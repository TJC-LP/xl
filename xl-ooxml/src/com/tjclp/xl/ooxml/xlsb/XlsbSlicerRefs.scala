package com.tjclp.xl.ooxml.xlsb

import scala.collection.mutable
import scala.util.boundary, boundary.break
import scala.xml.{Elem, NamespaceBinding, PrefixedAttribute, Null}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlUtil

/** The parent part declares slicer references in a version-targeted extension, in both formats. */
private[xl] object XlsbSlicerRefs:
  val cacheRel = "http://schemas.microsoft.com/office/2007/relationships/slicerCache"
  val viewRel = "http://schemas.microsoft.com/office/2007/relationships/slicer"
  private val office2010 = 0x0e02
  private def uri(book: Boolean) = if book then "{BBE1A952-AA13-448e-AADC-164F8A28A991}"
  else "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}"
  private def listTag(book: Boolean) = if book then "slicerCaches" else "slicerList"
  private def itemTag(book: Boolean) = if book then "slicerCache" else "slicer"
  private def kids(e: Elem) = e.child.collect { case c: Elem => c }.toVector
  private def target(blocks: List[Biff12.Extension]) = blocks match
    case b :: Nil =>
      b.kind == 35 && b.targets.exists(t => t.product == 0 && t.version == office2010)
    case _ => false
  def record(kind: Int, blocks: List[Biff12.Extension], book: Boolean): Boolean =
    val first = if book then 1070 else 1079
    target(blocks) && kind >= first && kind <= first + 3
  def isExtension(e: Elem, book: Boolean): Boolean =
    e.label == "ext" && e.attribute("uri").exists(_.text.equalsIgnoreCase(uri(book)))
  def fromXml(path: String, root: Elem, book: Boolean): XLResult[Vector[String]] = boundary:
    def bad(s: String): Nothing = break(Left(XLError.ParseError(path, s)))
    val es = kids(root).filter(_.label == "extLst").flatMap(kids).filter(isExtension(_, book))
    if es.size > 1 then bad("multiple slicer reference extensions")
    val refs = es.flatMap { e =>
      if e.attributes.asAttrMap.keySet != Set("uri") then
        bad("unsupported slicer reference extension attributes")
      val g = kids(e) match
        case Vector(s)
            if s.label == listTag(book) && s.namespace == XlsbSlicers.ns && s.attributes.isEmpty =>
          s
        case _ => bad("unsupported slicer reference collection")
      val rows = kids(g); if rows.isEmpty then bad("empty slicer reference collection")
      rows.map { n =>
        if n.label != itemTag(
            book
          ) || n.namespace != XlsbSlicers.ns || n.attributes.length != 1 || kids(n).nonEmpty
        then bad("unsupported slicer relationship reference")
        n.attribute(XmlUtil.nsRelationships, "id")
          .map(_.text)
          .filter(_.nonEmpty)
          .getOrElse(bad("missing slicer relationship ID"))
      }
    }
    if refs.distinct.size != refs.size then bad("duplicate slicer relationship ID")
    Right(refs)
  def withXml(root: Elem, book: Boolean, ids: Vector[String]): Elem =
    val base = root.scope
    val scope =
      NamespaceBinding("x14", XlsbSlicers.ns, NamespaceBinding("r", XmlUtil.nsRelationships, base))
    val refs =
      ids.map(id => Elem("x14", itemTag(book), PrefixedAttribute("r", "id", id, Null), scope, true))
    val list = Elem("x14", listTag(book), Null, scope, true, refs*)
    val ext = XmlUtil.elem("ext", "uri" -> uri(book))(list).copy(scope = base)
    if kids(root).exists(_.label == "extLst") then
      root.copy(child = root.child.map {
        case e: Elem if e.label == "extLst" =>
          e.copy(child = e.child.filterNot {
            case x: Elem => isExtension(x, book); case _ => false
          } :+ ext)
        case n => n
      })
    else root.copy(child = root.child :+ Elem(root.prefix, "extLst", Null, base, true, ext))

  def fromBinary(path: String, bytes: Array[Byte], book: Boolean): XLResult[Vector[String]] =
    boundary:
      val p = new PivotPart(path, e => break(Left(e))); import p.*
      val first = if book then 1070 else 1079
      var state = 0; var enclosing = -1; val ids = Vector.newBuilder[String]
      get(Biff12.foldWithContext(path, bytes, ()) { (_, r, blocks) =>
        if record(r.kind, blocks, book) then
          val parent = blocks.headOption.map(_.offset).getOrElse(-1)
          if r.kind == first && state == 0 && r.payloadSize == 0 then {
            enclosing = parent; state = 1
          } else if parent != enclosing then
            fail("multiple or disjoint slicer reference collections")
          else if r.kind == first + 2 && state == 1 then
            val c = new Cursor(r);
            if c.int() != 8 then fail("unsupported slicer reference FRTHeader")
            val n = c.word();
            if n < 1 || n > 255 || r.payloadSize != 6 + n * 2 then
              fail("invalid slicer relationship ID")
            val id =
              new String(r.payloadBytes, 6, n * 2, java.nio.charset.StandardCharsets.UTF_16LE);
            ids += id; state = 2
          else if r.kind == first + 3 && state == 2 && r.payloadSize == 0 then state = 1
          else if r.kind == first + 1 && state == 1 && r.payloadSize == 0 then state = 3
          else fail("invalid slicer reference record sequence")
        else if state == 1 || state == 2 then fail("untranslated slicer reference extension")
        Right(())
      })
      val result = ids.result()
      if state != 0 && (state != 3 || result.isEmpty) || result.distinct.size != result.size then
        fail("invalid or duplicate slicer relationship IDs")
      Right(result)

  def withBinary(
    path: String,
    bytes: Array[Byte],
    book: Boolean,
    ids: Vector[String]
  ): XLResult[Array[Byte]] = boundary:
    val p = new PivotPart(path, e => break(Left(e))); import p.*
    if ids.isEmpty || ids.distinct.size != ids.size || ids.exists(s => s.isEmpty || s.length > 255)
    then fail("invalid slicer relationship IDs")
    if get(fromBinary(path, bytes, book)).nonEmpty then
      fail("duplicate destination slicer reference collection")
    val first = if book then 1070 else 1079; val end = if book then 132 else 130
    var ordinary = 0; var endAt = -1
    val ext = mutable.LinkedHashMap.empty[Int, Int]
    get(Biff12.foldWithContext(path, bytes, ()) { (_, r, blocks) =>
      if blocks.isEmpty then {
        if r.kind == end then endAt = r.frameOffset else ordinary = r.endOffset
      } else
        blocks.lastOption.filter(_.kind == 35).foreach(b => ext.getOrElseUpdate(b.offset, r.kind))
      Right(())
    })
    if endAt < 0 then fail("missing parent end before slicer reference insertion")
    val previous = if book then Set(1068) else Set(1135, 1054, 1058)
    val pos = ext.iterator
      .collectFirst { case (start, kind) if start >= ordinary && !previous(kind) => start }
      .getOrElse(endAt)
    val b = Biff12Out.encode { o =>
      o.record(35, Biff12Out.encode(_.int(office2010))); o.record(first)
      ids.foreach { id =>
        o.record(
          first + 2,
          Biff12Out.encode { p =>
            p.int(8); p.short(id.length); id.foreach(ch => p.short(ch.toInt))
          }
        );
        o.record(first + 3)
      }
      o.record(first + 1); o.record(36)
    }
    Right(bytes.take(pos) ++ b ++ bytes.drop(pos))
