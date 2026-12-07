package com.tjclp.xl.ooxml.xlsb

import java.nio.charset.StandardCharsets.UTF_16LE
import scala.collection.mutable
import scala.util.boundary, boundary.break
import scala.xml.{Elem, NamespaceBinding, Null, PrefixedAttribute}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlUtil

/**
 * The versioned registration belongs to the workbook or worksheet, independently of the slicer
 * part.
 */
private[xl] object XlsbSlicerRefs:
  val cacheRel = "http://schemas.microsoft.com/office/2007/relationships/slicerCache"
  val viewRel = "http://schemas.microsoft.com/office/2007/relationships/slicer"
  private val x15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
  final case class Ref(id: String, table: Boolean)
  private def uri(book: Boolean, table: Boolean) = (book, table) match
    case (true, false) => "{BBE1A952-AA13-448e-AADC-164F8A28A991}"
    case (false, false) => "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}"
    case (true, true) => "{46BE6895-7355-4A93-B00E-2C351335B9C9}"
    case (false, true) => "{3A4CF648-6AED-40F4-86FF-DC5316D8AED3}"
  private def listTag(book: Boolean) = if book then "slicerCaches" else "slicerList"
  private def itemTag(book: Boolean) = if book then "slicerCache" else "slicer"
  private val families = Vector(false, true)
  private def kids(e: Elem) = e.child.collect { case c: Elem => c }.toVector
  private def extFamily(e: Elem, book: Boolean): Option[Boolean] =
    if e.label != "ext" then None
    else families.find(t => e.attribute("uri").exists(_.text.equalsIgnoreCase(uri(book, t))))
  def isExtension(e: Elem, book: Boolean) = extFamily(e, book).isDefined

  private def first(book: Boolean, table: Boolean) =
    if !book then 1079 else if table then 2075 else 1070
  private def version(table: Boolean) = if table then 0x0f03 else 0x0e02
  private def family(kind: Int, blocks: List[Biff12.Extension], book: Boolean): Option[Boolean] =
    blocks match
      case b :: Nil if b.kind == 35 =>
        families.find { table =>
          val start = first(book, table)
          kind >= start && kind <= start + (if book && table then 1 else 3) &&
          b.targets.exists(t => t.product == 0 && t.version == version(table))
        }
      case _ => None
  def record(kind: Int, blocks: List[Biff12.Extension], book: Boolean) =
    family(kind, blocks, book).isDefined

  def refsXml(path: String, root: Elem, book: Boolean): XLResult[Vector[Ref]] = boundary:
    def bad(s: String): Nothing = break(Left(XLError.ParseError(path, s)))
    val es = kids(root)
      .filter(_.label == "extLst")
      .flatMap(kids)
      .flatMap(e => extFamily(e, book).map(_ -> e))
    if es.distinctBy(_._1).size != es.size then bad("duplicate slicer reference extension")
    val refs = es.flatMap { (table, e) =>
      if e.attributes.asAttrMap.keySet != Set("uri") then
        bad("unsupported slicer reference extension attributes")
      val listNamespace = if table && book then x15 else XlsbSlicers.ns
      val g = kids(e) match
        case Vector(s)
            if s.label == listTag(book) && s.namespace == listNamespace && s.attributes.isEmpty =>
          s
        case _ => bad("unsupported slicer reference collection")
      val rows = kids(g)
      if rows.isEmpty || !book && rows.size != 1 then
        bad("invalid slicer reference collection size")
      rows.map { n =>
        if n.label != itemTag(
            book
          ) || n.namespace != XlsbSlicers.ns || n.attributes.length != 1 || kids(n).nonEmpty
        then bad("unsupported slicer relationship reference")
        Ref(
          n.attribute(XmlUtil.nsRelationships, "id")
            .map(_.text)
            .filter(s => s.nonEmpty && s.length <= 255)
            .getOrElse(bad("invalid slicer relationship ID")),
          table
        )
      }
    }
    if refs.distinctBy(_.id).size != refs.size then bad("duplicate slicer relationship ID")
    Right(refs)
  def fromXml(path: String, root: Elem, book: Boolean): XLResult[Vector[String]] =
    refsXml(path, root, book).map(_.map(_.id))

  def withXml(root: Elem, book: Boolean, ids: Vector[String], table: Boolean = false): Elem =
    val base = root.scope
    val scope = NamespaceBinding(
      "x14",
      XlsbSlicers.ns,
      NamespaceBinding("x15", x15, NamespaceBinding("r", XmlUtil.nsRelationships, base))
    )
    val refs =
      ids.map(id => Elem("x14", itemTag(book), PrefixedAttribute("r", "id", id, Null), scope, true))
    val list = Elem(if table && book then "x15" else "x14", listTag(book), Null, scope, true, refs*)
    val ext = XmlUtil.elem("ext", "uri" -> uri(book, table))(list).copy(scope = base)
    if kids(root).exists(_.label == "extLst") then
      root.copy(child = root.child.map {
        case e: Elem if e.label == "extLst" =>
          e.copy(child = e.child.filterNot {
            case x: Elem => extFamily(x, book).contains(table)
            case _ => false
          } :+ ext)
        case n => n
      })
    else root.copy(child = root.child :+ Elem(root.prefix, "extLst", Null, base, true, ext))

  def refsBinary(path: String, bytes: Array[Byte], book: Boolean): XLResult[Vector[Ref]] = boundary:
    val p = new PivotPart(path, e => break(Left(e))); import p.*
    final class Group(val offset: Int):
      var state = 0
      var count = 0
    val groups = mutable.Map.empty[Boolean, Group]
    val ids = Vector.newBuilder[Ref]
    get(Biff12.foldWithContext(path, bytes, ()) { (_, r, blocks) =>
      family(r.kind, blocks, book) match
        case Some(table) =>
          val parent = blocks.headOption.fold(-1)(_.offset)
          val g = groups.getOrElseUpdate(table, new Group(parent))
          if g.offset != parent then fail("duplicate slicer reference extension")
          val start = first(book, table); val compact = book && table
          val item = if compact then start + 1 else start + 2
          if r.kind == start && g.state == 0 && r.payloadSize == 0 then g.state = 1
          else if r.kind == item && g.state == 1 then
            val c = new Cursor(r)
            if c.int() != 8 then fail("unsupported slicer reference FRTHeader")
            val n = c.word()
            if n < 1 || n > 255 || r.payloadSize != 6 + 2 * n then
              fail("invalid slicer relationship ID")
            ids += Ref(new String(r.payloadBytes, 6, 2 * n, UTF_16LE), table); g.count += 1
            if !compact then g.state = 2
          else if !compact && r.kind == start + 3 && g.state == 2 && r.payloadSize == 0 then
            g.state = 1
          else if !compact && r.kind == start + 1 && g.state == 1 && r.payloadSize == 0 then
            g.state = 3
          else fail("invalid slicer reference record sequence")
        case None =>
          if groups.values.exists(g => blocks.exists(_.offset == g.offset)) then
            fail("untranslated slicer reference extension")
      Right(())
    })
    val all = ids.result()
    if all.distinctBy(_.id).size != all.size || groups.exists { (table, g) =>
        g.count == 0 || !book && g.count != 1 || g.state != (if book && table then 1 else 3)
      }
    then fail("invalid or duplicate slicer relationship IDs")
    Right(all)
  def fromBinary(path: String, bytes: Array[Byte], book: Boolean): XLResult[Vector[String]] =
    refsBinary(path, bytes, book).map(_.map(_.id))

  def withBinary(
    path: String,
    bytes: Array[Byte],
    book: Boolean,
    ids: Vector[String],
    table: Boolean = false
  ): XLResult[Array[Byte]] = boundary:
    val p = new PivotPart(path, e => break(Left(e))); import p.*
    if ids.isEmpty || !book && ids.size != 1 || ids.distinct.size != ids.size || ids.exists(s =>
        s.isEmpty || s.length > 255
      )
    then fail("invalid slicer relationship IDs")
    val earlier = get(refsBinary(path, bytes, book))
    if earlier.exists(e => e.table == table || ids.contains(e.id)) then
      fail("duplicate destination slicer reference collection")
    val start = first(book, table); val compact = book && table; val end = if book then 132 else 130
    var ordinary = 0; var endAt = -1; var modelAt = -1
    val ext = mutable.LinkedHashMap.empty[Int, Int]
    get(Biff12.foldWithContext(path, bytes, ()) { (_, r, blocks) =>
      if blocks.isEmpty then
        if r.kind == end then endAt = r.frameOffset
        else if book && r.kind == 2121 then modelAt = r.frameOffset
        else if modelAt < 0 then ordinary = r.endOffset
      else
        blocks.lastOption.foreach(b =>
          ext.getOrElseUpdate(b.offset, if b.kind == 35 then r.kind else -1)
        )
      Right(())
    })
    if endAt < 0 then fail("missing parent end before slicer reference insertion")
    val previous =
      if book then
        Set(1036, 1113) ++ Option
          .when(table)(Set(1070, 1117, 2048, 2051, 2080, 2083))
          .toList
          .flatten
      else
        Set(1135, 1054, 1058) ++ Option
          .when(table)(Set(1079, 1103, 1104, 1169, 2068))
          .toList
          .flatten
    val latest = if modelAt < 0 then endAt else modelAt
    val pos = ext.iterator
      .collectFirst {
        case (offset, k) if offset >= ordinary && offset < latest && !previous(k) => offset
      }
      .getOrElse(latest)
    val b = Biff12Out.encode { o =>
      o.record(35, Biff12Out.encode(_.int(version(table)))); o.record(start)
      ids.foreach { id =>
        o.record(
          if compact then start + 1 else start + 2,
          Biff12Out.encode { q =>
            q.int(8); q.short(id.length); id.foreach(ch => q.short(ch.toInt))
          }
        )
        if !compact then o.record(start + 3)
      }
      if !compact then o.record(start + 1)
      o.record(36)
    }
    Right(bytes.take(pos) ++ b ++ bytes.drop(pos))
