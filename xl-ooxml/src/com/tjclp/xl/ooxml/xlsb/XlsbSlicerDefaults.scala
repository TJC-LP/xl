package com.tjclp.xl.ooxml.xlsb

import scala.collection.mutable
import scala.util.boundary, boundary.break
import scala.xml.{Elem, NamespaceBinding}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlUtil

/**
 * Workbook-wide default slicer and timeline style names are stored in two separate style
 * extensions.
 */
private[xl] object XlsbSlicerDefaults:
  final case class Family(
    uri: String,
    ns: String,
    prefix: String,
    tag: String,
    attribute: String,
    version: Int,
    begin: Int,
    styles: Int
  )
  val slicer = Family(
    "{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}",
    XlsbSlicers.ns,
    "x14",
    "slicerStyles",
    "defaultSlicerStyle",
    0x0e02,
    1131,
    1142
  )
  val timeline = Family(
    "{9260A510-F301-46a8-8635-F512D64BE5F5}",
    "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main",
    "x15",
    "timelineStyles",
    "defaultTimelineStyle",
    0x0f03,
    2096,
    2098
  )
  private val families = Vector(slicer, timeline)
  final case class Defaults(values: Map[Family, String], omissions: Vector[String])
  def builtIn(s: String, f: Family = slicer): Boolean =
    val pre = if f == slicer then "SlicerStyle" else "TimeSlicerStyle"
    (1 to 6).exists(i =>
      s.equalsIgnoreCase(pre + "Light" + i) || s.equalsIgnoreCase(pre + "Dark" + i)
    ) || (1 to 2).exists(i => s.equalsIgnoreCase(pre + "Other" + i))
  private def children(e: Elem) = e.child.collect { case x: Elem => x }.toVector
  def fromXml(path: String, r: Elem): XLResult[Defaults] = boundary:
    def bad(s: String): Nothing = break(Left(XLError.ParseError(path, s)))
    val result = Map.newBuilder[Family, String]; val notes = Vector.newBuilder[String]
    val ex = children(r).filter(_.label == "extLst").flatMap(children)
    families.foreach { f =>
      val matches = ex.filter(e => e.attribute("uri").exists(_.text.equalsIgnoreCase(f.uri)))
      if matches.size > 1 then bad("duplicate " + f.tag)
      matches.foreach { e =>
        children(e) match
          case Vector(t) if t.label == f.tag && t.namespace == f.ns =>
            if children(t).nonEmpty || (t.attributes.asAttrMap.keySet - f.attribute).nonEmpty then
              notes += s"custom ${f.tag} definitions"
            t.attribute(f.attribute).map(_.text).filter(_.nonEmpty).foreach { n =>
              if builtIn(n, f) then result += f -> n
              else notes += s"untranslated custom ${f.attribute} $n"
            }
          case _ => notes += s"unsupported ${f.tag} extension"
      }
    };
    Right(Defaults(result.result(), notes.result()))
  def fromBinary(path: String, bytes: Array[Byte]): XLResult[Defaults] = boundary:
    val p = new PivotPart(path, e => break(Left(e))); import p.*
    val result = mutable.LinkedHashMap.empty[Family, String];
    val notes = mutable.LinkedHashSet.empty[String]
    var active = Option.empty[(Family, Int)]
    get(Biff12.foldWithContext(path, bytes, ()) { (_, r, blocks) =>
      val block = blocks.headOption.filter(b => blocks.size == 1 && b.kind == 35 && b.includesExcel)
      families.find(f =>
        r.kind == f.begin && block.exists(
          _.targets.exists(t => t.product == 0 && t.version == f.version)
        )
      ) match
        case Some(f) => active = block.map(b => f -> b.offset)
        case None =>
          active.foreach { (f, offset) =>
            if block.forall(_.offset != offset) then fail("unterminated " + f.tag)
            if r.kind == f.styles then
              val c = new Cursor(r); if c.int() != 0 then fail("unexpected slicer style FRTHeader")
              val n = if get(r.int(c.offset)) == -1 then { c.int(); "" }
              else c.wide(255)
              c.end()
              if n.nonEmpty then
                if builtIn(n, f) then result.update(f, n)
                else notes += s"untranslated custom ${f.attribute} $n"
            else if r.kind == f.begin + 1 then active = None
            else if r.kind != f.styles + 1 then notes += s"custom ${f.tag} definitions"
          }
      Right(())
    });
    if active.nonEmpty then fail("unterminated slicer style extension")
    Right(Defaults(result.toMap, notes.toVector))
  def xml(root: Elem, values: Map[Family, String]): Elem =
    val old = children(root).find(_.label == "extLst")
    val original = old.getOrElse(XmlUtil.elem("extLst")().copy(scope = root.scope))
    val kept = original.child.filterNot {
      case e: Elem =>
        values.keys.exists(f => e.attribute("uri").exists(_.text.equalsIgnoreCase(f.uri)))
      case _ => false
    }
    val add = families.flatMap(f =>
      values.get(f).map { n =>
        val tag = XmlUtil
          .elem(f.tag, f.attribute -> n)()
          .copy(prefix = f.prefix, scope = NamespaceBinding(f.prefix, f.ns, root.scope))
        XmlUtil.elem("ext", "uri" -> f.uri)(tag).copy(scope = root.scope)
      }
    )
    val ext = original.copy(child = kept ++ add)
    if old.isEmpty then root.copy(child = root.child :+ ext)
    else
      root.copy(child = root.child.map { case e: Elem if e.label == "extLst" => ext; case n => n })
  def binary(path: String, bytes: Array[Byte], values: Map[Family, String]): XLResult[Array[Byte]] =
    boundary:
      val p = new PivotPart(path, e => break(Left(e))); import p.*
      val existing = get(fromBinary(path, bytes));
      val missing = values.filterNot((f, n) => existing.values.get(f).contains(n))
      if missing.isEmpty then break(Right(bytes))
      if existing.values.keys.exists(missing.contains) then
        fail("conflicting destination slicer style defaults")
      val end = get(
        Biff12.fold(path, bytes, 278, 279, Option.empty[Int])((a, r) =>
          Right(if r.kind == 279 then Some(r.frameOffset) else a)
        )
      ).getOrElse(fail("missing styles trailer"))
      val data = Biff12Out.encode { o =>
        families.foreach(f =>
          missing.get(f).foreach { n =>
            o.record(35, Biff12Out.encode(_.int(f.version))); o.record(f.begin)
            o.record(f.styles, Biff12Out.encode { b => b.int(0); b.wideString(n) });
            o.record(f.styles + 1); o.record(f.begin + 1); o.record(36)
          }
        )
      }
      Right(bytes.take(end) ++ data ++ bytes.drop(end))
