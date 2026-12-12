package com.tjclp.xl.ooxml.xlsb

import scala.xml.{Elem, Node}
import cats.syntax.all.*
import com.tjclp.xl.addressing.CellRange
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlUtil

/** Base worksheet calculation settings and the classic IGNOREECS production. */
private[xl] object XlsbSheetSettings:
  val customPropertyRel =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customProperty"
  final case class Property(name: String, rid: String)
  final case class Rule(ranges: Vector[CellRange], flags: Int)
  final case class Values(
    recalculate: Option[Boolean] = None,
    ignored: Vector[Rule] = Vector.empty,
    breaks: Vector[XlsbPageBreaks.Group] = Vector.empty,
    properties: Vector[Property] = Vector.empty
  )
  private val flags = Vector(
    "evalError",
    "emptyCellReference",
    "numberStoredAsText",
    "formulaRange",
    "formula",
    "twoDigitTextYear",
    "unlockedFormula",
    "listDataValidation",
    "calculatedColumn"
  )
  private def main(e: Elem): Boolean = Option(e.namespace).forall(_ == XmlUtil.nsSpreadsheetML)
  private def children(n: Node) = n.child.collect { case e: Elem => e }.toVector
  private def flag(e: Elem, name: String): Option[Boolean] =
    e.attribute(name).fold("false")(_.text.trim) match
      case "false" | "0" => Some(false)
      case "true" | "1" => Some(true)
      case _ => None

  private def rule(e: Elem): Option[Rule] = for
    _ <- Option.when(main(e) && e.label == "ignoredError")(())
    raw <- e.attribute("sqref").map(_.text)
    areas <- raw.trim
      .split("\\s+")
      .iterator
      .filter(_.nonEmpty)
      .toVector
      .traverse(t => CellRange.parse(t).toOption.map(r => CellRange(r.start, r.end)))
    if areas.size < 8192
    bits <- flags.zipWithIndex.foldM(0)((bits, f) =>
      flag(e, f._1).map(on => if on then bits | (1 << f._2) else bits)
    )
  yield Rule(areas, bits)

  private def property(e: Elem): Option[Property] = for
    _ <- Option.when(
      main(e) && e.label == "customPr" && children(e).isEmpty && e.attributes.length == 2
    )(())
    name <- e
      .attribute("name")
      .map(a => XmlUtil.decodeXstring(a.text))
      .filter(s => s.nonEmpty && s.length <= 65535)
    id <- XlsbPageSetup.rid(e).filter(_.length <= 255)
  yield Property(name, id)

  def recognized(e: Elem): Boolean = main(e) && (e.label match
    case "customProperties" =>
      e.attributes.isEmpty && children(e).nonEmpty && children(e).forall(property(_).nonEmpty)
    case "rowBreaks" | "colBreaks" => XlsbPageBreaks.fromXml(e).isDefined
    case "sheetCalcPr" =>
      children(e).isEmpty && e.attributes.asAttrMap.keySet.subsetOf(Set("fullCalcOnLoad")) &&
      flag(e, "fullCalcOnLoad").nonEmpty
    case "ignoredErrors" =>
      e.attributes.isEmpty && children(e).nonEmpty && children(e).forall(r =>
        children(r).isEmpty &&
          r.attributes.asAttrMap.keySet.subsetOf(flags.toSet + "sqref") && rule(r).nonEmpty
      )
    case _ => false)

  def fromXml(path: String, root: Elem): XLResult[Values] =
    val calc = children(root).filter(e => main(e) && e.label == "sheetCalcPr")
    val lists = children(root).filter(e => main(e) && e.label == "ignoredErrors")
    if calc.size > 1 || lists.size > 1 then
      Left(XLError.ParseError(path, "duplicate worksheet settings"))
    else
      Right(
        Values(
          calc.headOption.flatMap(flag(_, "fullCalcOnLoad")),
          lists.flatMap(children).flatMap(rule),
          children(root).flatMap(XlsbPageBreaks.fromXml),
          children(root)
            .filter(e => main(e) && e.label == "customProperties")
            .flatMap(children)
            .flatMap(property)
        )
      )

  private[xlsb] def readRule(r: Biff12.Record): XLResult[Rule] = for
    bits <- r.int(0)
    count <- r.int(4)
    _ <- Either.cond(
      count >= -1 && count < 8192 && r.payloadSize == 8 + 16 * count.max(0),
      (),
      r.invalid("invalid ignored-error range count")
    )
    ranges <- (0 until count).toVector.traverse(i => XlsbSheetObjects.range(r, 8 + i * 16))
  yield Rule(ranges, bits & 0x1ff)

  def fromBinary(path: String, bytes: Array[Byte]): XLResult[Values] =
    fromBinaryWithLosses(path, bytes).flatMap((v, losses) => losses.headOption.toLeft(v))

  /** A bad optional record can be omitted independently of the other worksheet settings. */
  def fromBinaryWithLosses(path: String, bytes: Array[Byte]): XLResult[(Values, Vector[XLError])] =
    final case class Pending(group: XlsbPageBreaks.Group, count: Int)
    final case class State(
      values: Values = Values(),
      inIgnored: Boolean = false,
      // Retain the first error until the collection ends, so one bad group yields one loss.
      page: Option[XLResult[Pending]] = None,
      losses: Vector[XLError] = Vector.empty
    ):
      def omit(error: XLError): State = copy(losses = losses :+ error)
      def finishPage(result: XLResult[XlsbPageBreaks.Group]): State =
        val closed = copy(page = None)
        result.fold(
          closed.omit,
          g => closed.copy(values = values.copy(breaks = values.breaks :+ g))
        )
      def finishIncomplete: State = page.fold(this)(p =>
        finishPage(
          p.flatMap(_ => Left(XLError.ParseError(path, "unterminated page break collection")))
        )
      )

    Biff12
      .fold(path, bytes, 129, 130, State()) { (s, r) =>
        val v = s.values
        r.kind match
          case 625 =>
            val property = for
              name <- r.string(0, 65535)
              offset = 4 + 2 * name.length
              id <- r.string(offset, 255)
              _ <- Either.cond(
                name.nonEmpty && id.nonEmpty && offset + 4 + 2 * id.length == r.payloadSize,
                (),
                r.invalid("invalid sheet custom property")
              )
            yield Property(name, id)
            Right(
              property.fold(s.omit, p => s.copy(values = v.copy(properties = v.properties :+ p)))
            )
          case 392 | 394 =>
            val pending = for
              count <- r.int(0)
              manual <- r.int(4)
              _ <- Either.cond(
                r.payloadSize == 8 && count >= 0 && count <= XlsbPageBreaks.maxReadable &&
                  manual >= 0 && manual <= count,
                (),
                r.invalid("invalid page break count")
              )
              _ <- Either.cond(
                !v.breaks.exists(_.begin == r.kind),
                (),
                r.invalid("duplicate page break collection")
              )
            yield Pending(XlsbPageBreaks.Group(r.kind == 392, Vector.empty), count)
            Right(s.finishIncomplete.copy(page = Some(pending)))
          case 396 =>
            val pending = for
              active <- s.page.getOrElse(Left(r.invalid("unexpected page break")))
              _ <- Either.cond(
                active.group.entries.size < active.count,
                (),
                r.invalid("unexpected page break")
              )
              br <- XlsbPageBreaks.entry(r)
            yield active.copy(group = active.group.copy(entries = active.group.entries :+ br))
            Right(s.copy(page = Some(pending)))
          case 393 | 395 =>
            val group = s.page
              .getOrElse(Left(r.invalid("unexpected page break collection end")))
              .flatMap { p =>
                Either.cond(
                  r.kind == p.group.begin + 1 && p.group.entries.size == p.count && r.payloadSize == 0,
                  p.group,
                  r.invalid("invalid page break collection end")
                )
              }
            Right(s.finishPage(group))
          case 663 if v.recalculate.isEmpty && r.payloadSize == 1 =>
            r.byte(0).map(n => s.copy(values = v.copy(recalculate = Some((n & 1) != 0))))
          case 648 if !s.inIgnored && v.ignored.isEmpty && r.payloadSize == 0 =>
            Right(s.copy(inIgnored = true))
          case 649 if s.inIgnored =>
            readRule(r).map(rule => s.copy(values = v.copy(ignored = v.ignored :+ rule)))
          case 650 if s.inIgnored && v.ignored.nonEmpty && r.payloadSize == 0 =>
            Right(s.copy(inIgnored = false))
          case 663 | 648 | 649 | 650 =>
            Left(r.invalid("invalid worksheet settings record sequence"))
          case _ => Right(s)
      }
      .flatMap { s =>
        val done = s.finishIncomplete
        Either.cond(
          !done.inIgnored,
          done.values -> done.losses,
          XLError.ParseError(path, "unterminated ignored errors")
        )
      }

  private[xlsb] def ruleBytes(rule: Rule): Array[Byte] = Biff12Out.encode { out =>
    out.int(rule.flags); out.int(rule.ranges.size);
    rule.ranges.foreach(XlsbWriter.writeRange(out, _))
  }

  /** Preserve foreign bytes between rules. Collapse the enclosing collection only when empty. */
  private[xlsb] def moveIgnoredTargets(
    path: String,
    bytes: Array[Byte],
    move: CellRange => Option[CellRange]
  ): XLResult[Array[Byte]] =
    XlsbWorksheetSpans.collect(path, bytes).flatMap { sheet =>
      val rules = sheet.all(649)
      if rules.isEmpty then Right(bytes)
      else
        rules
          .traverse { record =>
            readRule(record).map { rule =>
              val moved = rule.ranges.flatMap(move)
              val patch =
                if rule.ranges == moved then None
                else if moved.isEmpty then
                  Some(
                    XlsbWorksheetSpans
                      .Patch(record.frameOffset, record.endOffset, Array.emptyByteArray)
                  )
                else
                  val updated = ruleBytes(rule.copy(ranges = moved))
                  // A source-backed edit owns only the range list.
                  Array.copy(record.payloadBytes, 0, updated, 0, 4)
                  Some(XlsbWorksheetSpans.frame(record, updated))
              (moved.nonEmpty || rule.ranges.isEmpty, patch)
            }
          }
          .flatMap { mapped =>
            val patches = mapped.flatMap(_._2)
            if patches.isEmpty then Right(bytes)
            else if mapped.exists(_._1) then XlsbWorksheetSpans.render(path, bytes, patches)
            else
              (sheet.first(648), sheet.first(650)) match
                case (Some(begin), Some(end))
                    if begin.endOffset + rules
                      .map(r => r.endOffset - r.frameOffset)
                      .sum == end.frameOffset =>
                  XlsbWorksheetSpans.render(
                    path,
                    bytes,
                    Vector(
                      XlsbWorksheetSpans
                        .Patch(begin.frameOffset, end.endOffset, Array.emptyByteArray)
                    )
                  )
                case _ =>
                  Left(
                    XLError.UnsupportedCapability(
                      "shift ignored errors",
                      path,
                      "the empty collection contains other records"
                    )
                  )
          }
    }

  def toBinary(path: String, bytes: Array[Byte], v: Values): XLResult[Array[Byte]] =
    if v.breaks.exists(_.entries.size > XlsbPageBreaks.maxWritable) then
      Left(XLError.InvalidWorkbook(s"XLSB page break count exceeds ${XlsbPageBreaks.maxWritable}"))
    else if v == Values() then Right(bytes)
    else
      XlsbWorksheetSpans.collect(path, bytes).flatMap { recs =>
        val calc = v.recalculate.map(on =>
          recs.insertion(663, Biff12Out.encode(_.record(663, Array[Byte](if on then 1 else 0))))
        )
        val ignored = Option.when(v.ignored.nonEmpty) {
          val data = Biff12Out.encode { out =>
            out.record(648); v.ignored.foreach(r => out.record(649, ruleBytes(r))); out.record(650)
          }
          recs.insertion(648, data)
        }
        val props = Option.when(v.properties.nonEmpty) {
          recs.insertion(
            625,
            Biff12Out.encode(out =>
              v.properties.foreach { prop =>
                out.record(
                  625,
                  Biff12Out.encode(p => { p.wideString(prop.name); p.wideString(prop.rid) })
                )
              }
            )
          )
        }
        XlsbWorksheetSpans.render(
          path,
          bytes,
          (calc.toList ++ ignored.toList ++ props.toList).toVector ++ v.breaks
            .map(g => recs.insertion(g.begin, g.binary))
        )
      }

  def toXml(root: Elem, v: Values): Elem =
    val withBreaks =
      if v.breaks.isEmpty && v.properties.isEmpty then root
      else
        val later = Set(
          "customProperties",
          "cellWatches",
          "ignoredErrors",
          "smartTags",
          "drawing",
          "legacyDrawing",
          "legacyDrawingHF",
          "picture",
          "oleObjects",
          "controls",
          "webPublishItems",
          "tableParts",
          "extLst"
        )
        val (before, tail) = root.child.span(n => !later(n.label))
        val props = Option.when(v.properties.nonEmpty) {
          val items = v.properties.map(p =>
            XlsbPageSetup.related(
              XmlUtil
                .elem("customPr", "name" -> XmlUtil.escapeXstringAttr(p.name))()
                .copy(scope = root.scope),
              p.rid
            )
          )
          XmlUtil.elem("customProperties")(items*).copy(scope = root.scope)
        }
        root.copy(child =
          before ++ v.breaks
            .sortBy(_.begin)
            .map(_.xml.copy(scope = root.scope)) ++ props.toList ++ tail
        )
    val after = v.recalculate.fold(withBreaks) { on =>
      val pos = withBreaks.child.lastIndexWhere(_.label == "sheetData") + 1
      val elem = XmlUtil
        .elem("sheetCalcPr", "fullCalcOnLoad" -> (if on then "1" else "0"))()
        .copy(scope = root.scope)
      withBreaks.copy(child = withBreaks.child.patch(pos, Seq(elem), 0))
    }
    if v.ignored.isEmpty then after
    else
      val later = Set(
        "smartTags",
        "drawing",
        "legacyDrawing",
        "legacyDrawingHF",
        "picture",
        "oleObjects",
        "controls",
        "webPublishItems",
        "tableParts",
        "extLst"
      )
      val at = after.child.indexWhere(n => later(n.label))
      val rows = v.ignored.map { r =>
        val attrs = flags.zipWithIndex.collect {
          case (name, i) if (r.flags & (1 << i)) != 0 => name -> "1"
        }
        val refs =
          r.ranges.map(a => if a.start == a.end then a.start.toA1 else a.toA1).mkString(" ")
        XmlUtil.elem("ignoredError", (("sqref" -> refs) +: attrs)*)().copy(scope = root.scope)
      }
      val list = XmlUtil.elem("ignoredErrors")(rows*).copy(scope = root.scope)
      after.copy(child = after.child.patch(if at < 0 then after.child.size else at, Seq(list), 0))
