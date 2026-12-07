package com.tjclp.xl.ooxml.xlsb

import scala.xml.{Elem, Node}
import cats.syntax.all.*
import com.tjclp.xl.addressing.CellRange
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlUtil

/** Base worksheet calculation settings and the classic IGNOREECS production. */
private[xl] object XlsbSheetSettings:
  final case class Rule(ranges: Vector[CellRange], flags: Int)
  final case class Values(recalculate: Option[Boolean] = None, ignored: Vector[Rule] = Vector.empty)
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

  def recognized(e: Elem): Boolean = main(e) && (e.label match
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
          lists.flatMap(children).flatMap(rule)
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
    Biff12
      .fold(path, bytes, 129, 130, (Values(), false)) { case ((v, open), r) =>
        r.kind match
          case 663 if v.recalculate.isEmpty && r.payloadSize == 1 =>
            r.byte(0).map(n => v.copy(recalculate = Some((n & 1) != 0)) -> open)
          case 648 if !open && v.ignored.isEmpty && r.payloadSize == 0 => Right(v -> true)
          case 649 if open => readRule(r).map(rule => v.copy(ignored = v.ignored :+ rule) -> true)
          case 650 if open && v.ignored.nonEmpty && r.payloadSize == 0 => Right(v -> false)
          case 663 | 648 | 649 | 650 =>
            Left(r.invalid("invalid worksheet settings record sequence"))
          case _ => Right(v -> open)
      }
      .flatMap { (v, open) =>
        Either.cond(!open, v, XLError.ParseError(path, "unterminated ignored errors"))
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
    if v == Values() then Right(bytes)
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
        XlsbWorksheetSpans.render(path, bytes, (calc.toList ++ ignored.toList).toVector)
      }

  def toXml(root: Elem, v: Values): Elem =
    val after = v.recalculate.fold(root) { on =>
      val pos = root.child.lastIndexWhere(_.label == "sheetData") + 1
      val elem = XmlUtil
        .elem("sheetCalcPr", "fullCalcOnLoad" -> (if on then "1" else "0"))()
        .copy(scope = root.scope)
      root.copy(child = root.child.patch(pos, Seq(elem), 0))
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
