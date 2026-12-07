package com.tjclp.xl.ooxml.xlsb

import scala.util.Try
import scala.xml.Elem
import cats.syntax.all.*
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.cf.{CfRule, Cfvo}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{XmlSecurity, XmlUtil}
import com.tjclp.xl.sheets.FilterIconSet

/**
 * Native classic icon sets translate into the self-contained rule XML supported by
 * CfRule.Preserved. Unknown extension children remain opaque. The numeric IDs match MS-XLSB
 * KPISets.
 */
private[xlsb] object XlsbIconSets:
  import XlsbRuleFields.*
  import XlsbStyleRecords.u16
  final case class Icon(
    kind: FilterIconSet,
    show: Boolean,
    reverse: Boolean,
    points: Vector[(Cfvo, Boolean)],
    priority: Int,
    stop: Boolean
  )
  private def count(set: FilterIconSet): Int = set.xmlToken.take(1).toIntOption.getOrElse(0)
  private def xmlToken(v: Cfvo): (String, String) = v match
    case Cfvo.Min => "min" -> "";
    case Cfvo.Max => "max" -> "";
    case Cfvo.Num(n) => "num" -> n.bigDecimal.stripTrailingZeros.toPlainString
    case Cfvo.Percent(n) => "percent" -> n.bigDecimal.stripTrailingZeros.toPlainString
    case Cfvo.Percentile(n) => "percentile" -> n.bigDecimal.stripTrailingZeros.toPlainString;
    case Cfvo.Formula(s) => "formula" -> s

  def read(
    frames: Vector[Biff12.Record],
    at: ARef,
    priority: Int,
    stop: Boolean,
    decode: Decode
  ): XLResult[Option[CfRule]] =
    frames.find(_.kind == 465) match
      case None => Right(None)
      case Some(start) =>
        for
          id <- start.int(0)
          flags <- start.u16(4)
          thresholds <- frames.filter(_.kind == 471).traverse { r =>
            for
              point <- XlsbConditionalFormats.readValue(r, at, decode)
              use <- r.int(12)
              inclusive <- r.int(16)
            yield point.map(_ -> (use == 0 || inclusive != 0))
          }
        yield for
          set <- FilterIconSet.values
            .lift(id)
            .filter(k => count(k) == thresholds.size && k != FilterIconSet.NoIcons)
          if thresholds.forall(_.isDefined)
        yield
          val points = thresholds.flatten.map { (c, gte) =>
            val (key, value) = xmlToken(c)
            XmlUtil.elem(
              "cfvo",
              (Vector("type" -> key) ++ Option.when(value.nonEmpty)("val" -> value).toList ++ Option
                .unless(gte)("gte" -> "0")
                .toList)*
            )()
          }
          val icon = XmlUtil.elem(
            "iconSet",
            (Vector("iconSet" -> set.xmlToken) ++ Option
              .when((flags & 2) != 0)("showValue" -> "0")
              .toList ++ Option.when((flags & 4) == 0)("reverse" -> "1").toList)*
          )(points*)
          val rule = XmlUtil.elem(
            "cfRule",
            (Vector(
              "xmlns" -> XmlUtil.nsSpreadsheetML,
              "type" -> "iconSet",
              "priority" -> priority.toString
            ) ++ Option.when(stop)("stopIfTrue" -> "1").toList)*
          )(icon)
          CfRule.Preserved(XmlUtil.compact(rule), Some(priority), None)

  def parse(rule: CfRule.Preserved): XLResult[Icon] =
    def children(e: Elem) = e.child.collect { case c: Elem => c }.toVector
    def v(e: Elem, k: String) = e.attribute(k).map(_.text)
    def allowed(e: Elem, keys: String*) = e.attributes.asAttrMap.keys.forall(keys.contains)
    def bool(e: Elem, k: String, d: Boolean) = v(e, k).fold(Option(d)) {
      case "1" | "true" => Some(true); case "0" | "false" => Some(false); case _ => None
    }
    XmlSecurity.parseSafe(rule.xml, "iconSet").flatMap { e =>
      (for
        _ <- Option.when(
          e.label == "cfRule" && v(e, "type")
            .contains("iconSet") && allowed(e, "type", "priority", "stopIfTrue") && rule.dxf.isEmpty
        )(())
        priority <- rule.priority.orElse(v(e, "priority").flatMap(_.toIntOption)).filter(_ > 0)
        stop <- bool(e, "stopIfTrue", false)
        group <- children(e) match
          case Vector(i)
              if i.label == "iconSet" && allowed(i, "iconSet", "percent", "showValue", "reverse") =>
            Some(i)
          case _ => None
        set <- FilterIconSet.values.find(
          _.xmlToken == v(group, "iconSet").getOrElse("3TrafficLights1")
        )
        percent <- bool(group, "percent", true) if percent
        show <- bool(group, "showValue", true); reverse <- bool(group, "reverse", false)
        cs = children(group) if cs.size == count(set) && set != FilterIconSet.NoIcons
        points <- cs.traverse { c =>
          for
            _ <- Option.when(
              c.label == "cfvo" && allowed(c, "type", "val", "gte") && children(c).isEmpty
            )(())
            gte <- bool(c, "gte", true)
            point <- v(c, "type").flatMap {
              case "min" => Some(Cfvo.Min); case "max" => Some(Cfvo.Max);
              case "formula" => v(c, "val").map(Cfvo.Formula.apply)
              case t =>
                v(c, "val")
                  .flatMap(s => Try(BigDecimal(s)).toOption)
                  .flatMap(n =>
                    t match
                      case "num" => Some(Cfvo.Num(n));
                      case "percent" => Some(Cfvo.Percent(n));
                      case "percentile" => Some(Cfvo.Percentile(n));
                      case _ => None
                  )
            }
          yield point -> gte
        }
      yield Icon(set, show, reverse, points, priority, stop)).toRight(
        XLError.UnsupportedCapability(
          "encode XLSB conditional format",
          "preserved rule",
          "rule or extension properties do not map to a classic BIFF12 icon set"
        )
      )
    }

  def records(icon: Icon, at: ARef, encode: Encode): XLResult[Array[Byte]] =
    icon.points
      .traverse { (point, gte) =>
        XlsbConditionalFormats.value(point, at, encode).map { b =>
          val buf = XlsbWorksheetSpans.le(b); buf.putInt(12, 1);
          buf.putInt(16, if gte then 1 else 0); b
        }
      }
      .map { vs =>
        Biff12Out.encode { out =>
          out.record(
            465,
            Biff12Out.encode { p =>
              p.int(icon.kind.ordinal);
              p.short((if icon.show then 0 else 2) | (if icon.reverse then 0 else 4))
            }
          )
          vs.foreach(out.record(471, _)); out.record(466)
        }
      }
