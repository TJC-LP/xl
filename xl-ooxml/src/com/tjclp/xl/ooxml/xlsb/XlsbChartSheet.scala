package com.tjclp.xl.ooxml.xlsb

import scala.collection.mutable
import scala.util.boundary, boundary.break
import scala.xml.{Elem, NamespaceBinding, Null, PrefixedAttribute, TopScope}
import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlUtil
import com.tjclp.xl.ooxml.style.{ColorHelpers, DxfCodec}
import com.tjclp.xl.styles.color.Color

/** Chart tabs have their own record grammar (MS-XLSB §2.1.7.6), separate from a grid sheet. */
private[xl] object XlsbChartSheet:
  final case class Projection(xml: Elem, unknown: Vector[String])
  private val margins = Vector("left", "right", "top", "bottom", "header", "footer")
  private val headerFlags =
    Vector("differentOddEven", "differentFirst", "scaleWithDoc", "alignWithMargins")
  private val headerNames =
    Vector("oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter")
  private val printNames = Vector("paperSize", "horizontalDpi", "verticalDpi", "copies")
  private val relTags =
    Map(550 -> "drawing", 551 -> "legacyDrawing", 552 -> "legacyDrawingHF", 562 -> "picture")
  private def el(n: String, a: (String, String)*)(children: scala.xml.Node*) =
    XmlUtil.elem(n, a*)(children*)
  private def relElem(tag: String, rid: String): Elem =
    val e = el(tag)()
    e.copy(
      attributes = new PrefixedAttribute("r", "id", rid, Null),
      scope = NamespaceBinding("r", XmlUtil.nsRelationships, TopScope)
    )

  def fromBinary(path: String, bytes: Array[Byte]): XLResult[Projection] = boundary:
    def take[A](a: XLResult[A]): A = a.fold(e => break(Left(e)), identity)
    val props = Vector.newBuilder[Elem]
    val views = Vector.newBuilder[Elem]
    val remaining = Vector.newBuilder[Elem]
    val unknown = mutable.LinkedHashSet.empty[String]
    val prot = take(XlsbProtection.fromPart(path, bytes, XlsbProtection.Owner.Chart))
    take(Biff12.fold(path, bytes, 129, 130, ()) { (_, r) =>
      def u16(o: Int) = take(r.byte(o)) | (take(r.byte(o + 1)) << 8)
      def flag(mask: Int, i: Int) = if (mask & (1 << i)) != 0 then "1" else "0"
      def nullable(o: Int): (Int, Option[String]) =
        if take(r.int(o)) == -1 then (o + 4, None)
        else { val v = take(r.string(o, 32767)); (o + 4 + 2 * v.length, Some(v)) }
      r.kind match
        case 651 =>
          val color = take(XlsbStyles.color(r, 2, Vector.empty)).map(c =>
            DxfCodec.colorToXml(c).copy(label = "tabColor")
          )
          val code = take(r.string(10, 32767))
          val attrs =
            Vector("published" -> flag(u16(0), 0)) ++ Option.when(code.nonEmpty)("codeName" -> code)
          props += el("sheetPr", attrs*)(color.toList*)
        case 141 =>
          views += el(
            "sheetView",
            "tabSelected" -> flag(u16(0), 0),
            "zoomScale" -> take(r.int(2)).toString,
            "workbookViewId" -> take(r.int(6)).toString
          )()
        case 476 =>
          remaining += el(
            "pageMargins",
            margins.zipWithIndex.map((n, i) => n -> take(r.double(i * 8)).toString)*
          )()
        case 652 =>
          val flags = u16(18)
          val attrs = printNames.zipWithIndex.map((n, i) =>
            n -> java.lang.Integer.toUnsignedString(take(r.int(i * 4)))
          ) ++ Vector(
            "firstPageNumber" -> u16(16).toString,
            "orientation" -> (if (flags & 8) != 0 then "default"
                              else if (flags & 1) != 0 then "landscape"
                              else "portrait"),
            "blackAndWhite" -> flag(flags, 2),
            "useFirstPageNumber" -> flag(flags, 4),
            "draft" -> flag(flags, 5)
          )
          val (_, rid) = nullable(20)
          val node = el("pageSetup", attrs*)()
          remaining += rid
            .filter(_.nonEmpty)
            .fold(node)(id =>
              node.copy(
                attributes = new PrefixedAttribute("r", "id", id, node.attributes),
                scope = NamespaceBinding("r", XmlUtil.nsRelationships, node.scope)
              )
            )
        case 479 =>
          var pos = 2
          val content = headerNames.flatMap { name =>
            val (end, s) = nullable(pos); pos = end; s.map(v => el(name)(scala.xml.Text(v)))
          }
          remaining += el(
            "headerFooter",
            headerFlags.zipWithIndex.map((n, i) => n -> flag(u16(0), i))*
          )(content*)
        case k if relTags.contains(k) => remaining += relElem(relTags(k), take(r.string(0, 255)))
        case 129 | 130 | 139 | 140 | 142 | 480 | 669 | 679 => ()
        case k => unknown += s"chart sheet record $k"
      Right(())
    })
    val v = views.result()
    if v.isEmpty then break(Left(XLError.ParseError(path, "missing chart sheet view")))
    val children = props.result() ++ Vector(el("sheetViews")(v*)) ++ prot ++ remaining.result()
    Right(
      Projection(
        <chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">{
          children
        }</chartsheet>,
        unknown.toVector
      )
    )

  def unknownXml(xml: Elem): Vector[String] =
    val known = Set(
      "sheetPr",
      "sheetViews",
      "sheetProtection",
      "pageMargins",
      "pageSetup",
      "headerFooter"
    ) ++ relTags.values
    xml.child.collect {
      case e: Elem if !known(e.label) => "chart sheet element " + e.label
    }.toVector

  def binary(path: String, xml: Elem): XLResult[Array[Byte]] = boundary:
    def invalid(reason: String): Nothing = break(Left(XLError.ParseError(path, reason)))
    def opt(e: scala.xml.Node, key: String) = e.attribute(key).map(_.text)
    def flag(e: scala.xml.Node, key: String, default: Boolean = false) = opt(e, key).fold(default) {
      case "1" | "true" => true
      case "0" | "false" => false
      case _ => invalid(s"invalid $key Boolean")
    }
    def value(e: scala.xml.Node, key: String, default: Int) = opt(e, key).fold(default)(
      _.toLongOption
        .filter(v => v >= 0 && v <= 0xffffffffL)
        .map(_.toInt)
        .getOrElse(invalid(s"invalid $key"))
    )
    def rid(e: scala.xml.Node) = e.attribute(XmlUtil.nsRelationships, "id").map(_.text)
    val views = (xml \ "sheetViews" \ "sheetView").toVector
    if views.isEmpty then invalid("missing chart sheet view")
    Right(Biff12Out.encode { out =>
      out.record(129)
      (xml \ "sheetPr").headOption.foreach { p =>
        val color = (p \ "tabColor").headOption.flatMap { e =>
          opt(e, "rgb")
            .flatMap(s => scala.util.Try(java.lang.Long.parseLong(s, 16).toInt).toOption)
            .map(Color.Rgb.apply)
            .orElse {
              opt(e, "theme")
                .flatMap(_.toIntOption)
                .flatMap(ColorHelpers.themeSlotFromIndex)
                .map(slot =>
                  Color.Theme(slot, opt(e, "tint").flatMap(_.toDoubleOption).getOrElse(0d))
                )
            }
        }
        out.record(
          651,
          Biff12Out.encode { b =>
            b.short(if flag(p, "published", true) then 1 else 0); XlsbStyleWriter.color(b, color);
            b.wideString(opt(p, "codeName").getOrElse(""))
          }
        )
      }
      out.record(139)
      views.foreach { e =>
        out.record(
          141,
          Biff12Out.encode { b =>
            b.short(if flag(e, "tabSelected") then 1 else 0); b.int(value(e, "zoomScale", 100));
            b.int(value(e, "workbookViewId", 0))
          }
        );
        out.record(142)
      }
      out.record(140)
      (xml \ "sheetProtection")
        .collectFirst { case e: Elem => e }
        .foreach(e =>
          out.bytes(
            XlsbProtection
              .binary(e, XlsbProtection.Owner.Chart)
              .fold(err => break(Left(err)), identity)
          )
        )
      (xml \ "pageMargins").headOption.foreach(e =>
        out.record(
          476,
          Biff12Out.encode { b =>
            margins.foreach(n =>
              b.double(
                opt(e, n)
                  .flatMap(_.toDoubleOption)
                  .filter(v => v.isFinite && v >= 0)
                  .getOrElse(invalid("invalid chart margins"))
              )
            )
          }
        )
      )
      (xml \ "pageSetup").headOption.foreach { e =>
        out.record(
          652,
          Biff12Out.encode { b =>
            printNames.zip(Vector(1, 600, 600, 1)).foreach((n, d) => b.int(value(e, n, d)))
            b.short(value(e, "firstPageNumber", 1))
            val orientation = opt(e, "orientation").getOrElse("default")
            b.short(
              (if orientation == "default" then 8 else if orientation == "landscape" then 1 else 0)
              | (if flag(e, "blackAndWhite") then 4
                 else 0) | (if flag(e, "useFirstPageNumber") then 16
                            else 0) | (if flag(e, "draft") then 32 else 0)
            )
            rid(e).fold(b.int(-1))(b.wideString)
          }
        )
      }
      (xml \ "headerFooter").headOption.foreach { e =>
        out.record(
          479,
          Biff12Out.encode { b =>
            b.short(
              headerFlags.indices.foldLeft(0)((bits, i) =>
                if flag(e, headerFlags(i), i >= 2) then bits | (1 << i) else bits
              )
            )
            headerNames.foreach(n => (e \ n).headOption.fold(b.int(-1))(v => b.wideString(v.text)))
          }
        );
        out.record(480)
      }
      relTags.toVector.sortBy(_._1).foreach { (k, t) =>
        (xml \ t).headOption.foreach(e =>
          out.record(
            k,
            Biff12Out.encode(_.wideString(rid(e).getOrElse(invalid(s"$t requires a relationship"))))
          )
        )
      }
      out.record(130)
    })
