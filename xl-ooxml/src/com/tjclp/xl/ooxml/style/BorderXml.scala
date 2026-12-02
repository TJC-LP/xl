package com.tjclp.xl.ooxml.style

import scala.xml.{Elem, UnprefixedAttribute}
import com.tjclp.xl.ooxml.{XmlSecurity, XmlUtil}
import com.tjclp.xl.styles.border.{Border, BorderSide, BorderStyle, DiagonalBorder}
import com.tjclp.xl.styles.color.Color

/**
 * CT_Border, including the shared diagonal line and its independent direction bits. A source with
 * extra fields retains its XML; edits replace only modeled properties that changed.
 */
private[xl] object BorderXml:
  private val order =
    Vector("start", "end", "left", "right", "top", "bottom", "diagonal", "vertical", "horizontal")
  private val sideNames = Vector("left", "right", "top", "bottom", "diagonal")
  private val tokens = BorderStyle.values
    .map(s => OoxmlStyles.borderStyleToken(s).toLowerCase(java.util.Locale.ROOT) -> s)
    .toMap
  private def kids(e: Elem) = e.child.collect { case n: Elem => n }.toVector
  private def modeled(e: Elem) = Option(e.namespace).forall(ns =>
    ns.isEmpty || ns == XmlUtil.nsSpreadsheetML || ns == "http://purl.oclc.org/ooxml/spreadsheetml/main"
  )
  private def child(e: Elem, k: String) = kids(e).find(n => n.label == k && modeled(n))
  private def enabled(e: Elem, k: String) = Set("1", "true")(e \@ k)
  private def side(e: Elem, k: String, palette: IndexedPalette): BorderSide =
    child(e, k).fold(BorderSide.none) { n =>
      val line =
        tokens.getOrElse((n \@ "style").toLowerCase(java.util.Locale.ROOT), BorderStyle.None)
      BorderSide(line, child(n, "color").flatMap(WorkbookStyles.parseColor(_, palette)))
    }
  private def model(e: Elem, palette: IndexedPalette) = Border(
    side(e, "left", palette),
    side(e, "right", palette),
    side(e, "top", palette),
    side(e, "bottom", palette),
    DiagonalBorder(
      side(e, "diagonal", palette),
      enabled(e, "diagonalUp"),
      enabled(e, "diagonalDown")
    )
  )

  private val colorAttrs = Set("rgb", "theme", "tint", "indexed", "auto")
  def read(e: Elem): Border = read(e, IndexedPalette.standard)
  def read(e: Elem, palette: IndexedPalette): Border =
    val b = model(e, palette)
    val extra = (e.attributes.asAttrMap.keySet -- Set("diagonalUp", "diagonalDown")).nonEmpty ||
      kids(e).exists { s =>
        !sideNames.contains(s.label) || !modeled(s) || Option(s.prefix).nonEmpty ||
        (s.attributes.asAttrMap.keySet - "style").nonEmpty ||
        s.attribute("style")
          .exists(v => !tokens.contains(v.text.toLowerCase(java.util.Locale.ROOT))) ||
        kids(s).exists { c =>
          c.label != "color" || !modeled(c) || Option(c.prefix).nonEmpty || kids(c).nonEmpty ||
          (c.attributes.asAttrMap.keySet -- Set("rgb", "theme", "tint")).nonEmpty ||
          (c.attribute("tint").isDefined && c.attribute("theme").isEmpty)
        }
      }
    if extra then b.copy(sourceXml = Some(XmlUtil.compact(e))) else b

  private def attr(e: Elem, k: String, value: Option[String]): Elem =
    val tail = e.attributes.remove(k)
    e.copy(attributes = value.fold(tail)(s => new UnprefixedAttribute(k, s, tail)))
  private def color(c: Color): Elem = c match
    case Color.Rgb(argb) => XmlUtil.elem("color", "rgb" -> f"$argb%08X")()
    case Color.Theme(slot, tint) =>
      XmlUtil.elem(
        "color",
        (Vector("theme" -> ColorHelpers.themeSlotToIndex(slot).toString) ++ OoxmlStyles
          .tintToken(tint)
          .map("tint" -> _))*
      )()

  private def sideXml(k: String, s: BorderSide): Elem =
    val attributes = Option
      .when(s.style != BorderStyle.None)("style" -> OoxmlStyles.borderStyleToken(s.style))
      .toList
    val ink =
      if s.style != BorderStyle.None || k == "diagonal" then s.color.toList.map(color) else Nil
    XmlUtil.elem(k, attributes*)(ink*)

  private def sides(b: Border) = Vector(
    "left" -> b.left,
    "right" -> b.right,
    "top" -> b.top,
    "bottom" -> b.bottom,
    "diagonal" -> b.diagonal.side
  )
  private def fresh(b: Border): Elem =
    val d = b.diagonal
    val flags = Option.when(d.down)("diagonalDown" -> "1").toList ++ Option
      .when(d.up)("diagonalUp" -> "1")
      .toList
    XmlUtil.elem("border", flags*)(sides(b).collect {
      case (k, s) if k != "diagonal" || d != DiagonalBorder.none => sideXml(k, s)
    }*)

  private def replace(e: Elem, key: String, value: Option[Elem], rank: Vector[String]): Elem =
    val idx = e.child.indexWhere { case n: Elem => n.label == key && modeled(n); case _ => false }
    if idx >= 0 then e.copy(child = e.child.patch(idx, value.toList, 1))
    else
      value.fold(e) { v =>
        val next = e.child.indexWhere(n => rank.indexOf(n.label) > rank.indexOf(key))
        e.copy(child = e.child.patch(if next < 0 then e.child.size else next, Seq(v), 0))
      }

  private def overlay(original: Elem, requested: Border, palette: IndexedPalette): Elem =
    val before = model(original, palette); val a = before.diagonal; val b = requested.diagonal
    val down =
      if a.down == b.down then original
      else attr(original, "diagonalDown", Option.when(b.down)("1"))
    val flags = if a.up == b.up then down else attr(down, "diagonalUp", Option.when(b.up)("1"))
    sides(before).zip(sides(requested)).foldLeft(flags) { case (node, ((k, old), (_, now))) =>
      if old == now then node
      else
        val raw =
          child(node, k).getOrElse(XmlUtil.elem(k)().copy(prefix = node.prefix, scope = node.scope))
        val line =
          if old.style == now.style then raw
          else
            attr(
              raw,
              "style",
              Option.when(now.style != BorderStyle.None)(OoxmlStyles.borderStyleToken(now.style))
            )
        val next =
          if old.color == now.color then line
          else
            val ink = now.color.map { c =>
              val encoded = color(c).copy(prefix = line.prefix, scope = line.scope)
              child(line, "color").fold(encoded) { originalColor =>
                val clean = originalColor.copy(attributes =
                  colorAttrs.foldLeft(originalColor.attributes)((as, key) => as.remove(key))
                )
                encoded.attributes.asAttrMap.toVector
                  .sortBy(_._1)
                  .foldLeft(clean)((e, a) => attr(e, a._1, Some(a._2)))
              }
            }
            replace(line, "color", ink, Vector("color"))
        replace(node, k, Some(next), order)
    }

  def write(b: Border): Elem = write(b, IndexedPalette.standard)
  def write(b: Border, palette: IndexedPalette): Elem =
    b.sourceXml
      .flatMap(xml => XmlSecurity.parseSafe(xml, "preserved border").toOption)
      .fold(fresh(b))(overlay(_, b, palette))
