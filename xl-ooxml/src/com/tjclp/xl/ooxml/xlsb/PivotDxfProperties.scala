package com.tjclp.xl.ooxml.xlsb

import scala.collection.mutable
import scala.util.boundary, boundary.break
import scala.xml.Elem
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.styles.fill.PatternType

/**
 * Sparse DXF properties: the presence of an individual color or alignment attribute is significant.
 */
private[xlsb] object PivotDxfProperties:
  private val sides = Vector("top", "bottom", "left", "right", "diagonal", "vertical", "horizontal")
  private val alignment = Map(
    15 -> "horizontal",
    16 -> "vertical",
    17 -> "textRotation",
    18 -> "indent",
    19 -> "readingOrder",
    20 -> "wrapText",
    21 -> "justifyLastLine",
    22 -> "shrinkToFit",
    42 -> "relativeIndent"
  )
  private val fontBooleans = Map(
    28 -> "i",
    29 -> "strike",
    30 -> "outline",
    31 -> "shadow",
    32 -> "condense",
    33 -> "extend"
  )
  private val patterns = XlsbStyleRecords.patterns.map(PatternType.token)
  private val lineNames = XlsbStyleXml.borderStyles
  private val underlines = Map(
    0 -> "none",
    1 -> "single",
    2 -> "double",
    33 -> "singleAccounting",
    34 -> "doubleAccounting"
  )
  private val vert = Vector("baseline", "superscript", "subscript")
  private val schemes = Vector("none", "major", "minor")

  def decode(path: String, r: Biff12.Record): XLResult[Elem] = boundary:
    val p = new PivotPart(path, e => break(Left(e))); import p.*
    val c = new Cursor(r); c.word(); c.word(); val size = c.word()
    val font = Vector.newBuilder[Elem]; val fill = Vector.newBuilder[Elem];
    val border = Vector.newBuilder[Elem]
    val pattern = Vector.newBuilder[(String, String)];
    val battrs = Vector.newBuilder[(String, String)]
    val align = Vector.newBuilder[(String, String)];
    val protect = Vector.newBuilder[(String, String)]; val num = Vector.newBuilder[(String, String)]
    val seen = mutable.Set.empty[Int]
    def color(tag: String): Elem =
      val node =
        get(XlsbStyleXml.color(r, c.offset, tag)).getOrElse(xml(tag, Vector("auto" -> "1")));
      c.offset += 8; node
    def text(): String = {
      val length = c.word(); val end = c.offset.toLong + length * 2L
      if end > r.payloadSize then fail("truncated DXF string")
      val v = new String(
        r.payloadBytes,
        c.offset,
        length * 2,
        java.nio.charset.StandardCharsets.UTF_16LE
      );
      c.offset = end.toInt; v
    }
    def choice(xs: Vector[String], i: Int) =
      xs.lift(i).getOrElse(fail("unknown differential style enumeration"))
    def boolean() = {
      val v = c.byte(); if v > 1 then fail("invalid differential style Boolean"); v.toString
    }
    for _ <- 0 until size do
      val start = c.offset; val id = c.word(); val width = c.word()
      if width < 4 || width > r.payloadSize - start || !seen.add(id) then
        fail("invalid or repeated differential style property")
      id match
        case 0 => pattern += "patternType" -> choice(patterns, c.byte())
        case 1 | 2 => fill += color(if id == 1 then "fgColor" else "bgColor")
        case 5 => font += color("color")
        case k if k >= 6 && k <= 12 =>
          val ink = color("color"); val line = choice(lineNames, c.word());
          border += xml(sides(k - 6), Vector("style" -> line), Vector(ink))
        case 13 | 14 => battrs += (if id == 13 then "diagonalUp" else "diagonalDown") -> boolean()
        case k if alignment.contains(k) =>
          val v = k match
            case 15 => choice(XlsbStyleXml.horizontal, c.byte())
            case 16 => choice(XlsbStyleXml.vertical, c.byte())
            case 18 => c.word().toString
            case 42 => c.word().toShort.toString
            case 20 | 21 | 22 => boolean()
            case _ => c.byte().toString
          align += alignment(k) -> v
        case 24 => font += xml("name", Vector("val" -> text()))
        case 25 =>
          val weight = c.word();
          if weight != 400 && weight != 700 then fail("unrepresentable differential font weight")
          font += xml("b", Vector("val" -> (if weight == 700 then "1" else "0")))
        case 26 =>
          font += xml(
            "u",
            Vector("val" -> underlines.getOrElse(c.word(), fail("unknown underline")))
          )
        case 27 => font += xml("vertAlign", Vector("val" -> choice(vert, c.word())))
        case k if fontBooleans.contains(k) =>
          font += xml(fontBooleans(k), Vector("val" -> boolean()))
        case 34 | 35 =>
          font += xml(if id == 34 then "charset" else "family", Vector("val" -> c.byte().toString))
        case 36 =>
          font += xml(
            "sz",
            Vector("val" -> (BigDecimal(c.int()) / 20).bigDecimal.stripTrailingZeros.toPlainString)
          )
        case 37 => font += xml("scheme", Vector("val" -> choice(schemes, c.byte())))
        case 38 => num += "formatCode" -> text()
        case 41 => num += "numFmtId" -> c.word().toString
        case 43 | 44 => protect += (if id == 43 then "locked" else "hidden") -> boolean()
        case k => fail(s"untranslated differential style property $k")
      if c.offset != start + width then fail("invalid differential style property width")
    c.end()
    val ff = font.result(); val fg = fill.result(); val pat = pattern.result();
    val bb = border.result(); val ba = battrs.result(); val aa = align.result();
    val nn = num.result(); val pp = protect.result()
    val parts = Vector.newBuilder[Elem]
    if ff.nonEmpty then parts += xml("font", child = ff)
    if nn.nonEmpty then parts += xml("numFmt", nn)
    if fg.nonEmpty || pat.nonEmpty then
      parts += xml("fill", child = Vector(xml("patternFill", pat, fg)))
    if aa.nonEmpty then parts += xml("alignment", aa)
    if bb.nonEmpty || ba.nonEmpty then
      val order = Vector("left", "right", "top", "bottom", "diagonal", "vertical", "horizontal")
      parts += xml("border", ba, bb.sortBy(e => order.indexOf(e.label)))
    if pp.nonEmpty then parts += xml("protection", pp)
    Right(xml("dxf", child = parts.result()))

  def encode(path: String, e: Elem): XLResult[Array[Byte]] = boundary:
    val p = new PivotPart(path, err => break(Left(err))); import p.*
    val props = mutable.Map.empty[Int, Array[Byte]]
    def prop(id: Int)(f: Biff12Out => Unit): Unit =
      if props.contains(id) then fail("repeated DXF property")
      props.update(id, Biff12Out.encode(f))
    def selection(xs: Vector[String], s: String): Int = {
      val at = xs.indexOf(s); if at < 0 then fail("unknown differential style enumeration"); at
    }
    def color(x: Elem): Array[Byte] =
      // A BrtFont BrtColor and the XFPropColor payload use the same eight-byte encoding.
      val (f, losses) = get(
        XlsbStyleBinary.encode(
          path,
          XlsbStyleXml.fonts,
          xml("font", child = Vector(x.copy(label = "color")))
        )
      )
      if losses.nonEmpty then fail("unsupported differential color")
      f.slice(12, 20)
    def value(x: Elem) = required(x, "val")
    def string(o: Biff12Out, s: String): Unit = {
      if s.length > 32767 then fail("DXF string is too long"); o.short(s.length);
      s.foreach(ch => o.short(ch.toInt))
    }
    check(e, Set.empty, Set("font", "numFmt", "fill", "alignment", "border", "protection"))
    val roots = children(e);
    if roots.map(_.label).distinct.size != roots.size then
      fail("duplicate differential style component")
    roots.foreach { root =>
      root.label match
        case "fill" =>
          check(root, Set.empty, Set("patternFill"));
          children(root) match
            case Vector(f) =>
              check(f, Set("patternType"), Set("fgColor", "bgColor"));
              attr(f, "patternType").foreach(v => prop(0)(_.byte(selection(patterns, v))))
              children(f).foreach(n =>
                prop(if n.label == "fgColor" then 1 else 2)(_.bytes(color(n)))
              )
            case _ => fail("unsupported differential fill")
        case "alignment" =>
          check(root, alignment.values.toSet);
          alignment.foreach { (id, k) =>
            attr(root, k).foreach { v =>
              prop(id) { o =>
                id match
                  case 15 => o.byte(selection(XlsbStyleXml.horizontal, v))
                  case 16 => o.byte(selection(XlsbStyleXml.vertical, v))
                  case 18 => o.short(number(root, k, max = 65535))
                  case 42 => o.short(number(root, k, min = -32768, max = 32767))
                  case 20 | 21 | 22 => o.byte(if bool(root, k) then 1 else 0)
                  case _ => o.byte(number(root, k, max = 255))
              }
            }
          }
        case "border" =>
          check(root, Set("diagonalUp", "diagonalDown"), sides.toSet)
          Vector("diagonalUp", "diagonalDown").zipWithIndex.foreach { (k, i) =>
            attr(root, k).foreach(_ => prop(13 + i)(_.byte(if bool(root, k) then 1 else 0)))
          }
          children(root).foreach { side =>
            check(side, Set("style"), Set("color")); val cs = children(side);
            if cs.size > 1 then fail("duplicate differential border color")
            prop(6 + sides.indexOf(side.label)) { o =>
              o.bytes(cs.headOption.fold(Array.fill[Byte](8)(0))(color));
              o.short(selection(lineNames, attr(side, "style").getOrElse("none")))
            }
          }
        case "numFmt" =>
          check(root, Set("numFmtId", "formatCode"));
          attr(root, "formatCode").foreach(s => prop(38)(string(_, s)));
          attr(root, "numFmtId").foreach(_ =>
            prop(41)(_.short(number(root, "numFmtId", max = 65535)))
          )
        case "protection" =>
          check(root, Set("locked", "hidden"));
          Vector("locked", "hidden").zipWithIndex.foreach { (k, i) =>
            attr(root, k).foreach(_ => prop(43 + i)(_.byte(if bool(root, k) then 1 else 0)))
          }
        case "font" =>
          check(
            root,
            Set.empty,
            fontBooleans.values.toSet ++ Set(
              "name",
              "b",
              "u",
              "vertAlign",
              "color",
              "charset",
              "family",
              "sz",
              "scheme"
            )
          )
          children(root).foreach { x =>
            if x.label != "color" then check(x, Set("val"))
            x.label match
              case "color" => prop(5)(_.bytes(color(x)))
              case "name" => prop(24)(string(_, value(x)))
              case "b" => prop(25)(_.short(if bool(x, "val", true) then 700 else 400))
              case "u" =>
                prop(26)(
                  _.short(
                    underlines
                      .find(_._2 == attr(x, "val").getOrElse("single"))
                      .map(_._1)
                      .getOrElse(fail("invalid differential underline"))
                  )
                )
              case "vertAlign" => prop(27)(_.short(selection(vert, value(x))))
              case "charset" | "family" =>
                prop(if x.label == "charset" then 34 else 35)(_.byte(number(x, "val", max = 255)))
              case "sz" =>
                val size = decimal(x, "val") * 20;
                if !size.isValidInt || size <= 0 then fail("invalid differential font size")
                prop(36)(_.int(size.toInt))
              case "scheme" => prop(37)(_.byte(selection(schemes, value(x))))
              case k =>
                val id = fontBooleans
                  .find(_._2 == k)
                  .map(_._1)
                  .getOrElse(fail("unsupported differential font property"));
                prop(id)(_.byte(if bool(x, "val", true) then 1 else 0))
          }
        case _ => fail("unsupported differential style component")
    }
    Right(Biff12Out.encode { o =>
      o.short(if props.contains(11) || props.contains(12) then 1 else 0); o.short(0);
      o.short(props.size)
      props.toVector.sortBy(_._1).foreach { (id, b) =>
        o.short(id); o.short(4 + b.length); o.bytes(b)
      }
    })
