package com.tjclp.xl.ooxml.xlsb

import scala.xml.Elem
import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlUtil
import com.tjclp.xl.styles.fill.PatternType
import com.tjclp.xl.styles.font.Underline

/**
 * Component-level SpreadsheetML representation of native style fields, including fields outside
 * CellStyle. Source style inheritance and XF indices are handled by XlsbNamedStyles.
 */
private[xlsb] object XlsbStyleXml:
  import XlsbStyleRecords.u16
  final case class Section(begin: Int, item: Int, xml: String, row: String)
  val formats = Section(615, 44, "numFmts", "numFmt")
  val fonts = Section(611, 43, "fonts", "font")
  val fills = Section(603, 45, "fills", "fill")
  val borders = Section(613, 46, "borders", "border")
  val masters = Section(626, 47, "cellStyleXfs", "xf")
  val cells = Section(617, 47, "cellXfs", "xf")
  val names = Section(619, 48, "cellStyles", "cellStyle")
  val indexed = Section(565, 475, "indexedColors", "rgbColor")
  val sections = Vector(formats, fonts, fills, borders, masters, cells, names, indexed)
  val byStart = sections.map(s => s.begin -> s).toMap

  final case class Records(
    begins: Map[Section, Biff12.Record] = Map.empty,
    ends: Map[Section, Biff12.Record] = Map.empty,
    rows: Map[Section, Vector[Biff12.Record]] = Map.empty,
    active: Option[Section] = None,
    paletteStart: Option[Biff12.Record] = None,
    tableStylesEnd: Option[Biff12.Record] = None,
    dxfCount: Int = 0
  )
  def records(path: String, bytes: Array[Byte]): XLResult[Records] =
    Biff12.fold(path, bytes, 278, 279, Records()) { (s, r) =>
      byStart.get(r.kind) match
        case Some(t) => Right(s.copy(begins = s.begins.updated(t, r), active = Some(t)))
        case None =>
          s.active match
            case Some(t) if r.kind == t.begin + 1 =>
              Right(s.copy(ends = s.ends.updated(t, r), active = None))
            case Some(t) if r.kind == t.item =>
              Right(s.copy(rows = s.rows.updated(t, s.rows.getOrElse(t, Vector.empty) :+ r)))
            case _ if r.kind == 505 => r.int(0).map(n => s.copy(dxfCount = n))
            case _ if r.kind == 473 => Right(s.copy(paletteStart = Some(r)))
            case _ if r.kind == 509 => Right(s.copy(tableStylesEnd = Some(r)))
            case _ => Right(s)
    }

  private[xlsb] val horizontal = Vector(
    "general",
    "left",
    "center",
    "right",
    "fill",
    "justify",
    "centerContinuous",
    "distributed"
  )
  private[xlsb] val vertical = Vector("top", "center", "bottom", "justify", "distributed")
  private[xlsb] val applies = Vector(
    "applyNumberFormat",
    "applyFont",
    "applyAlignment",
    "applyBorder",
    "applyFill",
    "applyProtection"
  )
  def elem(tag: String, attrs: (String, String)*)(kids: scala.xml.Node*): Elem =
    XmlUtil.elem(tag, attrs*)(kids*)
  private def bool(value: Boolean) = if value then "1" else "0"
  def rgba(bytes: Int): String =
    f"${(bytes >>> 24) & 255}%02X${bytes & 255}%02X${(bytes >>> 8) & 255}%02X${(bytes >>> 16) & 255}%02X"

  private[xlsb] def color(r: Biff12.Record, at: Int, label: String): XLResult[Option[Elem]] = for
    flags <- r.byte(at); id <- r.byte(at + 1); t <- r.u16(at + 2); value <- r.int(at + 4)
    kind = flags >>> 1
    _ <- Either.cond(kind <= 3, (), r.invalid("unknown style color"))
    tint = t.toShort.toInt / (if t >= 32768 then 32768.0 else 32767.0)
  yield
    val attr = kind match
      case 1 => Some("indexed" -> id.toString)
      case 2 => Some("rgb" -> rgba(value))
      case 3 => Some("theme" -> id.toString)
      case _ => None
    attr.map(a =>
      elem(label, (Vector(a) ++ Option.when(t != 0)("tint" -> tint.toString).toList)*)()
    )

  def row(s: Section, r: Biff12.Record): XLResult[Elem] = s match
    case `fonts` =>
      for
        height <- r.u16(0); flags <- r.u16(2); weight <- r.u16(4); esc <- r.u16(6); u <- r.byte(8)
        underline <- XlsbStyleRecords.underlines.get(u).toRight(r.invalid("invalid font underline"))
        family <- r.byte(9); charset <- r.byte(10); ink <- color(r, 12, "color");
        scheme <- r.byte(20); name <- r.string(21, 31)
      yield
        val kids = Vector.newBuilder[Elem]
        kids += elem("name", "val" -> name)()
        if charset != 0 then kids += elem("charset", "val" -> charset.toString)()
        if family != 0 then kids += elem("family", "val" -> family.toString)()
        if weight >= 700 then kids += elem("b")()
        Vector(
          2 -> "i",
          8 -> "strike",
          16 -> "outline",
          32 -> "shadow",
          64 -> "condense",
          128 -> "extend"
        ).foreach((bit, tag) => if (flags & bit) != 0 then kids += elem(tag)())
        ink.foreach(kids += _)
        kids += elem("sz", "val" -> (height / 20.0).toString)()
        if underline != Underline.None then kids += elem("u", "val" -> Underline.token(underline))()
        if esc != 0 then
          kids += elem("vertAlign", "val" -> (if esc == 1 then "superscript" else "subscript"))()
        if scheme == 1 || scheme == 2 then
          kids += elem("scheme", "val" -> (if scheme == 1 then "major" else "minor"))()
        elem("font")(kids.result()*)
    case `fills` =>
      for
        pattern <- r.int(0)
        result <-
          if pattern == 40 then
            for
              kind <- r.int(20); params <- (0 until 5).toVector.traverse(i => r.double(24 + 8 * i))
              n <- r.int(64);
              _ <- Either.cond(
                n >= 0 && n <= (r.payloadSize - 68) / 16,
                (),
                r.invalid("invalid gradient stop count")
              )
              stops <- (0 until n).toVector.traverse { i =>
                for c <- color(r, 68 + i * 16, "color"); pos <- r.double(76 + i * 16)
                yield elem("stop", "position" -> pos.toString)(c.toList*)
              }
            yield
              val attributes =
                if kind == 0 then Vector("type" -> "linear", "degree" -> params(0).toString)
                else
                  Vector("type" -> "path") ++ Vector("left", "right", "top", "bottom").zip(
                    params.drop(1).map(_.toString)
                  )
              elem("gradientFill", attributes*)(stops*)
          else
            for
              pat <- XlsbStyleRecords.patterns
                .lift(pattern)
                .toRight(r.invalid("unknown pattern fill"))
              fg <- color(r, 4, "fgColor"); bg <- color(r, 12, "bgColor")
            yield elem("patternFill", "patternType" -> PatternType.token(pat))(
              (if pattern == 0 then Nil else fg.toList ++ bg.toList)*
            )
      yield elem("fill")(result)
    case `borders` =>
      for
        flags <- r.byte(0)
        sides <- Vector(("left", 21), ("right", 31), ("top", 1), ("bottom", 11), ("diagonal", 41))
          .traverse { (label, at) =>
            for
              id <- r.byte(at);
              style <- borderStyles.lift(id).toRight(r.invalid("unknown border style"));
              ink <- color(r, at + 2, "color")
            yield elem(label, Option.when(id != 0)("style" -> style).toList*)(
              (if id == 0 && label != "diagonal" then Nil else ink.toList)*
            )
          }
      yield elem(
        "border",
        (Option.when((flags & 2) != 0)("diagonalUp" -> "1").toList ++ Option
          .when((flags & 1) != 0)("diagonalDown" -> "1")
          .toList)*
      )(sides*)
    case `formats` =>
      (r.u16(0), r.string(2, 255)).mapN((id, code) =>
        elem("numFmt", "numFmtId" -> id.toString, "formatCode" -> code)()
      )
    case `masters` | `cells` =>
      for
        parent <- r.u16(0); fmt <- r.u16(2); font <- r.u16(4); fill <- r.u16(6); border <- r.u16(8)
        rotation <- r.byte(10); indent <- r.byte(11); al <- r.byte(12); flags <- r.byte(13);
        apply <- r.u16(14)
        vert <- vertical.lift((al >>> 3) & 7).toRight(r.invalid("unknown vertical alignment"))
      yield
        val attrs = Vector(
          "numFmtId" -> fmt.toString,
          "fontId" -> font.toString,
          "fillId" -> fill.toString,
          "borderId" -> border.toString
        ) ++
          Option.when(s == cells)("xfId" -> parent.toString).toList ++ Option
            .when((flags & 64) != 0)("pivotButton" -> "1")
            .toList ++
          Option.when((flags & 128) != 0)("quotePrefix" -> "1").toList ++ applies.indices.collect {
            case i if (apply & (1 << i)) != 0 => applies(i) -> bool(s == cells)
          }
        val align = Vector.newBuilder[(String, String)]
        if (al & 7) != 0 then align += "horizontal" -> horizontal(al & 7)
        if vert != "bottom" then align += "vertical" -> vert
        if rotation != 0 then align += "textRotation" -> rotation.toString
        if indent != 0 then align += "indent" -> indent.toString
        if (al & 64) != 0 then align += "wrapText" -> "1"
        if (al & 128) != 0 then align += "justifyLastLine" -> "1"
        if (flags & 1) != 0 then align += "shrinkToFit" -> "1"
        if ((flags >>> 2) & 3) != 0 then align += "readingOrder" -> ((flags >>> 2) & 3).toString
        val alignment = align.result()
        val protect = Option.when((flags & 48) != 16)(
          elem(
            "protection",
            "locked" -> bool((flags & 16) != 0),
            "hidden" -> bool((flags & 32) != 0)
          )()
        )
        elem("xf", attrs*)(
          (Option
            .when(alignment.nonEmpty)(elem("alignment", alignment*)())
            .toList ++ protect.toList)*
        )
    case `names` =>
      for
        xf <- r.int(0); flags <- r.u16(4); builtin <- r.byte(6); level <- r.byte(7);
        length <- r.int(8)
        name <-
          if length == -1 then Right(builtinName(builtin, level))
          else r.string(8, 255)
      yield elem(
        "cellStyle",
        (Vector(
          "name" -> com.tjclp.xl.ooxml.XmlUtil.escapeXstringAttr(name),
          "xfId" -> xf.toString
        ) ++ Option
          .when((flags & 1) != 0)("builtinId" -> builtin.toString)
          .toList ++
          Option.when((flags & 2) != 0)("hidden" -> "1").toList ++ Option
            .when((flags & 4) != 0)("customBuiltin" -> "1")
            .toList ++
          Option
            .when((builtin == 1 || builtin == 2) && level <= 6)("iLevel" -> level.toString)
            .toList)*
      )()
    case `indexed` => r.int(0).map(i => elem("rgbColor", "rgb" -> ("00" + rgba(i).drop(2)))())
    case _ => Left(r.invalid("unknown style record collection"))

  private[xlsb] val borderStyles = Vector(
    "none",
    "thin",
    "medium",
    "dashed",
    "dotted",
    "thick",
    "double",
    "hair",
    "mediumDashed",
    "dashDot",
    "mediumDashDot",
    "dashDotDot",
    "mediumDashDotDot",
    "slantDashDot"
  )
  private def builtinName(id: Int, level: Int): String = id match
    case 1 | 2 => s"${if id == 1 then "Row" else "Col"}Level_${level + 1}"
    case n if n >= 29 && n <= 52 =>
      val accent = s"Accent${(n - 29) / 4 + 1}"
      val tint = (n - 29) % 4 * 20
      if tint == 0 then accent else s"$tint% - $accent"
    case _ => builtinNames.getOrElse(id, s"Style$id")

  private val builtinNames = Map(
    0 -> "Normal",
    3 -> "Comma",
    4 -> "Currency",
    5 -> "Percent",
    6 -> "Comma [0]",
    7 -> "Currency [0]",
    8 -> "Hyperlink",
    9 -> "Followed Hyperlink",
    10 -> "Note",
    11 -> "Warning Text",
    15 -> "Title",
    16 -> "Heading 1",
    17 -> "Heading 2",
    18 -> "Heading 3",
    19 -> "Heading 4",
    20 -> "Input",
    21 -> "Output",
    22 -> "Calculation",
    23 -> "Check Cell",
    24 -> "Linked Cell",
    25 -> "Total",
    26 -> "Good",
    27 -> "Bad",
    28 -> "Neutral",
    53 -> "Explanatory Text"
  )
