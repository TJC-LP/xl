package com.tjclp.xl.cli.helpers

import scala.util.chaining.*

import cats.effect.IO
import cats.syntax.traverse.*
import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.cli.ColorParser
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.sheets.styleSyntax.{withCellStyle, withRangeStyle}
import com.tjclp.xl.styles.alignment.{Align, HAlign, VAlign}
import com.tjclp.xl.styles.border.{Border, BorderSide, BorderStyle}
import com.tjclp.xl.styles.fill.Fill
import com.tjclp.xl.styles.font.{Font, Underline}
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.numfmt.NumFmt

/**
 * Style building utilities for CLI commands.
 *
 * Provides helpers for building CellStyle from CLI options and parsing style-related strings.
 */
object StyleBuilder:

  /**
   * Build a CellStyle from CLI options.
   *
   * @return
   *   IO containing CellStyle, or error if parsing fails
   */
  def buildCellStyle(
    bold: Boolean,
    italic: Boolean,
    underline: Boolean,
    bg: Option[String],
    fg: Option[String],
    fontSize: Option[Double],
    fontName: Option[String],
    align: Option[String],
    valign: Option[String],
    wrap: Boolean,
    numFormat: Option[String],
    border: Option[String],
    borderTop: Option[String],
    borderRight: Option[String],
    borderBottom: Option[String],
    borderLeft: Option[String],
    borderColor: Option[String]
  ): IO[CellStyle] =
    for
      bgColor <- bg.traverse(s => IO.fromEither(ColorParser.parse(s).left.map(new Exception(_))))
      fgColor <- fg.traverse(s => IO.fromEither(ColorParser.parse(s).left.map(new Exception(_))))
      bdrColor <- borderColor.traverse(s =>
        IO.fromEither(ColorParser.parse(s).left.map(new Exception(_)))
      )
      hAlign <- align.traverse(s => IO.fromEither(parseHAlign(s).left.map(new Exception(_))))
      vAlign <- valign.traverse(s => IO.fromEither(parseVAlign(s).left.map(new Exception(_))))
      bdrStyle <- border.traverse(s =>
        IO.fromEither(parseBorderStyle(s).left.map(new Exception(_)))
      )
      bdrTopStyle <- borderTop.traverse(s =>
        IO.fromEither(parseBorderStyle(s).left.map(new Exception(_)))
      )
      bdrRightStyle <- borderRight.traverse(s =>
        IO.fromEither(parseBorderStyle(s).left.map(new Exception(_)))
      )
      bdrBottomStyle <- borderBottom.traverse(s =>
        IO.fromEither(parseBorderStyle(s).left.map(new Exception(_)))
      )
      bdrLeftStyle <- borderLeft.traverse(s =>
        IO.fromEither(parseBorderStyle(s).left.map(new Exception(_)))
      )
      nFmt <- numFormat.traverse(s => IO.fromEither(parseNumFmt(s).left.map(new Exception(_))))
    yield
      val font = Font.default
        .withBold(bold)
        .withItalic(italic)
        .withUnderline(if underline then Underline.Single else Underline.None)
        .pipe(f => fgColor.fold(f)(c => f.withColor(c)))
        .pipe(f => fontSize.fold(f)(s => f.withSize(s)))
        .pipe(f => fontName.fold(f)(n => f.withName(n)))

      val fill = bgColor.map(Fill.Solid.apply).getOrElse(Fill.None)

      // Build border: --border applies to all sides, per-side options override
      val cellBorder =
        buildBorder(bdrStyle, bdrTopStyle, bdrRightStyle, bdrBottomStyle, bdrLeftStyle, bdrColor)

      val alignment = Align.default
        .pipe(a => hAlign.fold(a)(h => a.withHAlign(h)))
        .pipe(a => vAlign.fold(a)(v => a.withVAlign(v)))
        .pipe(a => if wrap then a.withWrap() else a)

      CellStyle(
        font = font,
        fill = fill,
        border = cellBorder,
        numFmt = nFmt.getOrElse(NumFmt.General),
        align = alignment
      )

  /**
   * Build a Border from CLI options. --border applies to all sides, per-side options override.
   */
  private def buildBorder(
    allSides: Option[BorderStyle],
    top: Option[BorderStyle],
    right: Option[BorderStyle],
    bottom: Option[BorderStyle],
    left: Option[BorderStyle],
    color: Option[com.tjclp.xl.styles.color.Color]
  ): Border =
    val base = allSides.getOrElse(BorderStyle.None)
    val topSide = BorderSide(top.getOrElse(base), color)
    val rightSide = BorderSide(right.getOrElse(base), color)
    val bottomSide = BorderSide(bottom.getOrElse(base), color)
    val leftSide = BorderSide(left.getOrElse(base), color)
    // Only create non-none border if at least one side has a style
    if topSide.style == BorderStyle.None && rightSide.style == BorderStyle.None &&
      bottomSide.style == BorderStyle.None && leftSide.style == BorderStyle.None
    then Border.none
    else Border(left = leftSide, right = rightSide, top = topSide, bottom = bottomSide)

  /**
   * Build a description list of style options for output.
   */
  def buildStyleDescription(
    bold: Boolean,
    italic: Boolean,
    underline: Boolean,
    bg: Option[String],
    fg: Option[String],
    fontSize: Option[Double],
    fontName: Option[String],
    align: Option[String],
    valign: Option[String],
    wrap: Boolean,
    numFormat: Option[String],
    border: Option[String]
  ): List[String] =
    List(
      if bold then Some("bold") else None,
      if italic then Some("italic") else None,
      if underline then Some("underline") else None,
      bg.map(c => s"bg=$c"),
      fg.map(c => s"fg=$c"),
      fontSize.map(s => s"font-size=$s"),
      fontName.map(n => s"font-name=$n"),
      align.map(a => s"align=$a"),
      valign.map(v => s"valign=$v"),
      if wrap then Some("wrap") else None,
      numFormat.map(f => s"format=$f"),
      border.map(b => s"border=$b")
    ).flatten

  /**
   * Parse horizontal alignment string.
   */
  def parseHAlign(s: String): Either[String, HAlign] =
    s.toLowerCase match
      case "left" => Right(HAlign.Left)
      case "center" => Right(HAlign.Center)
      case "right" => Right(HAlign.Right)
      case "justify" => Right(HAlign.Justify)
      case "general" => Right(HAlign.General)
      case other => Left(s"Unknown horizontal alignment: $other. Use left, center, right, justify")

  /**
   * Parse vertical alignment string.
   */
  def parseVAlign(s: String): Either[String, VAlign] =
    s.toLowerCase match
      case "top" => Right(VAlign.Top)
      case "middle" | "center" => Right(VAlign.Middle)
      case "bottom" => Right(VAlign.Bottom)
      case other => Left(s"Unknown vertical alignment: $other. Use top, middle, bottom")

  /**
   * Parse border style string.
   */
  def parseBorderStyle(s: String): Either[String, BorderStyle] =
    s.toLowerCase match
      case "none" => Right(BorderStyle.None)
      case "thin" => Right(BorderStyle.Thin)
      case "medium" => Right(BorderStyle.Medium)
      case "thick" => Right(BorderStyle.Thick)
      case "dashed" => Right(BorderStyle.Dashed)
      case "dotted" => Right(BorderStyle.Dotted)
      case "double" => Right(BorderStyle.Double)
      case other => Left(s"Unknown border style: $other. Use none, thin, medium, thick")

  /** The semantic format names every CLI surface accepts, in help-text order. */
  val numFmtNames: List[String] =
    List(
      "general",
      "integer",
      "number",
      "decimal",
      "currency",
      "percent",
      "percent_decimal",
      "date",
      "datetime",
      "time",
      "text"
    )

  /**
   * Resolve a semantic format name, or None when the string is not one.
   *
   * Single source of truth for the named table — the streaming batch path (GH-475) had its own
   * copy, which silently shipped a smaller table.
   */
  def parseNumFmtName(s: String): Option[NumFmt] =
    s.toLowerCase match
      case "general" => Some(NumFmt.General)
      case "integer" => Some(NumFmt.Integer)
      case "number" | "decimal" => Some(NumFmt.Decimal)
      case "currency" => Some(NumFmt.Currency)
      case "percent" => Some(NumFmt.Percent)
      case "percent_decimal" => Some(NumFmt.PercentDecimal)
      case "date" => Some(NumFmt.Date)
      case "datetime" => Some(NumFmt.DateTime)
      case "time" => Some(NumFmt.Time)
      case "text" => Some(NumFmt.Text)
      case _ => None

  /**
   * GH-475: does the string look like an Excel format code rather than a fat-fingered name?
   *
   * Section separators (`;`) and quoted literals count on their own — `"Yes ";;"No "` (the 1/0
   * toggle-flag idiom) is a legal code with no digit-placeholder in it at all, and the older
   * "contains # 0 @ yy mm dd hh" heuristic dropped it. A doubled date/time letter (`yy`, `mm`,
   * `dd`, `hh`, `ss`) counts anywhere, and so does a string made only of date/time letters (`y m d
   * h s`), `AM/PM` / `A/P` and the separators Excel's date formats use (`/ - . : , space`): `m/d`,
   * `d`, `h`, `m/yy` and `h:mm AM/PM` are all in Excel's Format Cells list (GH-999). Ordinary words
   * ("medium", "decimal", "curency") have other letters, so they still fail.
   */
  def looksLikeFormatCode(s: String): Boolean =
    val lower = s.toLowerCase
    val structural = "#0@?;\"*_\\[%".exists(s.contains(_))
    val dateLike = List("yy", "mm", "dd", "hh", "ss", "am/pm").exists(lower.contains)
    structural || dateLike || isDateTimeCode(lower)

  /**
   * True when a custom code formats a date or time (`m/d`, `yyyy-mm-dd`, `h:mm AM/PM`) and holds no
   * digit placeholders, so a string written under it should be read as a date (GH-999).
   */
  def isDateFormatCode(code: String): Boolean =
    val lower = formatTokens(code.toLowerCase)
    !"#0?@".exists(lower.contains(_)) &&
    (List("yy", "mm", "dd", "hh", "ss", "am/pm").exists(lower.contains) || isDateTimeCode(lower))

  /**
   * The format tokens of `code` alone: quoted literals, escaped (`\x`), padded (`_x`) and repeated
   * (`*x`) characters dropped, and a bracket kept only when it is an elapsed-time field (`[h]`), so
   * the letters of `"Address: "` or a `[Red]` colour are not read as date fields.
   */
  private def formatTokens(lower: String): String =
    val out = new StringBuilder
    @annotation.tailrec
    def go(i: Int): Unit =
      if i < lower.length then
        lower.charAt(i) match
          case '"' =>
            val close = lower.indexOf('"', i + 1)
            go(if close < 0 then lower.length else close + 1)
          case '\\' | '_' | '*' => go(i + 2)
          case '[' =>
            val close = lower.indexOf(']', i + 1)
            val end = if close < 0 then lower.length else close
            val inner = lower.substring(i + 1, end)
            if inner.nonEmpty && inner.forall(c => "hms".contains(c)) then out.append(inner)
            go(end + 1)
          case c =>
            out.append(c)
            go(i + 1)
    go(0)
    out.toString

  /**
   * GH-999: `lower` is made only of date/time letters, `am/pm` / `a/p` markers and date separators,
   * with at least one letter: a short date or time code such as `m/d`, `d` or `h`.
   */
  private def isDateTimeCode(lower: String): Boolean =
    val bare = lower.replace("am/pm", "").replace("a/p", "")
    lower.trim.nonEmpty &&
    bare.forall(c => "ymdhs".contains(c) || "/-.:, ".contains(c)) &&
    (bare.exists(c => "ymdhs".contains(c)) || bare.length < lower.length)

  /**
   * GH-475: warning for a numFmt string that is neither a known name nor code-shaped.
   *
   * The string is still accepted as a custom code (Excel, not xl, is the authority on what a code
   * means), but a typo like `curency` used to ship as numFmt 165 in total silence.
   */
  def numFmtWarning(s: String): Option[String] =
    Option.when(parseNumFmtName(s).isEmpty && !looksLikeFormatCode(s))(
      s"Warning: numFmt '$s' is neither a known format name nor an Excel format code — " +
        s"applying it verbatim as a custom code. Known names: ${numFmtNames.mkString(", ")}."
    )

  /**
   * GH-475: print [[numFmtWarning]] to stderr for a direct CLI `--format` argument.
   *
   * The `style` command is where a semantic name actually gets fat-fingered by a human, and it has
   * no warning channel of its own (stdout is the command's result). The batch path warns through
   * `BatchParser.ParseResult.warnings`, which Main already drains to stderr, so this is called only
   * from the two `style` command handlers — calling it from `buildCellStyle` would double-warn.
   */
  def warnNumFmt(numFormat: Option[String]): IO[Unit] =
    IO(numFormat.flatMap(numFmtWarning).foreach(System.err.println))

  /**
   * Parse number format string.
   *
   * Accepts named formats (general, number, currency, percent, date, text) and custom Excel format
   * codes. Any other string is accepted as a custom format code (see [[numFmtWarning]] for the typo
   * signal).
   */
  def parseNumFmt(s: String): Either[String, NumFmt] =
    // Accept any non-name string as a custom format - Excel will interpret it.
    // This allows custom formats like "0.0x", "$#,##0;($#,##0)", "0 \"bps\"", etc.
    Right(parseNumFmtName(s).getOrElse(NumFmt.Custom(s)))

  /**
   * Merge two CellStyles, applying non-default values from newStyle to existingStyle.
   *
   * The merge logic applies each component from newStyle only if it differs from the default,
   * otherwise preserves the value from existingStyle.
   */
  def mergeStyles(existingStyle: CellStyle, newStyle: CellStyle): CellStyle =
    val defaultStyle = CellStyle.default

    // Merge fonts: apply non-default properties from newStyle
    val mergedFont = {
      val existing = existingStyle.font
      val newer = newStyle.font
      val default = Font.default
      existing
        .withBold(if newer.bold != default.bold then newer.bold else existing.bold)
        .withItalic(if newer.italic != default.italic then newer.italic else existing.italic)
        .withUnderline(
          if newer.underline != default.underline then newer.underline else existing.underline
        )
        .pipe(f =>
          if newer.color != default.color then newer.color.map(f.withColor).getOrElse(f) else f
        )
        .pipe(f => if newer.sizePt != default.sizePt then f.withSize(newer.sizePt) else f)
        .pipe(f => if newer.name != default.name then f.withName(newer.name) else f)
    }

    // Merge fill: use newStyle if not None
    val mergedFill =
      if newStyle.fill != Fill.None then newStyle.fill else existingStyle.fill

    // Merge border: delegate to the core per-side overlay so CLI semantics cannot drift
    // from the library's (Border.merge / Patch.MergeBorder, GH-279)
    val mergedBorder = existingStyle.border.merge(newStyle.border)

    // Merge numFmt: use newStyle if not General
    val mergedNumFmt =
      if newStyle.numFmt != NumFmt.General then newStyle.numFmt else existingStyle.numFmt

    // Merge alignment: apply non-default properties
    val mergedAlign = {
      val existing = existingStyle.align
      val newer = newStyle.align
      val default = Align.default
      existing
        .pipe(a =>
          if newer.horizontal != default.horizontal then a.withHAlign(newer.horizontal) else a
        )
        .pipe(a => if newer.vertical != default.vertical then a.withVAlign(newer.vertical) else a)
        .pipe(a => if newer.wrapText != default.wrapText then a.withWrap(newer.wrapText) else a)
    }

    CellStyle(
      font = mergedFont,
      fill = mergedFill,
      border = mergedBorder,
      numFmt = mergedNumFmt,
      align = mergedAlign
    )

  /**
   * Style `range` on `sheet`: `replace` sets `style` outright, otherwise it is merged into each
   * target's existing style ([[mergeStyles]]).
   *
   * A whole column (`C:C`) or a whole row (`5:5`) is styled the way Excel formats one (GH-1000):
   * the column's `<col style>` or the row's `<row s customFormat>` default changes, and only cells
   * that already exist there are restyled, instead of writing 1,048,576 or 16,384 empty cells. An
   * empty position whose look comes from the other axis keeps it, so Excel writes it as a cell: a
   * styled row crossing a styled column (a row default wins over a column default), and a styled
   * column crossing a row being styled for the first time. The whole sheet (`A:XFD`) sets every
   * column's default and restyles the row defaults already present.
   */
  def styleRange(sheet: Sheet, range: CellRange, style: CellStyle, replace: Boolean): Sheet =
    val restyle: CellStyle => CellStyle =
      if replace then _ => style else existing => mergeStyles(existing, style)
    if range.isFullColumn || range.isFullRow then styleAxes(sheet, range, restyle)
    else if replace then sheet.withRangeStyle(range, style)
    else
      range.cells.foldLeft(sheet) { (s, ref) =>
        // an empty position merges into what it shows: its row or column default (GH-1000)
        val shown = s.cells.get(ref).fold(inherited(s, ref))(c => ownStyle(s, c.styleId))
        s.withCellStyle(ref, restyle(shown))
      }

  private def ownStyle(sheet: Sheet, id: Option[com.tjclp.xl.styles.units.StyleId]): CellStyle =
    id.flatMap(sheet.styleRegistry.get).getOrElse(CellStyle.default)

  private def rowStyle(sheet: Sheet, row: Row): Option[CellStyle] =
    sheet.rowProperties.get(row).flatMap(_.styleId).flatMap(sheet.styleRegistry.get)

  private def colStyle(sheet: Sheet, col: Column): Option[CellStyle] =
    sheet.columnProperties.get(col).flatMap(_.styleId).flatMap(sheet.styleRegistry.get)

  /** What a position with no cell record shows: its row default, else its column default. */
  private def inherited(sheet: Sheet, ref: ARef): CellStyle =
    rowStyle(sheet, ref.row).orElse(colStyle(sheet, ref.col)).getOrElse(CellStyle.default)

  private def styleAxes(sheet: Sheet, range: CellRange, restyle: CellStyle => CellStyle): Sheet =
    val wholeSheet = range.isFullColumn && range.isFullRow
    val byColumn = range.isFullColumn
    val cols = (range.colStart.index0 to range.colEnd.index0).map(Column.from0)
    val rows = (range.rowStart.index0 to range.rowEnd.index0).map(Row.from0)
    val styledRows = sheet.rowProperties.collect { case (r, p) if p.styleId.isDefined => r }
    val styledCols = sheet.columnProperties.collect { case (c, p) if p.styleId.isDefined => c }
    // empty positions inside the range whose look comes from the other axis's default
    val crossing: Vector[ARef] =
      if wholeSheet then Vector.empty
      else if byColumn then
        styledRows.toVector.sortBy(_.index0).flatMap(r => cols.map(c => ARef(c, r)))
      else styledCols.toVector.sortBy(_.index0).flatMap(c => rows.map(r => ARef(c, r)))
    val crossingTargets = crossing
      .filter(ref => sheet.cells.get(ref).isEmpty)
      .map(ref => ref -> restyle(inherited(sheet, ref)))
    val existing = sheet.cells.inRange(range).toVector
    val withAxes =
      if byColumn then
        val withCols = cols.foldLeft(sheet) { (s, c) =>
          s.withColumnStyle(c, restyle(colStyle(s, c).getOrElse(CellStyle.default)))
        }
        // every column changes, so the row defaults that override them change too
        if wholeSheet then
          styledRows.foldLeft(withCols)((s, r) =>
            s.withRowStyle(r, restyle(rowStyle(s, r).getOrElse(CellStyle.default)))
          )
        else withCols
      else
        rows.foldLeft(sheet) { (s, r) =>
          s.withRowStyle(r, restyle(rowStyle(s, r).getOrElse(CellStyle.default)))
        }
    // one merge into the store (#891): a write per cell copies its row each time
    val (registry, restyled) =
      existing.foldLeft((withAxes.styleRegistry, Vector.empty[com.tjclp.xl.cells.Cell])) {
        case ((reg, acc), cell) =>
          val (next, id) = reg.register(restyle(ownStyle(withAxes, cell.styleId)))
          (next, acc :+ cell.withStyle(id))
      }
    val withCells =
      withAxes.copy(styleRegistry = registry, cells = withAxes.cells.putAll(restyled))
    crossingTargets.foldLeft(withCells) { case (s, (ref, target)) =>
      if inherited(s, ref).canonicalKey == target.canonicalKey then s
      else s.withCellStyle(ref, target)
    }
