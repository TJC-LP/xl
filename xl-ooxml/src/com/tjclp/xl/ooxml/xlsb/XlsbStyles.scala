package com.tjclp.xl.ooxml.xlsb

import cats.syntax.all.*

import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.style.{ColorHelpers, StyleIndex, WorkbookStyles}
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.alignment.{Align, HAlign, VAlign}
import com.tjclp.xl.styles.border.{Border, BorderSide, BorderStyle}
import com.tjclp.xl.styles.color.{Color, ThemePalette}
import com.tjclp.xl.styles.fill.{Fill, PatternType}
import com.tjclp.xl.styles.font.{Font, FontScript, Underline}
import com.tjclp.xl.styles.numfmt.NumFmt

/**
 * BIFF12 style records in MS-XLSB §2.1.7.50. Cell and rich-text font indices are positional. The
 * typed projection follows WorkbookStyles. Source-backed writes must preserve the original part for
 * properties outside that model, including gradients, font family/scheme and extension blocks.
 * `write` builds a new styles part.
 */
private[xl] object XlsbStyles:
  import XlsbStyleRecords.*

  final case class Extended(
    bytes: Array[Byte],
    styleIds: Vector[Int],
    fontIds: Map[Font, Int],
    fontCount: Int
  )

  /**
   * Append new XF/component records while retaining the source's existing IDs and unmodeled
   * records. An edit with a source XF clones that XF and overlays its changed modeled fields.
   * `styleIds` parallels edits. `fontIds` contains indices for the explicitly requested runFonts.
   */
  def extend(
    path: String,
    source: Array[Byte],
    edits: Vector[(Option[Int], CellStyle)],
    runFonts: Vector[Font] = Vector.empty
  ): XLResult[Extended] =
    XlsbStyleExtension(path, source, edits, runFonts)

  def write(index: StyleIndex): XLResult[Array[Byte]] = XlsbStyleWriter.write(index, Vector.empty)

  def write(index: StyleIndex, dxfs: Vector[com.tjclp.xl.styles.Dxf]): XLResult[Array[Byte]] =
    XlsbStyleWriter.write(index, dxfs)

  def read(path: String, bytes: Array[Byte]): XLResult[WorkbookStyles] =
    for
      sections <- Biff12.fold(path, bytes, 278, 279, Collections())(_.accept(_))
      _ <- Either.cond(
        sections.active.isEmpty,
        (),
        XLError.ParseError(path, "unterminated styles collection")
      )
      palette <- sections(IndexedColors).traverse(r => r.int(0).map(v => asRgb(v | 0xff000000)))
      fontTable <- sections(Fonts).traverse(font(_, palette))
      richRunProperties <- sections(Fonts).traverse(XlsbRunFonts.properties)
      fonts = if sections.contents.contains(Fonts) then fontTable else Vector(Font.default)
      fillTable <- sections(Fills).traverse(fill(_, palette))
      fills = if sections.contents.contains(Fills) then fillTable else Vector(Fill.default)
      borderTable <- sections(Borders).traverse(border(_, palette))
      borders = if sections.contents.contains(Borders) then borderTable else Vector(Border.none)
      numFmts <- sections(Formats).traverse(r =>
        (r.u16(0), r.string(2, 255)).mapN((i, code) => i -> NumFmt.Custom(code))
      )
      _ <- Either.cond(
        numFmts.distinctBy(_._1).size == numFmts.size,
        (),
        XLError.ParseError(path, "duplicate number format ID")
      )
      masters <- sections(StyleXfs).traverse(_.u16(4))
      formats = numFmts.toMap
      entries <- sections(CellXfs).traverse(r =>
        cellXf(r, fonts, fills, borders, formats, masters.size)
      )
      _ <- Either.cond(
        entries.nonEmpty,
        (),
        XLError.ParseError(path, "styles part has no cell XFs")
      )
    yield WorkbookStyles(
      cellStyles = entries.map(_._2),
      fonts = fonts,
      fills = fills,
      borders = borders,
      customNumFmts = numFmts,
      xfIds = entries.map(_._1),
      normalFont = masters.headOption.filter(_ == 0).flatMap(fonts.lift),
      richRunProperties =
        if richRunProperties.exists(_.isDefined) then richRunProperties else Vector.empty
    )

  private def asRgb(rgba: Int): Color.Rgb =
    Color.Rgb((rgba & 0xff00ff00) | ((rgba & 0xff) << 16) | ((rgba >>> 16) & 0xff))

  private[xlsb] def color(
    r: Biff12.Record,
    offset: Int,
    palette: Vector[Color.Rgb]
  ): XLResult[Option[Color]] =
    for
      flags <- r.byte(offset)
      index <- r.byte(offset + 1)
      shade <- r.u16(offset + 2)
      rgba <- r.int(offset + 4)
      tint = shade.toShort.toInt / (if shade >= 32768 then 32768.0 else 32767.0)
      result <- (flags >>> 1) match
        case 0 => Right(None)
        case 1 =>
          val base = palette.lift(index).orElse(ColorHelpers.indexedColorToRgb(index))
          Right(base.collect { case Color.Rgb(raw) =>
            Color.Rgb(ThemePalette.applyTint(raw, tint))
          })
        case 2 => Right(Some(Color.Rgb(ThemePalette.applyTint(asRgb(rgba).argb, tint))))
        case 3 =>
          Right(
            ColorHelpers
              .themeSlotFromIndex(index)
              .map(Color.Theme(_, tint))
              .orElse(Option.when((flags & 1) != 0)(asRgb(rgba)))
          )
        case t => Left(r.invalid(s"invalid color type $t"))
    yield result

  private def font(r: Biff12.Record, palette: Vector[Color.Rgb]): XLResult[Font] =
    for
      twips <- r.u16(0)
      flags <- r.u16(2)
      weight <- r.u16(4)
      script <- r.u16(6)
      u <- r.byte(8)
      underline <- underlines.get(u).toRight(r.invalid(s"invalid underline $u"))
      ink <- color(r, 12, palette)
      name <- r.string(21, 31)
      _ <- Either.cond(
        name.nonEmpty && twips >= 20 && twips <= 8191,
        (),
        r.invalid("invalid font name or height")
      )
    yield Font(
      name,
      twips / 20.0,
      weight >= 700,
      (flags & 2) != 0,
      underline,
      ink,
      (flags & 8) != 0,
      scripts.lift(script).getOrElse(FontScript.Baseline)
    )

  private def fill(r: Biff12.Record, palette: Vector[Color.Rgb]): XLResult[Fill] =
    for
      pattern <- r.int(0)
      count <- r.int(64)
      result <-
        if pattern == 40 then
          // Gradients have no Fill counterpart. Check their declared payload before projecting them.
          Either
            .cond(
              count >= 0 && count <= (Int.MaxValue - 68) / 16,
              (),
              r.invalid("invalid gradient stop count")
            )
            .flatMap(_ => if count == 0 then Right(()) else r.byte(67 + 16 * count).map(_ => ()))
            .map(_ => Fill.None)
        else
          for
            kind <- patterns.lift(pattern).toRight(r.invalid(s"invalid fill pattern $pattern"))
            fg <- color(r, 4, palette)
            bg <- color(r, 12, palette)
          yield kind match
            case PatternType.None => Fill.None
            case PatternType.Solid => fg.fold[Fill](Fill.None)(Fill.Solid.apply)
            case other => Fill.Pattern(fg, bg, other)
    yield result

  private def border(r: Biff12.Record, palette: Vector[Color.Rgb]): XLResult[Border] =
    def side(offset: Int, preserveDormant: Boolean = false): XLResult[BorderSide] = for
      id <- r.byte(offset)
      style <- lines.lift(id).toRight(r.invalid(s"invalid border line style $id"))
      ink <- color(r, offset + 2, palette)
    yield
      if style == BorderStyle.None && !preserveDormant then BorderSide.none
      else BorderSide(style, ink)
    for
      top <- side(1)
      bottom <- side(11)
      left <- side(21)
      right <- side(31)
      diag <- side(41, true)
      flags <- r.byte(0)
    yield Border(
      left,
      right,
      top,
      bottom,
      com.tjclp.xl.styles.border.DiagonalBorder(diag, (flags & 2) != 0, (flags & 1) != 0)
    )

  private def cellXf(
    r: Biff12.Record,
    fonts: Vector[Font],
    fills: Vector[Fill],
    borders: Vector[Border],
    formats: Map[Int, NumFmt],
    masterCount: Int
  ): XLResult[(Int, CellStyle)] =
    def component[A](offset: Int, table: Vector[A], label: String) =
      r.u16(offset).flatMap(i => table.lift(i).toRight(r.invalid(s"missing $label $i")))
    for
      parent <- r.u16(0)
      _ <- Either.cond(parent < masterCount, (), r.invalid(s"missing style XF $parent"))
      storedFormat <- r.u16(2)
      // Aspose can put 0xffff on a synthesized XF without declaring a BrtFmt. Keep its
      // original bytes on a preserving save and expose the General display fallback.
      fmt = if storedFormat == 0xffff && !formats.contains(storedFormat) then 0 else storedFormat
      numFmt <- formats
        .get(fmt)
        .orElse(NumFmt.fromId(fmt))
        .orElse(Option.when(fmt < NumFmt.FirstCustomId)(NumFmt.General))
        .toRight(r.invalid(s"missing number format $fmt"))
      font <- component(4, fonts, "font")
      fill <- component(6, fills, "fill")
      border <- component(8, borders, "border")
      rotation <- r.byte(10)
      indent <- r.byte(11)
      flags <- r.byte(12)
      protectionFlags <- r.byte(13)
      used <- r.u16(14)
      _ <- Either.cond(
        rotation <= 180 || rotation == 255,
        (),
        r.invalid(s"invalid text rotation $rotation")
      )
      vertical <- verticals.lift((flags >>> 3) & 7).toRight(r.invalid("invalid vertical alignment"))
    yield parent -> CellStyle(
      font,
      fill,
      border,
      numFmt,
      Some(fmt),
      Align(horizontals(flags & 7), vertical, (flags & 64) != 0, indent, rotation),
      Option.when((used & 32) != 0 || (protectionFlags & 48) != 16)(
        com.tjclp.xl.protection
          .CellProtection((protectionFlags & 16) != 0, (protectionFlags & 32) != 0)
      )
    )

  // The collection (rather than the record ID) distinguishes cell XFs from named-style XFs.
  private final case class Collections(
    active: Option[(Int, Option[Int])] = None,
    contents: Map[Int, Vector[Biff12.Record]] = Map.empty
  ):
    def apply(section: Int): Vector[Biff12.Record] = contents.getOrElse(section, Vector.empty)

    def accept(r: Biff12.Record): XLResult[Collections] =
      if sectionItem.contains(r.kind) then
        if active.nonEmpty || contents.contains(r.kind) then
          Left(r.invalid("duplicate or nested styles collection"))
        else
          val count = if r.kind == IndexedColors then Right(None) else r.int(0).map(Some(_))
          count.flatMap(n =>
            Either.cond(
              n.forall(_ >= 0),
              copy(active = Some(r.kind -> n), contents = contents.updated(r.kind, Vector.empty)),
              r.invalid("negative style count")
            )
          )
      else
        active match
          case Some((section, n)) if r.kind == section + 1 =>
            Either.cond(
              n.forall(_ == apply(section).size),
              copy(active = None),
              r.invalid("incorrect styles collection count")
            )
          case Some((section, _)) if sectionItem.get(section).contains(r.kind) =>
            Right(copy(contents = contents.updated(section, apply(section) :+ r)))
          case _
              if sectionItem.valuesIterator.contains(r.kind) || sectionItem.contains(r.kind - 1) =>
            Left(r.invalid("style record outside its collection"))
          case _ => Right(this)

private[xlsb] object XlsbStyleRecords:
  val Fonts = 611
  val Fills = 603
  val Borders = 613
  val Formats = 615
  val StyleXfs = 626
  val CellXfs = 617
  val IndexedColors = 565
  val sectionItem = Map(
    Fonts -> 43,
    Fills -> 45,
    Borders -> 46,
    Formats -> 44,
    StyleXfs -> 47,
    CellXfs -> 47,
    IndexedColors -> 475
  )

  extension (record: Biff12.Record)
    def u16(offset: Int): XLResult[Int] =
      (record.byte(offset), record.byte(offset + 1)).mapN((low, high) => low | (high << 8))

  val patterns = Vector(
    PatternType.None,
    PatternType.Solid,
    PatternType.MediumGray,
    PatternType.DarkGray,
    PatternType.LightGray,
    PatternType.DarkHorizontal,
    PatternType.DarkVertical,
    PatternType.DarkDown,
    PatternType.DarkUp,
    PatternType.DarkGrid,
    PatternType.DarkTrellis,
    PatternType.LightHorizontal,
    PatternType.LightVertical,
    PatternType.LightDown,
    PatternType.LightUp,
    PatternType.LightGrid,
    PatternType.LightTrellis,
    PatternType.Gray125,
    PatternType.Gray0625
  )
  val lines = Vector(
    BorderStyle.None,
    BorderStyle.Thin,
    BorderStyle.Medium,
    BorderStyle.Dashed,
    BorderStyle.Dotted,
    BorderStyle.Thick,
    BorderStyle.Double,
    BorderStyle.Hair,
    BorderStyle.MediumDashed,
    BorderStyle.DashDot,
    BorderStyle.MediumDashDot,
    BorderStyle.DashDotDot,
    BorderStyle.MediumDashDotDot,
    BorderStyle.SlantDashDot
  )
  val scripts = Vector(FontScript.Baseline, FontScript.Superscript, FontScript.Subscript)

  val underlines = Map(
    0 -> Underline.None,
    1 -> Underline.Single,
    2 -> Underline.Double,
    0x21 -> Underline.SingleAccounting,
    0x22 -> Underline.DoubleAccounting
  )
  val horizontals = Vector(
    HAlign.General,
    HAlign.Left,
    HAlign.Center,
    HAlign.Right,
    HAlign.Fill,
    HAlign.Justify,
    HAlign.CenterContinuous,
    HAlign.Distributed
  )
  val verticals =
    Vector(VAlign.Top, VAlign.Middle, VAlign.Bottom, VAlign.Justify, VAlign.Distributed)
