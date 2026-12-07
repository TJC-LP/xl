package com.tjclp.xl.ooxml.style

import scala.xml.*

import com.tjclp.xl.ooxml.XmlUtil.getChildren
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.alignment.{Align, HAlign, VAlign}
import com.tjclp.xl.styles.border.{Border, BorderSide, BorderStyle}
import com.tjclp.xl.styles.color.Color
import com.tjclp.xl.styles.fill.{Fill, PatternType}
import com.tjclp.xl.styles.font.{Font, Underline}
import com.tjclp.xl.styles.numfmt.NumFmt

/**
 * Parsed workbook-level styles with complete OOXML structure.
 *
 * Stores both domain model (cellStyles) and raw OOXML vectors (fonts, fills, borders) for
 * byte-perfect preservation during surgical writes.
 *
 * @param dxfs
 *   raw `<dxfs>` children (differential formats) in table order — conditional-formatting dxfId
 *   attributes index into this vector (GH-136)
 * @param normalFont
 *   the Normal (xfId-0 cellStyleXf) font, but only when it lives in font slot 0 — Excel's own
 *   layout, and the only slot the GH-425 defaultFont write path targets. An exotic Normal at a
 *   non-zero slot yields None (it still rides through surgical preservation).
 * @param xfIds
 *   per cellXf, the `xfId` of the named-style master it derives from (GH-610), parallel to
 *   `cellStyles`; absent or malformed attributes read as 0 (Normal). Not part of [[CellStyle]] — it
 *   is a table-position fact, carried by [[StyleIndex]] on the write side.
 * @param preserved
 *   the unmodeled styles-part sections (`cellStyleXfs`, `cellStyles`, `tableStyles`, `colors`,
 *   `extLst`) for verbatim passthrough (GH-610)
 */
final case class WorkbookStyles(
  cellStyles: Vector[CellStyle],
  fonts: Vector[Font],
  fills: Vector[Fill],
  borders: Vector[Border],
  customNumFmts: Vector[(Int, NumFmt)],
  dxfs: Vector[Elem] = Vector.empty,
  normalFont: Option[Font] = None,
  xfIds: Vector[Int] = Vector.empty,
  preserved: PreservedStyleParts = PreservedStyleParts.empty,
  @scala.annotation.experimental @scala.annotation.unroll richRunProperties: Vector[
    Option[String]
  ] = Vector.empty
):
  def styleAt(index: Int): Option[CellStyle] = cellStyles.lift(index)

  /** The named-style master (`xfId`) cellXf `index` derives from; 0 (Normal) when unrecorded. */
  def xfIdAt(index: Int): Int = xfIds.lift(index).getOrElse(0)

object WorkbookStyles:
  val default: WorkbookStyles = WorkbookStyles(
    cellStyles = Vector(CellStyle.default),
    fonts = Vector(Font.default),
    fills = Vector(Fill.default),
    borders = Vector(Border.none),
    customNumFmts = Vector.empty
  )

  def fromXml(elem: Elem): Either[String, WorkbookStyles] =
    val numFmts = parseNumFmts(elem)
    val preserved = PreservedStyleParts.fromXml(elem)
    val palette = IndexedPalette.fromColors(preserved.colors)
    val fonts = parseFonts(elem, palette)
    val fills = parseFills(elem, palette)
    val borders = parseBorders(elem, palette)
    val phoneticFonts = (elem \ "fonts" \ "font").collect { case f: Elem =>
      val extra = f.child
        .collect { case c: Elem => c }
        .exists(c =>
          !Set("name", "b", "i", "u", "sz", "color")(
            c.label
          ) || (c.label == "color" && !c.attributes.asAttrMap.keySet
            .subsetOf(Set("rgb", "theme", "tint")))
        )
      Option.when(extra)(com.tjclp.xl.ooxml.PhoneticXml.fontProperties(f))
    }.toVector
    val cellStyles = parseCellXfs(elem, fonts, fills, borders, numFmts)
    val dxfs = (elem \ "dxfs").headOption
      .collect { case e: Elem => getChildren(e, "dxf").toVector }
      .getOrElse(Vector.empty)
    Right(
      WorkbookStyles(
        cellStyles = cellStyles,
        fonts = fonts,
        fills = fills,
        borders = borders,
        customNumFmts = numFmts.toVector.sortBy(_._1),
        dxfs = dxfs,
        normalFont = parseNormalFont(elem, fonts),
        xfIds = parseXfIds(elem),
        preserved = preserved,
        richRunProperties =
          if phoneticFonts.exists(_.isDefined) then phoneticFonts else Vector.empty
      )
    )

  /**
   * The `xfId` of every cellXf in table order (GH-610). Lenient-total: a missing, non-numeric or
   * negative attribute reads as 0 — the Normal master, which every styles.xml has.
   */
  private def parseXfIds(root: Elem): Vector[Int] =
    (root \ "cellXfs").headOption match
      case Some(cellXfsElem: Elem) =>
        getChildren(cellXfsElem, "xf").map { xf =>
          xf.attribute("xfId").flatMap(_.text.toIntOption).filter(_ >= 0).getOrElse(0)
        }.toVector
      case _ => Vector.empty

  /**
   * The Normal font (GH-425): the first cellStyleXfs xf's fontId resolved against the font table,
   * modeled only when it is slot 0 (see [[WorkbookStyles.normalFont]]). A styles.xml without
   * cellStyleXfs implies fontId 0 — font slot 0 is the de-facto Normal font.
   */
  private def parseNormalFont(root: Elem, fonts: Vector[Font]): Option[Font] =
    (root \ "cellStyleXfs").headOption match
      case Some(cellStyleXfs: Elem) =>
        getChildren(cellStyleXfs, "xf").headOption.flatMap { xf =>
          val fontId = xf.attribute("fontId").flatMap(_.text.toIntOption).getOrElse(0)
          if fontId == 0 then fonts.headOption else None
        }
      case _ => fonts.headOption

  private def parseNumFmts(root: Elem): Map[Int, NumFmt] =
    (root \ "numFmts").headOption match
      case Some(numFmtsElem: Elem) =>
        getChildren(numFmtsElem, "numFmt").flatMap { fmtElem =>
          val idOpt = fmtElem.attribute("numFmtId").flatMap(attr => attr.text.toIntOption)
          val codeOpt = fmtElem.attribute("formatCode").map(_.text)
          (idOpt, codeOpt) match
            // A <numFmt> table entry is by definition a custom declaration: keep the id -> code
            // binding VERBATIM, never NumFmt.parse it to a built-in enum case. Collapsing a
            // built-in-equal code (e.g. "0.00%") discarded the code and the writer degraded the
            // still-referenced custom id to formatCode="General" on the next write (GH-404).
            // Cost of verbatim: a file-declared Custom("0.00%") no longer canonicalKey-dedups
            // with a programmatic NumFmt.PercentDecimal — an extra xf, bloat not corruption.
            case (Some(id), Some(code)) => Some(id -> NumFmt.Custom(code))
            case _ => None
        }.toMap
      case Some(_) => Map.empty
      case None => Map.empty

  private def parseFonts(root: Elem, palette: IndexedPalette): Vector[Font] =
    (root \ "fonts").headOption match
      case Some(fontsElem: Elem) =>
        val parsed = getChildren(fontsElem, "font").map(parseFont(_, palette)).toVector
        if parsed.nonEmpty then parsed else Vector(Font.default)
      case Some(_) => Vector(Font.default)
      case None => Vector(Font.default)

  private[xl] def parseFont(fontElem: Elem, palette: IndexedPalette): Font =
    val name = (fontElem \ "name").headOption
      .flatMap(_.attribute("val"))
      .map(_.text)
      .filter(_.nonEmpty)
      .getOrElse(Font.default.name)
    // Font requires sizePt > 0; treat non-positive (or NaN) sizes from malformed
    // files as absent so the parser stays total (GH-278, DOM analog of GH-264)
    val size = (fontElem \ "sz").headOption
      .flatMap(_.attribute("val"))
      .flatMap(v => v.text.toDoubleOption)
      .filter(_ > 0)
      .getOrElse(Font.default.sizePt)
    val bold = com.tjclp.xl.ooxml.XmlUtil.fontFlag(fontElem, "b")
    val italic = com.tjclp.xl.ooxml.XmlUtil.fontFlag(fontElem, "i")
    // u@val per ST_UnderlineValues (GH-423): bare <u/> means single (the schema default);
    // unknown tokens from malformed files stay lenient and read as Single (the pre-typed
    // truthy behavior for any present <u>)
    val underline = (fontElem \ "u").headOption match
      case Some(u) =>
        u.attribute("val")
          .map(attr => Underline.fromToken(attr.text).getOrElse(Underline.Single))
          .getOrElse(Underline.Single)
      case None => Underline.None
    val color =
      (fontElem \ "color").headOption.collect { case e: Elem => e }.flatMap(parseColor(_, palette))
    val strike = (fontElem \ "strike").headOption.exists(n => !Set("0", "false")(n \@ "val"))
    Font(
      name,
      size,
      bold,
      italic,
      underline,
      color,
      strike,
      com.tjclp.xl.ooxml.XmlUtil.fontScript(fontElem)
    )

  private def parseFills(root: Elem, palette: IndexedPalette): Vector[Fill] =
    (root \ "fills").headOption match
      case Some(fillsElem: Elem) =>
        val parsed = getChildren(fillsElem, "fill").map(parseFill(_, palette)).toVector
        if parsed.nonEmpty then parsed else Vector(Fill.None)
      case Some(_) => Vector(Fill.None)
      case None => Vector(Fill.None)

  private[xl] def parseFill(fillElem: Elem, palette: IndexedPalette): Fill =
    (fillElem \ "patternFill").headOption match
      case Some(patternElem: Elem) =>
        val patternType = patternElem
          .attribute("patternType")
          .flatMap(attr => parsePatternType(attr.text))
          .getOrElse(PatternType.None)
        patternType match
          case PatternType.None => Fill.None
          case PatternType.Solid =>
            val fg =
              (patternElem \ "fgColor").headOption
                .collect { case e: Elem => e }
                .flatMap(parseColor(_, palette))
            fg.map(Fill.Solid.apply).getOrElse(Fill.None)
          case other =>
            // GH-566: fgColor and bgColor are both optional (CT_PatternFill). openpyxl writes the
            // foreground only; Excel writes indexed 64/65 or auto="1" for its automatic colours,
            // which parseColor reports as None — the texture is kept, never collapsed to no fill.
            val fg =
              (patternElem \ "fgColor").headOption
                .collect { case e: Elem => e }
                .flatMap(parseColor(_, palette))
            val bg =
              (patternElem \ "bgColor").headOption
                .collect { case e: Elem => e }
                .flatMap(parseColor(_, palette))
            Fill.Pattern(fg, bg, other)
      case Some(_) => Fill.None
      case None => Fill.None

  private def parsePatternType(value: String): Option[PatternType] =
    PatternType.fromToken(value)

  private def parseBorders(root: Elem, palette: IndexedPalette): Vector[Border] =
    (root \ "borders").headOption match
      case Some(bordersElem: Elem) =>
        val parsed = getChildren(bordersElem, "border").map(parseBorder(_, palette)).toVector
        if parsed.nonEmpty then parsed else Vector(Border.none)
      case Some(_) => Vector(Border.none)
      case None => Vector(Border.none)

  private[xl] def parseBorder(borderElem: Elem, palette: IndexedPalette): Border =
    BorderXml.read(borderElem, palette)

  private def parseCellXfs(
    root: Elem,
    fonts: Vector[Font],
    fills: Vector[Fill],
    borders: Vector[Border],
    numFmts: Map[Int, NumFmt]
  ): Vector[CellStyle] =
    (root \ "cellXfs").headOption match
      case Some(cellXfsElem: Elem) =>
        val masters = root \ "cellStyleXfs" \ "xf"
        val parsed = getChildren(cellXfsElem, "xf").map { xfElem =>
          parseCellStyle(xfElem, fonts, fills, borders, numFmts, masters)
        }.toVector
        if parsed.nonEmpty then parsed else Vector(CellStyle.default)
      case Some(_) => Vector(CellStyle.default)
      case None => Vector(CellStyle.default)

  private def parseCellStyle(
    xfElem: Elem,
    fonts: Vector[Font],
    fills: Vector[Fill],
    borders: Vector[Border],
    numFmts: Map[Int, NumFmt],
    masters: scala.collection.Seq[scala.xml.Node]
  ): CellStyle =
    val font = xfElem
      .attribute("fontId")
      .flatMap(attr => attr.text.toIntOption)
      .flatMap(fonts.lift)
      .getOrElse(Font.default)
    val fill = xfElem
      .attribute("fillId")
      .flatMap(attr => attr.text.toIntOption)
      .flatMap(fills.lift)
      .getOrElse(Fill.default)
    val border = xfElem
      .attribute("borderId")
      .flatMap(attr => attr.text.toIntOption)
      .flatMap(borders.lift)
      .getOrElse(Border.none)
    val numFmtIdOpt = xfElem.attribute("numFmtId").flatMap(attr => attr.text.toIntOption)
    val numFmt =
      numFmtIdOpt.flatMap(id => numFmts.get(id).orElse(NumFmt.fromId(id))).getOrElse(NumFmt.General)
    val align = parseAlignment(xfElem).getOrElse(Align.default)
    CellStyle(
      font = font,
      fill = fill,
      border = border,
      numFmt = numFmt,
      numFmtId = numFmtIdOpt.filterNot(declaresBareCode(_, numFmts)),
      protection = com.tjclp.xl.ooxml.ProtectionXml.cell(xfElem, masters),
      align = align
    )

  /**
   * GH-995: `id` is a locale-dependent built-in (`$` currency 5-8 and 41-44, short dates 14 and 22)
   * that the file declares with exactly the code a bare id now reads as (`"$"#,##0_);...` under 5).
   * The declaration pins `"$"` in every locale, but the model could not tell it from a bare id, so
   * the style carries no id and the writer declares the code again at 164+. A declaration that
   * differs from the bare reading keeps its slot (StyleIndex declares it there); a bare id stays
   * bare.
   */
  private def declaresBareCode(id: Int, numFmts: Map[Int, NumFmt]): Boolean =
    NumFmt.isLocaleDependentId(id) && numFmts.get(id).exists(d => NumFmt.fromId(id).contains(d))

  private def parseAlignment(xfElem: Elem): Option[Align] =
    (xfElem \ "alignment").headOption match
      case Some(alignElem: Elem) =>
        val horizontal = alignElem.attribute("horizontal").flatMap(attr => parseHAlign(attr.text))
        val vertical = alignElem.attribute("vertical").flatMap(attr => parseVAlign(attr.text))
        val wrap = alignElem
          .attribute("wrapText")
          .flatMap(attr => parseBool(attr.text))
          .getOrElse(Align.default.wrapText)
        // OOXML indent is an unsigned int; ignore negative values from malformed files so the
        // parser stays total (Align requires indent >= 0)
        val indent = alignElem
          .attribute("indent")
          .flatMap(attr => attr.text.toIntOption)
          .filter(_ >= 0)
          .getOrElse(Align.default.indent)
        // ST_TextRotation admits 0-180 plus 255 (vertical stacked); drop anything else from
        // malformed files so the parser stays total (Align requires the same range)
        val textRotation = alignElem
          .attribute("textRotation")
          .flatMap(attr => attr.text.toIntOption)
          .filter(v => (v >= 0 && v <= 180) || v == Align.VerticalTextRotation)
          .getOrElse(Align.default.textRotation)
        Some(
          Align(
            horizontal = horizontal.getOrElse(Align.default.horizontal),
            vertical = vertical.getOrElse(Align.default.vertical),
            wrapText = wrap,
            indent = indent,
            textRotation = textRotation
          )
        )
      case Some(_) => None
      case None => None

  private def parseHAlign(value: String): Option[HAlign] =
    value.toLowerCase match
      case "general" => Some(HAlign.General)
      case "left" => Some(HAlign.Left)
      case "center" => Some(HAlign.Center)
      case "right" => Some(HAlign.Right)
      case "justify" => Some(HAlign.Justify)
      case "fill" => Some(HAlign.Fill)
      case "centercontinuous" => Some(HAlign.CenterContinuous)
      case "distributed" => Some(HAlign.Distributed)
      case _ => None

  private def parseVAlign(value: String): Option[VAlign] =
    value.toLowerCase match
      case "top" => Some(VAlign.Top)
      case "center" => Some(VAlign.Middle)
      case "bottom" => Some(VAlign.Bottom)
      case "justify" => Some(VAlign.Justify)
      case "distributed" => Some(VAlign.Distributed)
      case _ => None

  private def parseBool(value: String): Option[Boolean] =
    value match
      case "1" | "true" | "TRUE" => Some(true)
      case "0" | "false" | "FALSE" => Some(false)
      case _ => None

  private[ooxml] def parseColor(colorElem: Elem): Option[Color] =
    parseColor(colorElem, IndexedPalette.standard)

  private[xl] def parseColor(colorElem: Elem, palette: IndexedPalette): Option[Color] =
    // Try RGB first
    colorElem
      .attribute("rgb")
      .flatMap(attr => parseRgb(attr.text))
      .orElse {
        // Try theme color
        for
          themeAttr <- colorElem.attribute("theme")
          idx <- themeAttr.text.toIntOption
          slot <- ColorHelpers.themeSlotFromIndex(idx)
        yield
          val tint =
            colorElem.attribute("tint").flatMap(attr => attr.text.toDoubleOption).getOrElse(0.0)
          Color.Theme(slot, tint)
      }
      .orElse {
        // Try indexed color (standard Excel palette)
        colorElem
          .attribute("indexed")
          .flatMap(attr => attr.text.toIntOption)
          .flatMap(idx =>
            palette
              .resolve(idx, (colorElem \@ "tint").toDoubleOption.filter(_.isFinite).getOrElse(0.0))
          )
      }

  private def parseRgb(value: String): Option[Color] =
    val cleaned = value.trim.stripPrefix("#")
    val normalized =
      if cleaned.length == 6 then Some("FF" + cleaned)
      else if cleaned.length == 8 then
        // Excel/openpyxl often write 00RRGGBB where 00 means opaque, not transparent
        // This is a quirk of the format - treat 00 alpha as fully opaque (FF)
        val alpha = cleaned.substring(0, 2)
        if alpha == "00" then Some("FF" + cleaned.substring(2))
        else Some(cleaned)
      else None
    normalized.flatMap { hex =>
      try Some(Color.Rgb(java.lang.Long.parseUnsignedLong(hex, 16).toInt))
      catch case _: NumberFormatException => None
    }
