package com.tjclp.xl.ooxml.style

import scala.xml.*

import com.tjclp.xl.api.Workbook
import com.tjclp.xl.ooxml.XmlUtil.{elem, getChildren, nsSpreadsheetML}
import com.tjclp.xl.ooxml.{SaxSerializable, SaxWriter, XmlWritable}
import com.tjclp.xl.ooxml.SaxSupport.*
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.alignment.{Align, HAlign, VAlign}
import com.tjclp.xl.styles.border.{Border, BorderSide, BorderStyle}
import com.tjclp.xl.styles.color.Color
import com.tjclp.xl.styles.fill.{Fill, PatternType}
import com.tjclp.xl.styles.font.{Font, Underline}
import com.tjclp.xl.styles.numfmt.NumFmt
import com.tjclp.xl.styles.units.StyleId

private[ooxml] val defaultStylesScope: NamespaceBinding =
  NamespaceBinding(null, nsSpreadsheetML, TopScope)

/**
 * Serializer for xl/styles.xml
 *
 * @param preservedDxfs
 *   differential formats for conditional formatting, verbatim from the source
 * @param preserved
 *   the source's unmodeled sections — named-style masters and names, table-style defaults, palette,
 *   styles-level extLst — re-emitted verbatim in schema order (GH-610). With `cellStyleXfs` present
 *   every cellXf carries its `StyleIndex.xfIds` master; otherwise the single `Normal` pair is
 *   written and every `xfId` is 0, so no reference can dangle.
 */
final case class OoxmlStyles(
  index: StyleIndex,
  rootAttributes: Option[MetaData] = None,
  rootScope: NamespaceBinding = defaultStylesScope,
  preservedDxfs: Option[Elem] = None, // Differential formats for conditional formatting
  preserved: PreservedStyleParts = PreservedStyleParts.empty,
  @scala.annotation.experimental @scala.annotation.unroll phoneticFonts: Map[Int, Elem] = Map.empty
) extends XmlWritable,
      SaxSerializable:

  /** Named-style masters riding through; 0 when the single Normal pair is written instead. */
  private val masterCount: Int = preserved.masterCount

  /**
   * An `xfId` as written: the carried master when it exists in the emitted `cellStyleXfs`, else 0.
   * xl introduces no dangling reference — a source's own out-of-range `xfId`, or one whose masters
   * table is empty, is repaired to Normal, as the pre-GH-610 writer did for every xf.
   */
  private def clampXfId(id: Int): Int =
    if preserved.hasNamedStyles && id >= 0 && id < masterCount then id else 0

  private def xfIdToken(i: Int): String = clampXfId(index.xfIdAt(i)).toString

  /**
   * The source `<xf>` records of `cellXfs`, in table order (GH-610). Output slot `i` IS source xf
   * `i` — `StyleIndex` keeps the source table positional and only appends — so such a slot is
   * emitted verbatim (references followed, `xfId` clamped) rather than regenerated from its
   * `CellStyle`, keeping `applyFont`/`applyFill`/`applyBorder`/`applyNumberFormat`, `quotePrefix`,
   * `<protection>` and the source's own attribute order. Slots past the source table are xl's.
   */
  private val sourceCellXfs: Vector[Elem] =
    preserved.cellXfs.map(e => getChildren(e, "xf").toVector).getOrElse(Vector.empty)

  /**
   * Component-reference remaps for a preserved `<xf>`: where source table entry `i` landed in the
   * output. Fonts and borders are positional in source mode, so those are identity; the fills table
   * can shift when the serializer's mandatory `none`/`gray125` leaders dedup against a source table
   * that does not lead with them, or when two source fills parse equal.
   */
  private def componentRemaps(
    allFills: Vector[Fill],
    fillMap: Map[Fill, Int]
  ): Map[String, Int => Int] =
    Map(
      "fontId" -> OoxmlStyles
        .followTable(index.fonts, index.fonts, OoxmlStyles.firstIndex(index.fonts)),
      "fillId" -> OoxmlStyles.followTable(index.fills, allFills, fillMap),
      "borderId" -> OoxmlStyles
        .followTable(index.borders, index.borders, OoxmlStyles.firstIndex(index.borders))
    )

  /** The preserved `<cellStyleXfs>` (when it has masters), component references followed. */
  private def preservedCellStyleXfs(allFills: Vector[Fill], fillMap: Map[Fill, Int]): Option[Elem] =
    preserved.cellStyleXfs
      .filter(_ => preserved.hasNamedStyles)
      .map(OoxmlStyles.remapXfChildren(_, componentRemaps(allFills, fillMap)))

  /**
   * `<cellStyles>` rides through only alongside the masters it names (see [[PreservedStyleParts]]).
   */
  private def preservedCellStyles: Option[Elem] =
    preserved.cellStyles.filter(_ => preserved.hasNamedStyles)

  def toXml: Elem =
    // Number formats (only custom ones; built-ins are implicit)
    val numFmtsElem =
      if index.numFmts.nonEmpty then
        Some(
          elem("numFmts", "count" -> index.numFmts.size.toString)(
            index.numFmts.sortBy(_._1).map { case (id, fmt) =>
              // Total inverse — a "General" fallback here silently un-formats cells (GH-404)
              elem("numFmt", "numFmtId" -> id.toString, "formatCode" -> NumFmt.formatCode(fmt))()
            }*
          )
        )
      else None

    // Fonts
    val fontsElem = elem("fonts", "count" -> index.fonts.size.toString)(
      index.fonts.zipWithIndex.map((f, i) => phoneticFonts.getOrElse(i, fontToXml(f)))*
    )

    /**
     * Default fills required by OOXML spec (ECMA-376 Part 1, section 18.8.21)
     *
     * REQUIRES: None ENSURES:
     *   - Vector contains exactly 2 fills
     *   - Index 0: Fill.None (patternType="none")
     *   - Index 1: the bare gray125 placeholder, Fill.Pattern(None, None, Gray125) — both colours
     *     automatic, exactly as Excel writes it; a source table's own bare gray125 parses to the
     *     same value and deduplicates against it (GH-566)
     * DETERMINISTIC: Yes (immutable constant) ERROR CASES: None (compile-time constant)
     */
    val defaultFills = Vector(Fill.None, OoxmlStyles.defaultGray125)
    // Deterministic deduplication preserving first occurrence order
    // Manual tracking ensures determinism while avoiding duplicate defaults
    val allFills = {
      val builder = Vector.newBuilder[Fill]
      val seen = scala.collection.mutable.Set.empty[Fill]

      for fill <- defaultFills ++ index.fills do
        if !seen.contains(fill) then
          seen += fill
          builder += fill
      builder.result()
    }
    val fillsElem = elem("fills", "count" -> allFills.size.toString)(
      allFills.map(fillToXml)*
    )

    // Borders
    val bordersElem = elem("borders", "count" -> index.borders.size.toString)(
      index.borders.map(borderToXml)*
    )

    // CellXfs (cell format styles)
    // Pre-build lookup maps for O(1) access instead of O(n) indexOf.
    // The getOrElse(_, 0) fallback doubles as the GH-425 sentinel resolution: a workbook
    // defaultFont keeps Font.default out of the table (see StyleIndex), so styles carrying
    // the "unspecified" sentinel resolve to font slot 0 — the Normal font.
    // First occurrence wins: a source table can hold equal entries (fonts differing only in
    // unmodeled attributes), and a regenerated xf must keep pointing at the earliest one.
    val fontMap = OoxmlStyles.firstIndex(index.fonts)
    val fillMap = OoxmlStyles.firstIndex(allFills)
    val borderMap = OoxmlStyles.firstIndex(index.borders)

    // GH-610: source cellXfs verbatim (references followed, xfId clamped); xl's own regenerated
    val cellXfRemaps = componentRemaps(allFills, fillMap) + ("xfId" -> clampXfId)
    val cellXfChildren = index.cellStyles.zipWithIndex.map { case (style, i) =>
      sourceCellXfs.lift(i) match
        case Some(xf) => OoxmlStyles.remapXfAttrs(xf, cellXfRemaps)
        case None => cellXfToXml(style, i, fontMap, fillMap, borderMap)
    }
    // Preserved xfs carry the source document's scope: the container takes that same scope so
    // nothing is re-declared on them (under a TopScope container scala.xml would print the whole
    // chain on every xf); regenerated (TopScope) children print nothing under either.
    val cellXfsElem = elem("cellXfs", "count" -> index.cellStyles.size.toString)(cellXfChildren*)
      .copy(scope = sourceCellXfs.headOption.map(_.scope).getOrElse(TopScope))

    // cellStyleXfs: Master formatting records (required per ECMA-376 section 18.8.9).
    // A source's named-style masters ride through verbatim (GH-610); otherwise one Normal entry
    // that cellXfs reference via xfId — fontId 0 makes font slot 0 the workbook default font
    // (GH-425 — StyleIndex puts metadata.defaultFont there).
    val cellStyleXfsElem = preservedCellStyleXfs(allFills, fillMap).getOrElse(
      elem("cellStyleXfs", "count" -> "1")(
        elem(
          "xf",
          "numFmtId" -> "0",
          "fontId" -> "0",
          "fillId" -> "0",
          "borderId" -> "0"
        )()
      )
    )

    // cellStyles: Named styles (required per ECMA-376 section 18.8.8) — the source's names
    // verbatim (GH-610), or at minimum the default "Normal" style
    val cellStylesElem = preservedCellStyles.getOrElse(
      elem("cellStyles", "count" -> "1")(
        elem(
          "cellStyle",
          "name" -> "Normal",
          "xfId" -> "0",
          "builtinId" -> "0"
        )()
      )
    )

    // Assemble styles.xml with preserved namespaces, differential formats and passthrough sections
    // CT_Stylesheet order: numFmts, fonts, fills, borders, cellStyleXfs, cellXfs, cellStyles,
    // dxfs, tableStyles, colors, extLst
    val children = numFmtsElem.toList ++ Seq(
      fontsElem,
      fillsElem,
      bordersElem,
      cellStyleXfsElem,
      cellXfsElem,
      cellStylesElem
    ) ++ preservedDxfs.toList ++ preserved.tableStyles.toList ++ preserved.colors.toList ++
      preserved.extLst.toList

    // Use preserved attributes if available, otherwise create minimal xmlns
    rootAttributes match
      case Some(attrs) =>
        // Use preserved attributes and scope from original
        Elem(null, "styleSheet", attrs, rootScope, minimizeEmpty = false, children*)
      case None =>
        // No preserved metadata - create minimal element
        elem("styleSheet", "xmlns" -> nsSpreadsheetML)(children*)

  def writeSax(writer: SaxWriter): Unit =
    writer.startDocument()
    writer.startElement("styleSheet", nsSpreadsheetML)

    val attrs = rootAttributes.getOrElse(Null)
    val scope = Option(rootScope).getOrElse(defaultStylesScope)
    SaxWriter.withAttributes(writer, writer.combinedAttributes(scope, attrs)*) {
      // numFmts
      if index.numFmts.nonEmpty then
        writer.startElement("numFmts")
        writer.writeAttribute("count", index.numFmts.size.toString)
        index.numFmts.sortBy(_._1).foreach { case (id, fmt) =>
          writer.startElement("numFmt")
          writer.writeAttribute("numFmtId", id.toString)
          // Total inverse — a "General" fallback here silently un-formats cells (GH-404)
          writer.writeAttribute("formatCode", NumFmt.formatCode(fmt))
          writer.endElement()
        }
        writer.endElement() // numFmts

      // Fonts
      writer.startElement("fonts")
      writer.writeAttribute("count", index.fonts.size.toString)
      index.fonts.zipWithIndex.foreach((f, i) =>
        phoneticFonts.get(i).fold(writeFontSax(writer, f))(writer.writeElem)
      )
      writer.endElement()

      // Fills (include defaults)
      val defaultFills = Vector(Fill.None, OoxmlStyles.defaultGray125)
      val allFills = {
        val builder = Vector.newBuilder[Fill]
        val seen = scala.collection.mutable.Set.empty[Fill]
        for fill <- defaultFills ++ index.fills do
          if !seen.contains(fill) then
            seen += fill
            builder += fill
        builder.result()
      }

      writer.startElement("fills")
      writer.writeAttribute("count", allFills.size.toString)
      allFills.foreach(writeFillSax(writer, _))
      writer.endElement()

      // Borders
      writer.startElement("borders")
      writer.writeAttribute("count", index.borders.size.toString)
      index.borders.foreach(writeBorderSax(writer, _))
      writer.endElement()

      val fontMap = OoxmlStyles.firstIndex(index.fonts)
      val fillMap = OoxmlStyles.firstIndex(allFills)
      val borderMap = OoxmlStyles.firstIndex(index.borders)

      // cellStyleXfs: Master formatting records (required per ECMA-376 section 18.8.9).
      // Source masters ride through verbatim (GH-610); else one Normal with fontId 0 = workbook
      // default font, same contract as the DOM backend (GH-425)
      preservedCellStyleXfs(allFills, fillMap) match
        case Some(el) => writer.writeElem(el)
        case None =>
          writer.startElement("cellStyleXfs")
          writer.writeAttribute("count", "1")
          writer.startElement("xf")
          writer.writeAttribute("numFmtId", "0")
          writer.writeAttribute("fontId", "0")
          writer.writeAttribute("fillId", "0")
          writer.writeAttribute("borderId", "0")
          writer.endElement() // xf
          writer.endElement() // cellStyleXfs

      // CellXfs — GH-610: source records verbatim (references followed, xfId clamped), xl's own
      // regenerated, same split as the DOM backend
      val cellXfRemaps = componentRemaps(allFills, fillMap) + ("xfId" -> clampXfId)
      writer.startElement("cellXfs")
      writer.writeAttribute("count", index.cellStyles.size.toString)
      index.cellStyles.zipWithIndex.foreach { case (style, i) =>
        sourceCellXfs.lift(i) match
          case Some(xf) => writer.writeElem(OoxmlStyles.remapXfAttrs(xf, cellXfRemaps))
          case None => writeCellXfSax(writer, style, i, fontMap, fillMap, borderMap)
      }
      writer.endElement() // cellXfs

      // cellStyles: Named styles (required per ECMA-376 section 18.8.8) — source names verbatim
      // (GH-610), else the default Normal
      preservedCellStyles match
        case Some(el) => writer.writeElem(el)
        case None =>
          writer.startElement("cellStyles")
          writer.writeAttribute("count", "1")
          writer.startElement("cellStyle")
          writer.writeAttribute("name", "Normal")
          writer.writeAttribute("xfId", "0")
          writer.writeAttribute("builtinId", "0")
          writer.endElement() // cellStyle
          writer.endElement() // cellStyles

      // dxfs, tableStyles, colors, extLst if preserved (CT_Stylesheet order)
      preservedDxfs.foreach(writer.writeElem)
      preserved.tableStyles.foreach(writer.writeElem)
      preserved.colors.foreach(writer.writeElem)
      preserved.extLst.foreach(writer.writeElem)
    }

    writer.endElement() // styleSheet
    writer.endDocument()
    writer.flush()

  /** Built-in id, else the declared custom id for the style's format code, else General (0). */
  private def numFmtIdOf(style: CellStyle): Int =
    style.numFmtId.getOrElse {
      // No raw ID -> derive from NumFmt enum (programmatic creation)
      NumFmt
        .builtInId(style.numFmt)
        .getOrElse(index.numFmts.find(_._2 == style.numFmt).map(_._1).getOrElse(0))
    }

  /**
   * An xl-authored cellXf regenerated from its `CellStyle`. The `getOrElse(_, 0)` fallbacks double
   * as the GH-425 sentinel resolution: a workbook defaultFont keeps Font.default out of the table
   * (see StyleIndex), so styles carrying the "unspecified" sentinel resolve to font slot 0 — the
   * Normal font. OOXML requires non-negative indices, so 0 (the default entry) is the fallback.
   */
  private def cellXfToXml(
    style: CellStyle,
    i: Int,
    fontMap: Map[Font, Int],
    fillMap: Map[Fill, Int],
    borderMap: Map[Border, Int]
  ): Elem =
    // Serialize alignment as child element if non-default
    val alignmentChild = alignmentToXml(style.align).toList
    val attrs = Vector(
      "applyAlignment" -> (if alignmentChild.nonEmpty then "1" else "0"),
      "borderId" -> borderMap.getOrElse(style.border, 0).toString,
      "fillId" -> fillMap.getOrElse(style.fill, 0).toString,
      "fontId" -> fontMap.getOrElse(style.font, 0).toString,
      "numFmtId" -> numFmtIdOf(style).toString,
      "xfId" -> xfIdToken(i)
    ) ++ style.protection.toList.map(_ => "applyProtection" -> "1")
    elem("xf", attrs*)((alignmentChild ++ style.protection.map(protectionXml).toList)*)

  private def protectionXml(p: com.tjclp.xl.protection.CellProtection): Elem =
    elem(
      "protection",
      "hidden" -> (if p.hidden then "1" else "0"),
      "locked" -> (if p.locked then "1" else "0")
    )()

  /** SAX twin of [[cellXfToXml]]: same attributes, same order. */
  private def writeCellXfSax(
    writer: SaxWriter,
    style: CellStyle,
    i: Int,
    fontMap: Map[Font, Int],
    fillMap: Map[Fill, Int],
    borderMap: Map[Border, Int]
  ): Unit =
    writer.startElement("xf")
    val alignmentChild = alignmentToSax(writer, style.align)
    writer.writeAttribute("applyAlignment", if alignmentChild.isDefined then "1" else "0")
    style.protection.foreach(_ => writer.writeAttribute("applyProtection", "1"))
    writer.writeAttribute("borderId", borderMap.getOrElse(style.border, 0).toString)
    writer.writeAttribute("fillId", fillMap.getOrElse(style.fill, 0).toString)
    writer.writeAttribute("fontId", fontMap.getOrElse(style.font, 0).toString)
    writer.writeAttribute("numFmtId", numFmtIdOf(style).toString)
    writer.writeAttribute("xfId", xfIdToken(i))
    alignmentChild.foreach(_.apply())
    style.protection.foreach(p => writer.writeElem(protectionXml(p)))
    writer.endElement()

  private def fontToXml(font: Font): Elem =
    val children = Vector(
      Some(elem("name", "val" -> font.name)()),
      Some(elem("sz", "val" -> OoxmlStyles.fontSizeToken(font.sizePt))()),
      if font.bold then Some(elem("b")()) else None,
      if font.italic then Some(elem("i")()) else None,
      underlineToXml(font.underline),
      font.color.map(colorToXml)
    ).flatten

    elem("font")(children*)

  /** u@val per ST_UnderlineValues; bare `<u/>` for Single (the schema default), GH-423. */
  private def underlineToXml(u: Underline): Option[Elem] = u match
    case Underline.None => None
    case Underline.Single => Some(elem("u")())
    case other => Some(elem("u", "val" -> Underline.token(other))())

  private def fillToXml(fill: Fill): Elem =
    fill match
      case Fill.None =>
        elem("fill")(elem("patternFill", "patternType" -> "none")())

      case Fill.Solid(color) =>
        elem("fill")(
          elem("patternFill", "patternType" -> "solid")(
            colorToXml(color).copy(label = "fgColor") // Use colorToXml to preserve theme colors
          )
        )

      case Fill.Pattern(fg, bg, patternType) =>
        // GH-566: a colour child emits only when present — an absent child is Excel's automatic
        // colour, so the mandatory gray125 placeholder (both automatic) comes out bare, exactly as
        // Excel writes it (GH-448). colorToXml preserves theme colours.
        elem("fill")(
          elem("patternFill", "patternType" -> OoxmlStyles.patternTypeToken(patternType))(
            (fg.map(c => colorToXml(c).copy(label = "fgColor")).toList ++
              bg.map(c => colorToXml(c).copy(label = "bgColor")).toList)*
          )
        )

  private def borderToXml(border: Border): Elem =
    elem("border")(
      borderSideToXml("left", border.left),
      borderSideToXml("right", border.right),
      borderSideToXml("top", border.top),
      borderSideToXml("bottom", border.bottom)
    )

  private def borderSideToXml(side: String, borderSide: BorderSide): Elem =
    if borderSide.style == BorderStyle.None then elem(side)()
    else
      val children = borderSide.color.map { color =>
        colorToXml(color) // Use colorToXml to preserve theme colors in borders
      }.toList
      elem(side, "style" -> OoxmlStyles.borderStyleToken(borderSide.style))(children*)

  private def colorToXml(color: Color): Elem =
    color match
      case Color.Rgb(argb) =>
        elem("color", "rgb" -> f"$argb%08X")()
      case Color.Theme(slot, tint) =>
        val slotIdx = ColorHelpers.themeSlotToIndex(slot)
        val attrs = Seq("theme" -> slotIdx.toString) ++
          OoxmlStyles.tintToken(tint).map("tint" -> _)
        elem("color", attrs*)()

  /**
   * Serialize alignment to XML element if non-default (ECMA-376 Part 1, section 18.8.1)
   *
   * Only emits <alignment> if at least one property differs from default. Omits default properties
   * for minimal XML output.
   *
   * REQUIRES: align is valid Align instance ENSURES:
   *   - Returns None if align == Align.default (optimization)
   *   - Returns Some(<alignment .../>) if any property differs from default
   *   - Only emits non-default attributes (horizontal, vertical, wrapText, indent, textRotation)
   *   - Attribute values match OOXML spec enum names (lowercase)
   *   - VAlign.Middle serializes as "center" per OOXML spec
   *   - wrapText serializes as "1" (true) or "0" (false)
   * DETERMINISTIC: Yes (pure transformation based on Align equality) ERROR CASES: None (total
   * function)
   *
   * @param align
   *   Alignment settings to serialize
   * @return
   *   Some(<alignment .../>) if non-default, None if all properties match Align.default
   */
  private def alignmentToXml(align: Align): Option[Elem] =
    // Don't emit alignment if it matches default exactly
    if align == Align.default then None
    else
      val attrs = Seq.newBuilder[(String, String)]

      // Only include non-default properties
      if align.horizontal != Align.default.horizontal then
        val hAlignStr = align.horizontal match
          case HAlign.CenterContinuous => "centerContinuous" // OOXML requires camelCase
          case other => other.toString.toLowerCase(java.util.Locale.ROOT)
        attrs += ("horizontal" -> hAlignStr)

      if align.vertical != Align.default.vertical then
        // VAlign.Middle serializes as "center" per OOXML spec
        val vAlignStr = align.vertical match
          case VAlign.Middle => "center"
          case other => other.toString.toLowerCase(java.util.Locale.ROOT)
        attrs += ("vertical" -> vAlignStr)

      if align.wrapText != Align.default.wrapText then
        attrs += ("wrapText" -> (if align.wrapText then "1" else "0"))

      if align.indent != Align.default.indent then attrs += ("indent" -> align.indent.toString)

      if align.textRotation != Align.default.textRotation then
        attrs += ("textRotation" -> align.textRotation.toString)

      val attrSeq = attrs.result()
      // If no attributes, don't emit element (though this shouldn't happen since align != default)
      if attrSeq.isEmpty then None
      else Some(elem("alignment", attrSeq*)())

  private def alignmentToSax(writer: SaxWriter, align: Align): Option[() => Unit] =
    if align == Align.default then None
    else
      Some { () =>
        val attrs = Seq.newBuilder[(String, String)]

        if align.horizontal != Align.default.horizontal then
          val hAlignStr = align.horizontal match
            case HAlign.CenterContinuous => "centerContinuous"
            case other => other.toString.toLowerCase(java.util.Locale.ROOT)
          attrs += ("horizontal" -> hAlignStr)

        if align.vertical != Align.default.vertical then
          val vAlignStr = align.vertical match
            case VAlign.Middle => "center"
            case other => other.toString.toLowerCase(java.util.Locale.ROOT)
          attrs += ("vertical" -> vAlignStr)

        if align.wrapText != Align.default.wrapText then
          attrs += ("wrapText" -> (if align.wrapText then "1" else "0"))

        if align.indent != Align.default.indent then attrs += ("indent" -> align.indent.toString)

        if align.textRotation != Align.default.textRotation then
          attrs += ("textRotation" -> align.textRotation.toString)

        val attrSeq = attrs.result()
        if attrSeq.nonEmpty then
          writer.startElement("alignment")
          SaxWriter.withAttributes(writer, attrSeq*) {
            ()
          }
          writer.endElement()
      }

  private def writeFontSax(writer: SaxWriter, font: Font): Unit =
    writer.startElement("font")
    writer.startElement("name")
    writer.writeAttribute("val", font.name)
    writer.endElement()

    writer.startElement("sz")
    writer.writeAttribute("val", OoxmlStyles.fontSizeToken(font.sizePt))
    writer.endElement()

    if font.bold then
      writer.startElement("b")
      writer.endElement()
    if font.italic then
      writer.startElement("i")
      writer.endElement()
    if font.underline != Underline.None then
      writer.startElement("u")
      if font.underline != Underline.Single then
        writer.writeAttribute("val", Underline.token(font.underline))
      writer.endElement()

    font.color.foreach { c =>
      writer.startElement("color")
      writeColorAttributes(writer, c)
      writer.endElement()
    }

    writer.endElement() // font

  private def writeFillSax(writer: SaxWriter, fill: Fill): Unit =
    writer.startElement("fill")
    fill match
      case Fill.None =>
        writer.startElement("patternFill")
        writer.writeAttribute("patternType", "none")
        writer.endElement()
      case Fill.Solid(color) =>
        writer.startElement("patternFill")
        writer.writeAttribute("patternType", "solid")
        writer.startElement("fgColor")
        writeColorAttributes(writer, color)
        writer.endElement()
        writer.endElement()
      case Fill.Pattern(fg, bg, patternType) =>
        writer.startElement("patternFill")
        // GH-566: colour children only when present (absent = Excel's automatic colour); the
        // mandatory gray125 placeholder therefore comes out bare, as Excel writes it (GH-448)
        writer.writeAttribute("patternType", OoxmlStyles.patternTypeToken(patternType))
        fg.foreach { c =>
          writer.startElement("fgColor")
          writeColorAttributes(writer, c)
          writer.endElement()
        }
        bg.foreach { c =>
          writer.startElement("bgColor")
          writeColorAttributes(writer, c)
          writer.endElement()
        }
        writer.endElement()
    writer.endElement()

  private def writeBorderSax(writer: SaxWriter, border: Border): Unit =
    writer.startElement("border")
    writeBorderSideSax(writer, "left", border.left)
    writeBorderSideSax(writer, "right", border.right)
    writeBorderSideSax(writer, "top", border.top)
    writeBorderSideSax(writer, "bottom", border.bottom)
    writer.endElement()

  private def writeBorderSideSax(writer: SaxWriter, side: String, borderSide: BorderSide): Unit =
    if borderSide.style == BorderStyle.None then
      writer.startElement(side)
      writer.endElement()
    else
      writer.startElement(side)
      writer.writeAttribute("style", OoxmlStyles.borderStyleToken(borderSide.style))
      borderSide.color.foreach { color =>
        writer.startElement("color")
        writeColorAttributes(writer, color)
        writer.endElement()
      }
      writer.endElement()

  private def writeColorAttributes(writer: SaxWriter, color: Color): Unit =
    color match
      case Color.Rgb(argb) =>
        writer.writeAttribute("rgb", f"$argb%08X")
      case Color.Theme(slot, tint) =>
        writer.writeAttribute("theme", ColorHelpers.themeSlotToIndex(slot).toString)
        OoxmlStyles.tintToken(tint).foreach(writer.writeAttribute("tint", _))

object OoxmlStyles:

  /**
   * Where source table entry `i` lands in the output table (GH-610): `i` itself when the output
   * still holds that entry at `i` (the positional, byte-stable case), else the output index of an
   * equal entry, else `i` unchanged (a reference the source already left dangling is not ours to
   * invent a target for).
   */
  private[ooxml] def followTable[A](source: Vector[A], out: Vector[A], outIndex: Map[A, Int])(
    i: Int
  ): Int =
    source.lift(i) match
      case Some(a) if out.lift(i).contains(a) => i
      case Some(a) => outIndex.getOrElse(a, i)
      case None => i

  /**
   * Re-point the `fontId`/`fillId`/`borderId` references of every `<xf>` in a preserved
   * `<cellStyleXfs>` through the given index maps (GH-610). Attribute order, every other attribute
   * (`numFmtId`, `applyX`, `quotePrefix`, ...) and child `<alignment>`/`<protection>` records are
   * untouched; when no reference moves the SAME element comes back, so the DOM serializer emits the
   * source bytes verbatim.
   */
  private[ooxml] def remapCellStyleXfs(
    cellStyleXfs: Elem,
    fontIdx: Int => Int,
    fillIdx: Int => Int,
    borderIdx: Int => Int
  ): Elem =
    remapXfChildren(
      cellStyleXfs,
      Map("fontId" -> fontIdx, "fillId" -> fillIdx, "borderId" -> borderIdx)
    )

  /**
   * Value -> FIRST table index. `zipWithIndex.toMap` keeps the LAST duplicate, which moved every
   * regenerated cellXf's `fontId` on a source whose fonts parse equal (GH-610 review).
   */
  private[ooxml] def firstIndex[A](table: Vector[A]): Map[A, Int] =
    table.zipWithIndex.foldLeft(Map.empty[A, Int]) { case (acc, (a, i)) =>
      if acc.contains(a) then acc else acc.updated(a, i)
    }

  /**
   * Re-point the integer attributes named in `remaps` on one `<xf>`. Attribute order, every other
   * attribute and the child records are untouched; when no value changes the SAME element comes
   * back, so the DOM serializer emits the source bytes verbatim.
   */
  private[ooxml] def remapXfAttrs(xf: Elem, remaps: Map[String, Int => Int]): Elem =
    def remapped(attr: MetaData): Option[String] =
      remaps.get(attr.key).flatMap { f =>
        attr.value.text.toIntOption.map(f).map(_.toString).filter(_ != attr.value.text)
      }
    val attrs = xf.attributes.iterator.toList
    if attrs.forall(a => remapped(a).isEmpty) then xf
    else
      val rebuilt = attrs.foldRight(Null: MetaData) { (a, acc) =>
        val v = remapped(a).getOrElse(a.value.text)
        a match
          case p: PrefixedAttribute => new PrefixedAttribute(p.pre, p.key, v, acc)
          case _ => new UnprefixedAttribute(a.key, v, acc)
      }
      xf.copy(attributes = rebuilt)

  /** [[remapXfAttrs]] over every `<xf>` child of a table; the SAME container when nothing moves. */
  private[ooxml] def remapXfChildren(container: Elem, remaps: Map[String, Int => Int]): Elem =
    val children = container.child.map {
      case e: Elem if e.label == "xf" => remapXfAttrs(e, remaps)
      case other => other
    }
    if children.iterator.zip(container.child.iterator).forall(_ eq _) then container
    else container.copy(child = children)

  /** Excel writes integral font sizes without a decimal point ("10", not "10.0") — GH-448. */
  private[ooxml] def fontSizeToken(sizePt: Double): String =
    if sizePt.isWhole then sizePt.toLong.toString else sizePt.toString

  /**
   * Excel's textual form for a theme tint (GH-448): omitted entirely when 0, otherwise up to 17
   * significant digits of the exact binary value in plain notation (`0.79998168889431442`), never
   * Java's shortest-round-trip form (`0.7999816888943144`). Both parse to the same Double; only the
   * Excel form is byte-identical to Excel-authored files. Shared with the streaming `StylePatcher`
   * (xl-cats-effect), hence `private[xl]`.
   */
  private[xl] def tintToken(tint: Double): Option[String] =
    if tint == 0.0 then None
    else
      Some(
        new java.math.BigDecimal(tint)
          .round(new java.math.MathContext(17))
          .stripTrailingZeros
          .toPlainString
      )

  /**
   * The mandatory fills[1] placeholder (ECMA-376 §18.8.21): a gray125 texture with both colours
   * automatic, which serializes BARE (`<patternFill patternType="gray125"/>`) exactly as Excel
   * writes it (GH-448). A source table's own bare gray125 parses to this same value and so
   * deduplicates against the leader instead of growing the table (GH-566).
   */
  private[ooxml] val defaultGray125: Fill =
    Fill.Pattern(foreground = None, background = None, pattern = PatternType.Gray125)

  /**
   * Canonical ST_BorderStyle token (ECMA-376 Part 1, §18.18.3) for each border style. Explicit
   * total mapping — the schema tokens are camelCase (`mediumDashDotDot`), which no `toString`
   * transformation of the enum case names produces reliably (GH-287). The reader stays lenient and
   * accepts any casing.
   */
  private[ooxml] def borderStyleToken(style: BorderStyle): String = style match
    case BorderStyle.None => "none"
    case BorderStyle.Thin => "thin"
    case BorderStyle.Medium => "medium"
    case BorderStyle.Thick => "thick"
    case BorderStyle.Dashed => "dashed"
    case BorderStyle.Dotted => "dotted"
    case BorderStyle.Double => "double"
    case BorderStyle.Hair => "hair"
    case BorderStyle.DashDot => "dashDot"
    case BorderStyle.DashDotDot => "dashDotDot"
    case BorderStyle.SlantDashDot => "slantDashDot"
    case BorderStyle.MediumDashed => "mediumDashed"
    case BorderStyle.MediumDashDot => "mediumDashDot"
    case BorderStyle.MediumDashDotDot => "mediumDashDotDot"

  /**
   * Canonical ST_PatternType token (ECMA-376 Part 1, §18.18.55). The table lives on the enum
   * ([[PatternType.token]]) so the streaming style codec spells it identically (GH-566).
   */
  private[ooxml] def patternTypeToken(pattern: PatternType): String = PatternType.token(pattern)

  /** Create minimal styles (default only) */
  def minimal: OoxmlStyles =
    val defaultIndex = StyleIndex(
      fonts = Vector(Font.default),
      fills = Vector(Fill.None),
      borders = Vector(Border.none),
      numFmts = Vector.empty,
      cellStyles = Vector(CellStyle.default),
      styleToIndex = Map(CellStyle.default.canonicalKey -> StyleId(0))
    )
    OoxmlStyles(defaultIndex)

  /** Create from workbook (discards remapping tables - only for simple use cases) */
  def fromWorkbook(wb: Workbook): OoxmlStyles =
    val (styleIndex, _) = StyleIndex.fromWorkbook(wb)
    OoxmlStyles(styleIndex)
