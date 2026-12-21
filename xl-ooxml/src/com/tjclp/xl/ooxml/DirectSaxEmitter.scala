package com.tjclp.xl.ooxml

import com.tjclp.xl.styles.font.FontScript

import com.tjclp.xl.api.{Sheet, Cell}
import com.tjclp.xl.cells.{ArrayMode, CellValue, FormulaKind}
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.richtext.RichText
import com.tjclp.xl.sheets.{RowProperties, SheetEdits}
import com.tjclp.xl.styles.Color
import com.tjclp.xl.styles.font.Underline
import com.tjclp.xl.ooxml.SaxSupport.writeElem
import com.tjclp.xl.ooxml.worksheet.{
  buildHyperlinksElem,
  buildPageMarginsElem,
  buildSheetViewsElem,
  collectHyperlinks,
  mergeHeaderFooterElem,
  mergeAutoFilterElem,
  mergePageSetupElem,
  mergePrintOptionsElem,
  mergeSheetFormatPrElem,
  mergeSheetPrElem,
  remappedStyleAttr
}
import java.util.Arrays

/**
 * Direct SAX emission from domain model, bypassing intermediate OOXML types.
 *
 * This emitter writes worksheet data directly from domain Sheet to SAX events, avoiding the
 * allocation of OoxmlWorksheet, OoxmlRow, and OoxmlCell intermediate objects. Used by the SaxStax
 * backend for optimized write performance.
 *
 * Performance: Avoids O(n) object allocations where n = cells + rows, reducing GC pressure and
 * improving write throughput by 5-7x for large worksheets.
 */
object DirectSaxEmitter:

  private val nsSpreadsheetML = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
  private val nsRelationships =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  private val cellComparator: java.util.Comparator[Cell] =
    new java.util.Comparator[Cell]:
      override def compare(a: Cell, b: Cell): Int =
        val rowDiff = a.ref.row.index0 - b.ref.row.index0
        if rowDiff != 0 then rowDiff else a.ref.col.index0 - b.ref.col.index0

  private val rowPropsComparator: java.util.Comparator[(Int, RowProperties)] =
    new java.util.Comparator[(Int, RowProperties)]:
      override def compare(a: (Int, RowProperties), b: (Int, RowProperties)): Int =
        Integer.compare(a._1, b._1)

  /**
   * Emit worksheet XML directly from domain Sheet.
   *
   * @param writer
   *   SAX writer to emit to
   * @param sheet
   *   Domain sheet with cells
   * @param sst
   *   Optional shared strings table for string deduplication
   * @param styleRemapping
   *   Map from sheet-local styleId to workbook-level styleId
   * @param tablePartsXml
   *   Optional tableParts XML element
   * @param escapeFormulas
   *   If true, escape text values starting with =, +, -, @ to prevent formula injection
   * @param legacyDrawingRelId
   *   The r:id of the sheet's vmlDrawing relationship, as planned by the writer (GH-557)
   * @param cellMetadata
   *   GH-714: the `cm` index of each dynamic-array variant, from the writer's metadata plan
   */
  def emitWorksheet(
    writer: SaxWriter,
    sheet: Sheet,
    sst: Option[SharedStrings],
    styleRemapping: Map[Int, Int],
    tablePartsXml: Option[scala.xml.Elem] = None,
    escapeFormulas: Boolean = false,
    legacyDrawingRelId: String = "rId2",
    cellMetadata: ArrayMode.Dynamic => Option[Int] = FormulaKindCodec.noCellMetadata
  ): Unit =
    writer.startDocument()
    writer.startElement("worksheet")

    // GH-265: sheet metadata (sheetPr, sheetViews, hyperlinks, page setup) must come out of the
    // streaming path too, in ECMA-376 18.3.1.99 schema order — mirroring the fresh-sheet branch of
    // OoxmlWorksheet.fromDomainWithMetadata. The tiny metadata Elems reuse the SAME builders as the
    // DOM writer (parity by construction); only the bulk sheetData stays hand-emitted for speed.
    SaxWriter.withAttributes(writer, "xmlns" -> nsSpreadsheetML, "xmlns:r" -> nsRelationships) {
      // sheetPr carries the pageSetUpPr fitToPage flag (GH-266) and tabColor (GH-358)
      mergeSheetPrElem(None, sheet.pageSetup, sheet.tabColor).foreach(writer.writeElem)

      // Calculate dimension from cells
      emitDimension(writer, sheet)

      // Freeze panes + view settings (GH-258) — BEFORE cols/sheetData
      buildSheetViewsElem(None, sheet.freezePane, sheet.viewSettings).foreach(writer.writeElem)

      // GH-426: sheet-default row height / column width — the CT_Worksheet slot before <cols>
      // GH-448: plus the outline summary attributes when any row/col carries an outlineLevel
      locally {
        val (maxRowOutline, maxColOutline) =
          com.tjclp.xl.ooxml.worksheet.sheetOutlineMaxes(sheet)
        mergeSheetFormatPrElem(
          None,
          sheet.defaultColumnWidth,
          sheet.defaultRowHeight,
          maxRowOutline,
          maxColOutline,
          baseColumnWidth = sheet.baseColumnWidth
        ).foreach(writer.writeElem)
      }

      // Emit column definitions if any
      emitCols(writer, sheet, styleRemapping)

      // Emit sheetData directly from domain cells
      emitSheetData(writer, sheet, sst, styleRemapping, escapeFormulas, cellMetadata)

      // GH-429: sheet-level autoFilter belongs after sheetData and before mergeCells.
      // The direct path is source-free, so only a modeled Ranged state materializes here.
      mergeAutoFilterElem(None, sheet.autoFilter).foreach(writer.writeElem)

      // Emit mergeCells if any
      emitMergeCells(writer, sheet)

      // Hyperlinks (GH-235) — the sheet .rels for them are written on both backends
      buildHyperlinksElem(collectHyperlinks(sheet)).foreach(writer.writeElem)

      // Print setup (GH-259/GH-266) — AFTER sheetData/mergeCells, before drawings
      mergePrintOptionsElem(None, sheet.pageSetup).foreach(writer.writeElem)
      buildPageMarginsElem(sheet.pageSetup).foreach(writer.writeElem)
      mergePageSetupElem(None, sheet.pageSetup).foreach(writer.writeElem)
      mergeHeaderFooterElem(None, sheet.pageSetup).foreach(writer.writeElem)

      // Emit legacyDrawing if comments are present
      emitLegacyDrawing(writer, sheet, legacyDrawingRelId)

      // Emit tableParts if provided
      tablePartsXml.foreach(writer.writeElem)
    }

    SparklineXml.overlay(None, sheet.sparklineGroups).foreach(writer.writeElem)
    writer.endElement() // worksheet
    writer.endDocument()
    writer.flush()

  /**
   * Emit dimension element based on cell extent.
   */
  private def emitDimension(writer: SaxWriter, sheet: Sheet): Unit =
    if sheet.cells.nonEmpty then
      val refs = sheet.cells.refs.toSeq
      val minCol = refs.map(_.col.index0).minOption.getOrElse(0)
      val maxCol = refs.map(_.col.index0).maxOption.getOrElse(0)
      val minRow = refs.map(_.row.index0).minOption.getOrElse(0)
      val maxRow = refs.map(_.row.index0).maxOption.getOrElse(0)

      val startRef = ARef.from0(minCol, minRow)
      val endRef = ARef.from0(maxCol, maxRow)

      writer.startElement("dimension")
      writer.writeAttribute("ref", s"${startRef.toA1}:${endRef.toA1}")
      writer.endElement()

  /**
   * Emit column definitions from sheet.
   *
   * Performance: Uses imperative two-pointer merge algorithm for O(1) memory overhead. The
   * .head/.tail calls are safe because we guard with nonEmpty check above.
   */
  @SuppressWarnings(
    Array(
      "org.wartremover.warts.IterableOps",
      "org.wartremover.warts.Var"
    )
  )
  private def emitCols(writer: SaxWriter, sheet: Sheet, styleRemapping: Map[Int, Int]): Unit =
    val colProps = sheet.columnProperties
    if colProps.nonEmpty then
      writer.startElement("cols")
      val sortedCols = colProps.toSeq.sortBy(_._1.index0)
      val unsizedWidth = SheetEdits.unsizedColumnFileWidth(sheet)

      var spanStart = sortedCols.head._1
      var spanEnd = spanStart
      var spanProps = sortedCols.head._2

      def emitSpan(): Unit =
        writer.startElement("col")
        writer.writeAttribute("min", spanStart.index1.toString)
        writer.writeAttribute("max", spanEnd.index1.toString)
        // Attribute order matches Excel's own writer: width, style, customWidth (GH-445)
        // GH-1004: Excel opens a <col> without width at width 0 (hidden)
        writer.writeAttribute("width", spanProps.width.getOrElse(unsizedWidth).toString)
        remappedStyleAttr(spanProps.styleId, styleRemapping)
          .foreach(s => writer.writeAttribute("style", s))
        // #869 review: an entry-widened width is not custom, so a later entry may widen it again
        if spanProps.width.isDefined && spanProps.customWidth then
          writer.writeAttribute("customWidth", "1")
        if spanProps.hidden then writer.writeAttribute("hidden", "1")
        spanProps.outlineLevel.foreach(l => writer.writeAttribute("outlineLevel", l.toString))
        if spanProps.collapsed then writer.writeAttribute("collapsed", "1")
        writer.endElement()

      sortedCols.tail.foreach { case (col, props) =>
        if col.index0 == spanEnd.index0 + 1 && props == spanProps then spanEnd = col
        else
          emitSpan()
          spanStart = col
          spanEnd = col
          spanProps = props
      }

      emitSpan()
      writer.endElement()

  /**
   * Emit sheetData directly from domain cells, grouped by row.
   *
   * Performance: Uses imperative two-pointer merge algorithm for O(1) memory overhead.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def emitSheetData(
    writer: SaxWriter,
    sheet: Sheet,
    sst: Option[SharedStrings],
    styleRemapping: Map[Int, Int],
    escapeFormulas: Boolean,
    cellMetadata: ArrayMode.Dynamic => Option[Int]
  ): Unit =
    writer.startElement("sheetData")

    val sortedCells = sheet.cells.iterator.toArray
    if sortedCells.length > 1 then Arrays.sort(sortedCells, cellComparator)

    val rowProps = sheet.rowProperties.iterator.map { case (row, props) =>
      (row.index1, props)
    }.toArray
    if rowProps.length > 1 then Arrays.sort(rowProps, rowPropsComparator)

    var cellIdx = 0
    var rowPropsIdx = 0

    while cellIdx < sortedCells.length || rowPropsIdx < rowProps.length do
      val nextCellRow =
        if cellIdx < sortedCells.length then sortedCells(cellIdx).ref.row.index1
        else Int.MaxValue
      val nextPropRow =
        if rowPropsIdx < rowProps.length then rowProps(rowPropsIdx)._1
        else Int.MaxValue

      val rowIdx = if nextCellRow <= nextPropRow then nextCellRow else nextPropRow
      val rowPropsOpt =
        if rowPropsIdx < rowProps.length && rowProps(rowPropsIdx)._1 == rowIdx then
          val props = rowProps(rowPropsIdx)._2
          rowPropsIdx += 1
          Some(props)
        else None

      val rowStart = cellIdx
      while cellIdx < sortedCells.length && sortedCells(cellIdx).ref.row.index1 == rowIdx do
        cellIdx += 1

      emitRow(
        writer,
        rowIdx,
        sortedCells,
        rowStart,
        cellIdx,
        rowPropsOpt,
        sst,
        styleRemapping,
        escapeFormulas,
        cellMetadata
      )

    writer.endElement() // sheetData

  /**
   * Emit a single row element.
   *
   * Performance: Uses imperative loop for O(1) memory overhead.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def emitRow(
    writer: SaxWriter,
    rowIdx: Int,
    cells: Array[Cell],
    start: Int,
    end: Int,
    rowProps: Option[RowProperties],
    sst: Option[SharedStrings],
    styleRemapping: Map[Int, Int],
    escapeFormulas: Boolean,
    cellMetadata: ArrayMode.Dynamic => Option[Int]
  ): Unit =
    writer.startElement("row")
    writer.writeAttribute("r", rowIdx.toString)

    // Row properties (attribute order per ECMA/Excel: r, s, customFormat, ht, customHeight, ...)
    rowProps.foreach { props =>
      // GH-445: row-default style, remapped like cell styleIds (the SAX path is source-free,
      // so there is no preserved attribute to overlay — emit iff the domain sets one)
      remappedStyleAttr(props.styleId, styleRemapping).foreach { s =>
        writer.writeAttribute("s", s)
        writer.writeAttribute("customFormat", "1")
      }
      props.height.foreach(h => writer.writeAttribute("ht", h.toString))
      if props.height.isDefined then writer.writeAttribute("customHeight", "1")
      if props.hidden then writer.writeAttribute("hidden", "1")
      props.outlineLevel.foreach(l => writer.writeAttribute("outlineLevel", l.toString))
      if props.collapsed then writer.writeAttribute("collapsed", "1")
    }

    // Emit cells sorted by column
    var idx = start
    while idx < end do
      emitCell(writer, cells(idx), sst, styleRemapping, escapeFormulas, cellMetadata)
      idx += 1

    writer.endElement() // row

  /**
   * Emit a single cell element directly from domain Cell.
   */
  private def emitCell(
    writer: SaxWriter,
    cell: Cell,
    sst: Option[SharedStrings],
    styleRemapping: Map[Int, Int],
    escapeFormulas: Boolean,
    cellMetadata: ArrayMode.Dynamic => Option[Int]
  ): Unit =
    val ref = cell.ref
    // Determine cell type and prepare value
    val (cellType, preparedValue) = determineCellType(cell.value, sst, escapeFormulas)

    writer.startElement("c")
    writer.writeAttribute("r", ref.toA1)

    // Style index (remapped)
    cell.styleId.foreach { localId =>
      val globalIdx = styleRemapping.getOrElse(localId.value, 0)
      if globalIdx > 0 then writer.writeAttribute("s", globalIdx.toString)
    }

    // Cell type
    if cellType.nonEmpty then writer.writeAttribute("t", cellType)

    // GH-714: a dynamic-array anchor's cell-metadata index (CT_Cell order: r, s, t, cm)
    cell.value match
      case CellValue.Formula(_, _, kind) =>
        FormulaKindCodec
          .cellMetadataOf(kind, cellMetadata)
          .foreach(cm => writer.writeAttribute("cm", cm.toString))
      case _ => ()

    // Cell value
    emitCellValue(writer, cellType, preparedValue, sst, escapeFormulas)

    writer.endElement() // c

  /**
   * Determine OOXML cell type from domain CellValue.
   */
  private def determineCellType(
    value: CellValue,
    sst: Option[SharedStrings],
    escapeFormulas: Boolean
  ): (String, CellValue) =
    value match
      case CellValue.Text(s) =>
        val safeText = if escapeFormulas then CellValue.escape(s) else s
        sst.flatMap(_.indexOf(safeText)) match
          case Some(idx) => ("s", CellValue.Text(idx.toString))
          case None => ("inlineStr", CellValue.Text(safeText))

      case CellValue.RichText(rt) =>
        sst.flatMap(_.indexOf(rt)) match
          case Some(idx) => ("s", CellValue.Text(idx.toString))
          case None => ("inlineStr", value)

      case CellValue.Number(_) => ("n", value)
      case CellValue.Bool(_) => ("b", value)

      case CellValue.DateTime(dt) =>
        val serial = CellValue.dateTimeToExcelSerial(dt)
        ("n", CellValue.Number(BigDecimal(serial)))

      case CellValue.Formula(_, cachedValue, _) =>
        // Cell type is determined by cached value type.
        // When no cached value exists, omit type attribute (empty string)
        // to let Excel infer the type. Using "str" for formulas without
        // cached values causes Excel to show a corruption warning.
        val cType = cachedValue match
          case Some(CellValue.Number(_)) => "n"
          case Some(CellValue.Bool(_)) => "b"
          case Some(CellValue.Error(_)) => "e"
          case Some(CellValue.Text(_)) => "str"
          case Some(CellValue.DateTime(_)) => "n"
          case _ => "" // No type attr - Excel infers
        (cType, value)

      case CellValue.Error(_) => ("e", value)
      case CellValue.Empty => ("", value)

  /**
   * Emit cell value content.
   */
  private def emitCellValue(
    writer: SaxWriter,
    cellType: String,
    value: CellValue,
    sst: Option[SharedStrings],
    escapeFormulas: Boolean
  ): Unit =
    value match
      case CellValue.Empty => ()

      case CellValue.Text(text) if cellType == "inlineStr" =>
        val escaped = XmlUtil.escapeXstring(text)
        writer.startElement("is")
        writer.startElement("t")
        if needsXmlSpacePreserve(escaped) then writer.writeAttribute("xml:space", "preserve")
        writer.writeCharacters(escaped)
        writer.endElement() // t
        writer.endElement() // is

      case CellValue.Text(text) =>
        // SST reference
        writer.startElement("v")
        writer.writeCharacters(text)
        writer.endElement()

      case CellValue.RichText(rt) =>
        emitRichText(writer, rt)

      case CellValue.Number(num) =>
        writer.startElement("v")
        writer.writeCharacters(XmlUtil.plainNumber(num))
        writer.endElement()

      case CellValue.Bool(b) =>
        writer.startElement("v")
        writer.writeCharacters(if b then "1" else "0")
        writer.endElement()

      case CellValue.Formula(expr, cachedValue, kind) =>
        // GH-430: record attrs via the shared codec; dataTable records carry no formula text.
        kind match
          case _: FormulaKind.OpaqueBinary =>
            () // Only the stored result has an XML representation.
          case _: FormulaKind.DataTable =>
            writer.emptyElement("f", com.tjclp.xl.ooxml.FormulaKindCodec.toAttrs(kind))
          case _ =>
            writer.startElement("f")
            com.tjclp.xl.ooxml.FormulaKindCodec.toAttrs(kind).foreach { case (name, v) =>
              writer.writeAttribute(name, v)
            }
            // GH-456: <f> carries the expression, never the display form's leading '=';
            // GH-556: post-2007 functions carry Excel's _xlfn. storage prefix
            writer.writeCharacters(FormulaStorage.toStored(expr))
            writer.endElement()
        emitCachedValue(writer, cachedValue)

      case CellValue.Error(err) =>
        import com.tjclp.xl.cells.CellError.toExcel
        writer.startElement("v")
        writer.writeCharacters(err.toExcel)
        writer.endElement()

      case CellValue.DateTime(dt) =>
        val serial = CellValue.dateTimeToExcelSerial(dt)
        writer.startElement("v")
        writer.writeCharacters(XmlUtil.plainNumber(serial))
        writer.endElement()

  /**
   * Emit cached value for formula cells.
   */
  private def emitCachedValue(writer: SaxWriter, cachedValue: Option[CellValue]): Unit =
    cachedValue.foreach {
      case CellValue.Number(num) =>
        writer.startElement("v")
        writer.writeCharacters(XmlUtil.plainNumber(num))
        writer.endElement()
      case CellValue.Text(s) =>
        writer.startElement("v")
        writer.writeCharacters(XmlUtil.escapeXstring(s))
        writer.endElement()
      case CellValue.Bool(b) =>
        writer.startElement("v")
        writer.writeCharacters(if b then "1" else "0")
        writer.endElement()
      case CellValue.Error(err) =>
        import com.tjclp.xl.cells.CellError.toExcel
        writer.startElement("v")
        writer.writeCharacters(err.toExcel)
        writer.endElement()
      case CellValue.DateTime(dt) =>
        // GH-378: cached DateTime serializes as the Excel serial (t="n"), like Excel itself
        writer.startElement("v")
        writer.writeCharacters(XmlUtil.plainNumber(CellValue.dateTimeToExcelSerial(dt)))
        writer.endElement()
      case _ => ()
    }

  /**
   * Emit rich text inline string.
   */
  private def emitRichText(writer: SaxWriter, richText: RichText): Unit =
    writer.startElement("is")

    richText.runs.foreach { run =>
      writer.startElement("r")

      // Emit font properties if present
      val preservedRpr = run.rawRPrXml.flatMap { xmlString =>
        XmlSecurity
          .parseSafe(xmlString, "worksheet richtext rPr")
          .toOption
          .map(XmlUtil.richRunNamespaces)
      }

      preservedRpr match
        case Some(elem) =>
          writer.writeElem(elem)
        case None =>
          run.font.foreach(emitFontRPr(writer, _))

      val runText = XmlUtil.escapeXstring(run.text)
      writer.startElement("t")
      if needsXmlSpacePreserve(runText) then writer.writeAttribute("xml:space", "preserve")
      writer.writeCharacters(runText)
      writer.endElement() // t

      writer.endElement() // r
    }

    com.tjclp.xl.ooxml.PhoneticXml.elements(richText).foreach(writer.writeElem)
    writer.endElement() // is

  /**
   * Emit font run properties (rPr) for rich text.
   */
  private def emitFontRPr(writer: SaxWriter, font: com.tjclp.xl.styles.Font): Unit =
    writer.startElement("rPr")

    if font.bold then
      writer.startElement("b")
      writer.endElement()

    if font.italic then
      writer.startElement("i")
      writer.endElement()
    if font.strike then
      writer.startElement("strike")
      writer.endElement()
    if font.script != FontScript.Baseline then
      writer.startElement("vertAlign")
      writer.writeAttribute("val", font.script.token)
      writer.endElement()

    if font.underline != Underline.None then
      writer.startElement("u")
      if font.underline != Underline.Single then
        writer.writeAttribute("val", Underline.token(font.underline))
      writer.endElement()

    font.color.foreach {
      case Color.Rgb(argb) =>
        writer.startElement("color")
        writer.writeAttribute("rgb", f"$argb%08X")
        writer.endElement()
      case Color.Theme(slot, tint) =>
        writer.startElement("color")
        // GH-448: themeSlotToIndex, NOT slot.ordinal — the ThemeSlot enum order swaps the
        // dark/light pairs relative to OOXML theme indices, so ordinal wrote Dark2 as Light2
        writer.writeAttribute(
          "theme",
          com.tjclp.xl.ooxml.style.ColorHelpers.themeSlotToIndex(slot).toString
        )
        com.tjclp.xl.ooxml.style.OoxmlStyles
          .tintToken(tint)
          .foreach(writer.writeAttribute("tint", _))
        writer.endElement()
    }

    writer.startElement("sz")
    writer.writeAttribute("val", font.sizePt.toString)
    writer.endElement()

    // CT_RPrElt spells the font element <rFont>, not the CT_Font <name> (GH-383)
    writer.startElement("rFont")
    writer.writeAttribute("val", font.name)
    writer.endElement()

    writer.endElement() // rPr

  /**
   * Emit merged cells.
   */
  private def emitMergeCells(writer: SaxWriter, sheet: Sheet): Unit =
    val mergedRanges = sheet.mergedRanges
    if mergedRanges.nonEmpty then
      writer.startElement("mergeCells")
      writer.writeAttribute("count", mergedRanges.size.toString)
      mergedRanges.toSeq
        .sortBy(r => (r.start.row.index0, r.start.col.index0))
        .foreach { range =>
          writer.startElement("mergeCell")
          writer.writeAttribute("ref", range.toA1)
          writer.endElement()
        }
      writer.endElement()

  /**
   * Emit legacyDrawing element for comments.
   */
  private def emitLegacyDrawing(writer: SaxWriter, sheet: Sheet, relId: String): Unit =
    if sheet.comments.nonEmpty then
      writer.startElement("legacyDrawing")
      writer.writeAttribute("r:id", relId)
      writer.endElement()

  /**
   * Check if text needs xml:space="preserve" attribute.
   */
  private def needsXmlSpacePreserve(text: String): Boolean =
    XmlUtil.needsXmlSpacePreserve(text)
