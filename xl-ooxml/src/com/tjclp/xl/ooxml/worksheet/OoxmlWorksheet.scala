package com.tjclp.xl.ooxml.worksheet

import scala.xml.*

import com.tjclp.xl.addressing.{ARef, CellRange, Row}
import com.tjclp.xl.ooxml.XmlUtil.{elem, nsRelationships}
import com.tjclp.xl.ooxml.{FormulaKindCodec, SaxSerializable, SaxWriter, SharedStrings, XmlWritable}
import com.tjclp.xl.cells.ArrayMode
import com.tjclp.xl.sheets.Sheet

/**
 * Worksheet for xl/worksheets/sheet#.xml
 *
 * Contains cell data in <sheetData> and preserves all worksheet metadata for surgical modification.
 * Unparsed elements are preserved as raw XML to maintain Excel compatibility.
 *
 * Elements are emitted in OOXML Part 1 schema order (section 18.3.1.99).
 *
 * @param rows
 *   Row data with cells
 * @param mergedRanges
 *   Merged cell ranges
 * @param sheetPr
 *   Sheet properties (pageSetUpPr, outlinePr, tabColor, etc.)
 * @param dimension
 *   Used range reference (e.g., ref="B1:U104")
 * @param sheetViews
 *   View settings (zoom, gridLines, selection, tabSelected, pane, etc.)
 * @param sheetFormatPr
 *   Default row/column sizes and outline levels
 * @param cols
 *   Column definitions (CRITICAL - widths, styles, hidden, outlineLevel, etc.)
 * @param pageMargins
 *   Page margins (left, right, top, bottom, header, footer)
 * @param pageSetup
 *   Page setup (orientation, paperSize, scale, fitToWidth, fitToHeight, etc.)
 * @param headerFooter
 *   Header and footer content
 * @param drawing
 *   Drawing reference for charts (r:id link to drawing.xml)
 * @param legacyDrawing
 *   Legacy VML drawing reference for comments (r:id link to vmlDrawing.vml)
 * @param picture
 *   Background picture reference
 * @param oleObjects
 *   OLE objects
 * @param controls
 *   ActiveX controls
 * @param extLst
 *   Extensions
 * @param otherElements
 *   Any other elements not explicitly handled
 */
case class OoxmlWorksheet(
  rows: Seq[OoxmlRow],
  mergedRanges: Set[CellRange] = Set.empty,
  // Worksheet metadata (emitted in OOXML schema order)
  sheetPr: Option[Elem] = None,
  dimension: Option[Elem] = None,
  sheetViews: Option[Elem] = None,
  sheetFormatPr: Option[Elem] = None,
  cols: Option[Elem] = None,
  conditionalFormatting: Seq[Elem] = Seq.empty,
  // GH-375: the single <dataValidations> container (modeled — emitted between
  // conditionalFormatting and the preserved hyperlinks, its ECMA-376 18.3.1.99 slot)
  dataValidations: Option[Elem] = None,
  printOptions: Option[Elem] = None,
  rowBreaks: Option[Elem] = None,
  colBreaks: Option[Elem] = None,
  customPropertiesWs: Option[Elem] = None,
  // Page layout
  pageMargins: Option[Elem] = None,
  pageSetup: Option[Elem] = None,
  headerFooter: Option[Elem] = None,
  // Drawings and objects
  drawing: Option[Elem] = None,
  legacyDrawing: Option[Elem] = None,
  picture: Option[Elem] = None,
  oleObjects: Option[Elem] = None,
  controls: Option[Elem] = None,
  // Tables
  tableParts: Option[Elem] = None,
  // Extensions
  extLst: Option[Elem] = None,
  otherElements: Seq[Elem] = Seq.empty,
  rootAttributes: MetaData = Null,
  rootScope: NamespaceBinding = defaultWorksheetScope,
  // GH-232: inline CT_Worksheet children (dataValidations, sheetProtection, autoFilter, hyperlinks,
  // etc.) that have no dedicated field above. Keyed by element label; re-emitted in schema order.
  preservedKnown: Map[String, Elem] = Map.empty
) extends XmlWritable,
      SaxSerializable:

  /**
   * Preserved/generated child elements re-emitted into the regenerated worksheet. Used to collect
   * namespace bindings and relationship references (GH-291, GH-895), so emission order is
   * irrelevant; preservedKnown is label-sorted for determinism.
   */
  private[ooxml] def preservedChildElems: Seq[Elem] =
    Seq(
      sheetPr,
      dimension,
      sheetViews,
      sheetFormatPr,
      cols,
      printOptions,
      rowBreaks,
      colBreaks,
      customPropertiesWs,
      pageMargins,
      pageSetup,
      headerFooter,
      drawing,
      legacyDrawing,
      picture,
      oleObjects,
      controls,
      tableParts,
      extLst,
      dataValidations
    ).flatten ++ conditionalFormatting ++
      preservedKnown.toSeq.sortBy(_._1).map(_._2) ++ otherElements

  /**
   * Root scope extended with any namespace binding used by a re-emitted child but missing from the
   * root (GH-291): openpyxl binds xmlns:r locally on `<drawing>`; child scopes are stripped on
   * re-emission, so required bindings are hoisted onto the regenerated root — the standard Excel
   * layout. Shared by both writer backends (toXml and writeSax).
   */
  private def emissionScope: NamespaceBinding =
    val base = Option(rootScope).getOrElse(defaultWorksheetScope)
    val hoisted = hoistUsedBindings(base, preservedChildElems)
    if rows.exists(_.dyDescent.isDefined) then ensureWellKnownPrefix(hoisted, "x14ac")
    else hoisted

  def writeSax(writer: SaxWriter): Unit =
    writer.startDocument()

    val scope = emissionScope
    val rootAttrs = Option(rootAttributes).getOrElse(Null)

    writer.startElement("worksheet")

    // Namespace declarations (deterministic order)
    import com.tjclp.xl.ooxml.SaxSupport.*
    SaxWriter.withAttributes(writer, writer.combinedAttributes(scope, rootAttrs)*) {
      // Emit metadata in OOXML order
      sheetPr.foreach(writer.writeElem)
      dimension.foreach(writer.writeElem)
      sheetViews.foreach(writer.writeElem)
      sheetFormatPr.foreach(writer.writeElem)
      cols.foreach(writer.writeElem) // Column definitions BEFORE sheetData

      // sheetData
      writer.startElement("sheetData")
      rows.sortBy(_.rowIndex).foreach(_.writeSax(writer))
      writer.endElement() // sheetData

      // GH-232: preserved inline elements between sheetData and mergeCells (schema order):
      // sheetCalcPr, sheetProtection, protectedRanges, scenarios, autoFilter, sortState, ...
      preservedAfterSheetData.foreach(l => preservedKnown.get(l).foreach(writer.writeElem))

      // mergeCells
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
        writer.endElement() // mergeCells

      // GH-232: phoneticPr (after mergeCells, before conditionalFormatting)
      preservedAfterMergeCells.foreach(l => preservedKnown.get(l).foreach(writer.writeElem))

      conditionalFormatting.foreach(writer.writeElem)

      // GH-375: dataValidations (modeled), then GH-232: hyperlinks (schema order)
      dataValidations.foreach(writer.writeElem)
      preservedAfterCondFmt.foreach(l => preservedKnown.get(l).foreach(writer.writeElem))

      printOptions.foreach(writer.writeElem)
      pageMargins.foreach(writer.writeElem)
      pageSetup.foreach(writer.writeElem)
      headerFooter.foreach(writer.writeElem)

      rowBreaks.foreach(writer.writeElem)
      colBreaks.foreach(writer.writeElem)
      customPropertiesWs.foreach(writer.writeElem)

      // GH-232: cellWatches, ignoredErrors, smartTags (after customProperties)
      preservedAfterCustomProps.foreach(l => preservedKnown.get(l).foreach(writer.writeElem))

      drawing.foreach(writer.writeElem)
      legacyDrawing.foreach(writer.writeElem)
      // GH-232: legacyDrawingHF (drawingHF, after legacyDrawing)
      preservedAfterLegacyDrawing.foreach(l => preservedKnown.get(l).foreach(writer.writeElem))
      picture.foreach(writer.writeElem)
      oleObjects.foreach(writer.writeElem)
      controls.foreach(writer.writeElem)
      // GH-232: webPublishItems (after controls, before tableParts)
      preservedAfterControls.foreach(l => preservedKnown.get(l).foreach(writer.writeElem))

      tableParts.foreach(writer.writeElem)

      extLst.foreach(writer.writeElem)

      otherElements.foreach(writer.writeElem)
    }

    writer.endElement() // worksheet
    writer.endDocument()
    writer.flush()

  def toXml: Elem =
    val children = Seq.newBuilder[Node]

    // Emit in OOXML Part 1 schema order (section 18.3.1.99) - critical for Excel compatibility
    sheetPr.foreach(e => children += cleanNamespaces(e))
    dimension.foreach(e => children += cleanNamespaces(e))
    sheetViews.foreach(e => children += cleanNamespaces(e))
    sheetFormatPr.foreach(e => children += cleanNamespaces(e))
    cols.foreach(e => children += cleanNamespaces(e)) // Column definitions BEFORE sheetData

    // sheetData (always regenerated with current cell values)
    val sheetDataElem = elem("sheetData")(
      rows.sortBy(_.rowIndex).map(_.toXml)*
    )
    children += sheetDataElem

    // GH-232: preserved inline elements between sheetData and mergeCells (schema order)
    preservedAfterSheetData.foreach(l =>
      preservedKnown.get(l).foreach(e => children += cleanNamespaces(e))
    )

    // mergeCells (regenerated if present)
    if mergedRanges.nonEmpty then
      val mergeCellElems = mergedRanges.toSeq
        .sortBy(r => (r.start.row.index0, r.start.col.index0))
        .map(range => elem("mergeCell", "ref" -> range.toA1)())
      children += elem("mergeCells", "count" -> mergedRanges.size.toString)(mergeCellElems*)

    // GH-232: phoneticPr (after mergeCells, before conditionalFormatting)
    preservedAfterMergeCells.foreach(l =>
      preservedKnown.get(l).foreach(e => children += cleanNamespaces(e))
    )

    // Conditional formatting (multiple allowed)
    conditionalFormatting.foreach(e => children += cleanNamespaces(e))

    // GH-375: dataValidations (modeled), then GH-232: hyperlinks (schema order)
    dataValidations.foreach(e => children += cleanNamespaces(e))
    preservedAfterCondFmt.foreach(l =>
      preservedKnown.get(l).foreach(e => children += cleanNamespaces(e))
    )

    // Page layout (after sheetData/mergeCells)
    printOptions.foreach(e => children += cleanNamespaces(e))
    pageMargins.foreach(e => children += cleanNamespaces(e))
    pageSetup.foreach(e => children += cleanNamespaces(e))
    headerFooter.foreach(e => children += cleanNamespaces(e))

    rowBreaks.foreach(e => children += cleanNamespaces(e))
    colBreaks.foreach(e => children += cleanNamespaces(e))
    customPropertiesWs.foreach(e => children += cleanNamespaces(e))

    // GH-232: cellWatches, ignoredErrors, smartTags (after customProperties)
    preservedAfterCustomProps.foreach(l =>
      preservedKnown.get(l).foreach(e => children += cleanNamespaces(e))
    )

    // Drawings and objects
    drawing.foreach(e => children += cleanNamespaces(e))
    legacyDrawing.foreach(e => children += cleanNamespaces(e))
    // GH-232: legacyDrawingHF (after legacyDrawing)
    preservedAfterLegacyDrawing.foreach(l =>
      preservedKnown.get(l).foreach(e => children += cleanNamespaces(e))
    )
    picture.foreach(e => children += cleanNamespaces(e))
    oleObjects.foreach(e => children += cleanNamespaces(e))
    controls.foreach(e => children += cleanNamespaces(e))
    // GH-232: webPublishItems (after controls, before tableParts)
    preservedAfterControls.foreach(l =>
      preservedKnown.get(l).foreach(e => children += cleanNamespaces(e))
    )

    // Tables
    tableParts.foreach(e => children += cleanNamespaces(e))

    // Extensions
    extLst.foreach(e => children += cleanNamespaces(e))

    // Any other elements
    otherElements.foreach(e => children += cleanNamespaces(e))

    val scope = emissionScope
    val attrs = Option(rootAttributes).getOrElse(Null)

    Elem(null, "worksheet", attrs, scope, minimizeEmpty = false, children.result()*)

object OoxmlWorksheet extends com.tjclp.xl.ooxml.XmlReadable[OoxmlWorksheet]:
  /** Create minimal empty worksheet */
  def empty: OoxmlWorksheet = OoxmlWorksheet(Seq.empty)

  /**
   * Apply the GH-429 autoFilter overlay to the preservedKnown map: `Ranged` replaces/creates the
   * `autoFilter` entry (children verbatim, identity fast-path inside [[mergeAutoFilterElem]]),
   * `Remove` deletes it, `None` passes the map through untouched.
   */
  private def overlaySheetSettings(
    known: Map[String, Elem],
    state: Option[com.tjclp.xl.sheets.AutoFilterState],
    protection: Option[com.tjclp.xl.protection.SheetProtection]
  ): Map[String, Elem] =
    val protectedSheet =
      com.tjclp.xl.ooxml.ProtectionXml.sheetElement(known.get("sheetProtection"), protection)
    val updated = protectedSheet.fold(known.removed("sheetProtection"))(e =>
      known.updated("sheetProtection", e)
    )
    mergeAutoFilterElem(known.get("autoFilter"), state) match
      case Some(e) => updated.updated("autoFilter", e)
      case None => updated.removed("autoFilter")

  /** Parse worksheet from XML (XmlReadable trait compatibility) */
  def fromXml(elem: scala.xml.Elem): Either[String, OoxmlWorksheet] =
    WorksheetReader.fromXml(elem)

  /** Parse worksheet from XML with optional SharedStrings table */
  def fromXmlWithSST(
    elem: scala.xml.Elem,
    sst: Option[SharedStrings]
  ): Either[String, OoxmlWorksheet] =
    WorksheetReader.fromXmlWithSST(elem, sst)

  /** Check that all formula expressions can be represented before creating a worksheet XML view. */
  def fromDomainChecked(
    sheet: Sheet,
    styleRemapping: Map[Int, Int] = Map.empty
  ): com.tjclp.xl.error.XLResult[OoxmlWorksheet] =
    Either.cond(
      !sheet.cells.hasOpaqueBinaryFormulas,
      fromDomain(sheet, styleRemapping),
      com.tjclp.xl.ooxml.XmlFormulaOutput.unsupported
    )

  /** Create an inline-string XML view. An opaque binary formula contributes its stored result. */
  def fromDomain(sheet: Sheet, styleRemapping: Map[Int, Int] = Map.empty): OoxmlWorksheet =
    fromDomainWithSST(sheet, None, styleRemapping, None)

  /**
   * Create worksheet from domain Sheet with optional SST and style remapping.
   *
   * @param sheet
   *   The domain Sheet to serialize
   * @param sst
   *   Optional SharedStrings table for string deduplication
   * @param styleRemapping
   *   Map from sheet-local styleId to workbook-level styleId
   * @param tableParts
   *   Optional tableParts XML element (generated from Sheet.tables)
   * @param escapeFormulas
   *   If true, escape text values starting with =, +, -, @ to prevent formula injection
   * @param condFmt
   *   Conditional-formatting slot (GH-136): `Some(elems)` is the planned emission (clean → source
   *   elements verbatim, dirty/fresh → CfCodec-generated); `None` falls back to the preserved
   *   source elements (legacy direct-caller behavior)
   */
  def fromDomainWithSST(
    sheet: Sheet,
    sst: Option[SharedStrings],
    styleRemapping: Map[Int, Int] = Map.empty,
    tableParts: Option[Elem] = None,
    escapeFormulas: Boolean = false,
    condFmt: Option[Seq[Elem]] = None,
    dataValidations: Option[Option[Elem]] = None,
    cellMetadata: ArrayMode.Dynamic => Option[Int] = FormulaKindCodec.noCellMetadata
  ): OoxmlWorksheet =
    fromDomainWithMetadata(
      sheet,
      sst,
      styleRemapping,
      None,
      tableParts,
      escapeFormulas,
      condFmt = condFmt,
      dataValidations = dataValidations,
      cellMetadata = cellMetadata
    )

  /**
   * Create worksheet from domain Sheet, preserving metadata from original worksheet XML.
   *
   * Used during surgical modification to regenerate sheetData while preserving all worksheet
   * metadata (column widths, view settings, page setup, etc.).
   *
   * @param sheet
   *   The domain Sheet with updated cell values
   * @param sst
   *   Optional SharedStrings table
   * @param styleRemapping
   *   Map from sheet-local styleId to workbook-level styleId
   * @param preservedMetadata
   *   Optional original worksheet to extract metadata from
   * @param tableParts
   *   Optional tableParts XML element (takes priority over preserved metadata)
   * @param escapeFormulas
   *   If true, escape text values starting with =, +, -, @ to prevent formula injection
   * @param drawingRef
   *   Generated `<drawing r:id="..."/>` element for a sheet acquiring its FIRST drawing part
   *   (GH-221); takes priority over any preserved drawing element. None preserves the source
   *   element (the same-path regeneration case).
   * @param condFmt
   *   Conditional-formatting slot (GH-136): exactly one producer per sheet. The unified writer
   *   always passes `Some(elems)` from its cf plan (cf-clean → preserved source elements verbatim,
   *   cf-dirty/fresh → CfCodec-generated; `Some(Seq.empty)` actively clears). `None` falls back to
   *   the preserved elements (legacy direct-caller behavior).
   * @param dataValidations
   *   Data-validation slot (GH-375, the condFmt shape): `Some(container)` is the planned emission
   *   (dv-clean → preserved source element verbatim, dv-dirty/fresh → DataValidationCodec;
   *   `Some(None)` actively clears); `None` falls back to the preserved element (legacy
   *   direct-caller behavior).
   * @param cellMetadata
   *   GH-714: the `cm` index the writer's metadata plan allocated to each dynamic-array variant.
   *   The default allocates none, so a direct caller with no metadata part to point at writes a
   *   dynamic record in its legacy shape rather than with a dangling `cm`.
   */
  def fromDomainWithMetadata(
    sheet: Sheet,
    sst: Option[SharedStrings],
    styleRemapping: Map[Int, Int] = Map.empty,
    preservedMetadata: Option[OoxmlWorksheet] = None,
    tableParts: Option[Elem] = None,
    escapeFormulas: Boolean = false,
    drawingRef: Option[Elem] = None,
    condFmt: Option[Seq[Elem]] = None,
    dataValidations: Option[Option[Elem]] = None,
    legacyDrawingRelId: String = "rId2",
    cellMetadata: ArrayMode.Dynamic => Option[Int] = FormulaKindCodec.noCellMetadata
  ): OoxmlWorksheet =
    val hyperlinks = buildHyperlinksElem(collectHyperlinks(sheet))
      .orElse(preservedMetadata.flatMap(_.preservedKnown.get("hyperlinks")))
    fromDomainWithPlannedHyperlinks(
      sheet,
      sst,
      styleRemapping,
      preservedMetadata,
      tableParts,
      escapeFormulas,
      drawingRef,
      condFmt,
      dataValidations,
      legacyDrawingRelId,
      cellMetadata,
      hyperlinks
    )

  private[ooxml] def fromDomainWithPlannedHyperlinks(
    sheet: Sheet,
    sst: Option[SharedStrings],
    styleRemapping: Map[Int, Int],
    preservedMetadata: Option[OoxmlWorksheet],
    tableParts: Option[Elem],
    escapeFormulas: Boolean,
    drawingRef: Option[Elem],
    condFmt: Option[Seq[Elem]],
    dataValidations: Option[Option[Elem]],
    legacyDrawingRelId: String,
    cellMetadata: ArrayMode.Dynamic => Option[Int],
    hyperlinks: Option[Elem]
  ): OoxmlWorksheet =
    // GH-558: the domain `sheet.rowProperties` is authoritative for every row attribute the reader
    // models (s/customFormat, ht/customHeight, hidden, outlineLevel, collapsed). A structural edit
    // remaps rowProperties, so a source row's copy of those attributes is stale at its ORIGINAL
    // index — re-emitting it there put a moved spacer height / hidden flag on two rows at once.
    // Preserved source rows therefore contribute only their UNMODELLED metadata (spans, thickBot,
    // thickTop, x14ac:dyDescent); the domain props for each index are applied on top, and every
    // index is emitted at most once (a malformed duplicate source record collapses to one).
    val preservedRows: Seq[OoxmlRow] =
      preservedMetadata.toList.flatMap(_.rows).map(_.withoutModelledProps).distinctBy(_.rowIndex)
    val preservedRowAttrs: Map[Int, OoxmlRow] = preservedRows.map(r => r.rowIndex -> r).toMap

    // Group cells by row
    // Optimization: Use TreeMap for auto-sorted grouping (avoids O(n log n) sort after groupBy)
    import scala.collection.immutable.TreeMap
    val cellsByRow = sheet.cells.iterator.toVector
      .groupBy(_.ref.row.index1) // 1-based row index
      .to(TreeMap) // Auto-sorted by key
      .toSeq

    // Create rows with cells (preserving attributes from original)
    val rowsWithCells = cellsByRow.map { case (rowIdx, cells) =>
      val ooxmlCells = cells.map { cell =>
        // Remap sheet-local styleId to workbook-level index
        val globalStyleIdx = cell.styleId.flatMap { localId =>
          // Look up in remapping table, fall back to 0 (default) if not found
          styleRemapping.get(localId.value).orElse(Some(0))
        }

        // Determine cell type and value based on CellValue type and SST availability
        val (cellType, value) = cell.value match
          case com.tjclp.xl.cells.CellValue.Text(s) =>
            // Apply formula injection escaping if enabled
            val safeText = if escapeFormulas then com.tjclp.xl.cells.CellValue.escape(s) else s
            sst.flatMap(_.indexOf(safeText)) match
              case Some(idx) => ("s", com.tjclp.xl.cells.CellValue.Text(idx.toString))
              case None => ("inlineStr", com.tjclp.xl.cells.CellValue.Text(safeText))
          case com.tjclp.xl.cells.CellValue.RichText(rt) =>
            // Check if RichText exists in SST (it can be shared!)
            sst.flatMap(_.indexOf(rt)) match
              case Some(idx) => ("s", com.tjclp.xl.cells.CellValue.Text(idx.toString))
              case None => ("inlineStr", cell.value)
          case com.tjclp.xl.cells.CellValue.Number(_) => ("n", cell.value)
          case com.tjclp.xl.cells.CellValue.Bool(_) => ("b", cell.value)
          case com.tjclp.xl.cells.CellValue.DateTime(dt) =>
            // Convert to Excel serial number
            val serial = com.tjclp.xl.cells.CellValue.dateTimeToExcelSerial(dt)
            ("n", com.tjclp.xl.cells.CellValue.Number(BigDecimal(serial)))
          case com.tjclp.xl.cells.CellValue.Formula(_, cachedValue, _) =>
            // Cell type determined by cached value. When no cached value,
            // omit type attribute (empty string) to let Excel infer.
            // Using "str" for formulas without cached values causes
            // Excel to show a corruption warning.
            val cellType = cachedValue match
              case Some(com.tjclp.xl.cells.CellValue.Number(_)) => "n"
              case Some(com.tjclp.xl.cells.CellValue.Bool(_)) => "b"
              case Some(com.tjclp.xl.cells.CellValue.Error(_)) => "e"
              case Some(com.tjclp.xl.cells.CellValue.Text(_)) => "str"
              case Some(com.tjclp.xl.cells.CellValue.DateTime(_)) => "n"
              case _ => "" // No type attr
            (cellType, cell.value)
          case com.tjclp.xl.cells.CellValue.Error(_) => ("e", cell.value)
          case com.tjclp.xl.cells.CellValue.Empty => ("", cell.value)

        val cm = cell.value match
          case com.tjclp.xl.cells.CellValue.Formula(_, _, kind) =>
            FormulaKindCodec.cellMetadataOf(kind, cellMetadata)
          case _ => None
        OoxmlCell(cell.ref, value, globalStyleIdx, cellType, cm)
      }.toSeq

      // The source record's unmodelled metadata rides along when the row existed in the source
      val baseRow = preservedRowAttrs.get(rowIdx) match
        case Some(source) => source.copy(cells = ooxmlCells)
        case None => OoxmlRow(rowIdx, ooxmlCells)

      // Domain row properties for THIS index (authoritative for the modelled attributes)
      sheet.rowProperties.get(Row.from1(rowIdx)) match
        case Some(domainProps) => applyDomainRowProps(baseRow, domainProps, styleRemapping)
        case None => baseRow
    }

    // Cell-free source rows: unmodelled metadata plus the domain props for THAT index, if any. A
    // row left with neither cells nor attributes — its cells and its properties both moved away —
    // is dropped, so a moved property leaves nothing behind at its old index. Rows that still have
    // (or gained) domain cells are excluded so each index comes from exactly one branch.
    val rowsWithCellsIndices = rowsWithCells.iterator.map(_.rowIndex).toSet
    val preservedRowsWithoutDomainCells = preservedRows
      .filterNot(row => rowsWithCellsIndices.contains(row.rowIndex))
      .map { source =>
        val cellFree = source.copy(cells = Seq.empty)
        sheet.rowProperties
          .get(Row.from1(source.rowIndex))
          .fold(cellFree)(props => applyDomainRowProps(cellFree, props, styleRemapping))
      }
      .filter(_.hasAttributes)

    // Generate empty rows for domain row properties not already represented
    val existingRowIndices =
      rowsWithCellsIndices ++ preservedRowsWithoutDomainCells.iterator.map(_.rowIndex)
    val emptyRowsFromDomain = sheet.rowProperties
      .filterNot { case (row, _) => existingRowIndices.contains(row.index1) }
      .map { case (row, props) =>
        applyDomainRowProps(OoxmlRow(row.index1, Seq.empty), props, styleRemapping)
      }
      .toSeq

    // Combine rows with cells + cell-free preserved/domain rows, then sort by index.
    val allRows =
      (rowsWithCells ++ preservedRowsWithoutDomainCells ++ emptyRowsFromDomain).sortBy(_.rowIndex)

    // Generate legacyDrawing element if sheet has comments but no preserved legacyDrawing. The
    // r:id is the one the writer's sheet-rels plan carries for the VML part (GH-557): "rId2" on a
    // fresh rels part, the appended or kept vmlDrawing rel's id behind preserved rels.
    val legacyDrawingElem =
      if sheet.comments.nonEmpty then
        preservedMetadata.flatMap(_.legacyDrawing).orElse {
          // New comments - generate legacyDrawing reference to VML
          Some(
            Elem(
              prefix = null,
              label = "legacyDrawing",
              attributes = new PrefixedAttribute("r", "id", legacyDrawingRelId, Null),
              scope = NamespaceBinding("r", nsRelationships, TopScope),
              minimizeEmpty = true
            )
          )
        }
      else preservedMetadata.flatMap(_.legacyDrawing)

    // Generate cols from domain properties if not preserved
    val generatedCols = buildColsElement(sheet, styleRemapping)

    // Calculate actual dimension from all rows (recalculate to reflect any new cells)
    val calculatedDimension: Option[Elem] =
      val allCells = allRows.flatMap(_.cells)
      for
        minCol <- allCells.map(_.ref.col.index0).minOption
        maxCol <- allCells.map(_.ref.col.index0).maxOption
        minRow <- allCells.map(_.ref.row.index0).minOption
        maxRow <- allCells.map(_.ref.row.index0).maxOption
      yield
        val startRef = ARef.from0(minCol, minRow)
        val endRef = ARef.from0(maxCol, maxRow)
        elem("dimension", "ref" -> s"${startRef.toA1}:${endRef.toA1}")()

    val hyperlinksMap = hyperlinks.iterator.map(e => "hyperlinks" -> e).toMap

    // If preservedMetadata is provided, use its metadata fields; otherwise use defaults (None)
    // (a generated legacyDrawing/hyperlinks element carries its own r: binding, which emission
    // hoists onto the root when the preserved scope lacks it — GH-291)
    preservedMetadata match
      case Some(preserved) =>
        OoxmlWorksheet(
          allRows, // Use merged rows (with cells + empty rows)
          sheet.mergedRanges,
          // Preserve all metadata from original, but use recalculated dimension.
          // GH-266: fitToWidth/fitToHeight require sheetPr/pageSetUpPr fitToPage="1"
          // GH-358: modeled tabColor overlays the preserved sheetPr
          mergeSheetPrElem(preserved.sheetPr, sheet.pageSetup, sheet.tabColor),
          calculatedDimension.orElse(
            preserved.dimension
          ), // Use calculated dimension, fallback to preserved
          buildSheetViewsElem(preserved.sheetViews, sheet.freezePane, sheet.viewSettings),
          // GH-426: modeled sheet defaults overlay the preserved element (unmodeled attrs ride)
          {
            val (maxRowOutline, maxColOutline) = sheetOutlineMaxes(sheet)
            mergeSheetFormatPrElem(
              preserved.sheetFormatPr,
              sheet.defaultColumnWidth,
              sheet.defaultRowHeight,
              maxRowOutline,
              maxColOutline,
              baseColumnWidth = sheet.baseColumnWidth
            )
          },
          // GH-558: the domain columnProperties is authoritative — the reader models every
          // well-formed <col> (min/max with width/style/hidden/outlineLevel/collapsed), so an empty
          // domain after a structural edit means NO column records, never the stale source <cols>.
          generatedCols,
          condFmt.getOrElse(preserved.conditionalFormatting), // GH-136: planned slot wins
          dataValidations.getOrElse(preserved.dataValidations), // GH-375: planned slot wins
          mergePrintOptionsElem(preserved.printOptions, sheet.pageSetup),
          preserved.rowBreaks,
          preserved.colBreaks,
          preserved.customPropertiesWs,
          // GH-259: overlay modeled print setup on the preserved XML (unmodeled bits survive)
          buildPageMarginsElem(sheet.pageSetup).orElse(preserved.pageMargins),
          mergePageSetupElem(preserved.pageSetup, sheet.pageSetup),
          mergeHeaderFooterElem(preserved.headerFooter, sheet.pageSetup),
          drawingRef.orElse(preserved.drawing), // GH-221: first-drawing wiring wins
          legacyDrawingElem, // Use computed element (preserved or generated)
          preserved.picture,
          preserved.oleObjects,
          preserved.controls,
          // Use parameter if provided; fall back to the preserved element ONLY while the model
          // still has tables — a table dropped by a structural collapse (GH-429) or removeTable
          // must not resurrect a <tableParts> whose part file no longer ships.
          tableParts.orElse(preserved.tableParts.filter(_ => sheet.tables.nonEmpty)),
          com.tjclp.xl.ooxml.SparklineXml.overlay(preserved.extLst, sheet.sparklineGroups),
          preserved.otherElements,
          preserved.rootAttributes,
          preserved.rootScope,
          // GH-232 preserve inline elements + GH-235 model-driven hyperlinks (overrides any raw)
          // + GH-429 autoFilter overlay (Ranged replaces @ref, Remove strips, None passthrough)
          overlaySheetSettings(
            preserved.preservedKnown - "hyperlinks",
            sheet.autoFilter,
            sheet.protection
          ) ++ hyperlinksMap
        )
      case None =>
        // No preserved metadata - create minimal worksheet with cols from domain
        OoxmlWorksheet(
          allRows, // GH-381: include property-only rows (rowProperties without cells)
          sheet.mergedRanges,
          // GH-266: fitToPage flag; GH-358: tabColor
          sheetPr = mergeSheetPrElem(None, sheet.pageSetup, sheet.tabColor),
          dimension = calculatedDimension,
          sheetViews = buildSheetViewsElem(None, sheet.freezePane, sheet.viewSettings),
          // GH-426: a modeled default row height / column width materializes without source XML
          sheetFormatPr = {
            val (maxRowOutline, maxColOutline) = sheetOutlineMaxes(sheet)
            mergeSheetFormatPrElem(
              None,
              sheet.defaultColumnWidth,
              sheet.defaultRowHeight,
              maxRowOutline,
              maxColOutline,
              baseColumnWidth = sheet.baseColumnWidth
            )
          },
          cols = generatedCols,
          conditionalFormatting = condFmt.getOrElse(Seq.empty), // GH-136: fresh workbooks get cf
          dataValidations = dataValidations.flatten, // GH-375: fresh workbooks get validations
          printOptions = mergePrintOptionsElem(None, sheet.pageSetup),
          pageMargins = buildPageMarginsElem(sheet.pageSetup),
          pageSetup = mergePageSetupElem(None, sheet.pageSetup),
          headerFooter = mergeHeaderFooterElem(None, sheet.pageSetup),
          drawing = drawingRef, // GH-221
          legacyDrawing = legacyDrawingElem,
          tableParts = tableParts,
          extLst = com.tjclp.xl.ooxml.SparklineXml.overlay(None, sheet.sparklineGroups),
          // GH-429: a modeled autoFilter materializes even without preserved source XML
          preservedKnown =
            overlaySheetSettings(Map.empty, sheet.autoFilter, sheet.protection) ++ hyperlinksMap
        )
