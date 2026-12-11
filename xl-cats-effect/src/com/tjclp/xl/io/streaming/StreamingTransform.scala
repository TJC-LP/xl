package com.tjclp.xl.io.streaming

import com.tjclp.xl.styles.font.FontScript

import java.io.{ByteArrayInputStream, ByteArrayOutputStream, InputStream, OutputStream}
import org.xml.sax.{Attributes, InputSource, Locator}
import org.xml.sax.ext.Locator2
import org.xml.sax.helpers.DefaultHandler
import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.cells.{CellValue, FormulaKind}
import com.tjclp.xl.ooxml.{
  FormulaKindCodec,
  FormulaStorage,
  SaxWriter,
  StaxSaxWriter,
  XmlSecurity,
  XmlUtil
}
import com.tjclp.xl.sheets.{ColumnProperties, RowProperties, SheetEdits}
import com.tjclp.xl.styles.font.Underline
import scala.collection.mutable

/**
 * SAX→StAX streaming transformer for worksheet modifications.
 *
 * This transformer reads worksheet XML via SAX parser and emits to StAX writer, modifying only
 * cells in the target range. All other content passes through unchanged.
 *
 * Supports:
 *   - Style changes (s="N" attribute)
 *   - Value changes (text, number, boolean, formula)
 *   - Combined style + value changes
 *
 * Memory includes the supplied patches and metadata, their indexes, and the current XML element.
 */
object StreamingTransform:

  /** Patch to apply to a cell during streaming */
  sealed trait CellPatch

  object CellPatch:
    /** Set cell style ID only */
    final case class SetStyle(styleId: Int) extends CellPatch

    /** Set cell value only (preserves existing style) */
    final case class SetValue(value: CellValue, preserveStyle: Boolean = true) extends CellPatch

    /** Set both style and value */
    final case class SetStyleAndValue(styleId: Int, value: CellValue) extends CellPatch

  /**
   * Patch to apply worksheet-level metadata during streaming.
   *
   * These patches modify structural elements outside `<sheetData>`:
   *   - `<cols>` element (before sheetData)
   *   - `<mergeCells>` element (after sheetData)
   *   - Row attributes (ht, customHeight, hidden)
   */
  sealed trait WorksheetPatch

  object WorksheetPatch:
    /** Column definitions to add or replace (widths, hidden, outlineLevel) */
    final case class SetColumns(columns: Map[Column, ColumnProperties]) extends WorksheetPatch

    /** Merged cell ranges to add */
    final case class AddMerges(ranges: Set[CellRange]) extends WorksheetPatch

    /** Merged cell ranges to remove */
    final case class RemoveMerges(ranges: Set[CellRange]) extends WorksheetPatch

    /** Row properties to apply (height, hidden, outlineLevel) */
    final case class SetRowProps(rows: Map[Row, RowProperties]) extends WorksheetPatch

  /**
   * Combined worksheet patches for a single transform operation.
   *
   * @param columns
   *   Column definitions to set (replaces existing if source has `<cols>`)
   * @param addMerges
   *   Merged ranges to add
   * @param removeMerges
   *   Merged ranges to remove
   * @param rowProps
   *   Row properties to apply
   */
  final case class WorksheetMetadata(
    columns: Map[Column, ColumnProperties] = Map.empty,
    addMerges: Set[CellRange] = Set.empty,
    removeMerges: Set[CellRange] = Set.empty,
    rowProps: Map[Row, RowProperties] = Map.empty,
    // GH-738: released dynamic spills; clear only existing cells, with explicit value patches winning.
    clearContents: Vector[CellRange] = Vector.empty
  ):
    def isEmpty: Boolean =
      columns.isEmpty && addMerges.isEmpty && removeMerges.isEmpty && rowProps.isEmpty && clearContents.isEmpty

  /**
   * Analysis of patches to enable early-abort optimization.
   *
   * @param minRow
   *   Minimum 1-based row index in patches
   * @param maxRow
   *   Maximum 1-based row index in patches
   * @param patchCount
   *   Number of cells to patch
   */
  final case class PatchAnalysis(minRow: Int, maxRow: Int, patchCount: Int)

  /** Analyze patches to determine row bounds for early abort optimization. */
  def analyzePatches(patches: Map[ARef, CellPatch]): Option[PatchAnalysis] =
    for
      first <- patches.keysIterator.map(_.row.index1).minOption
      last <- patches.keysIterator.map(_.row.index1).maxOption
    yield PatchAnalysis(first, last, patches.size)

  /**
   * Exception signaling early abort during write transform.
   *
   * Carries the row index where we aborted so the caller can splice from that row.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Null"))
  private[streaming] final class EarlyAbortWrite(val abortedAtRow: Int)
      extends RuntimeException(null, null, false, false)

  /** A contiguous style edit, including empty positions. Keep one remap per source style. */
  private[streaming] final case class RangeStyles(
    range: CellRange,
    remap: Map[Int, Int],
    replacement: Option[Int]
  ):
    val rows: Range = range.rowStart.index1 to range.rowEnd.index1
    val cols: Range = range.colStart.index0 to range.colEnd.index0

    def patch(style: Int): CellPatch =
      CellPatch.SetStyle(replacement.orElse(remap.get(style)).getOrElse(0))

  /** Determine OOXML cell type for a CellValue */
  private[streaming] def cellTypeForValue(value: CellValue): String =
    value match
      case CellValue.Text(_) => "inlineStr"
      case CellValue.Number(_) => "" // Empty = number type
      case CellValue.Bool(_) => "b"
      case CellValue.Formula(_, cachedValue, _) =>
        cachedValue match
          case Some(CellValue.Number(_)) => ""
          case Some(CellValue.Bool(_)) => "b"
          case Some(CellValue.Error(_)) => "e"
          case _ => "str"
      case CellValue.Error(_) => "e"
      case CellValue.DateTime(_) => "" // Stored as number
      case CellValue.RichText(_) => "inlineStr"
      case CellValue.Empty => ""

  /** Write cell content for a CellValue to the given writer */
  private[streaming] def writeCellContent(writer: SaxWriter, value: CellValue): Unit =
    value match
      case CellValue.Empty => ()

      case CellValue.Text(s) =>
        // <is><t>text</t></is> (_xHHHH_-escaped per GH-288)
        val escaped = XmlUtil.escapeXstring(s)
        writer.startElement("is")
        writer.startElement("t")
        if XmlUtil.needsXmlSpacePreserve(escaped) then
          writer.writeAttribute("xml:space", "preserve")
        writer.writeCharacters(escaped)
        writer.endElement() // t
        writer.endElement() // is

      case CellValue.Number(n) =>
        // <v>123</v>
        writer.startElement("v")
        writer.writeCharacters(n.toString)
        writer.endElement()

      case CellValue.Bool(b) =>
        // <v>1</v> or <v>0</v>
        writer.startElement("v")
        writer.writeCharacters(if b then "1" else "0")
        writer.endElement()

      case CellValue.Formula(expr, cachedValue, kind) =>
        // <f>formula</f><v>cached</v>
        // GH-430: record attrs via the shared codec; dataTable records carry no formula text.
        kind match
          case _: FormulaKind.DataTable =>
            writer.emptyElement(
              "f",
              com.tjclp.xl.ooxml.XmlFormulaOutput
                .checkedAttributes(kind)
                .fold(e => throw com.tjclp.xl.error.XLException(e), identity)
            )
          case _ =>
            writer.startElement("f")
            com.tjclp.xl.ooxml.XmlFormulaOutput
              .checkedAttributes(kind)
              .fold(e => throw com.tjclp.xl.error.XLException(e), identity)
              .foreach { case (name, v) =>
                writer.writeAttribute(name, v)
              }
            // GH-456: <f> carries the expression, never the display form's leading '=';
            // GH-556: post-2007 functions carry Excel's _xlfn. storage prefix
            writer.writeCharacters(FormulaStorage.toStored(expr))
            writer.endElement()
        cachedValue.foreach(cv => writeCachedValue(writer, cv))

      case CellValue.Error(err) =>
        import com.tjclp.xl.cells.CellError.toExcel
        writer.startElement("v")
        writer.writeCharacters(err.toExcel)
        writer.endElement()

      case CellValue.DateTime(dt) =>
        val serial = CellValue.dateTimeToExcelSerial(dt)
        writer.startElement("v")
        writer.writeCharacters(serial.toString)
        writer.endElement()

      case CellValue.RichText(rt) =>
        // <is><r>...</r></is>
        writer.startElement("is")
        rt.runs.foreach { run =>
          writer.startElement("r")
          run.font.foreach { font =>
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
            font.color.foreach { color =>
              writer.startElement("color")
              color match
                case com.tjclp.xl.styles.Color.Rgb(argb) =>
                  writer.writeAttribute("rgb", f"$argb%08X")
                case com.tjclp.xl.styles.Color.Theme(slot, tint) =>
                  writer.writeAttribute(
                    "theme",
                    com.tjclp.xl.ooxml.style.ColorHelpers.themeSlotToIndex(slot).toString
                  )
                  writer.writeAttribute("tint", tint.toString)
              writer.endElement()
            }
            writer.startElement("sz")
            writer.writeAttribute("val", font.sizePt.toString)
            writer.endElement()
            writer.startElement("name")
            writer.writeAttribute("val", font.name)
            writer.endElement()
            writer.endElement() // rPr
          }
          val runText = XmlUtil.escapeXstring(run.text)
          writer.startElement("t")
          if XmlUtil.needsXmlSpacePreserve(runText) then
            writer.writeAttribute("xml:space", "preserve")
          writer.writeCharacters(runText)
          writer.endElement() // t
          writer.endElement() // r
        }
        writer.endElement() // is

  /** Write cached formula value to the given writer */
  private[streaming] def writeCachedValue(writer: SaxWriter, value: CellValue): Unit =
    value match
      case CellValue.Number(n) =>
        writer.startElement("v")
        writer.writeCharacters(n.toString)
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
      case _ => ()

  /**
   * Transform worksheet XML, applying patches to target cells.
   *
   * Streams input→output in bounded buffers, modifying only cells in the patches map.
   *
   * @param input
   *   Source worksheet XML stream
   * @param output
   *   Target worksheet XML stream
   * @param patches
   *   Map of cell references to patches to apply
   */
  def transformWorksheet(
    input: InputStream,
    output: OutputStream,
    patches: Map[ARef, CellPatch]
  ): Unit =
    transformWorksheetWithMetadata(input, output, patches, WorksheetMetadata())

  /**
   * Transform worksheet XML, applying cell patches and worksheet metadata.
   *
   * Streams input→output in bounded buffers, modifying:
   *   - Cell values and styles (from patches map)
   *   - Column definitions (injected before sheetData)
   *   - Merged cell ranges (injected after sheetData)
   *   - Row properties (applied to row elements)
   *
   * @param input
   *   Source worksheet XML stream
   * @param output
   *   Target worksheet XML stream
   * @param patches
   *   Map of cell references to patches to apply
   * @param worksheetMetadata
   *   Worksheet-level metadata (cols, merges, row props)
   */
  def transformWorksheetWithMetadata(
    input: InputStream,
    output: OutputStream,
    patches: Map[ARef, CellPatch],
    worksheetMetadata: WorksheetMetadata
  ): Unit =
    transformRows(input, output, patches, worksheetMetadata, None, None, splice = false)
    ()

  /** SAX owns the parse and chooses the cut. Only the ZIP path requests raw tail copying. */
  private[streaming] def transformRows(
    input: InputStream,
    output: OutputStream,
    patches: Map[ARef, CellPatch],
    metadata: WorksheetMetadata,
    styles: Option[RangeStyles],
    abortAfter: Option[Int],
    splice: Boolean
  ): Option[Int] =
    val writer = StaxSaxWriter.create(output)
    // GH-350: strip the benign prolog before tracking read-ahead. All row bytes are unchanged.
    val source = XmlSecurity.stripLeadingDoctypeStream(input)
    val probe = Option.when(splice && abortAfter.isDefined)(new WorksheetSpliceInput(source))
    val handler = new TransformHandler(writer, patches, metadata, styles, abortAfter, probe)
    val parser = XmlSecurity.secureSaxParserFactory().newSAXParser()
    try
      parser.parse(InputSource(probe.getOrElse(source)), handler)
      writer.flush()
      None
    catch
      case e: EarlyAbortWrite =>
        writer.flush()
        probe.foreach(_.writeSuffix(output))
        Some(e.abortedAtRow)

  /**
   * Result of early-abort transform operation.
   *
   * @param outputBytes
   *   Transformed XML bytes (partial if early abort, ends with unclosed sheetData)
   * @param aborted
   *   True if parsing was aborted early
   * @param abortedAtRow
   *   1-based row index where we aborted (0 if not aborted) - first row NOT included in output
   */
  final case class EarlyAbortResult(
    outputBytes: Array[Byte],
    aborted: Boolean,
    abortedAtRow: Int
  )

  /**
   * Transform worksheet XML with early-abort optimization.
   *
   * This byte-array API returns the transformed prefix ending immediately before the first row past
   * the last target. The ZIP path uses the same handler with stream inputs and outputs.
   *
   * @param entryBytes
   *   Source worksheet XML as byte array
   * @param patches
   *   Map of cell references to patches to apply
   * @return
   *   EarlyAbortResult with transformed bytes and abort status
   */
  def transformWorksheetWithEarlyAbort(
    entryBytes: Array[Byte],
    patches: Map[ARef, CellPatch]
  ): EarlyAbortResult =
    analyzePatches(patches) match
      case None =>
        // No patches - just return original
        EarlyAbortResult(entryBytes, aborted = false, abortedAtRow = 0)

      case Some(analysis) =>
        val baos = new ByteArrayOutputStream()
        val row = transformRows(
          new ByteArrayInputStream(entryBytes),
          baos,
          patches,
          WorksheetMetadata(),
          None,
          Some(analysis.maxRow),
          splice = false
        )
        EarlyAbortResult(baos.toByteArray, row.isDefined, row.getOrElse(0))

  /**
   * Pre-scan worksheet to collect existing style IDs for cells in range.
   *
   * Used for merge mode: need existing styles to merge with new style.
   *
   * @param input
   *   Source worksheet XML stream
   * @param range
   *   Cell references to scan for
   * @return
   *   Map of cell references to their existing style IDs (0 if none)
   */
  def scanExistingStyles(
    input: InputStream,
    range: Set[ARef]
  ): Map[ARef, Int] =
    val result = mutable.Map[ARef, Int]()
    scanStyles(input) { (ref, style) =>
      if range.contains(ref) then result(ref) = style
    }
    result.toMap

  /** A style pass needs just the distinct xf IDs, including 0 if the range contains gaps. */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private[streaming] def scanStyleIds(input: InputStream, range: CellRange): Vector[Int] =
    val ids = mutable.Set.empty[Int]
    var count = 0L
    scanStyles(input) { (ref, style) =>
      if range.contains(ref) then
        ids += style
        // A duplicate cell must not hide a missing position later in the range.
        val row = ref.row.index0 - range.rowStart.index0
        val col = ref.col.index0 - range.colStart.index0
        if row.toLong * range.width + col == count then count += 1
    }
    // The default for implicit cells is appended after all styles found in the file.
    val ordered = ids.toVector.sorted
    if count < range.cellCount && !ids.contains(0) then ordered :+ 0 else ordered

  private def scanStyles(input: InputStream)(visit: (ARef, Int) => Unit): Unit =
    val parser = XmlSecurity.secureSaxParserFactory().newSAXParser()
    try
      parser.parse(
        InputSource(XmlSecurity.stripLeadingDoctypeStream(input)),
        new StyleScanHandler(visit)
      )
    finally scala.util.Try(input.close())

  /**
   * GH-935 review 2: what a streamed merge must know about a worksheet, from one SAX pass: the
   * cells inside `ranges` that hold content, every array-formula and data-table range (`<f
   * t="array" ref>`, `<f t="dataTable" ref>`, legacy or dynamic), and every hyperlink range.
   */
  final case class MergeContext(
    filled: Set[ARef],
    arrays: Vector[CellRange],
    links: Vector[CellRange]
  )

  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  def scanMergeContext(input: InputStream, ranges: Vector[CellRange]): MergeContext =
    val filled = mutable.Set[ARef]()
    val arrays = Vector.newBuilder[CellRange]
    val links = Vector.newBuilder[CellRange]
    val handler = new DefaultHandler:
      private var current: Option[ARef] = None
      override def startElement(
        uri: String,
        localName: String,
        qName: String,
        attributes: Attributes
      ): Unit =
        localName match
          case "c" =>
            current = Option(attributes.getValue("r"))
              .flatMap(r => ARef.parse(r).toOption)
              .filter(ref => ranges.exists(_.contains(ref)))
          case "f" =>
            current.foreach(filled += _)
            val t = Option(attributes.getValue("t"))
            if t.contains("array") || t.contains("dataTable") then
              Option(attributes.getValue("ref")).flatMap(r => CellRange.parse(r).toOption).foreach {
                arrays += _
              }
          case "v" | "is" => current.foreach(filled += _)
          case "hyperlink" =>
            Option(attributes.getValue("ref")).flatMap(r => CellRange.parse(r).toOption).foreach {
              links += _
            }
          case _ => ()
      override def endElement(uri: String, localName: String, qName: String): Unit =
        if localName == "c" then current = None
    val parser = XmlSecurity.secureSaxParserFactory().newSAXParser()
    try parser.parse(InputSource(XmlSecurity.stripLeadingDoctypeStream(input)), handler)
    finally scala.util.Try(input.close())
    MergeContext(filled.toSet, arrays.result(), links.result())

  /** GH-935 review: the `<mergeCell ref>` ranges of a worksheet, read in one SAX pass. */
  def scanMergedRanges(input: InputStream): Set[CellRange] =
    val result = mutable.Set[CellRange]()
    val handler = new DefaultHandler:
      override def startElement(
        uri: String,
        localName: String,
        qName: String,
        attributes: Attributes
      ): Unit =
        if localName == "mergeCell" then
          Option(attributes.getValue("ref")).flatMap(r => CellRange.parse(r).toOption).foreach {
            result += _
          }
    val parser = XmlSecurity.secureSaxParserFactory().newSAXParser()
    try parser.parse(InputSource(XmlSecurity.stripLeadingDoctypeStream(input)), handler)
    finally scala.util.Try(input.close())
    result.toSet

  /**
   * SAX handler that transforms worksheet XML via StAX writer.
   *
   * For cells in patches map:
   *   - Style patches: modify s="N" attribute, pass through content
   *   - Value patches: replace cell content entirely
   *   - StyleAndValue patches: modify both
   */
  @SuppressWarnings(
    Array(
      "org.wartremover.warts.Var",
      "org.wartremover.warts.While",
      "org.wartremover.warts.Return"
    )
  )
  private class TransformHandler(
    writer: SaxWriter,
    patches: Map[ARef, CellPatch],
    worksheetMetadata: WorksheetMetadata,
    styles: Option[RangeStyles],
    abortAfter: Option[Int],
    probe: Option[WorksheetSpliceInput]
  ) extends DefaultHandler:

    private var currentPatch: Option[CellPatch] = None
    private val pendingCharacters = new StringBuilder
    private var depth = 0
    private var cellDepth = 0 // Depth when we entered a patched cell
    private var skipContent = false // Skip content for value-patched cells
    private var contentWritten = false // Have we written replacement content?

    private val patchesByRow: Map[Int, Vector[Int]] =
      patches.keysIterator.toVector
        .groupMap(_.row.index1)(_.col.index0)
        .view
        .mapValues(_.sorted)
        .toMap
    private val sortedPatchRows: IndexedSeq[Int] =
      styles.fold[IndexedSeq[Int]](patchesByRow.keys.toVector.sorted)(_.rows)
    private def patchColumns(row: Int): IndexedSeq[Int] =
      styles match
        case Some(plan) if plan.rows.contains(row) => plan.cols
        case Some(_) => Vector.empty
        case None => patchesByRow.getOrElse(row, Vector.empty)
    private def missingPatch(ref: ARef): Option[CellPatch] =
      styles match
        case Some(plan) => Some(plan.patch(0))
        case None => patches.get(ref)
    private var nextPatchRowPos = 0

    private var inSheetData = false
    private var inRow = false
    private var currentRowIndex = 0
    private var lastSourceRowIndex = 0
    private var currentRowPatchCols: IndexedSeq[Int] = Vector.empty
    private var nextPatchColPos = 0

    // Track namespaces for proper emission
    private val pendingNamespaces = mutable.ListBuffer[(String, String)]()

    // Worksheet metadata state
    private val hasColumnsToInject = worksheetMetadata.columns.nonEmpty
    private val hasMergesToInject =
      worksheetMetadata.addMerges.nonEmpty || worksheetMetadata.removeMerges.nonEmpty
    // GH-1004: the source's <sheetFormatPr> defaults (it precedes <cols>), for unsized <col>s
    private var sourceDefaultColWidth: Option[Double] = None
    private var sourceBaseColWidth: Option[Int] = None
    private var inOriginalCols = false
    private var inMergeCells = false
    private var locator: Option[Locator2] = None
    private var tryAbort = abortAfter.isDefined
    override def setDocumentLocator(location: Locator): Unit =
      location match
        case l: Locator2 => locator = Some(l)
        case _ => ()

    private def canSplice(row: Int): Boolean =
      probe.forall { p =>
        // The generated prefix is UTF-8. Other encodings require a full transcode.
        locator.flatMap(l => Option(l.getEncoding)).exists(_.equalsIgnoreCase("UTF-8")) &&
        p.atRow(row)
      }

    override def startDocument(): Unit =
      writer.startDocument()

    override def endDocument(): Unit =
      writer.endDocument()
      writer.flush()

    override def startPrefixMapping(prefix: String, uri: String): Unit =
      pendingNamespaces += ((prefix, uri))

    override def startElement(
      uri: String,
      localName: String,
      qName: String,
      attributes: Attributes
    ): Unit =
      if tryAbort then probe.foreach(_.nextElement())
      flushCharacters()
      depth += 1

      // The caller supplies the final merge set, emitted at the end of sheetData.
      // Drop declarations belonging to skipped elements instead of accumulating them
      // and leaking them into the next element that is actually written.
      if (skipContent && depth > cellDepth) || inOriginalCols || inMergeCells then
        pendingNamespaces.clear()
        return

      if localName == "sheetFormatPr" then
        sourceDefaultColWidth =
          Option(attributes.getValue("defaultColWidth")).flatMap(_.toDoubleOption)
        sourceBaseColWidth = Option(attributes.getValue("baseColWidth")).flatMap(_.toIntOption)

      localName match
        case "cols" =>
          if hasColumnsToInject then
            // Skip original cols - we'll inject our own before sheetData
            inOriginalCols = true
            pendingNamespaces.clear()
          else
            // Pass through original cols
            if uri.nonEmpty then writer.startElement(qName, uri) else writer.startElement(qName)
            emitPendingNamespaces()
            for i <- 0 until attributes.getLength do
              writer.writeAttribute(attributes.getQName(i), attributes.getValue(i))

        case "sheetData" =>
          // Inject cols before sheetData if we have columns to inject
          if hasColumnsToInject then writeColsElement(worksheetMetadata.columns)

          inSheetData = true
          if uri.nonEmpty then writer.startElement(qName, uri) else writer.startElement(qName)
          emitPendingNamespaces()
          for i <- 0 until attributes.getLength do
            writer.writeAttribute(attributes.getQName(i), attributes.getValue(i))

        case "row" =>
          val rowIndex = parseRowIndex(attributes)
          lastSourceRowIndex = rowIndex
          if inSheetData then
            emitMissingRowsBefore(rowIndex)
            if tryAbort && abortAfter.exists(rowIndex > _) then
              tryAbort = false
              if canSplice(rowIndex) then throw new EarlyAbortWrite(rowIndex)
            currentRowIndex = rowIndex
            currentRowPatchCols = patchColumns(rowIndex)
            nextPatchColPos = 0
            inRow = true
            if nextPatchRowPos < sortedPatchRows.size &&
              sortedPatchRows(nextPatchRowPos) == rowIndex
            then nextPatchRowPos += 1

          if uri.nonEmpty then writer.startElement(qName, uri) else writer.startElement(qName)
          emitPendingNamespaces()

          // Apply row properties if we have them
          val rowProps = worksheetMetadata.rowProps.get(Row.from1(rowIndex))
          writeRowAttributes(attributes, rowProps)

        case "mergeCells" =>
          if hasMergesToInject then
            // Skip original mergeCells - we'll rebuild it after sheetData
            inMergeCells = true
            pendingNamespaces.clear()
          else
            // Pass through original mergeCells
            if uri.nonEmpty then writer.startElement(qName, uri) else writer.startElement(qName)
            emitPendingNamespaces()
            for i <- 0 until attributes.getLength do
              writer.writeAttribute(attributes.getQName(i), attributes.getValue(i))

        case "c" =>
          // Cell element - check if we need to patch it
          val cellRef = Option(attributes.getValue("r"))
          val parsedRef = cellRef.flatMap(ref => ARef.parse(ref).toOption)
          parsedRef.foreach { ref =>
            if inRow && currentRowPatchCols.nonEmpty then
              emitMissingCellsBefore(ref.col.index0)
              consumeCurrentCellIfPatched(ref.col.index0)
          }

          // Parse cell reference and check for patch
          val patch = parsedRef.flatMap { ref =>
            val explicit = styles match
              case Some(plan) if plan.range.contains(ref) =>
                Some(
                  plan.patch(Option(attributes.getValue("s")).flatMap(_.toIntOption).getOrElse(0))
                )
              case _ => patches.get(ref)
            if worksheetMetadata.clearContents.exists(_.contains(ref)) then
              explicit match
                case Some(CellPatch.SetStyle(id)) =>
                  Some(CellPatch.SetStyleAndValue(id, CellValue.Empty))
                case None => Some(CellPatch.SetValue(CellValue.Empty))
                case valuePatch => valuePatch
            else explicit
          }
          currentPatch = patch
          cellDepth = depth
          contentWritten = false

          // Determine if we need to skip original content (for value patches)
          skipContent = patch match
            case Some(_: CellPatch.SetValue) => true
            case Some(_: CellPatch.SetStyleAndValue) => true
            case _ => false

          // Start element with potentially modified attributes
          if uri.nonEmpty then writer.startElement(qName, uri) else writer.startElement(qName)

          // Emit pending namespace declarations
          emitPendingNamespaces()

          // Determine new cell type and style for value patches
          val (newType, newStyle) = patch match
            case Some(CellPatch.SetValue(value, preserveStyle)) =>
              val t = cellTypeForValue(value)
              val s =
                if preserveStyle then Option(attributes.getValue("s")).flatMap(_.toIntOption)
                else None
              (Some(t), s)
            case Some(CellPatch.SetStyleAndValue(styleId, value)) =>
              (Some(cellTypeForValue(value)), Some(styleId))
            case Some(CellPatch.SetStyle(styleId)) =>
              (None, Some(styleId))
            case None =>
              (None, None)

          // Write attributes
          var hasStyle = false
          var hasType = false
          for i <- 0 until attributes.getLength do
            val attrQName = attributes.getQName(i)
            val attrValue = attributes.getValue(i)

            if attrQName == "s" then
              hasStyle = true
              newStyle match
                case Some(sid) => writer.writeAttribute("s", sid.toString)
                case None => writer.writeAttribute(attrQName, attrValue)
            else if attrQName == "t" then
              hasType = true
              newType match
                case Some(t) if t.nonEmpty => writer.writeAttribute("t", t)
                case Some(_) => () // Empty type = number, don't write
                case None => writer.writeAttribute(attrQName, attrValue)
            else if skipContent && (attrQName == "cm" || attrQName == "vm") then
              // GH-714: cell/value metadata describe the content a value patch replaces — a
              // dynamic-array marker or a rich value (image in cell). Left on the new value, `cm`
              // turns a plain formula into a phantom dynamic array; a stream write never authors
              // either.
              ()
            else writer.writeAttribute(attrQName, attrValue)

          // Add missing attributes if needed
          newStyle.foreach { sid =>
            if !hasStyle && sid > 0 then writer.writeAttribute("s", sid.toString)
          }
          newType.foreach { t =>
            if !hasType && t.nonEmpty then writer.writeAttribute("t", t)
          }

        case _ =>
          // Other elements - pass through unchanged
          if uri.nonEmpty then writer.startElement(qName, uri) else writer.startElement(qName)
          emitPendingNamespaces()

          // Write all attributes unchanged
          for i <- 0 until attributes.getLength do
            writer.writeAttribute(attributes.getQName(i), attributes.getValue(i))

    override def endElement(uri: String, localName: String, qName: String): Unit =
      // If we're skipping content inside a value-patched cell
      if skipContent && depth > cellDepth then
        depth -= 1
        return

      // Skip original cols we're replacing
      if inOriginalCols then
        if localName == "cols" then inOriginalCols = false
        depth -= 1
        return

      // Skip original mergeCells we're rebuilding
      if inMergeCells then
        if localName == "mergeCells" then inMergeCells = false
        depth -= 1
        return

      flushCharacters()

      // For value-patched cells, write replacement content before closing
      if localName == "c" && skipContent && !contentWritten then
        currentPatch match
          case Some(CellPatch.SetValue(value, _)) =>
            writeCellContent(value)
            contentWritten = true
          case Some(CellPatch.SetStyleAndValue(_, value)) =>
            writeCellContent(value)
            contentWritten = true
          case _ => ()

      if localName == "row" && inSheetData then emitRemainingCells()
      if localName == "sheetData" then
        emitRemainingRows()
        // Inject mergeCells after sheetData if we have merges
        if hasMergesToInject then
          val finalMerges = worksheetMetadata.addMerges --
            worksheetMetadata.removeMerges
          if finalMerges.nonEmpty then
            // Close sheetData first, then emit mergeCells
            writer.endElement()
            depth -= 1
            inSheetData = false
            writeMergeCellsElement(finalMerges)
            return // Don't close again below

      writer.endElement()
      depth -= 1

      if localName == "c" then
        currentPatch = None
        skipContent = false
        cellDepth = 0
      if localName == "row" then
        inRow = false
        currentRowIndex = 0
        currentRowPatchCols = Vector.empty
        nextPatchColPos = 0
      if localName == "sheetData" then inSheetData = false

    override def characters(ch: Array[Char], start: Int, length: Int): Unit =
      // Skip content for value-patched cells, cols we're replacing, or mergeCells we're rebuilding
      if skipContent && depth > cellDepth then return
      if inOriginalCols then return
      if inMergeCells then return
      appendCharacters(ch, start, length)

    override def ignorableWhitespace(ch: Array[Char], start: Int, length: Int): Unit =
      if skipContent && depth > cellDepth then return
      if inOriginalCols then return
      if inMergeCells then return
      appendCharacters(ch, start, length)

    private def appendCharacters(ch: Array[Char], start: Int, length: Int): Unit =
      pendingCharacters.appendAll(ch, start, length)
      // XML allows long runs of whitespace and text. Bound the UTF-8 encoder's
      // scratch space without separating a surrogate pair split over SAX callbacks.
      val size = pendingCharacters.length
      if size >= 8192 && !Character.isHighSurrogate(pendingCharacters.charAt(size - 1)) then
        flushCharacters()

    private def emitPendingNamespaces(): Unit =
      pendingNamespaces.foreach { case (prefix, nsUri) =>
        if prefix.isEmpty then writer.writeAttribute("xmlns", nsUri)
        else writer.writeAttribute(s"xmlns:$prefix", nsUri)
      }
      pendingNamespaces.clear()

    private def flushCharacters(): Unit =
      if pendingCharacters.nonEmpty then
        // Skip flushing if we're inside a value-patched cell's content
        if !(skipContent && depth > cellDepth) then
          writer.writeCharacters(pendingCharacters.toString)
        pendingCharacters.clear()

    private def parseRowIndex(attributes: Attributes): Int =
      Option(attributes.getValue("r")).flatMap(_.toIntOption).getOrElse(lastSourceRowIndex + 1)

    private def emitMissingRowsBefore(targetRow: Int): Unit =
      while nextPatchRowPos < sortedPatchRows.size && sortedPatchRows(nextPatchRowPos) < targetRow
      do
        val rowIndex = sortedPatchRows(nextPatchRowPos)
        writePatchedRow(rowIndex)
        nextPatchRowPos += 1

    private def emitRemainingRows(): Unit =
      while nextPatchRowPos < sortedPatchRows.size do
        val rowIndex = sortedPatchRows(nextPatchRowPos)
        writePatchedRow(rowIndex)
        nextPatchRowPos += 1

    private def emitMissingCellsBefore(targetCol: Int): Unit =
      while nextPatchColPos < currentRowPatchCols.size &&
        currentRowPatchCols(nextPatchColPos) < targetCol
      do
        val colIndex = currentRowPatchCols(nextPatchColPos)
        val ref = ARef.from1(colIndex + 1, currentRowIndex)
        missingPatch(ref).foreach { patch =>
          writePatchedCell(ref, patch)
        }
        nextPatchColPos += 1

    private def emitRemainingCells(): Unit =
      while nextPatchColPos < currentRowPatchCols.size do
        val colIndex = currentRowPatchCols(nextPatchColPos)
        val ref = ARef.from1(colIndex + 1, currentRowIndex)
        missingPatch(ref).foreach { patch =>
          writePatchedCell(ref, patch)
        }
        nextPatchColPos += 1

    private def consumeCurrentCellIfPatched(colIndex: Int): Unit =
      if nextPatchColPos < currentRowPatchCols.size &&
        currentRowPatchCols(nextPatchColPos) == colIndex
      then nextPatchColPos += 1

    private def writePatchedRow(rowIndex: Int): Unit =
      val cols = patchColumns(rowIndex)
      if cols.nonEmpty then
        writer.startElement("row")
        writer.writeAttribute("r", rowIndex.toString)
        cols.foreach { colIndex =>
          val ref = ARef.from1(colIndex + 1, rowIndex)
          missingPatch(ref).foreach(patch => writePatchedCell(ref, patch))
        }
        writer.endElement()

    private def writePatchedCell(ref: ARef, patch: CellPatch): Unit =
      writer.startElement("c")
      writer.writeAttribute("r", ref.toA1)
      val (newType, newStyle) = patch match
        case CellPatch.SetValue(value, _) =>
          (Some(cellTypeForValue(value)), None)
        case CellPatch.SetStyle(styleId) =>
          (None, Some(styleId))
        case CellPatch.SetStyleAndValue(styleId, value) =>
          (Some(cellTypeForValue(value)), Some(styleId))
      newStyle.foreach { sid =>
        if sid > 0 then writer.writeAttribute("s", sid.toString)
      }
      newType.foreach { t =>
        if t.nonEmpty then writer.writeAttribute("t", t)
      }
      patch match
        case CellPatch.SetValue(value, _) => writeCellContent(value)
        case CellPatch.SetStyleAndValue(_, value) => writeCellContent(value)
        case _ => ()
      writer.endElement()

    // Delegate to companion object shared utility functions
    private def cellTypeForValue(value: CellValue): String =
      StreamingTransform.cellTypeForValue(value)

    private def writeCellContent(value: CellValue): Unit =
      StreamingTransform.writeCellContent(writer, value)

    /**
     * Write `<cols>` element with column definitions.
     *
     * Groups consecutive columns with identical properties to minimize XML size. Per OOXML Part 1
     * section 18.3.1.17, columns with same width/style/hidden can be collapsed.
     */
    private def writeColsElement(columns: Map[Column, ColumnProperties]): Unit =
      if columns.isEmpty then return

      writer.startElement("cols")

      // Sort columns by 1-based index and group consecutive identical ones
      val sortedCols = columns.toSeq.sortBy(_._1.index1)
      val groups = groupConsecutiveColumns(sortedCols)

      // GH-1004: Excel opens a <col> without width at width 0 (hidden), so an unsized one gets
      // the width an unsized column already has, without customWidth
      val unsizedWidth =
        SheetEdits.unsizedColumnFileWidth(sourceDefaultColWidth, sourceBaseColWidth)
      groups.foreach { case (minCol, maxCol, props) =>
        writer.startElement("col")
        writer.writeAttribute("min", minCol.toString)
        writer.writeAttribute("max", maxCol.toString)
        props.width match
          case Some(width) =>
            writer.writeAttribute("width", width.toString)
            if props.customWidth then writer.writeAttribute("customWidth", "1")
          case None => writer.writeAttribute("width", unsizedWidth.toString)
        if props.hidden then writer.writeAttribute("hidden", "1")
        props.styleId.foreach { sid =>
          writer.writeAttribute("style", sid.toString)
        }
        props.outlineLevel.filter(_ > 0).foreach { lvl =>
          writer.writeAttribute("outlineLevel", lvl.toString)
        }
        if props.collapsed then writer.writeAttribute("collapsed", "1")
        writer.endElement() // col
      }

      writer.endElement() // cols

    /**
     * Group consecutive columns with identical properties.
     *
     * @return
     *   Sequence of (minCol1, maxCol1, props) tuples
     */
    @SuppressWarnings(
      Array(
        "org.wartremover.warts.Var",
        "org.wartremover.warts.While",
        "org.wartremover.warts.IterableOps"
      )
    )
    private def groupConsecutiveColumns(
      sortedCols: Seq[(Column, ColumnProperties)]
    ): Seq[(Int, Int, ColumnProperties)] =
      if sortedCols.isEmpty then return Seq.empty

      val result = mutable.ListBuffer[(Int, Int, ColumnProperties)]()
      var groupStart = sortedCols.head._1.index1
      var groupEnd = groupStart
      var groupProps = sortedCols.head._2

      sortedCols.tail.foreach { case (col, props) =>
        val colIdx = col.index1
        if colIdx == groupEnd + 1 && props == groupProps then
          // Extend current group
          groupEnd = colIdx
        else
          // Close current group, start new one
          result += ((groupStart, groupEnd, groupProps))
          groupStart = colIdx
          groupEnd = colIdx
          groupProps = props
      }
      // Close final group
      result += ((groupStart, groupEnd, groupProps))
      result.toSeq

    /**
     * Write row attributes, merging with row properties if present.
     */
    private def writeRowAttributes(
      attributes: Attributes,
      rowProps: Option[RowProperties]
    ): Unit =
      rowProps match
        case None =>
          // No row props - pass through all attributes unchanged
          for i <- 0 until attributes.getLength do
            writer.writeAttribute(attributes.getQName(i), attributes.getValue(i))

        case Some(props) =>
          // Merge row props with existing attributes
          var hasHt = false
          var hasHidden = false
          var hasOutlineLevel = false

          for i <- 0 until attributes.getLength do
            val attrName = attributes.getQName(i)
            attrName match
              case "ht" =>
                hasHt = true
                // Use our height if specified, else original
                val height =
                  props.height.getOrElse(attributes.getValue(i).toDoubleOption.getOrElse(15.0))
                writer.writeAttribute("ht", height.toString)
                writer.writeAttribute("customHeight", "1")
              case "customHeight" =>
                () // Skip - we'll set it with ht
              case "hidden" =>
                hasHidden = true
                if props.hidden then writer.writeAttribute("hidden", "1")
              case "outlineLevel" =>
                hasOutlineLevel = true
                val level =
                  props.outlineLevel.getOrElse(attributes.getValue(i).toIntOption.getOrElse(0))
                if level > 0 then writer.writeAttribute("outlineLevel", level.toString)
              case _ =>
                writer.writeAttribute(attrName, attributes.getValue(i))

          // Add missing attributes from props
          props.height.foreach { ht =>
            if !hasHt then
              writer.writeAttribute("ht", ht.toString)
              writer.writeAttribute("customHeight", "1")
          }
          if props.hidden && !hasHidden then writer.writeAttribute("hidden", "1")
          props.outlineLevel.filter(_ > 0).foreach { lvl =>
            if !hasOutlineLevel then writer.writeAttribute("outlineLevel", lvl.toString)
          }

    /**
     * Write `<mergeCells>` element with merged ranges.
     */
    private def writeMergeCellsElement(merges: Set[CellRange]): Unit =
      if merges.isEmpty then return

      // Sort by (minRow, minCol) for deterministic output
      val sortedMerges = merges.toSeq.sortBy(r => (r.start.row.index1, r.start.col.index1))

      writer.startElement("mergeCells")
      writer.writeAttribute("count", sortedMerges.size.toString)

      sortedMerges.foreach { range =>
        writer.startElement("mergeCell")
        writer.writeAttribute("ref", range.toA1)
        writer.endElement()
      }

      writer.endElement() // mergeCells

  /**
   * SAX handler for scanning existing style IDs in a worksheet.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private class StyleScanHandler(
    visit: (ARef, Int) => Unit
  ) extends DefaultHandler:

    override def startElement(
      uri: String,
      localName: String,
      qName: String,
      attributes: Attributes
    ): Unit =
      if localName == "c" then
        Option(attributes.getValue("r")).foreach { refStr =>
          ARef.parse(refStr).toOption.foreach { ref =>
            val styleId = Option(attributes.getValue("s")).flatMap(_.toIntOption).getOrElse(0)
            visit(ref, styleId)
          }
        }
