package com.tjclp.xl.io

import java.io.Writer

import fs2.Stream
import fs2.data.xml.*
import fs2.data.xml.XmlEvent.*
import com.tjclp.xl.addressing.{ARef, CellRange, Column}
import com.tjclp.xl.cells.{ArrayMode, CellValue, FormulaKind}
import com.tjclp.xl.ooxml.{
  FormulaInjectionPolicy,
  FormulaKindCodec,
  FormulaStorage,
  SSTEntry,
  SharedStrings,
  SheetMetadataPart,
  XmlUtil
}
import com.tjclp.xl.ooxml.style.{OoxmlStyles, StyleIndex}
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.font.{Font, FontScript, Underline}
import com.tjclp.xl.styles.units.StyleId

/**
 * Tracks worksheet bounds during streaming. O(1) memory (4 integers).
 *
 * Thread-safety: NOT thread-safe. Use from a single fiber/thread only. The fs2 Stream processing
 * model ensures single-threaded access when used via evalTap.
 *
 * @example
 *   {{{
 *   val bounds = new BoundsAccumulator()
 *   rows.evalTap(row => Sync[F].delay(bounds.update(row)))
 *   // After stream completes:
 *   bounds.dimension // Option[CellRange] with tracked extent
 *   }}}
 */
// Mutable accumulator for O(1) memory bounds tracking during streaming
@SuppressWarnings(Array("org.wartremover.warts.Var"))
final class BoundsAccumulator:
  private var minRow: Int = Int.MaxValue
  private var maxRow: Int = Int.MinValue
  private var minCol: Int = Int.MaxValue
  private var maxCol: Int = Int.MinValue
  private var hasData: Boolean = false

  /**
   * Update bounds with row data.
   *
   * @param row
   *   Row data with 1-based rowIndex and 0-based column keys in cells map
   */
  @SuppressWarnings(Array("org.wartremover.warts.IterableOps"))
  def update(row: RowData): Unit =
    if row.cells.nonEmpty then
      val cols = row.cells.keys
      include(row.rowIndex, cols.min, cols.max)

  private[io] def include(row: Int, first: Int, last: Int): Unit =
    hasData = true
    minRow = minRow min row
    maxRow = maxRow max row
    minCol = minCol min first
    maxCol = maxCol max last

  /**
   * Get tracked dimension as CellRange.
   *
   * @return
   *   Some(CellRange) if any data was written, None if stream was empty
   */
  def dimension: Option[CellRange] =
    if hasData then
      // rowIndex is 1-based, so convert to 0-based for ARef.from0
      Some(
        CellRange(
          ARef.from0(minCol, minRow - 1),
          ARef.from0(maxCol, maxRow - 1)
        )
      )
    else None

/** The shared operation of the in-memory event API and the spillable ExcelIO row writers. */
private[io] trait StringInterner:
  def indexFor(s: String): Int

/**
 * Two-pass, in-memory shared-strings accumulator for direct users of the XML event API (GH-223).
 *
 * Pass 1 (while rows stream): every plain-text cell calls [[indexFor]], which assigns SST indices
 * in FIRST-OCCURRENCE order — so the index a cell emits is final the moment it is assigned, and the
 * worksheet body never needs a second pass. Pass 2 emits xl/sharedStrings.xml in the same order.
 *
 * Retains distinct strings for [[toSharedStrings]]. The ExcelIO writers use a bounded dictionary
 * instead. The reference count feeds the SST `count` attribute.
 *
 * Thread-safety: NOT thread-safe; single-fiber use only (same contract as [[BoundsAccumulator]]).
 */
@SuppressWarnings(Array("org.wartremover.warts.Var"))
final class SstAccumulator extends StringInterner:
  private val indexByString = scala.collection.mutable.LinkedHashMap.empty[String, Int]
  private var references: Int = 0

  /** SST index for `s`, assigning the next first-occurrence index when unseen. */
  def indexFor(s: String): Int =
    references += 1
    indexByString.getOrElseUpdate(s, indexByString.size)

  def uniqueCount: Int = indexByString.size

  def referenceCount: Int = references

  private[io] def strings: Iterator[String] = indexByString.keysIterator

  /** Build the table for xl/sharedStrings.xml: entries in first-occurrence order. */
  def toSharedStrings: SharedStrings =
    val entries = strings.map(s => Left(s): SSTEntry).toVector
    SharedStrings(entries, indexByString.toMap, references)

/**
 * Bounded, single-fiber metadata planner for a row write (GH-749). At most two variants are
 * retained. Extending the previous plan appends blocks, so an already emitted cm never moves.
 */
private[io] final class StreamingCellMetadata:
  private val plans = scala.collection.mutable.ArrayBuffer.empty[SheetMetadataPart.CellMetadataPlan]

  private def current: SheetMetadataPart.CellMetadataPlan =
    plans.lastOption.getOrElse(SheetMetadataPart.CellMetadataPlan.none)

  def indexFor(mode: ArrayMode.Dynamic): Option[Int] =
    current.lookup(mode) match
      case existing @ Some(_) => existing
      case None =>
        val plan = SheetMetadataPart.plan(part, current.cmOf.keySet + mode)
        plans += plan
        plan.lookup(mode)

  def part: Option[String] = current.output match
    case SheetMetadataPart.MetadataOutput.Generated(xml) => Some(xml)
    case SheetMetadataPart.MetadataOutput.Appended(xml) => Some(xml)
    case SheetMetadataPart.MetadataOutput.Untouched => None

/**
 * Streaming worksheet XML for the fs2-data-xml event API and ExcelIO's direct writer.
 *
 * Both paths share the cell encoding rules and emit one row at a time.
 *
 * The two-phase write approach enables dimension element support:
 *   - Phase 1: Stream rows to temp file, track bounds with BoundsAccumulator
 *   - Phase 2: Assemble final ZIP with dimension element (from tracked bounds)
 *
 * ExcelIO bounds the dictionary in memory and spills large tables to disk.
 *
 * Shared strings (GH-223): pass an [[SstAccumulator]] to the body/row/cell helpers to emit plain
 * text as `t="s"` SST references (first-occurrence indices); without one, text stays
 * `t="inlineStr"`. RichText always stays inline (mixed dialects are valid OOXML).
 */
object StreamingXmlWriter:

  // Helper to create attributes
  private def attr(name: String, value: String): Attr =
    Attr(QName(name), List(XmlString(value, false)))

  // OOXML namespaces
  private val nsSpreadsheetML = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
  private val nsRelationships =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

  /** Convert column index (0-based) to Excel letter (A, B, AA, etc.) */
  def columnToLetter(col: Int): String =
    def loop(n: Int, acc: String): String =
      if n < 0 then acc
      else loop((n / 26) - 1, s"${((n % 26) + 'A').toChar}$acc")
    loop(col, "")

  /**
   * Generate XML events for a single cell
   *
   * Converts CellValue to fs2-data-xml events for true streaming output.
   *
   * REQUIRES:
   *   - colIndex in range 0..16383 (Excel column limit)
   *   - rowIndex in range 1..1048576 (Excel row limit, 1-based)
   *   - value is valid CellValue
   * ENSURES:
   *   - Returns empty list for CellValue.Empty (no cell emitted)
   *   - Returns complete <c> element events for non-empty cells
   *   - Text cells: adds xml:space="preserve" via QName(Some("xml"), "space") when needed
   *   - Whitespace preserved byte-for-byte for text with leading/trailing/double spaces
   *   - All events are well-formed and balance StartTag/EndTag
   *   - Formula injection escaping applied when policy is Escape
   *   - Style attribute s="N" emitted when styleId is provided
   * DETERMINISTIC: Yes (pure transformation of inputs) ERROR CASES: None (total function over valid
   * CellValue)
   *
   * @param colIndex
   *   Column index (0-based)
   * @param rowIndex
   *   Row index (1-based for Excel compatibility)
   * @param value
   *   Cell value to serialize
   * @param injectionPolicy
   *   Formula injection escaping policy (default: None)
   * @param styleId
   *   Optional style index for s="N" attribute (from StyleIndex)
   * @param sst
   *   Optional SST accumulator (GH-223): when present, plain text is emitted as a t="s" reference
   *   whose index is assigned on first occurrence; when absent, text stays inline
   * @return
   *   List of XML events representing the cell
   */
  def cellToEvents(
    colIndex: Int,
    rowIndex: Int,
    value: CellValue,
    injectionPolicy: FormulaInjectionPolicy = FormulaInjectionPolicy.None,
    styleId: Option[Int] = None,
    sst: Option[SstAccumulator] = None
  ): List[XmlEvent] =
    cellToEvents(
      colIndex,
      rowIndex,
      value,
      injectionPolicy,
      styleId,
      sst,
      FormulaKindCodec.noCellMetadata
    )

  private[io] def cellToEvents(
    colIndex: Int,
    rowIndex: Int,
    value: CellValue,
    injectionPolicy: FormulaInjectionPolicy,
    styleId: Option[Int],
    sst: Option[SstAccumulator],
    cellMetadata: ArrayMode.Dynamic => Option[Int]
  ): List[XmlEvent] =
    val sink = new EventCells
    emitCell(
      sink,
      colIndex,
      rowIndex,
      value,
      injectionPolicy,
      styleId.getOrElse(0),
      sst,
      cellMetadata
    )
    sink.result()

  // The two sinks differ only in the representation of XML. Keep cell typing, formula and
  // metadata handling, SST assignment, whitespace preservation and rich-text rules in one place.
  private trait CellSink:
    def startCell(col: Int, row: Int, t: String, style: Int, cm: Option[Int]): Unit
    def start(name: String, attrs: List[(String, String)] = Nil, empty: Boolean = false): Unit
    def end(name: String): Unit
    def text(s: String): Unit

    def scalar(s: String): Unit =
      start("v")
      text(s)
      end("v")

    def shared(index: Int): Unit = scalar(index.toString)

    final def inlineText(s: String): Unit =
      val escaped = XmlUtil.escapeXstring(s)
      start("t", if XmlUtil.needsXmlSpacePreserve(escaped) then preserveSpace else Nil)
      text(escaped)
      end("t")

  private val preserveSpace = List("xml:space" -> "preserve")

  private final class EventCells extends CellSink:
    private val events = List.newBuilder[XmlEvent]

    def result(): List[XmlEvent] = events.result()

    def startCell(col: Int, row: Int, t: String, style: Int, cm: Option[Int]): Unit =
      val attrs = List.newBuilder[Attr]
      attrs += attr("r", columnToLetter(col) + row)
      if t.nonEmpty then attrs += attr("t", t)
      if style > 0 then attrs += attr("s", style.toString)
      cm.foreach(id => attrs += attr("cm", id.toString))
      events += StartTag(QName("c"), attrs.result(), false)

    def start(name: String, attrs: List[(String, String)], empty: Boolean): Unit =
      val attributes = attrs.map {
        case ("xml:space", v) => Attr(QName(Some("xml"), "space"), List(XmlString(v, false)))
        case (k, v) => attr(k, v)
      }
      events += StartTag(QName(name), attributes, empty)
      // fs2 pairs a self-closing StartTag with its matching EndTag.
      if empty then end(name)

    def end(name: String): Unit = events += EndTag(QName(name))

    def text(s: String): Unit = events += XmlString(s, false)

  private def emitCell(
    sink: CellSink,
    col: Int,
    row: Int,
    value: CellValue,
    injectionPolicy: FormulaInjectionPolicy,
    style: Int,
    sst: Option[StringInterner],
    cellMetadata: ArrayMode.Dynamic => Option[Int]
  ): Unit =
    import com.tjclp.xl.cells.CellError.toExcel

    value match
      case CellValue.Empty => ()
      case CellValue.Text(s) =>
        // Escape before interning. SharedStrings handles _xHHHH_ and whitespace at emission.
        val safe = injectionPolicy match
          case FormulaInjectionPolicy.Escape => CellValue.escape(s)
          case FormulaInjectionPolicy.None => s
        sst match
          case Some(acc) =>
            sink.startCell(col, row, "s", style, None)
            sink.shared(acc.indexFor(safe))
          case None =>
            sink.startCell(col, row, "inlineStr", style, None)
            sink.start("is")
            sink.inlineText(safe)
            sink.end("is")
      case CellValue.Number(n) =>
        sink.startCell(col, row, "n", style, None)
        sink.scalar(n.toString)
      case CellValue.Bool(b) =>
        sink.startCell(col, row, "b", style, None)
        sink.scalar(if b then "1" else "0")
      case CellValue.Error(err) =>
        sink.startCell(col, row, "e", style, None)
        sink.scalar(err.toExcel)
      case CellValue.DateTime(dt) =>
        sink.startCell(col, row, "n", style, None)
        sink.scalar(CellValue.dateTimeToExcelSerial(dt).toString)
      case CellValue.Formula(expr, cachedValue, kind) =>
        val attrs = com.tjclp.xl.ooxml.XmlFormulaOutput
          .checkedAttributes(kind)
          .fold(e => throw com.tjclp.xl.error.XLException(e), identity)
        val t = cachedValue match
          case Some(CellValue.Number(_) | CellValue.DateTime(_)) => "n"
          case Some(CellValue.Bool(_)) => "b"
          case Some(CellValue.Error(_)) => "e"
          case Some(CellValue.Text(_)) => "str"
          case _ => ""
        sink.startCell(col, row, t, style, FormulaKindCodec.cellMetadataOf(kind, cellMetadata))
        kind match
          case _: FormulaKind.DataTable => sink.start("f", attrs, empty = true)
          case _ =>
            sink.start("f", attrs)
            sink.text(FormulaStorage.toStored(expr))
            sink.end("f")
        cachedValue.foreach {
          case CellValue.Number(num) => sink.scalar(num.toString)
          case CellValue.Text(s) =>
            sink.start("v")
            sink.text(XmlUtil.escapeXstring(s))
            sink.end("v")
          case CellValue.Bool(b) => sink.scalar(if b then "1" else "0")
          case CellValue.Error(err) => sink.scalar(err.toExcel)
          case CellValue.DateTime(dt) =>
            sink.scalar(XmlUtil.plainNumber(CellValue.dateTimeToExcelSerial(dt)))
          case _ => ()
        }
      case CellValue.RichText(richText) =>
        sink.startCell(col, row, "inlineStr", style, None)
        sink.start("is")
        richText.runs.foreach { run =>
          sink.start("r")
          run.font.foreach { f =>
            sink.start("rPr")
            if f.bold then sink.start("b", empty = true)
            if f.italic then sink.start("i", empty = true)
            if f.strike then sink.start("strike", empty = true)
            if f.script != FontScript.Baseline then
              sink.start("vertAlign", List("val" -> f.script.token), empty = true)
            f.underline match
              case Underline.None => ()
              case Underline.Single => sink.start("u", empty = true)
              case other => sink.start("u", List("val" -> Underline.token(other)), empty = true)
            f.color.foreach { c =>
              sink.start("color", List("rgb" -> c.toHex.drop(1)), empty = true)
            }
            sink.start("sz", List("val" -> f.sizePt.toString), empty = true)
            sink.start("name", List("val" -> f.name), empty = true)
            sink.end("rPr")
          }
          sink.inlineText(run.text)
          sink.end("r")
        }
        sink.end("is")
    if value != CellValue.Empty then sink.end("c")

  private final class DirectCells extends CellSink:
    val xml = new StringBuilder(1024)

    // Append A1 components in place, without allocating a column label or reference string.
    private def column(n: Int): Unit =
      if n >= 26 then column(n / 26 - 1)
      if n >= 0 then xml.append(('A' + (n % 26)).toChar)

    // fs2-data-xml raw() aligns subsequent attributes under the first. Both multi-attribute
    // elements here (c and f) have a one-letter name, so continuation lines use three spaces.
    def startCell(col: Int, row: Int, t: String, style: Int, cm: Option[Int]): Unit =
      xml.append("<c r=\"")
      column(col)
      xml.append(row).append('"')
      if t.nonEmpty then xml.append("\n   t=\"").append(t).append('"')
      if style > 0 then xml.append("\n   s=\"").append(style).append('"')
      cm.foreach(id => xml.append("\n   cm=\"").append(id).append('"'))
      xml.append('>')

    private def attribute(separator: String, key: String, value: String): Unit =
      xml.append(separator).append(key).append("=\"")
      XmlUtil.escapeAttr(value, xml).append('"')

    def start(name: String, attrs: List[(String, String)], empty: Boolean): Unit =
      xml.append('<').append(name)
      attrs match
        case (key, value) :: rest =>
          attribute(" ", key, value)
          rest.foreach((k, v) => attribute("\n   ", k, v))
        case Nil => ()
      if empty then xml.append("/>") else xml.append('>')

    def end(name: String): Unit = xml.append("</").append(name).append('>')

    // Raw fs2 XmlString events are unescaped. Preserve their spelling where valid, but never
    // allow inline text, cached strings or expressions to inject markup into the worksheet.
    def text(s: String): Unit =
      if s.indexOf('&') >= 0 || s.indexOf('<') >= 0 || s.contains("]]>") then
        XmlUtil.escapeText(s, xml)
      else xml.append(s)

    // Only numeric, boolean and error literals reach these methods.
    override def scalar(s: String): Unit = xml.append("<v>").append(s).append("</v>")
    override def shared(index: Int): Unit = xml.append("<v>").append(index).append("</v>")

  /**
   * One per worksheet, confined to a single writer. Reuse the same sort and output buffers for
   * every row. Dense rows need no sort and sparse rows visit only populated columns.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private[io] final class RowEncoder(
    injectionPolicy: FormulaInjectionPolicy,
    sst: Option[StringInterner],
    metadata: StreamingCellMetadata,
    bounds: Option[BoundsAccumulator] = None
  ):
    private val sink = new DirectCells
    private val xml = sink.xml
    private val cellMetadata: ArrayMode.Dynamic => Option[Int] = metadata.indexFor
    private val columns = new Array[Int](Column.MaxIndex0 + 1)
    private val values = Array.fill[CellValue](Column.MaxIndex0 + 1)(CellValue.Empty)
    private val buffer = new Array[Char](8192)

    def write(row: RowData, out: Writer): Unit =
      writeRow(row.rowIndex, row.cells, Map.empty, Map.empty, out)

    def writeStyled(row: StyledRowData, remap: Map[Int, Int], out: Writer): Unit =
      writeRow(row.rowIndex, row.cells, row.cellStyles, remap, out)

    private def flush(out: Writer): Unit =
      val length = xml.length
      var offset = 0
      while offset < length do
        val n = buffer.length min (length - offset)
        xml.underlying.getChars(offset, offset + n, buffer, 0)
        out.write(buffer, 0, n)
        offset += n
      xml.clear()

    // Reuse the callback and its counters. Capturing local variables in foreachEntry would
    // allocate a closure and boxed counters for each row, even for one-cell rows.
    private var count = 0
    private var first = Int.MaxValue
    private var last = Int.MinValue
    private var outsideGrid = false
    private val collectCell: (Int, CellValue) => Unit = { (col, value) =>
      // Dimensions include explicitly empty cells even though the XML omits them.
      first = first min col
      last = last max col
      if value != CellValue.Empty then
        if col < 0 || col > Column.MaxIndex0 then outsideGrid = true
        else
          columns(count) = col
          values(col) = value
          count += 1
    }

    private def writeRow(
      row: Int,
      cells: Map[Int, CellValue],
      styles: Map[Int, Int],
      remap: Map[Int, Int],
      out: Writer
    ): Unit =
      count = 0
      first = Int.MaxValue
      last = Int.MinValue
      outsideGrid = false
      cells.foreachEntry(collectCell)
      bounds match
        case Some(acc) if first <= last => acc.include(row, first, last)
        case _ => ()

      def emit(col: Int, value: CellValue): Unit =
        val style =
          if styles.isEmpty then 0
          else styles.get(col).flatMap(remap.get).getOrElse(0)
        emitCell(sink, col, row, value, injectionPolicy, style, sst, cellMetadata)
        if xml.length >= buffer.length then flush(out)

      if count > 0 || outsideGrid then
        xml.append("<row r=\"").append(row).append("\">")
        if outsideGrid then
          // Preserve the event API's behavior for caller-supplied indices outside Excel's grid.
          cells.toList.sortBy(_._1).foreach { (col, value) =>
            emit(col, value)
            if col >= 0 && col <= Column.MaxIndex0 then values(col) = CellValue.Empty
          }
        else
          val dense = first >= 0 && last <= Column.MaxIndex0 && last - first + 1 == count
          if !dense then java.util.Arrays.sort(columns, 0, count)
          var i = 0
          while i < count do
            val col = if dense then first + i else columns(i)
            emit(col, values(col))
            values(col) = CellValue.Empty
            i += 1
        xml.append("</row>")
        flush(out)

  /** Generate XML events for a row */
  def rowToEvents(
    rowData: RowData,
    injectionPolicy: FormulaInjectionPolicy = FormulaInjectionPolicy.None,
    sst: Option[SstAccumulator] = None
  ): List[XmlEvent] =
    rowToEvents(rowData, injectionPolicy, sst, FormulaKindCodec.noCellMetadata)

  private[io] def rowToEvents(
    rowData: RowData,
    injectionPolicy: FormulaInjectionPolicy,
    sst: Option[SstAccumulator],
    cellMetadata: ArrayMode.Dynamic => Option[Int]
  ): List[XmlEvent] =
    val rowAttrs = List(attr("r", rowData.rowIndex.toString))

    // Sort cells by column for deterministic output
    val cellEvents = rowData.cells.toList
      .sortBy(_._1)
      .flatMap { case (colIdx, value) =>
        cellToEvents(colIdx, rowData.rowIndex, value, injectionPolicy, None, sst, cellMetadata)
      }

    if cellEvents.isEmpty then Nil // Skip empty rows
    else
      XmlEvent.StartTag(QName("row"), rowAttrs, false) ::
        cellEvents :::
        XmlEvent.EndTag(QName("row")) :: Nil

  /** Generate XML events for a styled row (with s="N" attributes) */
  def styledRowToEvents(
    rowData: StyledRowData,
    injectionPolicy: FormulaInjectionPolicy = FormulaInjectionPolicy.None,
    sst: Option[SstAccumulator] = None
  ): List[XmlEvent] =
    styledRowToEvents(rowData, injectionPolicy, sst, FormulaKindCodec.noCellMetadata)

  private[io] def styledRowToEvents(
    rowData: StyledRowData,
    injectionPolicy: FormulaInjectionPolicy,
    sst: Option[SstAccumulator],
    cellMetadata: ArrayMode.Dynamic => Option[Int]
  ): List[XmlEvent] =
    val rowAttrs = List(attr("r", rowData.rowIndex.toString))

    // Sort cells by column for deterministic output
    val cellEvents = rowData.cells.toList
      .sortBy(_._1)
      .flatMap { case (colIdx, value) =>
        val styleId = rowData.cellStyles.get(colIdx)
        cellToEvents(colIdx, rowData.rowIndex, value, injectionPolicy, styleId, sst, cellMetadata)
      }

    if cellEvents.isEmpty then Nil // Skip empty rows
    else
      XmlEvent.StartTag(QName("row"), rowAttrs, false) ::
        cellEvents :::
        XmlEvent.EndTag(QName("row")) :: Nil

  /**
   * Generate worksheet header events with optional dimension element.
   *
   * The dimension element must appear before sheetData in OOXML. When provided, it enables instant
   * metadata queries without streaming scan.
   *
   * @param dimension
   *   Optional cell range for dimension element. None omits the element.
   * @return
   *   List of XML events for worksheet opening and sheetData start
   */
  def worksheetHeader(dimension: Option[CellRange]): List[XmlEvent] =
    val dimEvents = dimension.toList.flatMap { range =>
      List(
        XmlEvent.StartTag(
          QName("dimension"),
          List(attr("ref", range.toA1)),
          true // self-closing: <dimension ref="A1:Z100"/>
        ),
        // fs2-data-xml pairs an isEmpty StartTag with its matching EndTag to render the
        // self-closing form; an unpaired isEmpty StartTag desynchronizes the renderer
        XmlEvent.EndTag(QName("dimension"))
      )
    }

    List(
      XmlEvent.StartTag(
        QName("worksheet"),
        List(
          attr("xmlns", nsSpreadsheetML),
          Attr(QName(Some("xmlns"), "r"), List(XmlString(nsRelationships, false)))
        ),
        false
      )
    ) ++ dimEvents ++ List(
      XmlEvent.StartTag(QName("sheetData"), Nil, false)
    )

  /**
   * Generate row events for worksheet body.
   *
   * Emits events incrementally as rows arrive, never materializing the full dataset.
   *
   * @param rows
   *   Stream of row data
   * @param injectionPolicy
   *   Formula injection escaping policy
   * @param sst
   *   Optional SST accumulator (GH-223) for t="s" string references
   * @return
   *   Stream of XML events for all rows
   */
  def worksheetBody[F[_]](
    rows: Stream[F, RowData],
    injectionPolicy: FormulaInjectionPolicy = FormulaInjectionPolicy.None,
    sst: Option[SstAccumulator] = None
  ): Stream[F, XmlEvent] =
    worksheetBody(rows, injectionPolicy, sst, FormulaKindCodec.noCellMetadata)

  private[io] def worksheetBody[F[_]](
    rows: Stream[F, RowData],
    injectionPolicy: FormulaInjectionPolicy,
    sst: Option[SstAccumulator],
    cellMetadata: ArrayMode.Dynamic => Option[Int]
  ): Stream[F, XmlEvent] =
    rows.flatMap(row => Stream.emits(rowToEvents(row, injectionPolicy, sst, cellMetadata)))

  /**
   * Generate row events for styled worksheet body.
   *
   * Emits events incrementally as rows arrive, including s="N" style attributes, for row-streaming
   * paths that provide explicit style ids.
   *
   * @param rows
   *   Stream of styled row data
   * @param injectionPolicy
   *   Formula injection escaping policy
   * @param sst
   *   Optional SST accumulator (GH-223) for t="s" string references
   * @return
   *   Stream of XML events for all rows with styles
   */
  def worksheetBodyStyled[F[_]](
    rows: Stream[F, StyledRowData],
    injectionPolicy: FormulaInjectionPolicy = FormulaInjectionPolicy.None,
    sst: Option[SstAccumulator] = None
  ): Stream[F, XmlEvent] =
    worksheetBodyStyled(rows, injectionPolicy, sst, FormulaKindCodec.noCellMetadata)

  private[io] def worksheetBodyStyled[F[_]](
    rows: Stream[F, StyledRowData],
    injectionPolicy: FormulaInjectionPolicy,
    sst: Option[SstAccumulator],
    cellMetadata: ArrayMode.Dynamic => Option[Int]
  ): Stream[F, XmlEvent] =
    rows.flatMap(row => Stream.emits(styledRowToEvents(row, injectionPolicy, sst, cellMetadata)))

  /**
   * Generate worksheet footer events.
   *
   * @return
   *   List of XML events for closing sheetData and worksheet
   */
  def worksheetFooter: List[XmlEvent] =
    List(
      XmlEvent.EndTag(QName("sheetData")),
      XmlEvent.EndTag(QName("worksheet"))
    )

  /**
   * Stream worksheet XML events with header/footer scaffolding.
   *
   * This is the original single-pass API that omits dimension. Use worksheetHeader/Body/Footer for
   * two-phase writes with dimension support.
   *
   * @param rows
   *   Stream of row data
   * @param injectionPolicy
   *   Formula injection escaping policy (default: None)
   */
  def worksheetEvents[F[_]](
    rows: Stream[F, RowData],
    injectionPolicy: FormulaInjectionPolicy = FormulaInjectionPolicy.None
  ): Stream[F, XmlEvent] =
    Stream.emits(worksheetHeader(None)) ++
      worksheetBody(rows, injectionPolicy) ++
      Stream.emits(worksheetFooter)

  /**
   * Build the styles.xml registry for a styled streaming write (GH-223).
   *
   * `styles(i)` is the CellStyle a `StyledRowData.cellStyles` value `i` refers to. Returns the
   * serializable [[OoxmlStyles]] (cellXf 0 is always CellStyle.default; duplicates collapse by
   * canonicalKey) plus the caller-index → emitted-cellXf-index remap to apply to each row's
   * `cellStyles` before emission. Deterministic: emitted order is default + first occurrence. The
   * component tables come from the in-memory writer's own builder (`StyleIndex.fromStyles`,
   * GH-675), so a style carrying a stale source `numFmtId` is re-declared at 164+ exactly as there
   * (GH-471).
   */
  def buildStyleTable(styles: Vector[CellStyle]): (OoxmlStyles, Map[Int, Int]) =
    import scala.collection.mutable
    val emitted =
      mutable.LinkedHashMap[String, (Int, CellStyle)](
        CellStyle.default.canonicalKey -> (0, CellStyle.default)
      )
    val remap = styles.zipWithIndex.map { case (style, callerIdx) =>
      val (idx, _) = emitted.getOrElseUpdate(style.canonicalKey, (emitted.size, style))
      callerIdx -> idx
    }.toMap
    val unified = emitted.valuesIterator.map(_._2).toVector
    val styleToIndex = emitted.view.map { case (key, (idx, _)) => key -> StyleId(idx) }.toMap
    (OoxmlStyles(StyleIndex.fromStyles(unified, styleToIndex, Font.default)), remap)
