package com.tjclp.xl.io

import cats.effect.Sync
import cats.syntax.all.*
import fs2.Stream
import java.io.InputStream
import org.xml.sax.{InputSource, Attributes}
import org.xml.sax.helpers.DefaultHandler
import scala.collection.mutable
import com.tjclp.xl.cells.{CellValue, CellError, FormulaKind}
import com.tjclp.xl.ooxml.{
  CellMetadataIndex,
  FormulaKindCodec,
  SharedStringIndex,
  SharedStrings,
  SSTEntry,
  XmlSecurity,
  XmlUtil
}
import java.util.concurrent.{ArrayBlockingQueue, BlockingQueue}
import java.util.concurrent.atomic.AtomicBoolean
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.ooxml.{FormulaStorage, SharedFormula}

/**
 * SAX-based streaming XML reader for maximum performance.
 *
 * Uses javax.xml.parsers.SAXParser (native Java parser) instead of fs2-data-xml for 3-4x speedup.
 * Emits the first row immediately and grows batches up to 1024 rows to amortize queue handoffs.
 */
object SaxStreamingReader:
  // Chunk size for batching rows - reduces queue operations from N to N/chunkSize
  private val chunkSize = 1024
  // Bound read-ahead on wide sheets too. A single row is never split.
  private val cellsPerChunk = 8192
  private val charactersPerChunk = 256 * 1024
  private val queueCapacity = 4

  private sealed trait ChunkEvent
  private object ChunkEvent:
    final case class Rows(rows: Vector[RowData]) extends ChunkEvent
    final case class Error(err: Throwable) extends ChunkEvent
    case object End extends ChunkEvent

  // Stackless exception for efficient early abort (no message, no stacktrace)
  @SuppressWarnings(Array("org.wartremover.warts.Null"))
  private final class AbortParsing extends RuntimeException(null, null, false, false)

  /**
   * Stream worksheet rows using SAX parser (3-4x faster than fs2-data-xml).
   *
   * Uses chunked batching to minimize queue synchronization overhead. Memory usage is O(chunkSize +
   * active shared-formula groups), rather than O(total rows or total formula groups).
   *
   * @param stream
   *   Worksheet XML input stream
   * @param sst
   *   Optional SharedStrings table for resolving string references
   * @return
   *   Stream of RowData
   */
  def parseWorksheetStream[F[_]: Sync](
    stream: InputStream,
    sst: Option[SharedStrings]
  ): Stream[F, RowData] =
    parseWorksheetStream(stream, sst, None, None)

  def parseWorksheetStream[F[_]: Sync](
    stream: InputStream,
    sst: Option[SharedStrings],
    rowBounds: Option[(Int, Int)],
    colBounds: Option[(Int, Int)],
    cellMetadata: CellMetadataIndex = CellMetadataIndex.empty
  ): Stream[F, RowData] =
    parseWorksheetWithRuby(
      stream,
      sst.fold(Vector.empty[SSTEntry])(_.strings),
      rowBounds,
      colBounds,
      cellMetadata,
      identity
    )

  private[xl] def parseWorksheetWithRuby[F[_]: Sync](
    stream: InputStream,
    sst: Vector[SSTEntry],
    rowBounds: Option[(Int, Int)],
    colBounds: Option[(Int, Int)],
    cellMetadata: CellMetadataIndex,
    resolveRuby: com.tjclp.xl.richtext.RichText => com.tjclp.xl.richtext.RichText
  ): Stream[F, RowData] =
    Stream
      .bracket {
        Sync[F].delay {
          val queue: BlockingQueue[ChunkEvent] = new ArrayBlockingQueue(queueCapacity)
          val cancelled = new AtomicBoolean(false)
          val parserThread = new Thread(
            () =>
              runParser(
                stream,
                sst,
                rowBounds,
                colBounds,
                cellMetadata,
                queue,
                cancelled,
                resolveRuby
              ),
            "xl-sax-stream"
          )
          parserThread.setDaemon(true)
          parserThread.start()
          (queue, cancelled, parserThread)
        }
      } { case (_, cancelled, parserThread) =>
        Sync[F].delay {
          cancelled.set(true)
          parserThread.interrupt()
        }
      }
      .flatMap { case (queue, _, _) =>
        // Use interruptible instead of blocking for lower overhead
        Stream
          .unfoldEval(false) { done =>
            if done then Sync[F].pure(None)
            else
              Sync[F].interruptible(queue.take()).map {
                case ChunkEvent.Rows(rows) => Some((Stream.emits(rows), false))
                case ChunkEvent.End => Some((Stream.empty, true))
                case ChunkEvent.Error(err) => Some((Stream.raiseError[F](err), true))
              }
          }
          .flatten
      }

  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private def runParser(
    stream: InputStream,
    sst: Vector[SSTEntry],
    rowBounds: Option[(Int, Int)],
    colBounds: Option[(Int, Int)],
    cellMetadata: CellMetadataIndex,
    queue: BlockingQueue[ChunkEvent],
    cancelled: AtomicBoolean,
    resolveRuby: com.tjclp.xl.richtext.RichText => com.tjclp.xl.richtext.RichText
  ): Unit =
    val rowBuffer = mutable.ArrayBuffer.empty[RowData]
    var bufferedCells = 0
    var bufferedCharacters = 0L
    // Publish the first row promptly, then grow batches to amortize the blocking handoff.
    var batchSize = 1

    def flushBuffer(): Unit =
      if rowBuffer.nonEmpty then
        if cancelled.get then throw new AbortParsing
        try queue.put(ChunkEvent.Rows(rowBuffer.toVector))
        catch
          case _: InterruptedException =>
            Thread.currentThread().interrupt()
            throw new AbortParsing
        rowBuffer.clear()
        bufferedCells = 0
        bufferedCharacters = 0L
        batchSize = (batchSize * 2).min(chunkSize)

    def emitRow(row: RowData, characters: Long): Unit =
      if cancelled.get then throw new AbortParsing
      rowBuffer += row
      bufferedCells += row.cells.size
      bufferedCharacters += characters
      if rowBuffer.size >= batchSize || bufferedCells >= cellsPerChunk || bufferedCharacters >= charactersPerChunk
      then flushBuffer()

    try
      // GH-350: shared XXE hardening + benign-doctype strip, matching the in-memory parseSafe path
      val parser = XmlSecurity.secureSaxParserFactory().newSAXParser()
      val handler =
        new WorksheetHandler(
          sst,
          rowBounds,
          colBounds,
          cellMetadata,
          emitRow,
          cancelled,
          resolveRuby
        )
      // Reaching the range end is normal completion. Keep the final flush inside
      // the outer cancellation handler, since the consumer may stop while it blocks.
      try parser.parse(InputSource(XmlSecurity.stripLeadingDoctypeStream(stream)), handler)
      catch case _: AbortParsing if !cancelled.get => ()
      flushBuffer()
      queue.put(ChunkEvent.End)
    catch
      case _: AbortParsing => ()
      case _: InterruptedException =>
        Thread.currentThread().interrupt()
        ()
      case t: Throwable =>
        try queue.put(ChunkEvent.Error(t))
        catch case _: InterruptedException => Thread.currentThread().interrupt()

  /**
   * SAX handler for parsing worksheet XML.
   *
   * Maintains mutable state machine for current row/cell being parsed. Emits completed RowData when
   * </row> is encountered.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private class WorksheetHandler(
    sst: Vector[SSTEntry],
    rowBounds: Option[(Int, Int)],
    colBounds: Option[(Int, Int)],
    cellMetadata: CellMetadataIndex,
    emitRow: (RowData, Long) => Unit,
    cancelled: AtomicBoolean,
    resolveRuby: com.tjclp.xl.richtext.RichText => com.tjclp.xl.richtext.RichText
  ) extends DefaultHandler:
    // Mutable state for current parsing context
    var currentRowIndex: Int = 0
    private var rowCharacters = 0L
    private val currentRowCells = Map.newBuilder[Int, CellValue]
    private val currentRowStyles = Map.newBuilder[Int, Int]
    var inRow = false
    var skipRow = false

    // Current cell state
    private var currentCellRef = ""
    var currentCellARef: Option[ARef] = None
    private var currentCellType = ""
    private var currentCellColIdx = 0
    private val firstCol = colBounds.fold(Int.MinValue)(_._1)
    private val lastCol = colBounds.fold(Int.MaxValue)(_._2)
    var currentCellStyleId: Option[Int] = None
    // GH-714: the cell's raw `cm` (resolved through the metadata index)
    var currentCellMetadata: Option[String] = None
    var skipCell = false
    var inValue = false
    var inFormula = false
    var inInlineStr = false
    private val ruby = new com.tjclp.xl.io.streaming.SaxPhonetics(resolveRuby)
    var inInlineRun = false
    var sawInlineRun = false
    var inTextElement = false
    var cachedValue: CellValue = CellValue.Empty
    var formulaText: Option[String] = None
    var formulaType: Option[String] = None
    var sharedFormulaIndex: Option[SharedFormula.Index] = None
    var sharedFormulaRange: Option[CellRange] = None
    // GH-430: t="array"/t="dataTable" record recognized from <f> attributes via the shared codec
    var formulaRecordKind: Option[FormulaKind] = None
    var inlineValue: Option[String] = None
    val valueText = new StringBuilder
    // Decoded inline-string runs for the current cell (each run decoded at </t>, GH-305)
    val inlineRuns = new StringBuilder
    // Bare <t> text directly under <is> (CT_Rst is (t?, r*, rPh*, phoneticPr?)); the DOM
    // reader ignores it whenever <r> runs exist, so it is accumulated separately.
    val bareInlineText = new StringBuilder
    // GH-370: shared formula masters are tiny compared with row data and let a one-pass stream
    // expand every spec-normal (master-first) dependent. Masters are captured even when their
    // cells fall outside requested row/column bounds.
    val sharedFormulaMasters: mutable.Map[SharedFormula.Index, SharedFormula.Master] =
      mutable.Map.empty

    // Evict only groups whose row-major end has passed. Scanning all live masters for
    // every cell makes a sheet full of shared formula columns quadratic in its width.
    private val expirations = mutable.PriorityQueue.empty[(Long, SharedFormula.Index)](using
      Ordering.by[(Long, SharedFormula.Index), Long](_._1).reverse
    )

    // Check cancelled periodically, including while scanning skipped rows.
    private var elementCount = 0
    private def maybeCheckCancelled(): Unit =
      elementCount += 1
      if (elementCount & 0x3fff) == 0 then // Check every 16384 elements
        if cancelled.get then throw new AbortParsing

    override def startElement(
      uri: String,
      localName: String,
      qName: String,
      attributes: Attributes
    ): Unit =
      maybeCheckCancelled()
      localName match
        case _ if inInlineStr && ruby.start(localName, attributes) => ()
        case "row" =>
          currentRowIndex = Option(attributes.getValue("r"))
            .flatMap(_.toIntOption)
            .getOrElse(currentRowIndex + 1)
          skipRow = rowBounds match
            case Some((startRow, endRow)) if currentRowIndex < startRow => true
            case Some((_, endRow)) if currentRowIndex > endRow => throw new AbortParsing
            case _ => false
          rowCharacters = 0L
          currentRowCells.clear()
          currentRowStyles.clear()
          inRow = true

        case "c" =>
          // SAX name lookups scan the attribute list. Visit it once, without asking
          // the parser to materialize style or value-type strings on excluded rows.
          var i = 0
          while i < attributes.getLength do
            attributes.getQName(i) match
              case "r" => currentCellRef = attributes.getValue(i)
              case "t" if !skipRow => currentCellType = attributes.getValue(i)
              case "s" if !skipRow => currentCellStyleId = attributes.getValue(i).toIntOption
              case "cm" if !skipRow => currentCellMetadata = Some(attributes.getValue(i))
              case _ => ()
            i += 1

          // Most cells only need the column. Parse a full address for shared formulas
          // and while a master is live (even a skipped cell can cause expiry).
          if sharedFormulaMasters.nonEmpty then
            currentCellARef = ARef.parse(currentCellRef).toOption
            currentCellARef.foreach(evictExpiredSharedMasters)
          skipCell = skipRow || currentCellRef.isEmpty || !currentCellRef.charAt(0).isLetter
          if !skipCell then
            currentCellColIdx = parseCellColumn(currentCellRef)
            skipCell = currentCellColIdx < firstCol || currentCellColIdx > lastCol

        case "v" if !skipCell =>
          inValue = true
          valueText.clear()

        case "f" =>
          inFormula = true
          formulaType = Option(attributes.getValue("t"))
          if formulaType.contains("shared") then
            if currentCellARef.isEmpty then currentCellARef = ARef.parse(currentCellRef).toOption
            sharedFormulaIndex = Option(attributes.getValue("si")).flatMap(SharedFormula.parseIndex)
            sharedFormulaRange = Option(attributes.getValue("ref"))
              .flatMap(CellRange.parse(_).toOption)
          if !skipCell then
            formulaRecordKind = FormulaKindCodec.fromAttrs(
              formulaType,
              name => Option(attributes.getValue(name))
            )
          valueText.clear()

        case "is" if !skipCell =>
          ruby.reset()
          inInlineStr = true
          inlineRuns.clear()
          bareInlineText.clear()
          sawInlineRun = false

        case "r" if inInlineStr =>
          inInlineRun = true

        case "t" if inInlineStr =>
          inTextElement = true
          valueText.clear()

        case _ => ()

    override def characters(ch: Array[Char], start: Int, length: Int): Unit =
      // Formula metadata must be read even for a skipped cell: a bounded stream may select a
      // dependent while its shared master lies just outside the requested row/column range.
      if !ruby.chars(
          ch,
          start,
          length
        ) && (inFormula || ((inValue || inTextElement) && !skipRow && !skipCell))
      then valueText.appendAll(ch, start, length)

    override def endElement(uri: String, localName: String, qName: String): Unit =
      localName match
        case _ if ruby.end(localName) => ()
        case "v" if inValue =>
          cachedValue = interpretCellValue(valueText, currentCellType)
          inValue = false
          valueText.clear()

        case "f" if inFormula =>
          // GH-293: the in-memory reader trims <f> text and treats a whitespace-only formula as
          // absent. Keep that behavior while retaining empty shared dependents (GH-370).
          val trimmed = valueText.toString.trim
          formulaText = Option.when(trimmed.nonEmpty)(trimmed)
          if formulaType.contains("shared") && trimmed.nonEmpty then
            for
              index <- sharedFormulaIndex
              ref <- currentCellARef
              range <- sharedFormulaRange.filter(_.contains(ref))
              if !sharedFormulaMasters.contains(index) // malformed active duplicate: first wins
            do
              sharedFormulaMasters(index) = SharedFormula.Master(ref, trimmed, Some(range))
              expirations.enqueue((position(range.end), index))
          inFormula = false
          valueText.clear()

        case "t" if inTextElement =>
          // GH-305: decode each run BEFORE concatenation, mirroring the DOM reader's
          // per-run decode - an _xHHHH_ escape is only honored within a single <t>,
          // never across run boundaries. Bare <t> text (outside any <r>) is stashed
          // separately: the DOM reader ignores it whenever <r> runs exist.
          val decoded = XmlUtil.decodeXstring(valueText.toString)
          if inInlineRun then
            sawInlineRun = true
            inlineRuns.append(decoded)
          else bareInlineText.append(decoded)
          inTextElement = false
          valueText.clear()

        case "r" if inInlineRun =>
          inInlineRun = false

        case "is" if inInlineStr =>
          // GH-293: defer the commit to </c> so the s= style index is recorded there,
          // exactly like SST and number cells. Runs win over a coexisting bare <t>
          // (DOM reader's rElems.nonEmpty dispatch); the bare <t> contributes only
          // when the <is> contains no runs.
          if !skipRow && !skipCell then
            inlineValue = Some(
              if sawInlineRun then inlineRuns.toString else bareInlineText.toString
            )
          inInlineStr = false
          inlineRuns.clear()
          bareInlineText.clear()

        case "c" =>
          if !skipCell then
            val cellValue =
              if formulaText.isDefined || formulaType.contains(
                  "shared"
                ) || formulaRecordKind.isDefined
              then formulaOrValue()
              else plainValue()
            if cellValue != CellValue.Empty then
              // The shared table is already resident. Budget strings newly retained by
              // the queue, including expansions of a large shared formula.
              cellValue match
                case CellValue.Text(s) if currentCellType != "s" => rowCharacters += s.length
                case CellValue.Formula(expr, cache, _) =>
                  rowCharacters += expr.length
                  cache.foreach {
                    case CellValue.Text(s) => rowCharacters += s.length
                    case _ => ()
                  }
                case CellValue.RichText(_) if currentCellType != "s" =>
                  rowCharacters += charactersPerChunk
                case _ => ()
              currentRowCells += ((currentCellColIdx, cellValue))
              currentCellStyleId.foreach(sid => currentRowStyles += ((currentCellColIdx, sid)))

          currentCellRef = ""
          currentCellARef = None
          currentCellType = ""
          currentCellMetadata = None
          currentCellStyleId = None
          skipCell = false
          cachedValue = CellValue.Empty
          formulaText = None
          formulaType = None
          sharedFormulaIndex = None
          sharedFormulaRange = None
          formulaRecordKind = None
          inlineValue = None
          inValue = false
          inFormula = false
          inInlineStr = false
          ruby.reset()
          inInlineRun = false
          sawInlineRun = false
          inTextElement = false
          valueText.clear()
          inlineRuns.clear()
          bareInlineText.clear()

        case "row" if inRow =>
          if !skipRow then
            emitRow(
              RowData(currentRowIndex, currentRowCells.result(), currentRowStyles.result()),
              rowCharacters
            )
          inRow = false
          skipRow = false

        case _ => ()

    // A nonempty formula wins, then inline strings, then <v>. Empty cached values
    // are omitted from formula records, just as on the DOM path.
    private def plainValue(): CellValue =
      inlineValue match
        case Some(text) if isInlineStringType => ruby.annotate(CellValue.Text(text))
        case _ => cachedValue

    private def formulaOrValue(): CellValue =
      val isSharedMaster =
        formulaType.contains("shared") &&
          formulaText.nonEmpty &&
          sharedFormulaIndex.nonEmpty &&
          currentCellARef.exists(ref => sharedFormulaRange.exists(_.contains(ref)))
      val expandedFormula =
        if !formulaType.contains("shared") || isSharedMaster then formulaText
        else
          sharedFormulaIndex match
            // A malformed/missing si cannot identify a group. Preserve a non-empty
            // expression when present, otherwise keep the cell visibly formula-shaped.
            case None => Some(formulaText.getOrElse("#REF!"))
            case Some(index) =>
              sharedFormulaMasters.get(index) match
                case Some(master) =>
                  Some(
                    currentCellARef
                      .filter(ref => master.range.exists(_.contains(ref)))
                      .map(ref => SharedFormula.translate(master, ref))
                      .getOrElse("#REF!")
                  )
                case None =>
                  // The group may be malformed, expired, or physically later in the XML. A
                  // one-pass row stream cannot distinguish those cases without retaining
                  // lifetime history or buffering emitted rows. Use the same visible #REF!
                  // representation that the DOM reader uses for an unresolved group; unlike
                  // the DOM path, this one-pass reader cannot resolve a later master.
                  Some("#REF!")

      // GH-430: array kind attaches only when the record carried text (DOM parity);
      // a dataTable record IS the formula — no text, display expression derived.
      // GH-435: a plain formula keeps its own ca/aca flags.
      val textKind = formulaRecordKind match
        case Some(arr: FormulaKind.ArrayFormula) if formulaText.nonEmpty =>
          FormulaKindCodec
            .withCellMetadata(Some(arr), currentCellMetadata, cellMetadata)
            .getOrElse(arr)
        case Some(plain: FormulaKind.Normal) => plain
        case _ => FormulaKind.Normal()
      val cache = Option.when(cachedValue != CellValue.Empty)(cachedValue)
      formulaRecordKind match
        case Some(dt: FormulaKind.DataTable) =>
          CellValue.Formula(FormulaKind.displayExpression(dt), cache, dt)
        case _ =>
          expandedFormula match
            case Some(formula) =>
              CellValue.Formula(FormulaStorage.fromStored(formula), cache, textKind)
            case None => plainValue()

    private def position(ref: ARef): Long =
      (ref.row.index0.toLong << 32) | ref.col.index0.toLong

    private def evictExpiredSharedMasters(current: ARef): Unit =
      val here = position(current)
      while expirations.headOption.exists(_._1 < here) do
        sharedFormulaMasters.remove(expirations.dequeue()._2)

    /** Cell types whose value may come from an <is> inline string (DOM reader contract). */
    private def isInlineStringType: Boolean =
      currentCellType == "inlineStr" || currentCellType == "str"

    private def parseCellColumn(cellRef: String): Int =
      // Preserve the reader's permissive column-prefix rule, including lowercase
      // references. Avoid allocating the prefix and a folding closure for each cell.
      var i = 0
      var col = 0
      while i < cellRef.length && cellRef.charAt(i).isLetter do
        col = col * 26 + (cellRef.charAt(i).toUpper - 'A' + 1)
        i += 1
      col - 1

    private def interpretCellValue(
      value: StringBuilder,
      cellType: String
    ): CellValue =
      cellType match
        case "s" =>
          SharedStringIndex.parse(value) match
            case Some(idx) if idx < sst.size =>
              sst(idx).fold(CellValue.Text.apply, CellValue.RichText.apply)
            case _ => CellValue.Empty
        case "inlineStr" | "str" => CellValue.Text(XmlUtil.decodeXstring(value.toString))
        case "b" =>
          CellValue.Bool(
            (value.length == 1 && value.charAt(0) == '1') ||
              (value.length == 4 && value.toString.equalsIgnoreCase("true"))
          )
        case "e" =>
          CellError.parse(value.toString).fold(_ => CellValue.Empty, CellValue.Error(_))
        case _ =>
          // Up to 18 ASCII digits always fit in a Long. Preserve scale, exponent and
          // arbitrary precision by using the standard decimal parser for every other form.
          var i = 0
          var n = 0L
          if value.length <= 18 then
            while i < value.length && value.charAt(i) >= '0' && value.charAt(i) <= '9' do
              n = n * 10 + (value.charAt(i) - '0')
              i += 1
          if i > 0 && i == value.length then CellValue.Number(BigDecimal(n))
          else
            val raw = value.toString
            try CellValue.Number(BigDecimal(raw))
            catch
              case _: NumberFormatException =>
                if cellType != "n" && raw.nonEmpty then CellValue.Text(raw)
                else CellValue.Empty
