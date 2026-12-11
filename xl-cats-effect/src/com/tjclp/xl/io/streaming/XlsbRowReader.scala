package com.tjclp.xl.io.streaming

import java.io.{BufferedInputStream, InputStream}
import java.nio.file.Path
import scala.annotation.tailrec
import scala.collection.mutable
import scala.util.boundary
import scala.util.boundary.break
import scala.util.control.NonFatal

import cats.effect.{Resource, Sync}
import cats.syntax.all.*
import fs2.{Chunk, Pull, Stream}

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.cells.{ArrayMode, Cell, CellValue, FormulaKind}
import com.tjclp.xl.error.{XLError, XLException, XLResult}
import com.tjclp.xl.io.RowData
import com.tjclp.xl.ooxml.{CellMetadataIndex, CellMetadataLookup}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.{Biff12, XlsbFormula, XlsbParts, XlsbRichString, XlsbSheetFormulas}
import com.tjclp.xl.styles.font.Font

/**
 * Pull-driven BIFF12 worksheet rows. The caller owns the catalog, shared strings and ZIP entry
 * guard. Retains a bounded batch of rows, one record and a cache of active formula groups.
 * Overlapping groups beyond the cache budget spill to disk.
 */
private[xl] object XlsbRowReader:
  def rows[F[_]: Sync](
    path: String,
    input: Resource[F, InputStream],
    strings: Int => Option[CellValue],
    context: XlsbFormula.Context,
    fonts: Vector[Font],
    styleCount: Int,
    config: ReaderConfig,
    range: Option[CellRange] = None,
    dynamicMetadata: Map[Int, ArrayMode.Dynamic] = Map.empty,
    runProperties: Vector[Option[String]] = Vector.empty,
    spillDir: Option[Path] = None,
    metadataLookup: Option[CellMetadataLookup] = None
  ): Stream[F, RowData] =
    val groups = Resource.fromAutoCloseable(Sync[F].delay(new XlsbFormulaIndex(spillDir)))
    Stream
      .resource(input.product(groups))
      .flatMap { (in, active) =>
        val source = new XlsbRecordInput(path, new BufferedInputStream(in), config)
        val scanner =
          new Scanner(
            source,
            strings,
            context,
            fonts,
            styleCount,
            config,
            range,
            metadataLookup.getOrElse(CellMetadataIndex(dynamicMetadata)),
            runProperties,
            active
          )
        // Start with one row for first-row probes, then amortize the blocking-pool handoff.
        // A failure belongs after any completed rows, even if the consumer takes only a prefix.
        def loop(limit: Int): Pull[F, RowData, Unit] =
          Pull.eval(Sync[F].interruptibleMany(scanner.batch(limit))).flatMap { (rows, failure) =>
            Pull.output(rows) >> (failure match
              case Some(e) => Pull.raiseError[F](XLException(e))
              case None if rows.isEmpty => Pull.done
              case None => loop((limit * 2).min(128)))
          }
        loop(1).stream
      }
      .handleErrorWith(e => Stream.raiseError[F](XLException(error(e))))

  /** Declared BrtWsDim. End the probe before reading a cell even when the declaration is absent. */
  def dimension[F[_]: Sync](
    path: String,
    input: Resource[F, InputStream],
    config: ReaderConfig
  ): F[XLResult[Option[CellRange]]] =
    input
      .use(in => Sync[F].interruptibleMany(dimensionOf(path, in, config)))
      .attempt
      .map(_.left.map(error).flatten)

  /** Synchronous probe for an already-open, guarded worksheet entry. The caller owns the stream. */
  def dimensionOf(
    path: String,
    in: InputStream,
    config: ReaderConfig
  ): XLResult[Option[CellRange]] =
    try scanDimension(new XlsbRecordInput(path, in, config))
    catch case NonFatal(e) => Left(error(e))

  private def error(e: Throwable): XLError = e match
    case e: XLException => e.error
    case limit: ZipEntryGuard.LimitExceeded => limit.error
    case _ => XLError.IOError(Option(e.getMessage).getOrElse(e.toString))

  private def requireRight[A, B](v: XLResult[A])(using boundary.Label[XLResult[B]]): A =
    v.fold(e => break(Left(e)), identity)

  private def readDimension(
    input: XlsbRecordInput,
    h: XlsbRecordInput.Header
  ): XLResult[CellRange] =
    XlsbParts
      .checkDimensionSize(h.size, reason => input.invalid(h.offset, reason))
      .flatMap(_ => input.read(h).flatMap(XlsbParts.dimension))

  private def scanDimension(input: XlsbRecordInput): XLResult[Option[CellRange]] = boundary:
    while true do
      requireRight(input.next()) match
        case None => break(Left(input.invalid(0, "incomplete worksheet")))
        case Some(h) if h.kind == 145 || h.kind == 130 => break(Right(None))
        case Some(h) if h.kind == 148 => break(readDimension(input, h).map(Some(_)))
        case Some(h) => requireRight(input.discard(h))
    Right(None)

  private final class Scanner(
    input: XlsbRecordInput,
    strings: Int => Option[CellValue],
    context: XlsbFormula.Context,
    fonts: Vector[Font],
    styleCount: Int,
    config: ReaderConfig,
    range: Option[CellRange],
    dynamicMetadata: CellMetadataLookup,
    runProperties: Vector[Option[String]],
    active: XlsbFormulaIndex
  ):
    import XlsbSheetFormulas.Group
    private val firstRow = range.fold(0)(_.rowStart.index0)
    private val lastRow = range.fold(Row.MaxIndex0)(_.rowEnd.index0)
    private val firstCol = range.fold(0)(_.colStart.index0)
    private val lastCol = range.fold(Column.MaxIndex0)(_.colEnd.index0)
    private val cells = mutable.Map.empty[Int, CellValue]
    private val styles = mutable.Map.empty[Int, Int]
    private val pending = mutable.ArrayBuffer.empty[(Cell, ARef, Boolean, Vector[Byte])]
    private var row = -1
    private var lastColumn = -1
    private var precedingFormula: Option[ARef] = None
    private var count = 0L
    private var inside = false
    private var metadataIndex = 0
    private var cellArrayMode: ArrayMode = ArrayMode.Legacy
    private var closedData = false
    private var done = false

    // Check between rows, so a single wide row can exceed the target. Shared strings and
    // expanded formulas can be far larger than their on-disk references.
    private val batchBytes = 64 * 1024
    private var expandedBytes = 0L

    def batch(limit: Int): (Chunk[RowData], Option[XLError]) =
      val start = input.position
      expandedBytes = 0L
      val rows = Vector.newBuilder[RowData]
      @tailrec
      def fill(remaining: Int): Option[XLError] =
        if remaining == 0 || done || input.position - start + expandedBytes >= batchBytes then None
        else
          next() match
            case Right(Some(row)) => rows += row; fill(remaining - 1)
            case Right(None) => None
            case Left(e) => Some(e)
      val failure =
        try fill(limit)
        catch case NonFatal(e) => Some(error(e))
      (Chunk.from(rows.result()), failure)

    private def account(value: CellValue): Unit = value match
      case CellValue.Text(text) => expandedBytes += 2L * text.length
      case CellValue.Formula(text, _, FormulaKind.OpaqueBinary(reason, tokens, _)) =>
        expandedBytes += 2L * (text.length + reason.length) + tokens.length
      case CellValue.Formula(text, _, _) => expandedBytes += 2L * text.length
      case CellValue.RichText(_) => expandedBytes = batchBytes // runs can carry arbitrary metadata
      case _ => ()

    private def savedRow: Boolean = row >= firstRow && row <= lastRow
    private def flush(): XLResult[Option[RowData]] = boundary:
      val result = Option.when(savedRow) {
        pending.foreach { (cell, anchor, ca, raw) =>
          val value = requireRight(
            XlsbSheetFormulas.member(
              cell,
              anchor,
              ca,
              raw,
              requireRight(active.get(anchor)),
              context
            )
          )
          account(value.value)
          cells.update(value.ref.col.index0, value.value)
        }
        RowData(row + 1, cells.toMap, styles.toMap)
      }
      cells.clear()
      styles.clear()
      pending.clear()
      Right(result)

    private def remember(record: Biff12.Record): XLResult[Unit] = boundary:
      val g = requireRight(XlsbSheetFormulas.readGroup(record, cellArrayMode))
      val r = g.range
      val master = requireRight(XlsbSheetFormulas.groupAnchor(record, g, precedingFormula))
      if active.contains(master) then Left(record.invalid("duplicate formula group master"))
      else
        if r.rowEnd.index0 >= firstRow && r.colStart.index0 <= lastCol && r.colEnd.index0 >= firstCol
        then
          active.insert(master, g, record)
          g match
            case Group.Table(_, dt) if savedRow =>
              val col = r.start.col.index0
              cells.get(col).foreach { v =>
                val saved = v match
                  case CellValue.Formula(_, cache, _) => cache
                  case other => Some(other)
                cells.update(col, CellValue.Formula(FormulaKind.displayExpression(dt), saved, dt))
              }
            case _ => ()
        Right(())

    private def visitColumn(h: XlsbRecordInput.Header, col: Int): XLResult[Unit] =
      if col <= lastColumn || col < 0 || col > Column.MaxIndex0 then
        Left(input.invalid(h.offset, s"invalid or out-of-order column $col"))
      else
        lastColumn = col
        precedingFormula = Option.when(h.kind >= 8 && h.kind <= 11)(ARef.from0(col, row))
        Right(())

    private def cell(h: XlsbRecordInput.Header): XLResult[Unit] = boundary:
      if row < 0 then break(Left(input.invalid(h.offset, "cell without a current row")))
      // Zero means no metadata. Probing page zero between high-index anchors would evict
      // the useful page of the spilled directory for every ordinary cell in a row.
      cellArrayMode =
        if metadataIndex <= 0 then ArrayMode.Legacy
        else dynamicMetadata.get(metadataIndex).getOrElse(ArrayMode.Legacy)
      metadataIndex = 0
      count += 1
      if config.maxCellCount > 0 && count > config.maxCellCount then
        break(Left(XLError.SecurityError(s"cell count exceeds limit ${config.maxCellCount}")))
      val compact = Biff12.shortCell(h.kind)
      if !compact && h.size < 8 then break(Left(input.invalid(h.offset, "truncated cell header")))
      val r =
        if !compact && input.fitsScratch(h) then
          // Read small records in one pass even outside the window. Validate the column
          // before allocating any larger payload, discarding unselected cells in bounded pieces.
          val record = requireRight(input.readTransient(h))
          val index = requireRight(record.int(0))
          requireRight(visitColumn(h, index))
          if !savedRow || index < firstCol || index > lastCol then break(Right(()))
          record
        else
          val index = if compact then lastColumn + 1 else requireRight(input.peekColumn(h))
          requireRight(visitColumn(h, index))
          if !savedRow || index < firstCol || index > lastCol then break(input.discard(h))
          requireRight(requireRight(input.readTransient(h)).explicitCell(index))
      val col = lastColumn
      val style = requireRight(r.int(4)) & 0xffffff
      if style >= styleCount then break(Left(r.invalid(s"invalid cell style $style")))
      val value = requireRight(
        XlsbParts.cachedCellValue(
          r,
          strings,
          rec =>
            XlsbRichString.read(rec, 8, fonts, config.maxStringLength, runProperties).map(_.value),
          config.maxStringLength
        )
      )
      val v =
        if h.kind < 8 || h.kind > 11 then value
        else
          val c = Cell(ARef.from0(col, row), value)
          val (parsed, ca) = requireRight(XlsbSheetFormulas.parseCell(r, c, context))
          parsed match
            case XlsbFormula.Decoded.SharedAnchor(anchor, raw) =>
              precedingFormula = Option.when(anchor == c.ref)(anchor)
              pending += ((c, anchor, ca, raw))
              value
            case other =>
              precedingFormula = None
              XlsbSheetFormulas.typed(c, other, FormulaKind.Normal(ca = ca), None).value
      account(v)
      cells.update(col, v)
      if style != 0 then styles.update(col, style)
      Right(())

    private def next(): XLResult[Option[RowData]] = boundary:
      while !done do
        requireRight(input.next()) match
          case None => break(Left(input.invalid(0, "missing worksheet end record")))
          case Some(h) =>
            h.kind match
              case 148 => requireRight(readDimension(input, h)); ()
              case 145 if !inside && !closedData =>
                requireRight(input.discard(h)); inside = true
              case 146 if inside =>
                requireRight(input.discard(h)); inside = false; closedData = true
                val prev = requireRight(flush()); row = -1
                if prev.nonEmpty then break(Right(prev))
              case 145 | 146 =>
                break(Left(input.invalid(h.offset, "unexpected sheetData boundary")))
              case 130 =>
                if !closedData then
                  break(Left(input.invalid(h.offset, "missing complete sheetData")))
                requireRight(input.discard(h))
                if !input.atEnd then
                  break(Left(input.invalid(h.offset, "data after worksheet end")))
                done = true
              case 0 if inside =>
                val r = requireRight(input.readTransient(h, 4))
                val index = requireRight(r.int(0))
                if index <= row || index < 0 || index > Row.MaxIndex0 then
                  break(Left(r.invalid(s"invalid or out-of-order row $index")))
                val prev = requireRight(flush())
                metadataIndex = 0
                row = index; lastColumn = -1; precedingFormula = None
                active.advance(row)
                if row > lastRow then done = true
                if prev.nonEmpty then break(Right(prev))
              case k if inside && Biff12.cell(k) => requireRight(cell(h))
              case 49 if inside =>
                metadataIndex = requireRight(requireRight(input.readTransient(h, 4)).int(0))
              case 426 | 427 | 428 if inside =>
                requireRight(remember(requireRight(input.read(h))))
              case _ => requireRight(input.discard(h))
      Right(None)
