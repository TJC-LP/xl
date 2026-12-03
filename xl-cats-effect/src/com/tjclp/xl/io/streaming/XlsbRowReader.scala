package com.tjclp.xl.io.streaming

import java.io.{BufferedInputStream, InputStream}
import scala.collection.mutable
import scala.util.boundary
import scala.util.boundary.break

import cats.effect.{Resource, Sync}
import cats.syntax.all.*
import fs2.Stream

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.cells.{ArrayMode, Cell, CellValue, FormulaKind}
import com.tjclp.xl.error.{XLError, XLException, XLResult}
import com.tjclp.xl.io.RowData
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.{Biff12, XlsbFormula, XlsbParts, XlsbRichString, XlsbSheetFormulas}
import com.tjclp.xl.styles.font.Font

/**
 * Pull-driven BIFF12 worksheet rows. The caller owns the catalog, shared strings and ZIP entry
 * guard. Only one row, one record and shared/array groups intersecting later rows are retained.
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
    runProperties: Vector[Option[String]] = Vector.empty
  ): Stream[F, RowData] =
    Stream
      .resource(input)
      .flatMap { in =>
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
            dynamicMetadata,
            runProperties
          )
        Stream
          .repeatEval(
            Sync[F]
              .interruptibleMany(scanner.next())
              .flatMap(r => Sync[F].fromEither(r.left.map(XLException(_))))
          )
          .unNoneTerminate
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
    catch case scala.util.control.NonFatal(e) => Left(error(e))

  private def error(e: Throwable): XLError = e match
    case e: XLException => e.error
    case limit: ZipEntryGuard.LimitExceeded => limit.error
    case _ => XLError.IOError(Option(e.getMessage).getOrElse(e.toString))

  private def requireRight[A, B](v: XLResult[A])(using boundary.Label[XLResult[B]]): A =
    v.fold(e => break(Left(e)), identity)

  private def scanDimension(input: XlsbRecordInput): XLResult[Option[CellRange]] = boundary:
    while true do
      requireRight(input.next()) match
        case None => break(Left(input.invalid(0, "incomplete worksheet")))
        case Some(h) if h.kind == 145 || h.kind == 130 => break(Right(None))
        case Some(h) if h.kind == 148 =>
          val r = requireRight(input.prefix(h, 16))
          val firstRow = requireRight(r.int(0))
          val lastRow = requireRight(r.int(4))
          val firstCol = requireRight(r.int(8))
          val lastCol = requireRight(r.int(12))
          if firstRow < 0 || firstRow > lastRow || lastRow > Row.MaxIndex0 || firstCol < 0 || firstCol > lastCol || lastCol > Column.MaxIndex0
          then break(Left(r.invalid("invalid declared worksheet dimension")))
          break(
            Right(Some(CellRange(ARef.from0(firstCol, firstRow), ARef.from0(lastCol, lastRow))))
          )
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
    dynamicMetadata: Map[Int, ArrayMode.Dynamic],
    runProperties: Vector[Option[String]]
  ):
    import XlsbSheetFormulas.Group
    private val firstRow = range.fold(0)(_.rowStart.index0)
    private val lastRow = range.fold(Row.MaxIndex0)(_.rowEnd.index0)
    private val firstCol = range.fold(0)(_.colStart.index0)
    private val lastCol = range.fold(Column.MaxIndex0)(_.colEnd.index0)
    private val cells = mutable.Map.empty[Int, CellValue]
    private val styles = mutable.Map.empty[Int, Int]
    private val pending = mutable.ArrayBuffer.empty[(Cell, ARef, Boolean, Vector[Byte])]
    private val active = mutable.Map.empty[ARef, Group]
    private val expiry =
      mutable.PriorityQueue.empty[(Int, ARef)](using Ordering.by[(Int, ARef), Int](_._1).reverse)
    private var row = -1
    private var lastColumn = -1
    private var count = 0L
    private var inside = false
    private var metadataIndex = 0
    private var cellArrayMode: ArrayMode = ArrayMode.Legacy
    private var closedData = false
    private var done = false

    private def savedRow: Boolean = row >= firstRow && row <= lastRow
    private def flush(): XLResult[Option[RowData]] = boundary:
      val result = Option.when(savedRow) {
        pending.foreach { (cell, anchor, ca, raw) =>
          val value = requireRight(
            XlsbSheetFormulas.member(cell, anchor, ca, raw, active.get(anchor), context)
          )
          cells.update(value.ref.col.index0, value.value)
        }
        RowData(row + 1, cells.toMap, styles.toMap)
      }
      cells.clear()
      styles.clear()
      pending.clear()
      Right(result)

    private def remember(g: Group): XLResult[Unit] =
      val r = g.range
      if r.rowStart.index0 != row || active.contains(r.start) then
        Left(XLError.ParseError(r.start.toA1, "formula group is not at its master row"))
      else
        if r.rowEnd.index0 >= firstRow && r.colStart.index0 <= lastCol && r.colEnd.index0 >= firstCol
        then
          active.update(r.start, g)
          expiry.enqueue((r.rowEnd.index0, r.start))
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

    private def cell(h: XlsbRecordInput.Header): XLResult[Unit] = boundary:
      if row < 0 then break(Left(input.invalid(h.offset, "cell without a current row")))
      cellArrayMode = dynamicMetadata.getOrElse(metadataIndex, ArrayMode.Legacy)
      metadataIndex = 0
      count += 1
      if config.maxCellCount > 0 && count > config.maxCellCount then
        break(Left(XLError.SecurityError(s"cell count exceeds limit ${config.maxCellCount}")))
      if !savedRow then break(input.discard(h))
      val col =
        if Biff12.shortCell(h.kind) then lastColumn + 1 else requireRight(input.peekColumn(h))
      if col <= lastColumn || col < 0 || col > Column.MaxIndex0 then
        break(Left(input.invalid(h.offset, s"invalid or out-of-order column $col")))
      lastColumn = col
      if col < firstCol || col > lastCol then break(input.discard(h))
      val r = requireRight(requireRight(input.read(h)).explicitCell(col))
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
              pending += ((c, anchor, ca, raw))
              value
            case other => XlsbSheetFormulas.typed(c, other, FormulaKind.Normal(ca = ca), None).value
      cells.update(col, v)
      if style != 0 then styles.update(col, style)
      Right(())

    def next(): XLResult[Option[RowData]] = boundary:
      while !done do
        requireRight(input.next()) match
          case None => break(Left(input.invalid(0, "missing worksheet end record")))
          case Some(h) =>
            h.kind match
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
                val r = requireRight(input.prefix(h, 4))
                val index = requireRight(r.int(0))
                if index <= row || index < 0 || index > Row.MaxIndex0 then
                  break(Left(r.invalid(s"invalid or out-of-order row $index")))
                val prev = requireRight(flush())
                metadataIndex = 0
                row = index; lastColumn = -1
                while expiry.headOption.exists(_._1 < row) do active.remove(expiry.dequeue()._2)
                if row > lastRow then done = true
                if prev.nonEmpty then break(Right(prev))
              case k if inside && Biff12.cell(k) => requireRight(cell(h))
              case 49 if inside =>
                metadataIndex = requireRight(requireRight(input.prefix(h, 4)).int(0))
              case 426 | 427 | 428 if inside =>
                requireRight(
                  remember(
                    requireRight(
                      XlsbSheetFormulas.readGroup(requireRight(input.read(h)), cellArrayMode)
                    )
                  )
                )
              case _ => requireRight(input.discard(h))
      Right(None)
