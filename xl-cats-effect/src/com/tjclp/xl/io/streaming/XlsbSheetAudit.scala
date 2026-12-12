package com.tjclp.xl.io.streaming

import java.io.InputStream
import java.nio.{ByteBuffer, ByteOrder}
import scala.util.boundary, boundary.break
import com.tjclp.xl.addressing.{ARef, Row, Column}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.Biff12
import com.tjclp.xl.ooxml.lint.{Finding, LintCategory}

private[xl] object XlsbSheetAudit:
  private final case class Entry(row: Int, group: Int, offset: Long)

  /** Consume a BIFF12 index one block at a time in row-major order. */
  private final class Index(path: String, in: InputStream, config: ReaderConfig):
    val frames = new XlsbRecordInput(path, in, config, 42, repeatedBegin = true)
    private var rowBase = -1
    private var rowEnd = -1
    private var pending = List.empty[Entry]
    private var ended = false
    def next(): XLResult[Option[Entry]] = boundary:
      def get[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
      while pending.isEmpty && !ended do
        get(frames.next()) match
          case None => break(Left(XLError.ParseError(path, "unterminated worksheet index")))
          case Some(h) if h.kind == 42 =>
            val r = get(frames.prefix(h, 24)); rowBase = get(r.int(0)); rowEnd = get(r.int(4))
            if rowBase < 0 || rowEnd <= rowBase || rowEnd.toLong > rowBase.toLong + 32 || rowEnd > Row.MaxIndex0 + 1
            then break(Left(r.invalid("invalid row-block bounds")))
          case Some(h) if h.kind == 40 =>
            val r = get(frames.prefix(h, 2124))
            val mask = get(r.int(0)); val rows = Integer.bitCount(mask)
            val offsetsAt = 12 + 2 * rows
            if r.payloadSize < offsetsAt then break(Left(r.invalid("truncated worksheet index")))
            val data = ByteBuffer.wrap(r.payloadBytes).order(ByteOrder.LITTLE_ENDIAN)
            val base = data.getLong(4)
            val spans =
              (0 until 32).filter(i => (mask & (1 << i)) != 0).zipWithIndex.flatMap { (rel, i) =>
                val columns = data.getShort(12 + 2 * i) & 0xffff
                (0 until 16).filter(g => (columns & (1 << g)) != 0).map(g => (rowBase + rel, g))
              }
            if h.size != offsetsAt + 4 * spans.size || spans.exists((row, _) => row >= rowEnd) then
              break(Left(r.invalid("invalid indexed row/column counts")))
            pending = spans.zipWithIndex.map { case ((row, group), i) =>
              Entry(row, group, base + Integer.toUnsignedLong(data.getInt(offsetsAt + 4 * i)))
            }.toList
          case Some(h) if h.kind == 277 => get(frames.discard(h)); ended = true
          case Some(h) =>
            break(Left(frames.invalid(h.offset, s"unexpected worksheet index record ${h.kind}")))
      pending match
        case a :: rest => pending = rest; Right(Some(a))
        case Nil => Right(None)

  def strings(
    path: String,
    in: InputStream,
    config: ReaderConfig
  ): XLResult[(Int, Vector[Finding])] = boundary:
    def get[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    val input = new XlsbRecordInput(path, in, config, 159)
    var unique = 0; var total = 0; var count = 0; var ended = false
    while !ended do
      get(input.next()) match
        case None => break(Left(XLError.ParseError(path, "unterminated SST")))
        case Some(h) if h.kind == 159 =>
          val r = get(input.prefix(h, 8)); total = get(r.int(0)); unique = get(r.int(4))
        case Some(h) if h.kind == 160 => get(input.discard(h)); ended = true
        case Some(h) => if h.kind == 19 then count += 1; get(input.discard(h))
    val findings = Option
      .when(total < unique || count != unique || !input.atEnd)(
        Finding(
          path,
          LintCategory.SharedStringOrphan,
          "BrtBeginSst",
          s"declared $total references and $unique unique strings, found $count string records"
        )
      )
      .toList
      .toVector
    Right((count, findings))

  def run(
    path: String,
    in: InputStream,
    index: Option[(String, InputStream)],
    sstSize: Int,
    xfCount: Int,
    config: ReaderConfig
  ): XLResult[Vector[Finding]] = boundary:
    val stream = new XlsbRecordInput(path, in, config)
    val idx = index.map((p, i) => new Index(p, i, config))
    val findings = Vector.newBuilder[Finding]
    def get[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    def report(k: LintCategory, at: Long, msg: String): Unit =
      findings += Finding(path, k, s"byte $at", msg)
    var row = -1; var column = -1; var segment = -1; var cellCount = 0L
    var prefixOffset = Option.empty[Long]
    var inData = false; var finished = false; var end = false
    while !end do
      get(stream.next()) match
        case None => break(Left(XLError.ParseError(path, "worksheet is missing BrtEndSheet")))
        case Some(h) =>
          val metadata = inData && Biff12.cellMetadata(h.kind)
          val cellStart = prefixOffset.getOrElse(h.offset)
          prefixOffset = Option.when(metadata)(cellStart)
          h.kind match
            case 145 =>
              if inData || finished then
                report(LintCategory.ChildOrder, h.offset, "unexpected BrtBeginSheetData");
              inData = true; get(stream.discard(h))
            case 146 =>
              if !inData then
                report(LintCategory.ChildOrder, h.offset, "unexpected BrtEndSheetData");
              inData = false; finished = true; get(stream.discard(h))
            case 130 => get(stream.discard(h)); end = true
            case 0 if inData =>
              val r = get(stream.prefix(h, 4)); val next = get(r.int(0))
              if next <= row || next < 0 || next > Row.MaxIndex0 then
                report(LintCategory.RefOutOfBounds, h.offset, s"invalid row $next after $row")
              row = next; column = -1; segment = -1
            case k if inData && Biff12.cell(k) =>
              val r = get(get(stream.prefix(h, 12)).explicitCell(column + 1));
              val col = get(r.int(0));
              val xf = get(r.int(4)) & 0xffffff
              cellCount += 1
              if config.maxCellCount > 0 && cellCount > config.maxCellCount then
                break(Left(XLError.SecurityError(s"$path exceeds the configured cell limit")))
              if row < 0 || col < 0 || col > Column.MaxIndex0 || col <= column then
                report(
                  LintCategory.RefOutOfBounds,
                  h.offset,
                  s"invalid column $col after $column in row $row"
                )
              if xf >= xfCount then
                report(
                  LintCategory.BinaryStructure,
                  h.offset,
                  s"cell style $xf is outside the $xfCount cell XFs"
                )
              if r.kind == 7 then
                val id = get(r.int(8))
                if id < 0 || id >= sstSize then
                  report(
                    LintCategory.SharedStringOrphan,
                    h.offset,
                    s"cell refers to unavailable shared string $id"
                  )
              column = col
              if segment != col / 1024 then
                segment = col / 1024
                idx.foreach { index =>
                  val expected = get(index.next())
                  val actual = Entry(row, segment, cellStart)
                  if !expected.contains(actual) then
                    report(
                      LintCategory.WorksheetIndex,
                      h.offset,
                      s"index entry $expected disagrees with $actual"
                    )
                }
            case 428 if inData =>
              val r = get(stream.prefix(h, 16)); val firstRow = get(r.int(0));
              val lastRow = get(r.int(4)); val firstCol = get(r.int(8));
              val lastCol = get(r.int(12))
              if firstRow <= 0 || firstCol <= 0 || firstRow > lastRow || firstCol > lastCol || lastRow > Row.MaxIndex0 || lastCol > Column.MaxIndex0
              then
                report(
                  LintCategory.DataTableTorn,
                  h.offset,
                  s"BrtTable range ($firstRow,$firstCol)..($lastRow,$lastCol) needs a preceding input row and column"
                )
            case _ => get(stream.discard(h))
    if !finished || inData || !stream.atEnd then
      report(LintCategory.BinaryStructure, 0, "invalid sheet envelope or trailing data")
    idx.foreach(i =>
      if get(i.next()).isDefined then
        report(
          LintCategory.WorksheetIndex,
          0,
          "worksheet index contains entries beyond the cell table"
        )
    )
    Right(findings.result())
