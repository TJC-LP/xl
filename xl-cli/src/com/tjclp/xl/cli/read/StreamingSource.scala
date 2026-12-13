package com.tjclp.xl.cli.read

import java.nio.file.Path

import cats.effect.{IO, Resource}
import cats.effect.std.NonEmptyHotswap
import cats.syntax.all.*
import fs2.{Chunk, Pull, Stream}
import org.xml.sax.SAXParseException

import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.{CellValue, DateSystem}
import com.tjclp.xl.cli.contract.{CliError, CliException, ErrorCode, Location, Warning}
import com.tjclp.xl.error.{XLError, XLException}
import com.tjclp.xl.io.{ExcelIO, RowData, WorkbookFile}
import com.tjclp.xl.io.streaming.{StringLookup, WorkbookRows, ZipEntryGuard}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.metadata.LightMetadata
import com.tjclp.xl.ooxml.style.WorkbookStyles

/**
 * The `--stream` strategy: the SAX row reader over one worksheet at a time, `styles.xml` loaded
 * once for number formats, `workbook.xml` for the sheet list and dimensions, and the shared-string
 * table parsed ONCE for every read of the run (GH-640: the table spills to disk when it exceeds
 * either the entry or text budget). The three are memoised effects: the first read that needs one
 * pays for it, the next reads — a table's second pass, the header row of `--header-row`, `cell`
 * after `view` — share it. Multi-range views acquire a [[WorkbookRows]] for either file format and
 * additionally probe hidden lines in the requested window. Ordinary streaming reads retain
 * [[Capability.streaming]] and report unavailable fields as unknown.
 *
 * The table is held to the reader's ZIP-bomb limits (`--max-size`, the same `ReaderConfig` the
 * in-memory load honours): a table past them is `SECURITY_ERROR` (exit 3) with the flag to raise as
 * the hint — under `--stream` the flag bounds this one part.
 */
final class StreamingSource private (
  path: Path,
  excel: ExcelIO[IO],
  metadata: IO[LightMetadata],
  sharedStrings: Resource[IO, StringLookup],
  styles: IO[WorkbookStyles],
  binary: IO[Boolean],
  prepared: Option[WorkbookRows[IO]] = None
) extends SheetSource:

  val capabilities: Set[Capability] =
    if prepared.isDefined then Capability.streaming + Capability.Hidden else Capability.streaming

  /** Setup failures belong to the workbook, outside the per-range recovery boundary. */
  override private[read] def forViews: Resource[IO, SheetSource] =
    Resource
      .eval(binary)
      .flatMap {
        case true => excel.binaryWorkbookRows(path)
        case false =>
          (Resource.eval(styles), sharedStrings).tupled.flatMap { (st, strings) =>
            excel.xmlWorkbookRows(path, strings, st)
          }
      }
      .adaptError {
        case e: CliException => e
        case e: XLException =>
          e.error match
            case _: XLError.SecurityError => e
            case _ => StreamingSource.readFailure(path, e)
        case e: ZipEntryGuard.LimitExceeded => XLException(e.error)
        case e => StreamingSource.readFailure(path, e)
      }
      .map { book =>
        new StreamingSource(
          path,
          excel,
          IO.pure(book.directory),
          sharedStrings,
          IO.pure(book.styles),
          binary,
          Some(book)
        )
      }

  def sheets: IO[Vector[SheetName]] = metadata.map(_.sheets.map(_.name))

  /**
   * The worksheet's `<dimension>` as written, else the bounding box of its non-empty cells. A
   * single-cell `<dimension>` is not trusted: Excel writes `<dimension ref="A1"/>` for an EMPTY
   * sheet, which the loaded workbook (no stored cell) reports as no used range, so a one-cell
   * extent is re-derived by the scan — a pass over at most one cell when the declaration is honest,
   * and the right answer when it is not.
   */
  def usedRange(sheet: SheetName): IO[Option[CellRange]] =
    val declared = prepared match
      case Some(book) => book.dimension(sheet)
      case None => metadata.map(_.sheets.find(_.name == sheet).flatMap(_.dimension))
    declared.flatMap {
      case Some(range) if range.width > 1 || range.height > 1 => IO.pure(Some(range))
      case _ => scanBounds(sheet)
    }

  /** The book's date system, from `workbook.xml`: date-formatted serials display in it (#970). */
  private def dateSystem: IO[DateSystem] = metadata.map(meta => DateSystem.of(meta.date1904))

  private def recordsFor(sheet: SheetName, window: Option[CellRange]): Stream[IO, RowData] =
    prepared match
      case Some(book) => book.rows(sheet, window)
      case None =>
        Stream.eval(binary).flatMap {
          case true =>
            window.fold(excel.readSheetStream(path, sheet.value))(r =>
              excel.readSheetStreamRange(path, sheet.value, r)
            )
          case false =>
            Stream
              .resource(sharedStrings)
              .flatMap(table => excel.readXmlRows(path, sheet.value, window, table))
        }

  def rows(sheet: SheetName, window: CellRange): Stream[IO, Vector[CellRecord]] =
    Stream
      .eval((styles, dateSystem).tupled)
      .flatMap((st, system) =>
        StreamingSource.dense(recordsFor(sheet, Some(window)), sheet, window, st, system)
      )
      .handleErrorWith(e => Stream.raiseError[IO](located(sheet)(e)))

  override private[read] def foldNumbers[A](sheet: SheetName, window: CellRange, initial: A)(
    add: (A, BigDecimal) => A
  ): IO[A] =
    // Load the same parts as rows, in the same order, so malformed styles and metadata still fail.
    val rows = recordsFor(sheet, Some(window))
    (styles *> dateSystem *> StreamingSource.foldNumbers(rows, window, initial)(add))
      .adaptError(located(sheet))

  def hiddenLines(sheet: SheetName, window: CellRange): IO[(Set[Int], Set[Int])] =
    prepared match
      case Some(book) => book.hiddenLines(sheet, window).adaptError(located(sheet))
      case None => IO.pure((Set.empty, Set.empty))

  def evaluated(
    sheet: SheetName,
    window: CellRange,
    strict: Boolean,
    warn: Warning => IO[Unit]
  ): IO[RecordGrid] =
    IO.raiseError(
      SheetSource.unsupported(
        "--eval is not supported with --stream (streaming view uses cached values only)",
        "omit --stream to evaluate formulas; use --max-size <MB> for a large file"
      )
    )

  def occupied(sheet: SheetName): Stream[IO, CellRecord] =
    Stream
      .eval((styles, dateSystem).tupled)
      .flatMap((st, system) =>
        recordsFor(sheet, None)
          .flatMap(row => Stream.emits(StreamingSource.records(row, sheet, st, system)))
      )
      .handleErrorWith(e => Stream.raiseError[IO](located(sheet)(e)))

  def detail(sheet: SheetName, ref: ARef, withStyle: Boolean): IO[CellDetail] =
    binary
      .flatMap {
        case true => excel.streamCellDetails(path, sheet.value, ref)
        case false =>
          sharedStrings.use(table =>
            styles.flatMap(st => excel.xmlCellDetails(path, sheet.value, ref, table, st))
          )
      }
      .adaptError(located(sheet))
      .flatMap(details => dateSystem.map(details -> _))
      .map { (details, system) =>
        val style = if withStyle then details.style else None
        CellDetail(
          CellRecord.of(
            sheet,
            ref,
            details.value,
            style,
            hidden = None,
            mergedInto = None,
            dateSystem = system
          ),
          details.comment,
          hyperlink = None,
          // No graph without the workbook: the reader's token list is not the precedent set (a
          // range token plus its endpoints is neither the cells it covers nor exact), so say so
          // instead
          dependencies = None,
          dependents = None
        )
      }

  def render(
    sheet: SheetName,
    window: CellRange,
    spec: RenderSpec,
    warn: Warning => IO[Unit]
  ): IO[String] =
    IO.raiseError(StreamingSource.renderUnsupported(spec))

  /**
   * A worksheet the parser rejects, from any read of `sheet`: `IO_READ` with the parser's message
   * and position, the file and the sheet in `location` — what the loaded reader reports for the
   * same part (GH-635). Every other failure passes as raised.
   */
  private def located(sheet: SheetName): PartialFunction[Throwable, Throwable] =
    case e: ZipEntryGuard.LimitExceeded => XLException(e.error)
    case sax: SAXParseException =>
      CliException(
        CliError(
          ErrorCode.IO_READ,
          s"Parse error at worksheet '${sheet.value}': ${CliError.messageOf(sax)} " +
            s"(line ${sax.getLineNumber}, column ${sax.getColumnNumber})",
          location = Some(Location(Some(path.toString), Some(sheet.value), None, None))
        )
      )
    case other => other

  /** The bounding box of every non-empty streamed cell; `None` when the sheet has none. */
  private def scanBounds(sheet: SheetName): IO[Option[CellRange]] =
    recordsFor(sheet, None).compile
      .fold(Option.empty[(Int, Int, Int, Int)]) { (acc, row) =>
        if row.cells.isEmpty then acc
        else
          val r = row.rowIndex - 1 // rowIndex is 1-based
          val cMin = row.cells.keys.foldLeft(Int.MaxValue)(_ min _)
          val cMax = row.cells.keys.foldLeft(Int.MinValue)(_ max _)
          Some(acc.fold((r, r, cMin, cMax)) { case (r1, r2, c1, c2) =>
            (r1 min r, r2 max r, c1 min cMin, c2 max cMax)
          })
      }
      .map(_.map { case (r1, r2, c1, c2) => CellRange(ARef.from0(c1, r1), ARef.from0(c2, r2)) })
      .adaptError(located(sheet))

object StreamingSource:

  // A table may outlive Reads.run: streamed output pulls rows during Main.emit. The
  // outer command owns that lifetime, including failures before the first pull.
  private[cli] type TableScope = NonEmptyHotswap[IO, StringLookup]

  private[cli] def withScope[A](stream: Boolean)(run: Option[TableScope] => IO[A]): IO[A] =
    if stream then
      NonEmptyHotswap[IO, StringLookup](Resource.pure(StringLookup.loaded(None))).use(scope =>
        run(Some(scope))
      )
    else run(None)

  def apply(
    path: Path,
    excel: ExcelIO[IO],
    config: ReaderConfig,
    scope: Option[TableScope] = None
  ): IO[StreamingSource] =
    val acquire = sharedStrings(path, excel, config)
    // A source used outside a CLI command instead scopes each table to its consuming stream.
    val strings = scope match
      case Some(owner) =>
        memoizedRead(owner.swap(acquire).void).map(ready => Resource.eval(ready) *> owner.get)
      case None => IO.pure(acquire)
    (
      memoizedRead(metadata(path, excel)),
      strings,
      memoizedRead(excel.loadStyles(path)),
      memoizedRead(IO.blocking(WorkbookFile.binary(path, config)))
    ).mapN(new StreamingSource(path, excel, _, _, _, _))

  /**
   * Cache failures as values in the memo's worker, then raise them in the consuming fiber. A fast
   * failing worker can finish before memoize attaches its join, causing the runtime to report the
   * handled error to stderr as well as the caller's normal CLI diagnostic. The worker now always
   * succeeds with its Either; laziness, cancellation and caching of both outcomes stay unchanged.
   */
  private def memoizedRead[A](read: IO[A]): IO[IO[A]] =
    read.attempt.memoize.map(_.rethrow)

  /** The refusal every styled format gets under `--stream`: today's exact text. */
  def renderUnsupported(spec: RenderSpec): CliException =
    SheetSource.unsupported(
      s"--stream not supported for ${spec.format.toString.toLowerCase} (needs styles). " +
        "Remove --stream flag or use markdown/csv/json format.",
      "omit --stream, or use --format markdown, csv or json"
    )

  /** The hint of a shared-string table past `--max-size` under `--stream`. */
  val tableLimitHint: String =
    "raise --max-size <MB> (0 = unlimited) to allow a larger shared-string table under --stream"

  /** `workbook.xml` under the `IO_READ` classification (the metadata reader raises plain text). */
  private def metadata(path: Path, excel: ExcelIO[IO]): IO[LightMetadata] =
    excel.readSheetMetadata(path).adaptError {
      case cli: CliException => cli
      case other => readFailure(path, other)
    }

  private def readFailure(path: Path, error: Throwable): CliException =
    CliException(
      CliError(
        ErrorCode.IO_READ,
        CliError.messageOf(error),
        location = Some(Location.file(path.toString))
      )
    )

  /**
   * The shared-string table under `config`'s ZIP-bomb limits (GH-640): a breach is the reader's own
   * `SecurityError`, coded `SECURITY_ERROR`, with [[tableLimitHint]] — the library's hint names
   * `--stream` as the way out, which this already is.
   */
  private[cli] def sharedStrings(
    path: Path,
    excel: ExcelIO[IO],
    config: ReaderConfig
  ): Resource[IO, StringLookup] =
    excel.xmlStrings(path, config).adaptError { case x: XLException =>
      x.error match
        case security: XLError.SecurityError =>
          CliException(
            CliError(
              security.code,
              security.message,
              hint = Some(tableLimitHint),
              location = Some(Location.file(path.toString)),
              cause = Some(security)
            )
          )
        case _ => x
    }

  /** One streamed row's occupied cells as records, left to right. */
  private def records(
    row: RowData,
    sheet: SheetName,
    styles: WorkbookStyles,
    dateSystem: DateSystem
  ): Vector[CellRecord] =
    row.cells.toVector.sortBy(_._1).map { (col, value) =>
      CellRecord.of(
        sheet,
        ARef.from0(col, row.rowIndex - 1),
        value,
        row.cellStyles.get(col).flatMap(styles.styleAt),
        hidden = None,
        mergedInto = None,
        dateSystem = dateSystem
      )
    }

  /**
   * Stats can skip holes and avoid building display records. The reader can repeat rows, so as in
   * dense the first occurrence wins, even when it is empty. Preserve left-to-right order within
   * each row because decimal addition may round. Probe dense columns directly and sort only the
   * occupied keys of widely spaced cells.
   */
  private[read] def foldNumbers[A](streamed: Stream[IO, RowData], window: CellRange, initial: A)(
    add: (A, BigDecimal) => A
  ): IO[A] =
    val cols = window.start.col.index0 to window.end.col.index0
    val last = window.end.row.index1
    def foldRow(acc: A, row: RowData): A =
      def visit(state: A, col: Int): A =
        row.cells.getOrElse(col, CellValue.Empty) match
          case CellValue.Number(n) => add(state, n)
          case CellValue.Formula(_, Some(CellValue.Number(n)), _) => add(state, n)
          case _ => state
      if row.cells.isEmpty then acc
      else if row.cells.size * 4 >= cols.size then cols.foldLeft(acc)(visit)
      else row.cells.keysIterator.filter(cols.contains).toArray.sorted.foldLeft(acc)(visit)

    streamed
      .takeWhile(_.rowIndex <= last)
      .compile
      .fold((window.start.row.index1, initial)) { (state, row) =>
        if row.rowIndex < state._1 then state
        else (row.rowIndex + 1, foldRow(state._2, row))
      }
      .map(_._2)

  /**
   * The streamed rows of a window as dense records: every row of the window in order, the rows the
   * reader never emitted (no cells) filled with empty records, every column of the window present.
   */
  private[read] def dense(
    streamed: Stream[IO, RowData],
    sheet: SheetName,
    window: CellRange,
    styles: WorkbookStyles,
    dateSystem: DateSystem = DateSystem.Excel1900
  ): Stream[IO, Vector[CellRecord]] =
    val firstRow = window.start.row.index0
    val lastRow = window.end.row.index0
    val cols = (window.start.col.index0 to window.end.col.index0).toVector
    def emptyRow(row: Int): Vector[CellRecord] =
      cols.map(col => CellRecord.empty(sheet, ARef.from0(col, row), hidden = None, None))
    def denseRow(row: RowData, rowIdx: Int): Vector[CellRecord] =
      cols.map { col =>
        val ref = ARef.from0(col, rowIdx)
        row.cells.get(col) match
          case Some(value) =>
            CellRecord.of(
              sheet,
              ref,
              value,
              row.cellStyles.get(col).flatMap(styles.styleAt),
              hidden = None,
              mergedInto = None,
              dateSystem = dateSystem
            )
          case None => CellRecord.empty(sheet, ref, hidden = None, None)
      }
    // A sparse worksheet can omit nearly a million rows. Bound both rows and cells per gap chunk.
    val gapRows = (4096 / cols.size.max(1)).max(1).min(256)
    def gap(from: Int, until: Int): Pull[IO, Vector[CellRecord], Unit] =
      if from >= until then Pull.done
      else
        val end = (from + gapRows).min(until)
        Pull.output(Chunk.from((from until end).map(emptyRow))) >> gap(end, until)
    def go(next: Int, s: Stream[IO, RowData]): Pull[IO, Vector[CellRecord], Unit] =
      s.pull.uncons1.flatMap {
        case Some((row, tail)) =>
          val idx = row.rowIndex - 1
          // The reader is row-ordered: a row past the window ends the pull (its tail is never read);
          // one not after the last emitted row is a duplicate and is skipped
          if idx > lastRow then gap(next, lastRow + 1)
          else if idx < next then go(next, tail)
          else gap(next, idx) >> Pull.output1(denseRow(row, idx)) >> go(idx + 1, tail)
        case None => gap(next, lastRow + 1)
      }
    go(firstRow, streamed).stream
