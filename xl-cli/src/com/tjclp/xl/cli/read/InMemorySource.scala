package com.tjclp.xl.cli.read

import cats.effect.IO
import cats.syntax.all.*
import fs2.{Chunk, Stream}

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.{Cell, CellValue, DateSystem, FormulaKind}
import com.tjclp.xl.cli.MemoryGuard
import com.tjclp.xl.cli.ViewFormat
import com.tjclp.xl.cli.contract.{CliError, CliException, ErrorCode, Location, Warning, WarningCode}
import com.tjclp.xl.cli.helpers.Resolve
import com.tjclp.xl.cli.output.{Convergence, RendererCommon}
import com.tjclp.xl.cli.raster.{RasterFormat, RasterizerChain}
import com.tjclp.xl.formula.{Clock, DependencyGraph, SheetEvaluator}
import com.tjclp.xl.formula.eval.{CfEvaluation, LiveRender}
import com.tjclp.xl.ooxml.worksheet.CfRenderLift
import com.tjclp.xl.styles.CellStyle

/**
 * The loaded-workbook strategy: every capability. Records are projected straight from the `Sheet`;
 * `view --eval` evaluates the window's formulas (and their closure) with the workbook as
 * cross-sheet context; `cell` walks the bounded cross-sheet graph.
 */
final class InMemorySource(wb: Workbook) extends SheetSource:

  val capabilities: Set[Capability] = Capability.inMemory

  /** The book's date system: its date-formatted serials display in it (#970). */
  private val dateSystem: DateSystem = DateSystem.of(wb.metadata.date1904)

  def sheets: IO[Vector[SheetName]] = IO.pure(wb.sheets.map(_.name))

  def usedRange(sheet: SheetName): IO[Option[CellRange]] =
    named(sheet).map(InMemorySource.dimension)

  def rows(sheet: SheetName, window: CellRange): Stream[IO, Vector[CellRecord]] =
    Stream.eval(named(sheet)).flatMap(s => InMemorySource.rows(s, window, dateSystem))

  def hiddenLines(sheet: SheetName, window: CellRange): IO[(Set[Int], Set[Int])] =
    named(sheet).map(InMemorySource.hiddenLines(_, window))

  override def grid(sheet: SheetName, window: CellRange): IO[RecordGrid] =
    named(sheet).map(InMemorySource.grid(_, window, dateSystem))

  def evaluated(
    sheet: SheetName,
    window: CellRange,
    strict: Boolean,
    warn: Warning => IO[Unit]
  ): IO[RecordGrid] =
    named(sheet).flatMap { s =>
      InMemorySource
        .evaluateSheetFormulas(s, Some(wb), window, strict, warn)
        .map(InMemorySource.grid(_, window, dateSystem))
    }

  def occupied(sheet: SheetName): Stream[IO, CellRecord] =
    Stream.eval(named(sheet)).flatMap { s =>
      // A cell that holds no value — a style-only record — is not occupied: the streaming reader
      // never emits one, and `search` has nothing to match in it. Row-major order over a hash map
      // means a sort; the key is one primitive per cell
      val ordered = s.cells.iterator
        .filter(InMemorySource.holdsValue)
        .map(cell => cell.ref -> cell)
        .toVector
        .sortBy { (ref, _) => InMemorySource.rowMajor(ref) }
      val merges = InMemorySource.MergeIndex(s.mergedRanges)
      val hidden = InMemorySource.HiddenLines(s)
      Stream.emits(ordered).map { (ref, cell) =>
        CellRecord.of(
          s.name,
          ref,
          cell.value,
          InMemorySource.styleOf(s, cell),
          Some(hidden.contains(ref)),
          merges.at(ref),
          dateSystem
        )
      }
    }

  def detail(sheet: SheetName, ref: ARef, withStyle: Boolean): IO[CellDetail] =
    named(sheet).map { s =>
      val cell = s.cells.get(ref)
      // A position with no record shows its row's or column's style, as in Excel (GH-1003)
      val style =
        if withStyle then cell.orElse(s.axisStyledEmpty(ref)).flatMap(InMemorySource.styleOf(s, _))
        else None
      val record = CellRecord.of(
        s.name,
        ref,
        cell.fold(CellValue.Empty)(_.value),
        style,
        Some(InMemorySource.isHidden(s, ref)),
        s.getMergedRange(ref),
        dateSystem
      )
      // ADR-017 §2.10: the bounded cross-sheet graph — precedents as declared (each named cell,
      // each range as one entry: what `deps --depth 1` lists, without its counts, so the line
      // stays pasteable), dependents through the symbolic range index. Same-sheet refs are
      // unqualified; cross-sheet ones carry the sheet spelled as a formula would (`QualifiedRef`'s
      // own rendering, the printer `deps` uses): `'On-Premise'!G9`, not `On-Premise!G9` (GH-609).
      // Ordered by (sheet, row, column) BEFORE rendering, so the order owes nothing to quoting.
      val current = DependencyGraph.QualifiedRef(s.name, ref)
      val graph = QualifiedGraph.of(wb)
      def show(q: DependencyGraph.QualifiedRef): String =
        if q.sheet == s.name then q.ref.toA1 else q.toString
      def listed(qs: Iterable[DependencyGraph.QualifiedRef]): Vector[String] =
        qs.toVector.sortBy(q => (q.sheet.value, q.ref.row.index0, q.ref.col.index0)).map(show)
      val declared = graph.declaredPrecedentsOf(current).map {
        case QualifiedGraph.Node.Cell(q) => show(q)
        case QualifiedGraph.Node.Range(r) => if r.sheet == s.name then r.a1 else r.toString
      }
      CellDetail(
        record,
        s.getComment(ref),
        // #931: the cell's own link, else the range hyperlink covering it
        s.hyperlinkAt(ref).map(_.target),
        Some(declared),
        Some(listed(graph.dependentsOf(current)))
      )
    }

  def render(
    sheet: SheetName,
    window: CellRange,
    spec: RenderSpec,
    warn: Warning => IO[Unit]
  ): IO[String] =
    named(sheet).flatMap { s =>
      val theme = wb.metadata.theme
      // GH-497: the pictures paint conditional formatting as Excel does — the rules the reader
      // preserved typed where xl can paint them — from the values they draw
      val lifted =
        if s.conditionalFormats.isEmpty then s
        else s.copy(conditionalFormats = CfRenderLift.lift(s.conditionalFormats))
      // `gate` is whether an evaluation failure is the --strict gate or an EVAL_FAILED warning.
      // Under --eval the formulas the paint reads are live too, so it never depends on the window
      def evaluated(gate: Boolean): IO[Sheet] =
        if spec.evalFormulas then
          InMemorySource.evaluateFormulas(
            lifted,
            LiveRender.evaluate(lifted, window, Clock.system, Some(wb)),
            gate,
            warn
          )
        else IO.pure(lifted)
      // the rendered sheet is the cross-sheet context: cached values, or live under --eval
      def painted(rendered: Sheet): IO[CfOverlay] =
        if rendered.conditionalFormats.isEmpty then IO.pure(CfOverlay.empty)
        else
          InMemorySource.conditionalPaint(
            rendered.evaluateConditionalFormats(window, Some(wb.put(rendered)), Clock.system),
            warn
          )
      def toSvg(rendered: Sheet, overlay: CfOverlay): IO[String] =
        MemoryGuard.blocking(
          SvgRenderer.toSvg(
            rendered,
            window,
            includeStyles = true,
            theme = theme,
            showLabels = spec.showLabels,
            showGridlines = spec.showGridlines,
            overlay = overlay,
            dateSystem = dateSystem
          )
        )
      spec.format match
        // The renders build the whole window's markup at once: under the memory guard (GH-636)
        case ViewFormat.Html =>
          evaluated(spec.strict).flatMap { s =>
            painted(s).flatMap { overlay =>
              MemoryGuard.blocking(
                HtmlRenderer.toHtml(
                  s,
                  window,
                  includeStyles = true,
                  includeComments = true,
                  theme = theme,
                  applyPrintScale = spec.printScale,
                  showLabels = spec.showLabels,
                  overlay = overlay,
                  dateSystem = dateSystem
                )
              )
            }
          }
        case ViewFormat.Svg =>
          evaluated(spec.strict).flatMap(s => painted(s).flatMap(toSvg(s, _)))
        case ViewFormat.Png | ViewFormat.Jpeg | ViewFormat.WebP | ViewFormat.Pdf =>
          spec.rasterOutput match
            case None =>
              IO.raiseError(
                CliException(
                  CliError.usage(
                    s"--raster-output required for ${spec.format.toString.toLowerCase} format (binary output cannot go to stdout)",
                    None
                  )
                )
              )
            case Some(outputPath) =>
              // Raster formats have never gated on --strict: an evaluation failure warns
              evaluated(false).flatMap { rendered =>
                painted(rendered)
                  .flatMap(toSvg(rendered, _))
                  .flatMap { svg =>
                    val rasterFormat = spec.format match
                      case ViewFormat.Jpeg => RasterFormat.Jpeg(spec.quality)
                      case ViewFormat.WebP => RasterFormat.WebP
                      case ViewFormat.Pdf => RasterFormat.Pdf
                      case _ => RasterFormat.Png
                    RasterizerChain
                      .convert(svg, outputPath, rasterFormat, spec.dpi, spec.rasterizer)
                      .map { used =>
                        s"Exported: $outputPath (${spec.format.toString.toLowerCase}, ${spec.dpi} DPI, $used)"
                      }
                  }
              }
        case ViewFormat.Markdown | ViewFormat.Json | ViewFormat.Ndjson | ViewFormat.Csv =>
          IO.raiseError(
            CliException(
              CliError(
                ErrorCode.INTERNAL,
                s"render called for the table format ${spec.format.toString.toLowerCase}"
              )
            )
          )
    }

  private def named(sheet: SheetName): IO[Sheet] =
    IO.fromEither(Resolve.named(wb, sheet).left.map(CliException(_)))

object InMemorySource:

  /**
   * The conditional-format paint of a render (GH-497): `evaluate`'s overlay, each rule it could not
   * paint warned as CF_NOT_RENDERED. The effect boundary of a CF step: an evaluation that throws —
   * an evaluator defect, a stack overflow on a deep formula — degrades to an unpainted picture and
   * one CF_NOT_RENDERED, never INTERNAL; a typed CLI failure (RESOURCE_LIMIT from the memory guard)
   * is re-raised.
   */
  def conditionalPaint(evaluate: => CfEvaluation, warn: Warning => IO[Unit]): IO[CfOverlay] =
    def unpainted(e: Throwable): IO[CfOverlay] =
      val detail = Option(e.getMessage).fold("")(m => s": $m")
      warn(
        Warning(
          WarningCode.CF_NOT_RENDERED,
          s"conditional formatting not rendered: its evaluation failed " +
            s"(${e.getClass.getSimpleName}$detail); the view is drawn without it"
        )
      ).as(CfOverlay.empty)
    MemoryGuard
      .blocking {
        // Fatal to the effect runtime once it escapes the thunk, so caught inside it
        try Right(evaluate)
        catch case e: StackOverflowError => Left(e)
      }
      .attempt
      .flatMap {
        case Right(Right(evaluation)) =>
          evaluation.unevaluated
            .traverse_(u => warn(Warning(WarningCode.CF_NOT_RENDERED, u.message)))
            .as(evaluation.overlay)
        case Right(Left(overflow)) => unpainted(overflow)
        case Left(typed: CliException) => IO.raiseError(typed)
        case Left(other) => unpainted(other)
      }

  /** The projection of a loaded sheet's window: what the sheet-based renderer adapters use. */
  def grid(
    sheet: Sheet,
    window: CellRange,
    dateSystem: DateSystem = DateSystem.Excel1900
  ): RecordGrid =
    val (hiddenRows, hiddenCols) = hiddenLines(sheet, window)
    val project = rowProjection(sheet, window, hiddenRows, hiddenCols, dateSystem)
    val rows = (window.start.row.index0 to window.end.row.index0).toVector.map(project)
    RecordGrid(sheet.name, window, rows, hiddenRows, hiddenCols)

  /**
   * [[grid]] with the window's formula cells evaluated one by one (the renderer-level `--eval` the
   * JSON tests pin): the computed value, or the Excel-style error token when the evaluation fails.
   */
  def evaluatedGrid(
    sheet: Sheet,
    window: CellRange,
    dateSystem: DateSystem = DateSystem.Excel1900
  ): RecordGrid =
    val base = grid(sheet, window, dateSystem)
    // GH-430: a dataTable record is never evaluated — its cache IS the value
    def evaluable(kind: FormulaKind): Boolean = kind match
      case _: FormulaKind.DataTable => false
      case _ => true
    base.copy(rows = base.rows.map(_.map { record =>
      record.formula match
        case Some(f) if evaluable(f.kind) =>
          // the cell as it is: at its position and by its record kind
          val result = SheetEvaluator
            .evaluateCell(sheet)(record.ref)
            .left
            .map(err => RendererCommon.formatEvalError(err.message))
          CellRecord.evaluated(record, result)
        case _ => record
    }))

  /**
   * The window's dense rows, [[rowChunk]] rows at a time: `stats` over a full column and `filter`
   * fold a million rows through here holding one chunk of them, where a `Vector` of every row
   * (fs2's `emits` takes its rows by value) would be the whole column's records in memory before
   * the first was seen.
   */
  def rows(
    sheet: Sheet,
    window: CellRange,
    dateSystem: DateSystem = DateSystem.Excel1900
  ): Stream[IO, Vector[CellRecord]] =
    val (hiddenRows, hiddenCols) = hiddenLines(sheet, window)
    val project = rowProjection(sheet, window, hiddenRows, hiddenCols, dateSystem)
    val lastRow = window.end.row.index0
    Stream.unfoldChunk(window.start.row.index0) { row =>
      Option.when(row <= lastRow) {
        val until = math.min(row + rowChunk, lastRow + 1)
        (Chunk.from((row until until).map(project)), until)
      }
    }

  /** How many rows of a window [[rows]] holds at once. */
  private[read] val rowChunk: Int = 256

  /**
   * The bounding box of every cell the sheet stores, styled-but-empty ones included — the
   * `<dimension>` the library's writer records, so `view` without a range and `filter` address the
   * same window from both sources for a file it wrote. (`Sheet.usedRange` spans the non-empty cells
   * only; another producer's `<dimension>` is whatever it wrote, see `StreamingSource`.)
   */
  def dimension(sheet: Sheet): Option[CellRange] =
    sheet.cells.refs
      .foldLeft(Option.empty[(Int, Int, Int, Int)]) { (acc, ref) =>
        val (c, r) = (ref.col.index0, ref.row.index0)
        Some(acc.fold((c, r, c, r)) { case (c1, r1, c2, r2) =>
          (c1 min c, r1 min r, c2 max c, r2 max r)
        })
      }
      .map { case (c1, r1, c2, r2) => CellRange(ARef.from0(c1, r1), ARef.from0(c2, r2)) }

  /**
   * One row of the window as dense records, with the state every row shares — the window's columns,
   * its hidden lines and the merges that touch it — computed once, not per row.
   */
  private def rowProjection(
    sheet: Sheet,
    window: CellRange,
    hiddenRows: Set[Int],
    hiddenCols: Set[Int],
    dateSystem: DateSystem
  ): Int => Vector[CellRecord] =
    val cols = (window.start.col.index0 to window.end.col.index0).toVector
    // Only the merges that touch the window can contain one of its cells
    val merges = MergeIndex(sheet.mergedRanges.filter(m => intersects(m, window)))
    row =>
      val rowHidden = hiddenRows.contains(row)
      cols.map { col =>
        val ref = ARef.from0(col, row)
        CellRecord.project(
          sheet.name,
          ref,
          sheet.cells.get(ref),
          styleOf(sheet, _),
          Some(rowHidden || hiddenCols.contains(col)),
          merges.at(ref),
          dateSystem
        )
      }

  /**
   * Merged ranges indexed by the rows they cover, so the merge containing a cell is found among the
   * few ranges on its row rather than by scanning them all (`search` over 60k cells with 5k merged
   * headers was O(cells × merges)). A range taller than [[MergeIndex.tallRows]] is kept aside and
   * scanned directly, so a whole-column merge does not index a million rows.
   */
  final class MergeIndex private (byRow: Map[Int, Vector[CellRange]], tall: Vector[CellRange]):
    def at(ref: ARef): Option[CellRange] =
      byRow
        .get(ref.row.index0)
        .flatMap(_.find(_.contains(ref)))
        .orElse(tall.find(_.contains(ref)))

    /** The ranges kept aside as tall (the two buckets are the test's business, not a caller's). */
    private[read] def tallRanges: Vector[CellRange] = tall

    /** How many rows the short ranges are indexed under. */
    private[read] def indexedRows: Int = byRow.size

  object MergeIndex:
    val tallRows: Int = 64

    def apply(merges: Iterable[CellRange]): MergeIndex =
      val (tall, short) = merges.toVector.partition(_.height > tallRows)
      val byRow = short
        .flatMap(m => (m.start.row.index0 to m.end.row.index0).map(_ -> m))
        .groupMap(_._1)(_._2)
      new MergeIndex(byRow, tall)

  /** Whether the cell holds a value (a type test — `!= Empty` would run every value's `equals`). */
  private def holdsValue(cell: Cell): Boolean = cell.value match
    case CellValue.Empty => false
    case _ => true

  /** The row-major sort key of a ref — one primitive, so a 60k-cell sort allocates no tuples. */
  private def rowMajor(ref: ARef): Long = (ref.row.index0.toLong << 32) | ref.col.index0.toLong

  /**
   * The sheet's hidden rows and columns, read once: `getRowProperties`/`getColumnProperties` build
   * a default record on every miss, which over a 60k-cell scan is 120k allocations for nothing.
   */
  final class HiddenLines private (val rows: Set[Int], val cols: Set[Int]):
    def contains(ref: ARef): Boolean =
      (rows.nonEmpty && rows.contains(ref.row.index0)) ||
        (cols.nonEmpty && cols.contains(ref.col.index0))

  object HiddenLines:
    def apply(sheet: Sheet): HiddenLines =
      new HiddenLines(
        sheet.rowProperties.collect { case (row, p) if p.hidden => row.index0 }.toSet,
        sheet.columnProperties.collect { case (col, p) if p.hidden => col.index0 }.toSet
      )

  /**
   * The window's hidden rows and columns: the sheet's ([[HiddenLines]], read once off the property
   * maps) clipped to the window — never a `getRowProperties` per row of a full column.
   */
  def hiddenLines(sheet: Sheet, window: CellRange): (Set[Int], Set[Int]) =
    val hidden = HiddenLines(sheet)
    (
      hidden.rows.filter(r => r >= window.start.row.index0 && r <= window.end.row.index0),
      hidden.cols.filter(c => c >= window.start.col.index0 && c <= window.end.col.index0)
    )

  private def isHidden(sheet: Sheet, ref: ARef): Boolean =
    sheet.getRowProperties(ref.row).hidden || sheet.getColumnProperties(ref.col).hidden

  private def styleOf(sheet: Sheet, cell: Cell): Option[CellStyle] =
    cell.styleId.flatMap(sheet.styleRegistry.get)

  private def intersects(a: CellRange, b: CellRange): Boolean =
    a.start.col.index0 <= b.end.col.index0 && b.start.col.index0 <= a.end.col.index0 &&
      a.start.row.index0 <= b.end.row.index0 && b.start.row.index0 <= a.end.row.index0

  /**
   * Evaluate the formula cells of a window, replacing them with their computed values so a render
   * shows live numbers (`view --eval`). Dependency-aware and per cell: the window's formulas and
   * their transitive precedents evaluate in topological order, and a formula that cannot evaluate
   * no longer sinks the render — it and the formulas blocked behind it keep exactly what the file
   * holds (the cached value, or the uncached formula), every other formula shows its live value.
   *
   * @param strict
   *   whether an evaluation failure is the `--strict` gate (`RECALC_GATE`, exit 1, nothing
   *   rendered) or one `EVAL_FAILED` warning through `warn`, located at the first failing cell;
   *   likewise for a cycle that did not converge (#917): the gate, or one `NOT_CONVERGED` warning
   */
  def evaluateSheetFormulas(
    sheet: Sheet,
    workbook: Option[Workbook],
    range: CellRange,
    strict: Boolean,
    warn: Warning => IO[Unit]
  ): IO[Sheet] =
    evaluateFormulas(
      sheet,
      SheetEvaluator.evaluateForRangePerCell(sheet)(range, Clock.system, workbook),
      strict,
      warn
    )

  /**
   * `sheet` with the live values of `evaluation` written in, its failures the `--strict` gate
   * (`strict`) or an EVAL_FAILED warning.
   */
  private def evaluateFormulas(
    sheet: Sheet,
    evaluation: => RangeEvalResult,
    strict: Boolean,
    warn: Warning => IO[Unit]
  ): IO[Sheet] =
    // GH-636: the evaluation builds the dependency graph and every result at once — under the
    // memory guard, so a heap it exhausts is RESOURCE_LIMIT rather than a fatal error
    MemoryGuard
      .blocking(evaluation)
      .flatMap { result =>
        // Sheet.put preserves the existing cell styleId
        val evaluated = result.values.foldLeft(sheet) { case (acc, (ref, value)) =>
          acc.put(ref, value)
        }
        val failures = result.failures.headOption match
          case None => IO.pure(evaluated)
          case Some(first) =>
            val failed = s"Formula evaluation failed: ${result.summary}"
            val location = Location(None, Some(first.sheet.value), Some(first.ref.toA1), None)
            // `view --eval --strict` is a user-requested gate (ADR-017 invariant 5): exit 1 with
            // RECALC_GATE, never a failure. Nothing renders under the gate, so its message says
            // what the render without --strict shows.
            if strict then
              IO.raiseError(
                CliException(
                  CliError(
                    ErrorCode.RECALC_GATE,
                    s"$failed; without --strict those cells show the file's values",
                    hint = Some(
                      "drop --strict to render the other cells live and see the failure as a " +
                        "warning"
                    ),
                    location = Some(location)
                  )
                )
              )
            else
              warn(
                Warning(
                  WarningCode.EVAL_FAILED,
                  s"$failed; those cells show the file's values",
                  Some(location)
                )
              ).as(evaluated)
        // #917: a cycle the window depends on that ran out of rounds (or stalled) shows its
        // last-round values. `recalc` says so in its summary and gates on it under --strict; the
        // window does the same, in the same words.
        val convergence =
          result.unconverged.headOption.zip(Convergence.message(result.unconverged)) match
            case None => IO.unit
            case Some((first, message)) =>
              val location = first.members.headOption
                .map((name, ref) => Location(None, Some(name.value), Some(ref.toA1), None))
              if strict then
                IO.raiseError(
                  CliException(
                    CliError(
                      ErrorCode.RECALC_GATE,
                      message,
                      hint = Some(
                        "drop --strict to render the last-round values and see this as a warning; " +
                          "raise the workbook's iteration limit or fix the cycle to converge it"
                      ),
                      location = location
                    )
                  )
                )
              else warn(Warning(WarningCode.NOT_CONVERGED, message, location))
        failures <* convergence
      }
