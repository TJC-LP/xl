package com.tjclp.xl.formula.eval

import java.util.concurrent.atomic.AtomicInteger
import java.util.concurrent.{ExecutionException, Executors, Future, ThreadFactory, TimeUnit}

import com.tjclp.xl.formula.ast.TExpr
import com.tjclp.xl.formula.functions.{FunctionSpec, FunctionSpecs}
import com.tjclp.xl.formula.graph.{DependencyGraph, FormulaParses}
import com.tjclp.xl.formula.graph.DependencyGraph.QualifiedRef
import com.tjclp.xl.formula.eval.SheetEvaluator.CellOutcome
import com.tjclp.xl.formula.printer.FormulaPrinter
import com.tjclp.xl.formula.parser.{FormulaParser, ParseError}
import com.tjclp.xl.formula.{Clock, Rng}

import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.{Cell, CellValue, FormulaKind}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook

import scala.util.control.NonFatal

// Import SheetEvaluator extension methods
import SheetEvaluator.*

/**
 * Extension methods for evaluating and caching formula values in workbooks.
 *
 * Usage:
 * {{{
 * import com.tjclp.xl.{*, given}
 *
 * val wb = Workbook(sheets).withCachedFormulas()
 * Excel.write(wb, "output.xlsx")
 * }}}
 */
object WorkbookEvaluator:

  extension (wb: Workbook)

    /**
     * Evaluate a formula in the context of the named sheet, with cross-sheet references resolved
     * against this workbook.
     *
     * Prefer this over `Sheet.evaluateFormula` in scripts: the workbook context is wired
     * automatically, so formulas like `='Other Sheet'!A1 * 2` just work.
     *
     * Note: explicit overloads instead of a default clock parameter — extension methods with
     * default arguments crash the compiler when merged through the formulaExports wildcard export
     * (see the DependentRecalculation note in exports.scala).
     */
    def evaluateFormula(
      formula: String,
      onSheet: SheetName,
      clock: Clock
    ): XLResult[CellValue] =
      wb(onSheet).flatMap(s => SheetEvaluator.evaluateFormula(s)(formula, clock, Some(wb)))

    /** Evaluate a formula on the named sheet with the system clock. */
    @annotation.targetName("evaluateFormulaOnSheetDefaultClock")
    def evaluateFormula(formula: String, onSheet: SheetName): XLResult[CellValue] =
      evaluateFormula(formula, onSheet, Clock.system)

    /**
     * Evaluate a formula on the named sheet (string variant). The sheet name is resolved at
     * runtime.
     */
    @annotation.targetName("evaluateFormulaOnSheetString")
    def evaluateFormula(
      formula: String,
      onSheet: String,
      clock: Clock
    ): XLResult[CellValue] =
      wb(onSheet).flatMap(s => SheetEvaluator.evaluateFormula(s)(formula, clock, Some(wb)))

    /** Evaluate a formula on the named sheet (string variant, system clock). */
    @annotation.targetName("evaluateFormulaOnSheetStringDefaultClock")
    def evaluateFormula(formula: String, onSheet: String): XLResult[CellValue] =
      evaluateFormula(formula, onSheet, Clock.system)

    /**
     * Evaluate a formula on the named sheet with an explicit randomness source (GH-115) —
     * deterministic RAND/RANDBETWEEN via `Rng.seeded(seed)`.
     */
    @annotation.targetName("evaluateFormulaOnSheetWithRng")
    def evaluateFormula(
      formula: String,
      onSheet: SheetName,
      clock: Clock,
      rng: Rng
    ): XLResult[CellValue] =
      wb(onSheet).flatMap(s => SheetEvaluator.evaluateFormula(s)(formula, clock, rng, Some(wb)))

    /** Evaluate a formula on the named sheet with an explicit rng (string variant, GH-115). */
    @annotation.targetName("evaluateFormulaOnSheetStringWithRng")
    def evaluateFormula(
      formula: String,
      onSheet: String,
      clock: Clock,
      rng: Rng
    ): XLResult[CellValue] =
      wb(onSheet).flatMap(s => SheetEvaluator.evaluateFormula(s)(formula, clock, rng, Some(wb)))

    /**
     * Evaluate all formulas and cache their computed values.
     *
     * Useful for:
     *   - CLI tools that need to display computed values
     *   - Files opened by tools other than Excel
     *   - Faster Excel open times (no recalculation needed)
     *
     * Formulas that fail to evaluate (unsupported functions, circular refs) are left without cached
     * values - Excel will recalculate on open.
     *
     * Implemented as `recalculate(clock).workbook`; use `recalculate` directly when you need to
     * know which cells failed.
     *
     * @param clock
     *   Clock for volatile functions (TODAY, NOW). Defaults to system clock.
     * @return
     *   Workbook with formula cells containing cached values
     */
    def withCachedFormulas(clock: Clock = Clock.system): Workbook =
      recalculate(clock).workbook

    /** Cache formula values with an explicit randomness source (GH-115). */
    @annotation.targetName("withCachedFormulasWithRng")
    def withCachedFormulas(clock: Clock, rng: Rng): Workbook =
      recalculate(clock, rng).workbook

    /**
     * Total whole-workbook recalculation with per-cell error reporting.
     *
     * Evaluates every formula in every sheet in dependency order, with cross-sheet references
     * resolved against this workbook. Failures never propagate: a failing cell becomes a
     * [[CellEvalError]] and stays uncached; cycle participants are isolated (reported as circular,
     * their downstream dependents as blocked) while the acyclic remainder still evaluates.
     *
     * GH-344: a formula that COMPUTES an Excel error value (#DIV/0!, #N/A, ...) evaluates
     * successfully — the error value caches (`Formula(expr, Some(Error(code)))`), writes as a
     * `t="e"` cell, and cascades to dependents like any precedent value. Such cells report via
     * [[RecalcResult.excelErrors]], never [[RecalcResult.errors]].
     *
     * {{{
     * val result = wb.recalculate()
     * result.errors.foreach(e => println(e.render))
     * Excel.write(result.workbook, "out.xlsx")  // partial results; failed cells stay uncached
     * result.toEither                           // Left(errors) when not clean
     * }}}
     *
     * Scope notes (GH-346): ordering and cycle isolation are workbook-level — one topological order
     * over the qualified (sheet!cell) graph, so every precedent (same-sheet or cross-sheet) is
     * computed exactly once before its dependents and never re-derived on demand, and a cycle that
     * spans sheets is detected by Tarjan exactly like a same-sheet one (participants reported
     * circular, downstream dependents blocked, the acyclic remainder still evaluating; see
     * RecalcSpec).
     *
     * Order (#767): formulas evaluate in the canonical order, the dependency-first order that takes
     * the top-left ready formula first (sheet name, then row, then column), so a seeded RAND draws
     * in that order. `errors` lists circular references, then cells blocked by them, each in that
     * grid order, then evaluation failures in evaluation order; it never depends on hash order.
     *
     * Dynamic references (GH-274): the static graph sees INDIRECT's *arguments*, not its resolved
     * *targets*. INDIRECT-bearing cells and their static dependents evaluate after all other
     * formulas (a stable evaluate-last partition of the canonical order) with stale caches
     * stripped, resolving not-yet-evaluated targets on demand under the depth-100 recursion guard —
     * so INDIRECT chains compute fresh values every recalculation. Dynamic cycles (INDIRECT
     * resolving into its own dependents) are not pre-detected by Tarjan; they surface as per-cell
     * recursion-guard errors while the rest of the workbook still evaluates. Because `recalculate`
     * is always full-workbook, Excel's "volatile" marking is moot here; the targeted
     * `recalculateAfterEdit` treats dynamic cells as always dirty instead.
     */
    def recalculate(clock: Clock = Clock.system): RecalcResult =
      recalculateImpl(wb, clock, None, None)

    /**
     * Total whole-workbook recalculation with an explicit randomness source (GH-115).
     *
     * Volatile semantics: RAND/RANDBETWEEN draw fresh values on every recalculate; with
     * `Rng.seeded(seed)` the whole recalculation is reproducible.
     */
    @annotation.targetName("recalculateWithRng")
    def recalculate(clock: Clock, rng: Rng): RecalcResult =
      recalculateImpl(wb, clock, Some(rng), None)

    /**
     * GH-373: recalculation with OPT-IN bounded iterative evaluation of circular references (system
     * clock).
     *
     * Cycle members fixpoint via Jacobi iteration instead of erroring — see [[IterativeCalc]] for
     * semantics (0-seeding, |Δ| < maxChange convergence, non-convergence keeps last values with no
     * error) and for the explicit bridge from a file's `<calcPr>` settings
     * (`wb.metadata.calcPr.filter(_.iterativeCalculation).map(IterativeCalc.fromCalcPr)`). Acyclic
     * workbooks behave exactly like the default `recalculate()`.
     *
     * Note: explicit overloads instead of default parameters — extension methods with default
     * arguments crash the compiler when merged through the formulaExports wildcard export (see the
     * DependentRecalculation note in exports.scala).
     */
    @annotation.targetName("recalculateIterative")
    def recalculate(iterative: IterativeCalc): RecalcResult =
      recalculateImpl(wb, Clock.system, None, Some(iterative))

    /** GH-373: iterative recalculation with an explicit clock. */
    @annotation.targetName("recalculateIterativeWithClock")
    def recalculate(clock: Clock, iterative: IterativeCalc): RecalcResult =
      recalculateImpl(wb, clock, None, Some(iterative))

    /** GH-373: iterative recalculation with an explicit clock and randomness source. */
    @annotation.targetName("recalculateIterativeWithClockRng")
    def recalculate(clock: Clock, rng: Rng, iterative: IterativeCalc): RecalcResult =
      recalculateImpl(wb, clock, Some(rng), Some(iterative))

    /**
     * GH-520: non-iterative recalculation with independent formula regions evaluated on
     * `parallelism` threads.
     *
     * The single topological order is partitioned into longest-path depth classes ("waves") of the
     * workbook graph: two cells in the same wave can have no path between them, so evaluating a
     * wave's members concurrently against the pre-wave snapshot computes exactly the values the
     * sequential pass computes, and results fold into the pass state in the sequential order — the
     * workbook, evaluated map, and error vector are identical to `recalculate()`, element for
     * element. Dynamic-reference cells (INDIRECT/OFFSET) and their static dependents keep their
     * sequential evaluate-last pass (their reads resolve at evaluation time, outside the static
     * graph), and `parallelism <= 1` is exactly `recalculate()`.
     *
     * Determinism caveats, by construction rather than by luck:
     *   - No seeded-[[Rng]] variant is offered: a seeded generator draws in evaluation-order
     *     sequence, which parallelism would reorder. RAND under this entry point uses the
     *     thread-safe system generator ([[Rng.system]] semantics), as `recalculate()` does.
     *   - No iterative variant is offered: cyclic components fixpoint sequentially (GH-492) and
     *     books that need `IterativeCalc` should use the sequential overloads.
     *   - A dependence the static graph cannot see (a defined name whose refersTo the parser
     *     rejects — multi-area or intersection names, GH-468's blind-name class) is invisible to
     *     wave placement exactly as it is invisible to the sequential Kahn order; both paths
     *     evaluate such readers at an arbitrary point. Parity is guaranteed for every dependence
     *     the graph can express.
     */
    def recalculateParallel(parallelism: Int): RecalcResult =
      recalculateImpl(wb, Clock.system, None, None, parallelism)

    /** GH-520: parallel non-iterative recalculation with an explicit clock. */
    @annotation.targetName("recalculateParallelWithClock")
    def recalculateParallel(clock: Clock, parallelism: Int): RecalcResult =
      recalculateImpl(wb, clock, None, None, parallelism)

    // ========== ADR-017 §2.8: the options-driven primitive ==========

    /**
     * Total whole-workbook recalculation driven by ONE options record (ADR-017 §2.8) — the
     * primitive the overloads above are forwarders for. `recalculate(RecalcOptions())` is
     * `recalculate()` on an acyclic book, byte for byte.
     *
     * Resolution, in this order:
     *   1. [[IterativeMode]]: `Off` → cycles isolate as errors; `FromCalcPr` → the book's own
     *      `<calcPr iterate="1"/>` is honoured exactly as the CLI's calcPr rule does
     *      (`wb.metadata.calcPr.filter(_.iterativeCalculation).map(IterativeCalc.fromCalcPr)`);
     *      `Force(calc)` → iterate with `calc`.
     *   2. A resolved iteration fixpoints sequentially with `options.clock` and `options.rng`
     *      (`parallelism` is ignored — cyclic components have no wave order; the CLI prints the
     *      same advisory). Otherwise `parallelism > 1` runs `recalculateParallel(options.clock,
     *      parallelism)` (the thread-safe system rng, see that method), else the sequential
     *      `recalculate(options.clock, options.rng)`.
     *   3. `seedTables` seeds every data-table interior of the RESULT with the same clock and
     *      iterative settings (`seedDataTablesReport`); the seeder's per-table warnings are not
     *      carried by the result.
     *
     * No default arguments — an extension method with defaults crashes the compiler when merged
     * through the formulaExports wildcard export; the options record is the mechanism.
     */
    @annotation.targetName("recalculateWithOptions")
    def recalculate(options: RecalcOptions): RecalcResult =
      recalculateOptionsImpl(wb, options, new Evaluator.AggregateMemo)

    /**
     * The public form of the after-edit seam (ADR-017 §2.8): recalculate the formulas an edit of
     * `modified` on `sheet` can have affected — the edited cells themselves when they are formulas,
     * their transitive dependents, every dynamic (INDIRECT/OFFSET) reader and every reader the
     * graph cannot resolve whose formula text can name a dirty cell
     * (`DependentRecalculation.editCone`, GH-606) — leaving every other cache byte-identical and
     * never touching the clock for an unaffected volatile cell (GH-504/GH-508). The cone evaluates
     * in the canonical order, drawing `options.rng` as a full recalculation would (#891). Wraps
     * `DependentRecalculation.recalculateAfterEdit`; it never re-derives the cone.
     *
     * When the resolved [[IterativeMode]] iterates (a `<calcPr iterate>` book under the default
     * `FromCalcPr`, or `Force`), the targeted pass has no fixpoint to offer and the whole book
     * recalculates through [[recalculate(options)]] instead — the same decision the CLI's write
     * path makes (WriteCommands.writeAfterRefresh); the CLI's cone-scoping of that result is Wave
     * 2's `Recalc.afterEdits`.
     */
    def recalculateAfterEdit(
      sheet: SheetName,
      modified: Set[ARef],
      options: RecalcOptions
    ): RecalcResult =
      if resolveIterative(wb, options).isDefined then recalculate(options)
      else
        DependentRecalculation.recalculateAfterEdit(
          wb,
          sheet,
          modified,
          options.clock,
          rng = options.rng
        )

    /**
     * Compute ONLY the formula cells that have no cached value (`Formula(_, None, _)`), in
     * dependency order, reading every input's cache exactly as it is; every cached cell stays
     * byte-identical (GH-468 doctrine — a cache another engine wrote is never second-guessed here,
     * even when it is wrong). Data-table records are never evaluated (their cache is their only
     * truth, GH-430). Uncached members of a reference cycle, and uncached cells blocked behind one,
     * are reported as errors — there is no dependency order to compute them in; use
     * [[recalculate(options)]] with an iterative mode for those. `options.iterative` and
     * `options.parallelism` therefore do not apply to this pass; `options.clock` and `options.rng`
     * do.
     *
     * Byte-identity of cached cells is unconditional: unlike the full and after-edit passes, a
     * failing or cyclic uncached cell does NOT withdraw the caches of its cached dependents — those
     * caches are the doctrine's truth, and this pass only ever ADDS caches. Failures are reported
     * in `errors`, nothing else moves.
     */
    def recalculateUncached(options: RecalcOptions): RecalcResult =
      recalculateUncachedImpl(wb, options, new Evaluator.AggregateMemo)

  // ========== #767: measured seams ==========

  /**
   * `wb.recalculate(options)` with an enabled [[RecalcCounters]]: the same pass, the same result,
   * with work counts and phase times added to `counters`. For the benchmark harness and its specs.
   */
  private[formula] def recalculateCounted(
    wb: Workbook,
    options: RecalcOptions,
    counters: RecalcCounters
  ): RecalcResult =
    recalculateOptionsImpl(wb, options, new Evaluator.AggregateMemo(counters = counters))

  /** `wb.recalculateUncached(options)` (what `Excel.writeChecked` runs) with `counters`. */
  private[formula] def recalculateUncachedCounted(
    wb: Workbook,
    options: RecalcOptions,
    counters: RecalcCounters
  ): RecalcResult =
    recalculateUncachedImpl(wb, options, new Evaluator.AggregateMemo(counters = counters))

  /**
   * `wb.recalculate(options)` with the generation's aggregate memo supplied by the caller: the #767
   * parity laws run one book with the per-pass caches on (and small slice thresholds) and off, and
   * compare the results cell by cell.
   */
  private[formula] def recalculateWithMemo(
    wb: Workbook,
    options: RecalcOptions,
    memo: Evaluator.AggregateMemo
  ): RecalcResult =
    recalculateOptionsImpl(wb, options, memo)

  /** `wb.recalculateUncached(options)` with the caller's memo, for the same laws. */
  private[formula] def recalculateUncachedWithMemo(
    wb: Workbook,
    options: RecalcOptions,
    memo: Evaluator.AggregateMemo
  ): RecalcResult =
    recalculateUncachedImpl(wb, options, memo)

  // ========== recalculate internals ==========

  /**
   * The options-driven primitive behind `recalculate(options)`: the iterative mode, parallelism and
   * table seeding resolve exactly as that method documents; `memo` is the generation's aggregate
   * memo (and carries its counters).
   */
  private def recalculateOptionsImpl(
    wb: Workbook,
    options: RecalcOptions,
    memo: Evaluator.AggregateMemo
  ): RecalcResult =
    val iterative = resolveIterative(wb, options)
    // #891: with table seeding the pass and the seeder share one graph (and its one parse of each
    // formula); built here, since only this caller knows a second consumer follows
    val shared = Option.when(options.seedTables)(buildGraph(wb, memo.counters))
    val base = iterative match
      case Some(calc) =>
        recalculateImpl(
          wb,
          options.clock,
          Some(options.rng),
          Some(calc),
          generationMemo = memo,
          built = shared
        )
      case None if options.parallelism > 1 =>
        recalculateImpl(wb, options.clock, None, None, options.parallelism, memo, shared)
      case None =>
        recalculateImpl(
          wb,
          options.clock,
          Some(options.rng),
          None,
          generationMemo = memo,
          built = shared
        )
    if !options.seedTables then base
    else
      val report =
        DataTableSeeder.seedReport(base.workbook, options.clock, iterative, shared, memo.counters)
      base.copy(workbook = report.workbook)

  /** The recalculation graph of `wb`, timed and counted as a pass's graph build. */
  private def buildGraph(wb: Workbook, counters: RecalcCounters): RecalcGraph =
    counters.time(RecalcCounters.Phase.GraphBuild)(RecalcGraph.build(wb, counters))

  /**
   * #891: `recalc --tables` in one call: a full recalculation of `wb` (iterative when `iterative`
   * is given, else over `parallelism` waves when above 1; system randomness, as the CLI's
   * `recalculate(clock)` / `recalculateParallel` / `recalculate(clock, iterative)`), then
   * `seedDataTablesReport` on its result at the same clock, with the book's own `<calcPr>` deciding
   * the seeder's iteration. The two steps share one recalculation graph, so each formula is parsed
   * once for both; run back to back through the public methods they each built one. The graph of
   * `wb` serves the recalculated book because the two differ in cached values only: the graph reads
   * formula texts, defined names, sheets and constant cells, none of which a recalculation writes.
   */
  private[xl] def recalculateThenSeedTables(
    wb: Workbook,
    clock: Clock,
    iterative: Option[IterativeCalc],
    parallelism: Int
  ): (RecalcResult, DataTableSeedReport) =
    recalculateThenSeedTablesCounted(wb, clock, iterative, parallelism, RecalcCounters.disabled)

  /** [[recalculateThenSeedTables]] with `counters`, for the parse-count laws. */
  private[formula] def recalculateThenSeedTablesCounted(
    wb: Workbook,
    clock: Clock,
    iterative: Option[IterativeCalc],
    parallelism: Int,
    counters: RecalcCounters
  ): (RecalcResult, DataTableSeedReport) =
    val memo = new Evaluator.AggregateMemo(counters = counters)
    val graph = buildGraph(wb, counters)
    val result = recalculateImpl(
      wb,
      clock,
      None,
      iterative,
      if iterative.isDefined then 1 else parallelism,
      memo,
      Some(graph)
    )
    val report = DataTableSeeder.seedReport(
      result.workbook,
      clock,
      DataTableSeeder.declaredIterative(result.workbook),
      Some(graph),
      counters
    )
    (result, report)

  /**
   * #891: a full recalculation of `wb` and the dirty cone of an edit to `seeds` on it
   * ([[DependentRecalculation.editCone]]) from one recalculation graph: what a `batch`, a name edit
   * and a write to an iterating book do, which built the graph once for each. Both questions are
   * asked of `wb` itself, the book the graph was built on.
   */
  private[xl] def recalculateWithEditCone(
    wb: Workbook,
    clock: Clock,
    iterative: Option[IterativeCalc],
    seeds: Set[QualifiedRef],
    pinned: Set[QualifiedRef] = Set.empty
  ): (RecalcResult, Set[QualifiedRef]) =
    recalculateWithEditConeCounted(wb, clock, iterative, seeds, RecalcCounters.disabled, pinned)

  /** [[recalculateWithEditCone]] with `counters`, for the parse-count laws. */
  private[formula] def recalculateWithEditConeCounted(
    wb: Workbook,
    clock: Clock,
    iterative: Option[IterativeCalc],
    seeds: Set[QualifiedRef],
    counters: RecalcCounters,
    pinned: Set[QualifiedRef] = Set.empty
  ): (RecalcResult, Set[QualifiedRef]) =
    val memo = new Evaluator.AggregateMemo(counters = counters)
    val graph = buildGraph(wb, counters)
    val cone = DependentRecalculation.editConeOn(wb, graph, seeds)
    // #1125: a cone member that calls a function xl lacks may hold a stale value now; it loses
    // its pin (a recalculation with no edit keeps it) and evaluates as before the pin existed
    val stale = cone.filter(q =>
      wb(q.sheet).toOption.exists(sh => SheetEvaluator.pinnedUntilEdited(sh.cells.valueAt(q.ref)))
    )
    val input =
      if stale.isEmpty then wb
      else
        val bySheet = stale.groupMap(_.sheet)(_.ref)
        wb.sheets.foldLeft(wb)((acc, sh) =>
          bySheet
            .get(sh.name)
            .fold(acc)(refs => acc.put(SheetEvaluator.stripFormulaCaches(sh, refs)))
        )
    val result = recalculateImpl(
      input,
      clock,
      None,
      iterative,
      generationMemo = memo,
      built = Some(graph),
      pinned = pinned
    )
    (result, cone)

  /**
   * #934: the iterative recalculation of `wb` that `recalc` runs (`recalculate(clock, iterative)`),
   * on a recalculation graph the caller already built for `wb`, so the audit's convergence check
   * parses no formula a second time.
   */
  /**
   * #934: whether each cyclic component converges, iterated against the book as saved — the
   * question `xl audit` asks. Each component runs through the same engine and settings
   * `recalculate(IterativeCalc)` uses (scheme, sweep order, warm seed from the members' caches,
   * `maxIter`, `maxChange`), but every cell outside the component reads its saved value instead of
   * being recomputed, as Excel resumes iterating from the current values. The cost is the members'
   * rounds alone, not a whole-book recalculation; the verdict equals recalculation's whenever the
   * saved caches are fresh (stale caches are a separate audit concern). A cycle fed by another
   * cycle reads that cycle's saved values where recalculation re-iterates it first, so its
   * last-round change (`maxDelta`) can differ by whatever the upstream cycle still moves.
   * Components are given in any order; each is reported with its members in canonical grid order,
   * as recalculation reports them.
   */
  private[eval] def convergenceAtCaches(
    wb: Workbook,
    clock: Clock,
    iterative: IterativeCalc,
    components: Vector[Vector[QualifiedRef]],
    graph: RecalcGraph,
    counters: RecalcCounters
  ): Vector[SccReport] =
    val pinnedClock = pinnedCalculationClock(clock)
    val memo = new Evaluator.AggregateMemo(counters = counters)
    // #790: a member reuses the graph build's parse of its formula
    memo.passCache.foreach(_.useParses(graph.parses))
    val sheets = wb.sheets
    val sheetIndex: Map[SheetName, Int] =
      sheets.iterator.zipWithIndex.map((s, i) => s.name -> i).toMap
    def withText(order: Vector[QualifiedRef]): List[(QualifiedRef, Int, String)] =
      order.toList.flatMap { q =>
        sheetIndex.get(q.sheet).flatMap { idx =>
          sheets(idx).cells.valueAt(q.ref) match
            case CellValue.Formula(expr, _, _) => Some((q, idx, expr))
            case _ => None
        }
      }
    components.map { component =>
      val members = withText(component.sortBy(QualifiedRef.gridKey))
      val sweep = iterative.scheme match
        case IterationScheme.GaussSeidel =>
          withText(graph.withinComponentOrder(component.sortBy(QualifiedRef.gridKey)))
        case IterationScheme.Jacobi => members
      val seed =
        if iterative.seedFromCaches then warmSeed(sheets, members)
        else Map.empty[QualifiedRef, CellValue]
      val outcome = jacobiFixpoint(
        wb,
        sheets,
        sweep,
        iterative,
        pinnedClock,
        Rng.system,
        Evaluator.recalculationInstance(_, _),
        seed,
        (q, text) => SheetEvaluator.parseFormulaCell(text, q.sheet, Some(q.ref), Some(memo))
      )
      SccReport(
        members = members.map((q, _, _) => (q.sheet, q.ref)).toVector,
        converged = outcome.converged,
        rounds = outcome.rounds,
        maxDelta = outcome.maxDelta,
        stalled = outcome.stalled,
        errorValued = members.exists((q, _, _) =>
          outcome.results.get(q).exists(_.exists(RecalcResult.carriedCellError(_).isDefined))
        )
      )
    }

  /** The iterative settings `options` resolve to for `wb` — None when cycles must isolate. */
  private def resolveIterative(wb: Workbook, options: RecalcOptions): Option[IterativeCalc] =
    options.iterative match
      case IterativeMode.Off => None
      case IterativeMode.FromCalcPr =>
        wb.metadata.calcPr.filter(_.iterativeCalculation).map(IterativeCalc.fromCalcPr)
      case IterativeMode.Force(calc) => Some(calc)

  private def recalculateUncachedImpl(
    wb: Workbook,
    options: RecalcOptions,
    memo: Evaluator.AggregateMemo
  ): RecalcResult =
    val counters = memo.counters
    val uncached: Set[QualifiedRef] = wb.sheets.iterator.flatMap { sheet =>
      sheet.cells.iterator.collect {
        case cell @ Cell(ref, _, _, _) if isUncachedEvaluable(cell.value) =>
          QualifiedRef(sheet.name, ref)
      }
    }.toSet
    if uncached.isEmpty then RecalcResult.cacheResults(wb, Map.empty, Vector.empty)
    else
      val calculationClock = pinnedCalculationClock(options.clock)
      val graph = counters.time(RecalcCounters.Phase.GraphBuild)(
        RecalcGraph.build(wb, counters)
      )
      // #790: evaluation reuses the build's parse of each formula
      memo.passCache.foreach(_.useParses(graph.parses))

      def formulaText(q: QualifiedRef): String =
        wb(q.sheet).toOption.fold(CellValue.Empty)(_.cells.valueAt(q.ref)) match
          case CellValue.Formula(expr, _, _) => expr
          case _ => q.ref.toA1

      val (cyclicCore, blocked) = counters.time(RecalcCounters.Phase.Tarjan) {
        val core = graph.cyclicCore
        (core, graph.valueDependents(core, Set.empty))
      }
      val skipped = cyclicCore ++ blocked
      // #891: listed as the full pass lists them — circular cells, then the cells they block, each
      // in grid order
      def skippedError(q: QualifiedRef, reason: String): CellEvalError =
        CellEvalError(q.sheet, q.ref, XLError.FormulaError(formulaText(q), reason))
      val skippedErrors =
        (cyclicCore & uncached).toVector
          .sortBy(QualifiedRef.gridKey)
          .map(skippedError(_, "Circular reference")) ++
          ((blocked -- cyclicCore) & uncached).toVector
            .sortBy(QualifiedRef.gridKey)
            .map(skippedError(_, "Blocked by an upstream circular reference"))
      counters.time(RecalcCounters.Phase.Kahn)(graph.order(skipped)) match
        case Left(unordered) =>
          // Unreachable: the cyclic core and its dependents left the order. Stay total anyway.
          val residual = (unordered.candidates & uncached).toVector
            .sortBy(QualifiedRef.gridKey)
            .map { q =>
              CellEvalError(
                q.sheet,
                q.ref,
                XLError.FormulaError(formulaText(q), unresolvable(unordered))
              )
            }
          RecalcResult.cacheResults(wb, Map.empty, skippedErrors ++ residual)
        case Right(sorted) =>
          val order = sorted.order
          // GH-274: dynamic readers and their static dependents evaluate last, as in the full pass,
          // but no cache is stripped — a cached cell stays byte-identical by contract.
          val bucket = counters.time(RecalcCounters.Phase.Dynamic) {
            val dynamic = DependencyGraph.dynamicCells(wb, parsesOf(memo)) -- skipped
            if dynamic.isEmpty then Set.empty[QualifiedRef]
            else dynamic ++ graph.orderedDependents(dynamic, skipped)
          }
          val targets = order.filter(uncached.contains)
          val ordered = targets.filterNot(bucket.contains) ++ targets.filter(bucket.contains)
          val sheetIndex: Map[SheetName, Int] =
            wb.sheets.zipWithIndex.map((s, i) => s.name -> i).toMap
          // #767: one slot per target in evaluation order; nothing is stripped, and a cached cell
          // outside the targets keeps the cache this pass reads, so it constrains no slice
          val slots = ordered.iterator.zipWithIndex.toMap
          memo.passCache.foreach(_.begin(Readiness.build(slots, Set.empty)))
          def evaluatorFor(q: QualifiedRef): Evaluator =
            Evaluator.recalculationInstance(
              options.rng,
              memo,
              callerPosition(slots, bucket, q),
              Some((q.sheet, q.ref))
            )
          val initial = PassState(wb.sheets, Map.empty, skippedErrors)
          val completed = counters.time(RecalcCounters.Phase.Eval) {
            ordered.foldLeft(initial) { (state, q) =>
              sheetIndex.get(q.sheet) match
                case None => state
                case Some(idx) =>
                  val result =
                    EvalDefect.xlGuard(formulaText(q), Some(q.ref)) {
                      SheetEvaluator.evaluateCellOutcome(
                        state.sheets(idx),
                        q.ref,
                        evaluatorFor(q),
                        calculationClock,
                        Some(wb.copy(sheets = state.sheets))
                      )
                    }
                  result match
                    case Right(outcome) =>
                      counters.time(RecalcCounters.Phase.SheetPut)(
                        state.computed(idx, q, outcome, memo.passCache)
                      )
                    case Left(error) =>
                      state.copy(errors = state.errors :+ CellEvalError(q.sheet, q.ref, error))
            }
          }
          // cacheResults withdraws nothing downstream of a failure: this pass promises cached cells
          // stay byte-identical unconditionally (GH-468).
          counters.time(RecalcCounters.Phase.Finalize)(
            RecalcResult.cacheResults(
              wb,
              completed.values,
              completed.errors,
              reasons = completed.reasons
            )
          )

  /** #790: the formula parses `memo`'s pass reuses (none when it has no pass cache). */
  private def parsesOf(memo: Evaluator.AggregateMemo): FormulaParses =
    memo.passCache.fold(FormulaParses.none)(_.parses)

  /** The message of a formula Kahn could not order (unreachable once cycles are removed). */
  private def unresolvable(unordered: RecalcGraph.Unordered): String =
    val stuck = unordered.remaining.toVector.sortBy(QualifiedRef.gridKey).mkString(", ")
    s"Unresolvable order: $stuck"

  /** A formula cell with no cache that evaluation can compute (data-table records cannot). */
  private[eval] def isUncachedEvaluable(value: CellValue): Boolean = value match
    case CellValue.Formula(_, None, _: FormulaKind.DataTable) => false
    case CellValue.Formula(_, None, _) => true
    case _ => false

  /**
   * GH-537 test seam: `recalculate` with the generation's aggregate memo supplied by the caller, so
   * a spec can read `memo.stats` after the run. Behaviour is exactly `recalculateImpl`'s — the memo
   * is the one every Straight segment of the walk (or the whole non-iterative pass) shares.
   */
  private[formula] def recalculateWithGenerationMemo(
    wb: Workbook,
    clock: Clock,
    rng: Rng,
    iterativeOpt: Option[IterativeCalc],
    generationMemo: Evaluator.AggregateMemo
  ): RecalcResult =
    recalculateImpl(wb, clock, Some(rng), iterativeOpt, generationMemo = generationMemo)

  private def recalculateImpl(
    wb: Workbook,
    clock: Clock,
    rngOpt: Option[Rng],
    iterativeOpt: Option[IterativeCalc],
    parallelism: Int = 1,
    generationMemo: Evaluator.AggregateMemo = new Evaluator.AggregateMemo,
    built: Option[RecalcGraph] = None,
    pinned: Set[QualifiedRef] = Set.empty
  ): RecalcResult =
    // One recalculate call is one volatile calculation generation. The lazy snapshot preserves
    // the old no-volatile fast path (the supplied clock is never touched), while ensuring an
    // arbitrary Clock is never invoked concurrently by wave workers.
    val calculationClock = pinnedCalculationClock(clock)
    // One narrowly scoped cache capability per generation. The evaluator itself is immutable and
    // AggregateMemo is thread-safe, so one instance can serve sequential cells and parallel wave
    // workers. GH-537: it also serves every acyclic Straight segment of the iterative condensation
    // walk — the one-pass invariant holds there because a reader of a range touching cyclic cell C
    // has a graph edge to C and is ordered after C's component has finalized; successful members
    // are written as plain values or, for formula cells, as their records cached with the value
    // (GH-695; `cacheable` only refuses uncached formulas, so both are cacheable and final), failed
    // members are stripped to uncached
    // formulas (`cacheable` refuses the range), and the deferred dynamic bucket's caches are
    // stripped up front so a range over a not-yet-evaluated bucket cell bypasses too. The rounds
    // INSIDE a fixpoint change the same ranges repeatedly and never see this memo: fixpointStep
    // hands the engine a fresh one per round. As with wave placement (GH-520), a dependence the
    // graph cannot see (GH-468's blind-name class) is invisible to this argument as well.
    // GH-695: record spill anchors' arrays only for a book that has `x#` readers
    if Evaluator.mayReadSpills(wb) then generationMemo.trackSpills()
    val generationRng = rngOpt.getOrElse(Rng.system)
    // #767: the pass's work counters (disabled on every public path)
    val counters = generationMemo.counters
    // Whole-book ordering needs only formula-to-formula reachability. Constant cells are read
    // during evaluation but can never participate in a cycle or constrain formula order. #767:
    // the compact graph keeps one node per distinct range and per formula-column segment, so its
    // size is O((formulas + ranges) log rows), never O(formulas × range size). #891: a caller
    // with a second consumer for the graph builds it (from this `wb`, with these counters) and
    // hands it in as `built`.
    val graph = built.getOrElse(buildGraph(wb, counters))
    // #790: evaluation reuses the build's parse of each formula
    generationMemo.passCache.foreach(_.useParses(graph.parses))

    def formulaText(q: QualifiedRef): String =
      wb(q.sheet).toOption.fold(CellValue.Empty)(_.cells.valueAt(q.ref)) match
        case CellValue.Formula(expr, _, _) => expr
        case _ => q.ref.toA1

    // GH-346: cycle isolation on the WORKBOOK-level graph — same-sheet and cross-sheet cycles
    // alike are detected by Tarjan and removed up front (previously a cross-sheet cycle fell
    // through to the evaluator's recursion depth guard).
    val cyclicCore = counters.time(RecalcCounters.Phase.Tarjan)(graph.cyclicCore)
    // GH-373: iterative mode inverts the cycle posture — the core fixpoints (no circular
    // errors) and its transitive dependents are NOT pre-marked blocked: they evaluate normally
    // off the converged values, AFTER the iteration (see the pre/post partition below).
    val iterating = iterativeOpt.isDefined && cyclicCore.nonEmpty
    val coreDependents = counters.time(RecalcCounters.Phase.Tarjan)(
      graph.valueDependents(cyclicCore, Set.empty)
    )
    val blocked = if iterating then Set.empty[QualifiedRef] else coreDependents

    // #767: both error vectors in grid order, never in Set iteration order
    val cycleErrors =
      if iterating then Vector.empty[CellEvalError]
      else
        cyclicCore.toVector.sortBy(QualifiedRef.gridKey).map { q =>
          CellEvalError(q.sheet, q.ref, XLError.FormulaError(formulaText(q), "Circular reference"))
        }
    // `dependents` excludes its seed set, so `blocked` is disjoint from the core
    val blockedErrors = blocked.toVector.sortBy(QualifiedRef.gridKey).map { q =>
      CellEvalError(
        q.sheet,
        q.ref,
        XLError.FormulaError(formulaText(q), "Blocked by an upstream circular reference")
      )
    }

    // The cyclic core always leaves the Kahn graph (it cannot be ordered); blocked dependents
    // leave it only in the default (non-iterative) path.
    val removed = cyclicCore ++ blocked

    counters.time(RecalcCounters.Phase.Kahn)(graph.order(removed)) match
      case Left(unordered) =>
        // Unreachable: the cyclic core and its dependents left the order. Stay total anyway.
        val residual = unordered.candidates.toVector.sortBy(QualifiedRef.gridKey).map { q =>
          CellEvalError(
            q.sheet,
            q.ref,
            XLError.FormulaError(formulaText(q), unresolvable(unordered))
          )
        }
        RecalcResult(
          workbook = wb,
          evaluated = wb.sheets.map(s => s.name -> Map.empty[ARef, CellValue]).toMap,
          errors = cycleErrors ++ blockedErrors ++ residual
        )

      case Right(ordered) =>
        val evalOrder = ordered.order
        // GH-274/GH-301: dynamic-reference cells (INDIRECT/OFFSET) and their transitive static
        // dependents evaluate last (a stable partition of a topological order stays topological), with stale caches stripped so a dynamic read of a
        // not-yet-evaluated bucket cell recursively evaluates fresh (re-entry-guarded, #829: a
        // read that closes on a cell being evaluated is its circular reference) instead of
        // trusting a previous generation's cache. The closure is workbook-level (GH-346): a
        // cross-sheet static dependent of a dynamic cell defers with it. Dynamic-free workbooks
        // take the identity path.
        val dynamicAll: Set[QualifiedRef] =
          counters.time(RecalcCounters.Phase.Dynamic)(
            DependencyGraph.dynamicCells(wb, parsesOf(generationMemo))
          )
        val dynamic: Set[QualifiedRef] = dynamicAll -- removed
        val bucket = counters.time(RecalcCounters.Phase.Dynamic) {
          if dynamic.isEmpty then Set.empty[QualifiedRef]
          else dynamic ++ graph.orderedDependents(dynamic, removed)
        }
        val orderedMain =
          if bucket.isEmpty then evalOrder else evalOrder.filterNot(bucket.contains)
        val orderedBucket =
          if bucket.isEmpty then List.empty[QualifiedRef] else evalOrder.filter(bucket.contains)

        // GH-492: the condensation walk evaluates the cyclic core too, so the deferral bucket must
        // be closed over the FULL graph — the bucket above skips the core, and a cyclic
        // component downstream of a dynamic cell would otherwise be scheduled ahead of it,
        // inverting a real edge. Dependent-closure lifts to whole components (mutual reachability
        // inside an SCC), so the stable partition of the condensation stays a valid order.
        val bucketIter =
          if !iterating then bucket
          else if dynamicAll.isEmpty then Set.empty[QualifiedRef]
          else dynamicAll ++ graph.orderedDependents(dynamicAll, Set.empty)

        val blockedCaches = if iterating then Set.empty[QualifiedRef] else removed
        val stripBySheet: Map[SheetName, Set[ARef]] =
          (bucketIter ++ blockedCaches).groupMap(_.sheet)(_.ref)
        val initialSheets: Vector[Sheet] =
          wb.sheets.map { s =>
            val toStrip = stripBySheet.getOrElse(s.name, Set.empty)
            if toStrip.isEmpty then s else SheetEvaluator.stripFormulaCaches(s, toStrip)
          }
        val sheetIndex: Map[SheetName, Int] =
          wb.sheets.zipWithIndex.map((s, i) => s.name -> i).toMap

        // GH-520: waves parallelize only the statically ordered region; the dynamic bucket keeps
        // its sequential evaluate-last pass (its reads resolve at evaluation time). A seeded Rng
        // forces the sequential fold — its draw sequence is evaluation-order.
        val threads =
          if rngOpt.isDefined then 1 else math.min(math.max(1, parallelism), MaxParallelism)
        // GH-492: iterative mode walks the SCC condensation once, in dependency-first order
        val iterationPlan: Option[Vector[CalcStep]] = iterativeOpt match
          case Some(_) if cyclicCore.nonEmpty =>
            val components = counters.time(RecalcCounters.Phase.Tarjan)(graph.components)
            val walk =
              if bucketIter.isEmpty then components
              else
                val (eager, deferred) =
                  components.partition(c => !c.members.exists(bucketIter.contains))
                eager ++ deferred
            Some(buildPlan(walk))
          case _ => None
        // GH-520: the parallel waves of the main region, when some wave is wide enough to share
        // out. `ordered.waves` partitions the order into longest-path depth classes over the
        // pruned graph: if u depends on v then depth(u) > depth(v), so a wave's members read only
        // earlier waves' values and evaluate against the same pre-wave snapshot. Waves below
        // [[ParallelWaveCutoff]] run through the sequential fold inside `evalParallelWaves`.
        val mainWaves: Option[Vector[Vector[QualifiedRef]]] =
          if iterationPlan.isDefined || threads <= 1 || orderedMain.isEmpty then None
          else
            Some(ordered.waves(orderedMain)).filter(
              _.exists(_.length >= ParallelWaveCutoff)
            )

        // #767: the slot each cell evaluates at — its index in the sequential order, its wave
        // under parallel waves (a wave reads only earlier waves' values), and its step of the
        // condensation walk in iterative mode (a cyclic component's members share one). The
        // pass's caches build a column slice at slot p only once every formula of the box this
        // pass evaluates has a slot below p (Readiness). The stripped cells the pass never
        // evaluates are the cyclic core and its blocked dependents of a non-iterative pass.
        val slots: Map[QualifiedRef, Int] = iterationPlan match
          case Some(plan) =>
            plan.iterator
              .flatMap {
                case CalcStep.Straight(order) => order.iterator.map(Vector(_))
                case CalcStep.Fixpoint(members) => Iterator(members)
              }
              .zipWithIndex
              .flatMap((members, slot) => members.iterator.map(_ -> slot))
              .toMap
          case None =>
            val (mainSlots, mainCount) = mainWaves match
              case Some(waves) =>
                (
                  waves.iterator.zipWithIndex
                    .flatMap((wave, slot) => wave.iterator.map(_ -> slot))
                    .toMap,
                  waves.length
                )
              case None => (orderedMain.iterator.zipWithIndex.toMap, orderedMain.length)
            mainSlots ++ orderedBucket.iterator.zipWithIndex.map((q, i) => q -> (mainCount + i))
        generationMemo.passCache.foreach(_.begin(Readiness.build(slots, blockedCaches)))
        // #744: a dynamic-bucket member reads slices at its own slot. Its reads only evaluation
        // resolves, but Readiness answers for any box it reads, whatever found it: every main-
        // region formula precedes the bucket, an earlier member has stored its value, and a later
        // one is stripped (uncached, so the copy refuses) and has a later slot (so Readiness
        // does). A box it cannot trust is scanned, as before. Refusing every member a slice
        // scanned whole columns once per call in books whose names compute their ranges
        // (`OFFSET($A$1,0,0,COUNTA($A:$A),1)`). The condensation walk keeps its members deferred.
        val deferred = if iterationPlan.isDefined then bucketIter else Set.empty[QualifiedRef]
        def evaluatorFor(q: QualifiedRef): Evaluator =
          Evaluator.recalculationInstance(
            generationRng,
            generationMemo,
            callerPosition(slots, deferred, q),
            Some((q.sheet, q.ref))
          )

        // Evaluate in the single global order, threading the partially evaluated workbook:
        // every reference — same-sheet or cross-sheet — reads its precedents as already-computed
        // values, so recursive re-derivation only arises on dynamic reads. The temp sheets live
        // in a Vector parallel to wb.sheets, updated incrementally, so per-cell cost is one
        // Workbook shell copy + one Vector update rather than re-mapping every sheet.
        // One cell against a snapshot of the threaded sheets; None when the node names a sheet
        // absent from the workbook. Shared verbatim by the sequential fold and the parallel waves
        // so the two paths cannot diverge per cell.
        def evalOne(
          sheets: Vector[Sheet],
          tempWb: Workbook,
          q: QualifiedRef,
          clk: Clock
        ): Option[Either[XLError, CellOutcome]] =
          sheetIndex.get(q.sheet).map { idx =>
            val tempSheet = sheets(idx)
            // GH-388 defense in depth: recalculate is documented total — a numeric blowup
            // escaping a function implementation (e.g. BigDecimal scale overflow in a
            // diverging Newton loop) must degrade to this cell's per-cell error, never
            // unwind the whole recalculation. The guarded evaluator contains throws from the
            // evaluation itself (#681); this catches anything around it.
            EvalDefect.xlGuard(formulaText(q), Some(q.ref)) {
              SheetEvaluator.evaluateCellOutcome(
                tempSheet,
                q.ref,
                evaluatorFor(q),
                clk,
                Some(tempWb)
              )
            }
          }

        def foldResult(
          state: PassState,
          q: QualifiedRef,
          result: Either[XLError, CellOutcome]
        ): PassState =
          sheetIndex.get(q.sheet) match
            case None => state
            case Some(idx) =>
              result match
                case Right(outcome) =>
                  counters.time(RecalcCounters.Phase.SheetPut)(
                    state.computed(idx, q, outcome, generationMemo.passCache)
                  )
                case Left(error) => state.failed(idx, q, error)

        def evalPass(
          order: List[QualifiedRef],
          init: PassState,
          clk: Clock
        ): PassState =
          order.foldLeft(init) { (state, q) =>
            evalOne(state.sheets, wb.copy(sheets = state.sheets), q, clk) match
              case None => state // node names a sheet absent from the workbook
              case Some(result) => foldResult(state, q, result)
          }

        def failPass(
          order: IterableOnce[QualifiedRef],
          init: PassState,
          message: String
        ): PassState =
          order.iterator.foldLeft(init) { (state, q) =>
            foldResult(state, q, Left(XLError.FormulaError(formulaText(q), message)))
          }

        /**
         * #767: the errors a wave pass appended, re-listed in `order`'s sequence. Waves fold in
         * depth order, and the canonical order is grid-ordered rather than depth-ordered, so a
         * failure in a shallow wave can follow a deeper one in `order`; each cell fails at most
         * once, so sorting by position gives the sequential pass's error vector exactly.
         */
        def inSequentialOrder(
          order: List[QualifiedRef],
          init: PassState,
          state: PassState
        ): PassState =
          val fresh = state.errors.drop(init.errors.length)
          if fresh.sizeIs <= 1 then state
          else
            val failed = fresh.iterator.map(e => QualifiedRef(e.sheet, e.ref)).toSet
            val position = order.iterator.zipWithIndex.filter((q, _) => failed.contains(q)).toMap
            state.copy(errors =
              init.errors ++ fresh.sortBy(e =>
                position.getOrElse(QualifiedRef(e.sheet, e.ref), Int.MaxValue)
              )
            )

        @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
        def evalParallelWaves(
          waves: Vector[Vector[QualifiedRef]],
          init: PassState,
          clk: Clock,
          threads: Int
        ): (PassState, Option[String]) =
          val threadFactory: ThreadFactory = runnable =>
            val thread = new Thread(
              runnable,
              s"xl-recalc-worker-${ParallelWorkerIds.incrementAndGet()}"
            )
            // Every exit path shuts the pool down. Daemon status is the final lifecycle
            // backstop for a function implementation that ignores interruption.
            thread.setDaemon(true)
            thread
          val pool = Executors.newFixedThreadPool(threads, threadFactory)
          var hardStopped = false

          def cancelOutstanding(futures: java.util.ArrayList[Future[?]]): Unit =
            var i = 0
            while i < futures.size() do
              futures.get(i).cancel(true)
              i += 1

          def stopNow(
            futures: java.util.ArrayList[Future[?]],
            restoreInterrupt: Boolean
          ): Unit =
            hardStopped = true
            cancelOutstanding(futures)
            pool.shutdownNow()
            var interrupted = restoreInterrupt
            try pool.awaitTermination(ParallelShutdownWaitSeconds, TimeUnit.SECONDS)
            catch case _: InterruptedException => interrupted = true
            if interrupted then Thread.currentThread().interrupt()

          try
            var state = init
            var waveIndex = 0
            var abortReason = Option.empty[String]
            while waveIndex < waves.length && abortReason.isEmpty do
              val wave = waves(waveIndex)
              if wave.length < ParallelWaveCutoff then state = evalPass(wave.toList, state, clk)
              else
                val sheets = state.sheets
                val snapshotWb = wb.copy(sheets = sheets)
                val results: Array[Option[Either[XLError, CellOutcome]]] =
                  Array.fill(wave.length)(None)
                // Formula costs are heterogeneous (a SUM over 5,000 cells and a scalar add can
                // share a wave). A shared cursor gives idle workers another cell instead of
                // pinning them behind the slowest static chunk; result slots and the fold order
                // remain deterministic.
                val nextIndex = AtomicInteger(0)
                val workerCount = math.min(threads, wave.length)
                val futures = new java.util.ArrayList[Future[?]]()
                try
                  var worker = 0
                  while worker < workerCount do
                    val task: Runnable = () =>
                      var i = nextIndex.getAndIncrement()
                      while i < wave.length do
                        results(i) = evalOne(sheets, snapshotWb, wave(i), clk)
                        i = nextIndex.getAndIncrement()
                    futures.add(pool.submit(task))
                    worker += 1

                  var futureIndex = 0
                  while futureIndex < futures.size() do
                    futures.get(futureIndex).get()
                    futureIndex += 1
                catch
                  case _: InterruptedException =>
                    val reason = "Parallel recalculation interrupted"
                    stopNow(futures, restoreInterrupt = true)
                    abortReason = Some(reason)
                  case execution: ExecutionException =>
                    Option(execution.getCause) match
                      // InterruptedException is not NonFatal in Scala because ordinary callers
                      // must preserve their own interrupt. Here it belongs to a worker Future;
                      // cancel the wave and report it without spuriously interrupting the caller.
                      case Some(_: InterruptedException) | Some(NonFatal(_)) | None =>
                        val reason = "Parallel recalculation worker failed"
                        stopNow(futures, restoreInterrupt = false)
                        abortReason = Some(reason)
                      case Some(fatal) =>
                        stopNow(futures, restoreInterrupt = false)
                        throw fatal
                  case NonFatal(_) =>
                    val reason = "Parallel recalculation worker failed"
                    stopNow(futures, restoreInterrupt = false)
                    abortReason = Some(reason)

                if abortReason.isEmpty then
                  state = wave.indices.foldLeft(state) { (st, i) =>
                    results(i).fold(st)(foldResult(st, wave(i), _))
                  }

              if abortReason.isEmpty then waveIndex += 1

            abortReason match
              case None => (state, None)
              case Some(reason) =>
                val unfinished = waves.drop(waveIndex).iterator.flatten
                (failPass(unfinished, state, reason), Some(reason))
          finally
            if !hardStopped then
              pool.shutdown()
              try
                if !pool.awaitTermination(ParallelShutdownWaitSeconds, TimeUnit.SECONDS) then
                  pool.shutdownNow()
                  pool.awaitTermination(ParallelShutdownWaitSeconds, TimeUnit.SECONDS)
              catch
                case _: InterruptedException =>
                  pool.shutdownNow()
                  Thread.currentThread().interrupt()

        /**
         * GH-492: fixpoint ONE cyclic condensation node against the threaded temp sheets, then fold
         * the result into the pass state. Successful members write their value into the temp sheets
         * (later components and acyclic cells read them) and into the evaluated map (they cache at
         * the end); failed members keep their original uncached formula cell, so dependents
         * recursively evaluate and surface the underlying error — the same posture as a failed
         * acyclic cell. Exhaustion is NOT an error (Excel keeps the last values); it is reported
         * through the returned [[SccReport]].
         */
        def fixpointStep(
          component: Vector[QualifiedRef],
          iterative: IterativeCalc,
          pinnedClock: Clock,
          state: PassState
        ): (PassState, SccReport) =
          val baseSheets = state.sheets
          def withText(order: Vector[QualifiedRef]): List[(QualifiedRef, Int, String)] =
            order.toList.flatMap(q => sheetIndex.get(q.sheet).map(idx => (q, idx, formulaText(q))))
          // `component` is the canonical grid listing (sheet name, row, column): the report, the
          // fold and the error order keep it. GH-482: a Gauss–Seidel round SWEEPS the members in the graph's
          // within-component order instead, publishing each value to the members after it;
          // Jacobi keeps the canonical sweep so 0.22.x trajectories (seeded-Rng draw order
          // included) reproduce bit for bit.
          val members = withText(component)
          val sweep = iterative.scheme match
            case IterationScheme.GaussSeidel =>
              withText(graph.withinComponentOrder(component))
            case IterationScheme.Jacobi => members
          // GH-469: Excel seeds iterative calculation from the CURRENT cell values. Read them off
          // the THREADED sheets, not the original workbook: a member whose cache the dynamic
          // bucket stripped correctly seeds 0, and no member can be read after being written
          // (each component is visited exactly once, and components are disjoint).
          val seed =
            if iterative.seedFromCaches then warmSeed(baseSheets, members)
            else Map.empty[QualifiedRef, CellValue]
          // GH-537: a FRESH aggregate memo per evaluation region. Under Jacobi that is one round —
          // every member is overlaid CACHED (Formula(expr, Some(previous))) and results apply only
          // at round end, so a range touching members is fixed for the round and its aggregate may
          // be shared by the members that read it; never across rounds, where the same range
          // changes. Under Gauss–Seidel members change mid-round, so the engine asks for a fresh
          // evaluator per member evaluation instead. The engine picks each region's memo (#891).
          val outcome =
            jacobiFixpoint(
              wb,
              baseSheets,
              sweep,
              iterative,
              pinnedClock,
              rngOpt.getOrElse(Rng.system),
              Evaluator.recalculationInstance(_, _),
              seed,
              // #790: a member reuses the graph build's parse of its formula
              (q, text) =>
                SheetEvaluator.parseFormulaCell(text, q.sheet, Some(q.ref), Some(generationMemo))
            )
          // a member's last-round value carries no reason: the round's diagnostic is not kept
          val folded = members.foldLeft(state) { case (st, (q, idx, _)) =>
            outcome.results.get(q) match
              case Some(Right(value)) =>
                st.computed(idx, q, CellOutcome(value, None), generationMemo.passCache)
              case Some(Left(error)) => st.failed(idx, q, error)
              case None => st // unreachable: every member evaluates every round
          }
          val report = SccReport(
            members = members.map((q, _, _) => (q.sheet, q.ref)).toVector,
            converged = outcome.converged,
            rounds = outcome.rounds,
            maxDelta = outcome.maxDelta,
            stalled = outcome.stalled,
            errorValued = members.exists((q, _, _) =>
              outcome.results.get(q).exists(_.exists(RecalcResult.carriedCellError(_).isDefined))
            )
          )
          (folded, report)

        def runPlan(
          plan: Vector[CalcStep],
          iterative: IterativeCalc,
          pinnedClock: Clock,
          init: PassState
        ): (PassState, Vector[SccReport]) =
          plan.foldLeft((init, Vector.empty[SccReport])) {
            case ((state, reports), CalcStep.Straight(order)) =>
              (evalPass(order, state, pinnedClock), reports)
            case ((state, reports), CalcStep.Fixpoint(component)) =>
              val (next, report) = fixpointStep(component, iterative, pinnedClock, state)
              (next, reports :+ report)
          }

        val initState = PassState(initialSheets, Map.empty, Vector.empty, pinned = pinned)

        // GH-492: iterative mode walks the SCC condensation ONCE in dependency-first order — a run
        // of acyclic components is one `evalPass`, each cyclic component is one `jacobiFixpoint`
        // against the threaded temp sheets. Every precedent is therefore a freshly computed value
        // before anything reads it, so no read can fall back to a loaded cache and `converged`
        // certifies the workbook's GLOBAL fixpoint (see RecalcResult). The clock is pinned ONCE
        // for the whole walk: one iterative recalculation is one volatile generation, in the
        // fixpoints AND in the acyclic bridges between them. Non-iterative recalculation uses the
        // same pinned generation so sequential and parallel paths observe identical volatile time.
        val (finalState, cycleReports) = counters.time(RecalcCounters.Phase.Eval)(
          (iterativeOpt, iterationPlan) match
            case (Some(iterative), Some(plan)) =>
              runPlan(plan, iterative, calculationClock, initState)
            case _ =>
              val (mainState, abortReason) = mainWaves match
                case None => (evalPass(orderedMain, initState, calculationClock), None)
                case Some(waves) =>
                  val widest = waves.iterator.map(_.length).maxOption.getOrElse(1)
                  val (state, reason) =
                    evalParallelWaves(waves, initState, calculationClock, math.min(threads, widest))
                  (inSequentialOrder(orderedMain, initState, state), reason)
              val completedState = abortReason match
                case None => evalPass(orderedBucket, mainState, calculationClock)
                case Some(reason) => failPass(orderedBucket, mainState, reason)
              (completedState, Vector.empty[SccReport])
        )

        val PassState(_, successful, evalErrors, reasons, _, writtenArrays) = finalState
        val failures = cycleErrors ++ blockedErrors ++ evalErrors
        counters.time(RecalcCounters.Phase.Finalize)(
          RecalcResult.cacheResultsWith(
            wb,
            successful,
            failures,
            graph.valueDependents,
            cycleReports,
            reasons,
            parsesOf(generationMemo),
            writtenArrays
          )
        )

  /**
   * #767: the slot a cell's top-level evaluation reads column slices at — its own slot in `slots`
   * unless it is `deferred` (a dynamic-bucket member its pass defers, whose reads only evaluation
   * resolves; since #744 the full non-iterative pass defers none).
   */
  private[eval] def callerPosition(
    slots: Map[QualifiedRef, Int],
    deferred: Set[QualifiedRef],
    q: QualifiedRef
  ): EvalPosition =
    if deferred.contains(q) then EvalPosition.None
    else slots.get(q).fold(EvalPosition.None)(EvalPosition.at)

  /**
   * GH-492: the threaded state of one recalculation pass (temp sheets, values, errors) — #692: and
   * the reasons of the error-valued cells, for [[RecalcResult.errorCells]].
   */
  private[eval] final case class PassState(
    sheets: Vector[Sheet],
    values: Map[SheetName, Map[ARef, CellValue]],
    errors: Vector[CellEvalError],
    reasons: Map[QualifiedRef, String] = Map.empty,
    /**
     * #949: the cells an edit wrote. A legacy array member among them keeps the written value, as a
     * plain `put` that does not reach the anchor keeps it: every edit path behaves the same.
     */
    pinned: Set[QualifiedRef] = Set.empty,
    /** #737: after edit pins, including writes whose value happens to match the saved cell. */
    writtenArrays: Set[QualifiedRef] = Set.empty
  ):
    /**
     * A computed cell: threaded onto its sheet and recorded, with its reason when it has one. #767:
     * a write that is not a formula record's cache (the cell holds no formula) may change which
     * cells of the sheet are populated, so it moves `cache`'s structural generation for the sheet.
     */
    def computed(
      idx: Int,
      q: QualifiedRef,
      outcome: CellOutcome,
      cache: Option[PassCache] = None
    ): PassState =
      cache.foreach { passCache =>
        if SheetEvaluator.threadChangesStructure(sheets(idx), q.ref) then
          passCache.structureChanged(q.sheet)
      }
      val threaded = SheetEvaluator.threadComputed(sheets(idx), q.ref, outcome.value)
      val sheetValues = values.getOrElse(q.sheet, Map.empty) + (q.ref -> outcome.value)
      // #949: an array's other cells, written as the constants they are
      val members =
        if pinned.isEmpty || outcome.members.isEmpty then outcome.members
        else outcome.members.filterNot((ref, _) => pinned.contains(QualifiedRef(q.sheet, ref)))
      val (sheet, recorded) =
        if members.isEmpty then (threaded, sheetValues)
        else
          val changed = members.filter((ref, v) => threaded.cells.valueAt(ref) != v)
          // only the member columns' slices are stale; a slice of another column stays right even
          // when a new member widens the used range, since that column has no cell there
          cache.foreach(c =>
            changed.iterator.map(_._1.col.index0).toSet.foreach(c.columnChanged(q.sheet, _))
          )
          (
            changed.foldLeft(threaded)((acc, member) => acc.put(member._1, member._2)),
            sheetValues ++ members
          )
      copy(
        sheets = sheets.updated(idx, sheet),
        values = values.updated(q.sheet, recorded),
        writtenArrays = if members.isEmpty then writtenArrays else writtenArrays + q,
        reasons = outcome.reason.fold(reasons - q)(why => reasons + (q -> why))
      )

    /**
     * A host failure: the cell's cache stripped (Excel recalculates it on open), the error kept,
     * and no reason — a failed cell has no error value to explain.
     */
    def failed(idx: Int, q: QualifiedRef, error: XLError): PassState =
      copy(
        sheets = sheets.updated(idx, SheetEvaluator.stripFormulaCaches(sheets(idx), Set(q.ref))),
        errors = errors :+ CellEvalError(q.sheet, q.ref, error),
        reasons = reasons - q
      )

  /**
   * Snapshot an explicit clock at most once per recalculation generation.
   *
   * The shared gate serializes first access to the caller's Clock, while separate lazy fields keep
   * the capability minimal: a TODAY-only workbook never calls `now`, and a NOW-only workbook never
   * calls `today`. Scala publishes each lazy result safely to every wave worker. Workbooks without
   * volatile time functions never force either snapshot.
   */
  private[eval] def pinnedCalculationClock(clock: Clock): Clock = new Clock:
    private val gate = new Object
    private lazy val generationToday = gate.synchronized(clock.today())
    private lazy val generationNow = gate.synchronized(clock.now())

    def today(): java.time.LocalDate = generationToday
    def now(): java.time.LocalDateTime = generationNow

  private val ParallelWorkerIds = AtomicInteger(0)
  private val ParallelShutdownWaitSeconds = 5L

  /** GH-520: hard cap on requested parallelism — a pool wider than this only adds contention. */
  private val MaxParallelism = 64

  /**
   * GH-520: waves narrower than this evaluate through the sequential fold. A chain-shaped region
   * produces thousands of single-cell waves; per-cell thread handoff would cost more than the
   * evaluation itself.
   */
  private val ParallelWaveCutoff = 16

  /**
   * GH-492: one step of the condensation walk.
   *
   * `Straight` batches a maximal run of CONSECUTIVE acyclic condensation nodes into a single
   * `evalPass` — which is why the non-iterative plan degenerates to one `Straight` holding the
   * whole topological order, i.e. to exactly the pre-GH-492 single pass.
   */
  private[eval] enum CalcStep derives CanEqual:
    case Straight(order: List[QualifiedRef])
    case Fixpoint(members: Vector[QualifiedRef])

  /** Collapse consecutive acyclic components into one `Straight`; each cyclic node is a step. */
  private[eval] def buildPlan(components: Vector[DependencyGraph.Scc]): Vector[CalcStep] =
    val (steps, trailing) =
      components.foldLeft((Vector.empty[CalcStep], Vector.empty[QualifiedRef])) {
        case ((acc, run), c) =>
          if c.cyclic then
            val flushed = if run.isEmpty then acc else acc :+ CalcStep.Straight(run.toList)
            (flushed :+ CalcStep.Fixpoint(c.members), Vector.empty[QualifiedRef])
          else (acc, run ++ c.members)
      }
    if trailing.isEmpty then steps else steps :+ CalcStep.Straight(trailing.toList)

  /**
   * GH-469: the members' currently cached values — Excel's iterative-calculation seed. Members with
   * no cache are omitted and fall back to 0 inside [[jacobiFixpoint]].
   *
   * Every cached value but an error seeds (#910): numbers, text, TRUE/FALSE and dates. Excel starts
   * iteration from whatever a cell holds, so a latch (`=IF(B1=76, C1, A1)`) keeps the value it
   * holds. That reverses the text half of GH-469's safeguard on purpose: a stale text cache in an
   * arithmetic cycle now persists as `#VALUE!` (`"junk" * 0.5`), as it does in Excel;
   * `seedFromCaches = false` (scripting API) is the cold start that heals it. Error caches never
   * seed: arithmetic propagates them (`#DIV/0! * 0.5 + 10` is `#DIV/0!`), so one would wedge a
   * healthy cycle at its poison and report `converged = true`. Nor does the placeholder xl's XLSB
   * writer stores for an uncached formula (`""` on a formula flagged to recalculate): read back, it
   * is no value the cell held, and the member starts at 0 as an uncached one does.
   */
  private[eval] def warmSeed(
    baseSheets: Vector[Sheet],
    members: List[(QualifiedRef, Int, String)]
  ): Map[QualifiedRef, CellValue] =
    members.flatMap { (q, idx, _) =>
      baseSheets.lift(idx).fold(CellValue.Empty)(_.cells.valueAt(q.ref)) match
        case CellValue.Formula(_, Some(CellValue.Error(_)), _) => None
        // xl's XLSB writer stores an uncached formula as "" flagged to recalculate: no held value
        case CellValue.Formula(_, Some(CellValue.Text("")), FormulaKind.Normal(_, true)) => None
        case CellValue.Formula(_, Some(cached), _) => Some(q -> cached)
        case _ => None
    }.toMap

  /**
   * GH-492: the outcome of one component's Jacobi fixpoint.
   *
   * @param maxDelta
   *   the largest |Δ| among NUMERIC members in the final round (None when no member was numeric)
   */
  private[eval] final case class FixpointOutcome(
    results: Map[QualifiedRef, Either[XLError, CellValue]],
    converged: Boolean,
    rounds: Int,
    maxDelta: Option[BigDecimal],
    stalled: Boolean
  )

  /**
   * The shared fixpoint engine (GH-373/GH-453/GH-454/GH-492/GH-482): iterate `members` against
   * `baseSheets` until every member's |Δ| < `maxChange` (strict), the loop stalls, or `maxIter`
   * rounds. (The name predates GH-482; the scheme is `iterative.scheme`.)
   *
   * Each member is `(qualified ref, index of its sheet in baseSheets, formula text)`, in the order
   * the caller wants them SWEPT. Members seed from `seed`, falling back to 0 for anything absent
   * (`Map.empty` therefore reproduces the original all-zero seeding exactly); each round overlays
   * every member's cell with `Formula(expr, Some(previousValue))` so every reference to a member —
   * including self-references — reads the previous round's value while the member's formula
   * re-evaluates. Callers pin the clock BEFORE calling (one fixpoint is one volatile generation). A
   * member that throws holds its previous value for later rounds (GH-388 degradation) and reports
   * its Left only from the final round.
   *
   * GH-482 — the scheme. Under [[IterationScheme.Jacobi]] every member reads that fixed overlay and
   * the sweep order is immaterial to the values. Under [[IterationScheme.GaussSeidel]] (the
   * default) the members are swept in list order and each `Right` is published into the overlay
   * before the next member evaluates — Excel's sequential sweep — so the order IS observable; the
   * callers pass `DependencyGraph.withinComponentOrder`, a pure function of the graph. Convergence
   * (`|Δ|` against the round's start) and the stationarity exit are scheme-independent.
   *
   * GH-537 — the per-round costs and the exit:
   *   - Member text never changes across rounds, so each DISTINCT member text is PARSED ONCE here
   *     (through `parse`, [[SheetEvaluator.parseFormula]] unless a test injects a counting seam)
   *     and its `TExpr` evaluated per round ([[SheetEvaluator.evaluateParsedWith]]); a parse
   *     failure is the same `Parse error:` XLError the acyclic path reports.
   *   - A member whose overlay is a PINNED cache (GH-353: a cached closed-workbook formula) never
   *     evaluates — it is the constant its saved value says (#961: falling back to `seed(q)` only
   *     when the base sheets hold no cache), its overlay from the first round on; that is decided
   *     once, not re-derived per round.
   *   - `roundEvaluator` is called once per Jacobi round with a FRESH aggregate memo: sound within
   *     a round (every member is overlaid cached, results apply at round end, so a range over
   *     members is fixed for the round) and unsound across rounds (the same range changes). A
   *     Gauss–Seidel sweep changes the overlay mid-round, so it calls the factory once per member
   *     evaluation. #891: every region's memo shares one [[Evaluator.AggregateMemo.fixpointCache]],
   *     so criteria ranges that hold no member are copied and indexed once per fixpoint. Every
   *     factory call receives the round's tracked `Rng`, preserving one underlying sequence.
   *   - A round that reproduces the previous one EXACTLY without converging can stop only if it
   *     consumed no randomness. RAND can be rounded and RANDBETWEEN can repeat, so equal cell
   *     values do not prove a random round will replay. Tracking draws at the existing `Rng`
   *     boundary also covers defined names, dynamic references and recursively evaluated cells,
   *     including a draw that throws. Without a draw, evaluation is fixed by the unchanged overlay
   *     and pinned clock; a failed member will fail again, so the loop reports `stalled` instead of
   *     burning `maxIter`.
   *
   * Non-convergence KEEPS the last values with no error — Excel's semantics, and the reason
   * exhaustion surfaces through [[FixpointOutcome]] rather than as a [[CellEvalError]].
   *
   * Used by both `recalculate(IterativeCalc)` (one call per cyclic condensation node) and the
   * data-table seeder's circular what-if substitution.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private[eval] def jacobiFixpoint(
    wb: Workbook,
    baseSheets: Vector[Sheet],
    members: List[(QualifiedRef, Int, String)],
    iterative: IterativeCalc,
    pinnedClock: Clock,
    rng: Rng,
    roundEvaluator: (Rng, Evaluator.AggregateMemo) => Evaluator,
    seedValues: Map[QualifiedRef, CellValue],
    parse: (QualifiedRef, String) => XLResult[TExpr[?]] = (_, text) =>
      SheetEvaluator.parseFormula(text),
    columnCache: Boolean = true
  ): FixpointOutcome =
    val zero: CellValue = CellValue.Number(BigDecimal(0))
    val seed: Map[QualifiedRef, CellValue] =
      members.map((q, _, _) => q -> seedValues.getOrElse(q, zero)).toMap
    val maxRounds = math.max(1, iterative.maxIter)
    // GH-537: one parse per DISTINCT text per fixpoint (FixpointEngineSpec counts them), made at
    // the first member holding the text (#790: `parse` may reuse the build's parse of that cell).
    val parsedText: Map[String, XLResult[TExpr[?]]] =
      members.distinctBy(_._3).map((q, _, text) => text -> parse(q, text)).toMap
    val parsed: Map[QualifiedRef, XLResult[TExpr[?]]] =
      members.map((q, _, text) => q -> parsedText(text)).toMap
    // Each member's formula kind, read from the book: an array formula member (a CSE record or a
    // dynamic-array anchor) evaluates as an array in every round, a plain one as a plain cell.
    val kinds: Map[QualifiedRef, FormulaKind] =
      members.map { (q, idx, _) =>
        val kind: FormulaKind =
          baseSheets.lift(idx).fold(CellValue.Empty)(_.cells.valueAt(q.ref)) match
            case CellValue.Formula(_, _, k) => k
            case _ => FormulaKind.Normal()
        q -> kind
      }.toMap
    def memberEvaluator(q: QualifiedRef, evaluator: Evaluator): Evaluator =
      kinds.get(q) match
        case Some(_: FormulaKind.ArrayFormula) => evaluator.withArrayResults
        case _ => evaluator
    def overlay(q: QualifiedRef, text: String, value: Option[CellValue]): CellValue =
      CellValue.Formula(text, value, kinds.getOrElse(q, FormulaKind.Normal()))
    // #961: each member's saved value as the base sheets hold it (a cache the caller stripped is
    // absent); a member reaching an unloaded workbook keeps it every round
    val savedValue: Map[QualifiedRef, CellValue] =
      members.flatMap { (q, idx, _) =>
        baseSheets.lift(idx).map(_.cells.valueAt(q.ref)).collect {
          case CellValue.Formula(_, Some(cached), _) => q -> cached
        }
      }.toMap
    // Pinned-ness depends on the text and on a cache being present — both fixed for the fixpoint.
    // #961: a pinned member holds its saved value, not the iteration seed, which is 0 when the
    // fixpoint starts cold (the data-table seeder, `seedFromCaches = false`)
    val pinnedConstant: Map[QualifiedRef, CellValue] =
      members.flatMap { (q, _, text) =>
        val pinValue = savedValue.getOrElse(q, seed(q))
        SheetEvaluator.pinnedCache(CellValue.Formula(text, Some(pinValue)), parsedText).map(q -> _)
      }.toMap

    // Convergence: numeric values compare by |Δ| < maxChange (strict, per Excel); non-numeric
    // results converge only on exact equality — GH-344: an error VALUE arriving as a member's
    // Right converges the moment it repeats (Error(Div0) == Error(Div0)), so error-valued cycle
    // members fixpoint like any other value with no code change.
    def changeBelowThreshold(prev: CellValue, next: CellValue): Boolean =
      (prev, next) match
        case (CellValue.Number(a), CellValue.Number(b)) => (a - b).abs < iterative.maxChange
        case (a, b) => a == b

    /** |Δ| for a numeric member that stayed numeric; None otherwise. */
    def numericDelta(prev: CellValue, next: CellValue): Option[BigDecimal] =
      (prev, next) match
        case (CellValue.Number(a), CellValue.Number(b)) => Some((a - b).abs)
        case _ => None

    /** One member against the round's overlay — GH-388 total: a throw is this member's Left. */
    def evaluateMember(
      q: QualifiedRef,
      idx: Int,
      text: String,
      sheets: Vector[Sheet],
      tempWb: Workbook,
      evaluator: Evaluator
    ): Either[XLError, CellValue] =
      pinnedConstant.get(q) match
        case Some(constant) => Right(constant)
        case None =>
          EvalDefect.xlGuard(text, Some(q.ref)) {
            parsed(q).flatMap(expr =>
              SheetEvaluator.evaluateParsedWith(
                sheets(idx),
                text,
                expr,
                memberEvaluator(q, evaluator),
                pinnedClock,
                Some(tempWb),
                Some(q.ref),
                savedValue.get(q)
              )
            )
          }

    // #891: the slices and equality indexes every region of this fixpoint shares (parity tests
    // switch them off with `columnCache`)
    val cells = Option.when(columnCache)(Evaluator.AggregateMemo.fixpointCache(members.map(_._1)))
    def regionMemo(): Evaluator.AggregateMemo =
      cells.fold(new Evaluator.AggregateMemo(columnCache = false))(
        Evaluator.AggregateMemo.inFixpoint
      )

    // #904: membership and order are fixed. Only the values vary between Jacobi rounds.
    val membersBySheet = members.groupBy(_._2).toVector.sortBy(_._1).map { (idx, onSheet) =>
      (idx, onSheet, IArray.from(onSheet.iterator.map(_._1.ref)))
    }

    def snapshot(values: Map[QualifiedRef, CellValue]): Vector[Sheet] =
      membersBySheet.foldLeft(baseSheets) { case (sheets, (idx, onSheet, refs)) =>
        val cells =
          IArray.from(onSheet.iterator.map((q, _, text) => overlay(q, text, values.get(q))))
        sheets.updated(idx, sheets(idx).withValues(refs, cells))
      }

    @annotation.tailrec
    def loop(
      round: Int,
      prev: Map[QualifiedRef, CellValue],
      overlaid: Vector[Sheet]
    ): FixpointOutcome =
      // Evaluation-local observation of the existing effect capability: all evaluators in this
      // round share this wrapper, and the underlying sequence continues across rounds. Mark the
      // attempt before delegating because a custom Rng may advance its state and then throw.
      var drewRandomness = false
      val roundRng = new Rng:
        def nextDouble(): Double =
          drewRandomness = true
          rng.nextDouble()
      val (results, published) = iterative.scheme match
        case IterationScheme.Jacobi =>
          // Every member reads the round's FIXED overlay: one evaluator (one memo) per round.
          val tempWb = wb.copy(sheets = overlaid)
          val evaluator = roundEvaluator(roundRng, regionMemo())
          val evaluated = members.map { (q, idx, text) =>
            q -> evaluateMember(q, idx, text, overlaid, tempWb, evaluator)
          }.toMap
          (evaluated, None)
        case IterationScheme.GaussSeidel =>
          // GH-482: sweep in `members` order (the caller's within-component order), publishing
          // each Right into the overlay before the next member reads it; a Left leaves the
          // previous value in place. The overlay changes mid-round, so every evaluation gets a
          // fresh evaluator — a memo shared across members would hand back stale aggregates.
          val (finalSheets, swept) =
            members.foldLeft((overlaid, Map.empty[QualifiedRef, Either[XLError, CellValue]])) {
              case ((sheets, acc), (q, idx, text)) =>
                val result =
                  evaluateMember(
                    q,
                    idx,
                    text,
                    sheets,
                    wb.copy(sheets = sheets),
                    roundEvaluator(roundRng, regionMemo())
                  )
                val published = result match
                  case Right(value) =>
                    sheets.updated(
                      idx,
                      sheets(idx).put(q.ref, overlay(q, text, Some(value)))
                    )
                  case Left(_) => sheets
                (published, acc.updated(q, result))
            }
          (swept, Some(finalSheets))
      val converged = members.forall { (q, _, _) =>
        results(q) match
          case Right(next) => changeBelowThreshold(prev.getOrElse(q, zero), next)
          case Left(_) => false
      }
      // A throwing/failing member holds its previous value for the next round so the rest of the
      // core keeps converging (GH-388 degradation, not unwinding).
      val next = members.map { (q, _, _) =>
        q -> results(q).getOrElse(prev.getOrElse(q, zero))
      }.toMap
      // GH-537: an exact replay that did not converge has a failing member (the Left guard keeps
      // the verdict literal even for a degenerate maxChange <= 0, where an all-Right exact replay
      // never satisfies the strict |Δ| < maxChange and legitimately runs to maxIter).
      val stalled =
        !converged && !drewRandomness && next == prev && results.valuesIterator.exists(_.isLeft)
      if converged || stalled || round >= maxRounds then
        val maxDelta = members.flatMap { (q, _, _) =>
          results(q).toOption.flatMap(next => numericDelta(prev.getOrElse(q, zero), next))
        }.maxOption
        FixpointOutcome(results, converged, round, maxDelta, stalled)
      // A sweep already wrote every success and kept every failure at its previous value.
      // Its final immutable sheets are exactly the next overlay. Jacobi has only read the old
      // snapshot, so publish its results together before the next round.
      else loop(round + 1, next, published.getOrElse(snapshot(next)))

    // #961: a pinned member's overlay holds its constant from the first round, so the members
    // that read it never see the seed instead
    val initial = seed ++ pinnedConstant
    loop(1, initial, snapshot(initial))
