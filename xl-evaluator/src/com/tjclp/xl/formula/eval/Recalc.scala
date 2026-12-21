package com.tjclp.xl.formula.eval

import java.util.regex.Pattern

import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.{Cell, CellError, CellValue, FormulaKind}
import com.tjclp.xl.error.XLError
import com.tjclp.xl.formula.Clock
import com.tjclp.xl.formula.graph.{DependencyGraph, FormulaParses, MetadataChanges, NameChanges}
import com.tjclp.xl.formula.graph.DependencyGraph.QualifiedRef
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.syntax.*
import com.tjclp.xl.workbooks.{CalcPr, Workbook}

/**
 * A formula cell that failed to evaluate during `Workbook.recalculate`, with its location and
 * structured error. The cell is left uncached — Excel recalculates it on open.
 *
 * GH-344: these are COULD-NOT-EVALUATE host failures only (parse errors, missing sheets, unknown
 * functions, cycle participants and blocked cells, contained blowups). A formula that COMPUTES an
 * Excel error value (#DIV/0!, #N/A, ...) is a successful evaluation — it caches, writes as a
 * `t="e"` cell, and reports through [[RecalcResult.excelErrors]] instead.
 */
final case class CellEvalError(
  sheet: SheetName,
  ref: ARef,
  error: XLError
) derives CanEqual:
  /**
   * Human-readable one-liner: `Sales!B2: Formula error in '=A1/0': ...` — GH-280: cell-ref-shaped
   * sheet names quote (`'A1'!B2: ...`) so the location reads unambiguously.
   */
  def render: String = s"${SheetName.quoteForFormula(sheet.value)}!${ref.toA1}: ${error.message}"

/**
 * The per-cell answer of `sheet.evaluateForRangePerCell` — the total range evaluation behind `xl
 * view --eval`. Unlike the fail-fast `evaluateForRange`, one formula that cannot evaluate does not
 * sink the rest: it is reported in `failures`, and the formulas that depend on it inside the
 * evaluation closure are `blocked` — never evaluated, so no stale cache is mixed into a live value
 * (the `RecalcResult` contract, GH-563).
 *
 * @param values
 *   the computed value of every formula cell inside the requested range that evaluated (an Excel
 *   error value such as #DIV/0! is a value, not a failure)
 * @param failures
 *   the formulas of the evaluation closure that could not evaluate — the range's own and the
 *   precedents outside it, on the range's sheet (in row-major order, cycle members included) and
 *   then on other sheets (#891; each [[CellEvalError]] names its sheet)
 * @param blocked
 *   the formulas of the closure on the range's sheet left unevaluated because a formula they depend
 *   on failed, in row-major order
 */
final case class RangeEvalResult(
  values: Map[ARef, CellValue],
  failures: Vector[CellEvalError],
  blocked: Vector[ARef],
  unconverged: Vector[SccReport] = Vector.empty
) derives CanEqual:

  /**
   * True when every formula of the evaluation closure computed a value. A cycle that ran out of
   * rounds still computed values (the last round's, as Excel keeps them), so it does not make a
   * result unclean: read [[unconvergedVerdict]] for that.
   */
  def isClean: Boolean = failures.isEmpty && blocked.isEmpty

  /**
   * #917: the verdict of the cycles in [[unconverged]], in the words `recalc` uses for the same
   * book ([[RecalcResult.unconvergedVerdict]]); `None` when every cycle the range depends on
   * converged, or nothing iterated.
   */
  def unconvergedVerdict: Option[String] = SccReport.unconvergedVerdict(unconverged)

  /**
   * One line naming what did not evaluate — the first three failures rendered with their location,
   * the rest counted, then the blocked dependents — or, when clean, the count of formulas the range
   * evaluated:
   * {{{
   * Evaluated 12 formulas
   * Sheet1!F2: Formula error in '=Missing!A1+1': ...; 1 dependent formula not evaluated (G2)
   * Sheet1!F2: ...; Sheet1!F3: ...; Sheet1!F4: ...; … and 2 more; 3 dependent formulas not evaluated (G2, G3, G4)
   * }}}
   */
  def summary: String =
    def plural(n: Int, one: String, many: String): String = if n == 1 then one else many
    if isClean then s"Evaluated ${values.size} ${plural(values.size, "formula", "formulas")}"
    else
      val maxShown = 3
      val shown = failures.take(maxShown).map(_.render)
      val more =
        if failures.sizeIs > maxShown then Vector(s"… and ${failures.size - maxShown} more")
        else Vector.empty
      val maxBlocked = 5
      val dependents =
        if blocked.isEmpty then Vector.empty
        else
          val refs = blocked.take(maxBlocked).map(_.toA1) ++
            (if blocked.sizeIs > maxBlocked then Vector("…") else Vector.empty)
          val label = plural(blocked.size, "dependent formula", "dependent formulas")
          Vector(s"${blocked.size} $label not evaluated (${refs.mkString(", ")})")
      (shown ++ more ++ dependents).mkString("; ")

/**
 * GH-482: how the members of ONE cyclic component read each other within an iterative round.
 */
enum IterationScheme derives CanEqual:
  /**
   * Every member reads the PREVIOUS round's values, so member order is immaterial to the values.
   * The scheme of 0.13.0–0.22.x; keep it to reproduce those trajectories bit for bit.
   */
  case Jacobi

  /**
   * Members evaluate in [[com.tjclp.xl.formula.graph.DependencyGraph.withinComponentOrder]] and
   * each published value is read by the members after it — a sequential sweep with the latest
   * values, Excel's iteration model, in Excel's documented sweep order (left to right, top to
   * bottom; the cut is the component's top-left member). Under it the circular chain `A1 = B1+1`,
   * `B1 = A1` reaches 100/100 after 100 iterations and a self-referencing counter steps once per
   * iteration, which Jacobi does not reproduce (~50/50). Typically far fewer rounds on banker-book
   * cycles (average-balance idioms). The default since 0.23.0.
   *
   * The sweep order is xl's deterministic graph order, not a calc chain read from the file: that it
   * lands where Excel's own chain does on a given book has not been verified against Excel.
   */
  case GaussSeidel

/**
 * GH-373: opt-in bounded iterative calculation for circular workbooks.
 *
 * Professional models are routinely circular by design (interest on average debt balances) and ship
 * with `<calcPr iterate="1">`. Passing an `IterativeCalc` to `recalculate` fixpoints each cyclic
 * component: members seed from their cached values, errors excepted (0 when uncached; #910), every
 * round re-evaluates the members, and the loop stops when every member's |Δ| < `maxChange`, after
 * `maxIter` rounds, or (GH-537) as soon as a round consumes no randomness and replays the previous
 * one exactly while a member still fails to evaluate. Non-convergence keeps the last values with NO
 * error — Excel's semantics, and the deliberate inversion of the default path's circular-reference
 * errors. Within a component the members read each other per [[IterationScheme]] — Gauss–Seidel by
 * default (GH-482: Excel's iterative calculation is a sequential sweep using the latest values, NOT
 * a Jacobi round as 0.13.0–0.22.x assumed); between components the condensation walk is
 * Gauss–Seidel by construction (GH-492).
 *
 * Deliberately NOT auto-derived from `wb.metadata.calcPr` — iteration is opt-in so the default
 * `recalculate()` stays byte-identical. Bridge explicitly when honoring a file's settings:
 * {{{
 * wb.metadata.calcPr
 *   .filter(_.iterativeCalculation)
 *   .map(IterativeCalc.fromCalcPr)
 *   .fold(wb.recalculate())(it => wb.recalculate(it))
 * }}}
 *
 * GH-492: `maxIter`/`maxChange` are PER strongly-connected component, not per workbook. Each cyclic
 * component fixpoints against its own budget while the condensation is walked in dependency-first
 * order, so one permanently-oscillating cycle can no longer burn the budget of (or block the
 * convergence verdict of) an unrelated one. Worst-case total work is unchanged (`maxIter × |cyclic
 * core|` member evaluations) and matches Excel's per-cell budget.
 *
 * @param maxIter
 *   Iteration cap (Excel UI default 100; values < 1 are treated as 1)
 * @param maxChange
 *   Convergence threshold: iteration stops when every cycle member changes by LESS than this
 *   between rounds (Excel UI default 0.001)
 * @param seedFromCaches
 *   GH-469: seed each cycle member from its LOADED cached value when it has one, falling back to 0
 *   otherwise — Excel's semantics (iterative calculation starts from the current cell values). A
 *   book already at a valid fixpoint therefore re-solves to itself in one round instead of being
 *   driven back through the 0-seed transient, which on guarded topologies (mutually
 *   `IF(ISERROR(…))`-guarded pairs) silently replaced valid numeric caches with the guard's text
 *   branch — itself a fixpoint, so the run reported convergence with no error at all. Every cached
 *   value but an error seeds (#910: a latch keeps the text, TRUE/FALSE or date it holds, as in
 *   Excel), so a stale text cache in an arithmetic cycle persists as `#VALUE!`, as it does in
 *   Excel. Error caches never seed: arithmetic propagates them, so one would wedge a healthy cycle
 *   at its poison and report `converged = true`; nor does the `""` placeholder xl's XLSB writer
 *   stores for an uncached formula. Set false for a cold start: the supported escape hatch for a
 *   book whose caches are known to be poisoned, and the pre-#910 healing of stale text caches
 *   (scripting API only: the CLI always honours the book's calcPr with this default). Members whose
 *   cache the dynamic (INDIRECT/OFFSET) bucket strips seed 0 regardless — their caches are declared
 *   stale.
 * @param scheme
 *   GH-482: how a component's members read each other within a round — [[IterationScheme]].
 *   Gauss–Seidel (the default, Excel's sweep) makes the evaluation ORDER observable: members are
 *   swept in [[com.tjclp.xl.formula.graph.DependencyGraph.withinComponentOrder]], a pure function
 *   of the graph, so results are still deterministic and insertion-order independent; a seeded
 *   [[com.tjclp.xl.formula.Rng]] is repeatable. Values land inside the same `maxChange` ball on a
 *   different trajectory and round counts change; `IterationScheme.Jacobi` reproduces the
 *   0.13.0–0.22.x trajectories.
 */
final case class IterativeCalc(
  maxIter: Int,
  maxChange: BigDecimal,
  seedFromCaches: Boolean = true,
  scheme: IterationScheme = IterationScheme.GaussSeidel
) derives CanEqual

object IterativeCalc:
  /**
   * Lift a workbook's modeled `<calcPr>` into iteration settings, applying Excel's defaults (100,
   * 0.001) for absent attributes and the default scheme ([[IterationScheme.GaussSeidel]], what
   * Excel does with the file). Callers gate on `calcPr.iterativeCalculation` themselves — see the
   * bridge example on [[IterativeCalc]].
   */
  def fromCalcPr(cp: CalcPr): IterativeCalc =
    IterativeCalc(cp.maxIterations.getOrElse(100), cp.maxChange.getOrElse(BigDecimal("0.001")))

/**
 * GH-492: one cyclic strongly-connected component's fixpoint verdict.
 *
 * Members are the component's cells sorted by (sheet name, row, column) — the canonical grid
 * listing. The order a Gauss–Seidel round EVALUATES them in is
 * `DependencyGraph.withinComponentOrder` (GH-482), a pure function of the graph. Uses
 * `(SheetName, ARef)` rather than the graph package's `QualifiedRef`: the latter does not derive
 * `CanEqual`, and the public result type stays free of a graph dependency (the same shape
 * [[CellEvalError]] already uses).
 *
 * @param converged
 *   true iff every member's |Δ| dropped below `maxChange` within `maxIter` rounds
 * @param rounds
 *   rounds actually run for THIS component — `maxIter` on exhaustion, the converging round on
 *   convergence, the first replayed round on a stall
 * @param maxDelta
 *   the largest |Δ| among numeric members in the final round (None when no member was numeric) —
 *   the residual a caller can size an exhaustion against
 * @param stalled
 *   GH-537: true iff the fixpoint stopped early because a round reproduced the previous one EXACTLY
 *   while some member still failed to evaluate and no randomness was consumed. With the clock
 *   pinned and the random sequence untouched, every further round would have been the same replay:
 *   the loop stops there instead of burning `maxIter`. Equal values after a random draw do not
 *   prove stationarity (RANDBETWEEN can repeat), so those rounds cannot stall. A stalled component
 *   is never `converged` — the failing member is reported as a [[CellEvalError]] — and `rounds` ≤
 *   `maxIter`: below it whenever the replay arrives before the budget runs out, equal when the
 *   first replay lands on the last budgeted round. Exhaustion proper (values still moving at
 *   `maxIter`) reports `stalled = false`.
 * @param errorValued
 *   #678: true iff some member's final value is an Excel error (#DIV/0!, #N/A, ...). Excel treats
 *   an error as a stable value, so a cycle can CONVERGE onto one — `A1 = 1/B1`, `B1 = 1/A1` from a
 *   zero seed settles on `#DIV/0!` in two rounds — and [[RecalcResult.certified]] deliberately
 *   stays true there (it certifies the fixpoint, not the data). This flag is how a caller tells a
 *   healthy fixpoint from an error-valued one without scanning [[RecalcResult.excelErrors]].
 */
final case class SccReport(
  members: Vector[(SheetName, ARef)],
  converged: Boolean,
  rounds: Int,
  maxDelta: Option[BigDecimal],
  stalled: Boolean = false,
  errorValued: Boolean = false
) derives CanEqual:

  /**
   * e.g. `'Debt'!B7, 'Debt'!B8 (+3 more): exhausted 400 round(s), max |Δ| = 3.9` or
   * `'Debt'!B7, 'Debt'!B8: stalled after 2 round(s): a member fails every round`
   */
  def render: String =
    val shown = members
      .take(2)
      .map((s, r) => s"${SheetName.quoteForFormula(s.value)}!${r.toA1}")
      .mkString(", ")
    val more = if members.sizeIs > 2 then s" (+${members.size - 2} more)" else ""
    val delta = maxDelta.fold("")(d => s", max |Δ| = $d")
    s"$shown$more: $verdict$delta"

  /**
   * THIS component's verdict with ITS rounds — `converged in 7 round(s)`, `stalled after 2
   * round(s): a member fails every round`, `exhausted 400 round(s)` — and #678's `converged in 2
   * round(s) onto error values` for a fixpoint some member holds an error at. GH-537: a stalled
   * component reports the round its replay was detected on, never another component's count.
   */
  def verdict: String =
    if converged && errorValued then s"converged in $rounds round(s) onto error values"
    else if converged then s"converged in $rounds round(s)"
    else if stalled then s"stalled after $rounds round(s): a member fails every round"
    else s"exhausted $rounds round(s)"

object SccReport:

  /**
   * The one verdict of a set of unconverged components (see [[RecalcResult.unconvergedVerdict]],
   * which documents the wording): exhaustion is the headline, else the stall rounds; `None` for an
   * empty set.
   */
  def unconvergedVerdict(unconverged: Vector[SccReport]): Option[String] =
    val (stalled, exhausted) = unconverged.partition(_.stalled)
    exhausted.map(_.rounds).maxOption match
      case Some(budget) =>
        Some(s"exhausted $budget round(s) without converging (last values kept)")
      case None =>
        val rounds = stalled.map(_.rounds)
        (rounds.minOption, rounds.maxOption) match
          case (Some(lo), Some(hi)) if lo == hi =>
            Some(s"stalled after $hi round(s): a cyclic member fails every round")
          case (Some(lo), Some(hi)) =>
            Some(s"stalled after $lo–$hi round(s): a cyclic member fails every round")
          case _ => None

/**
 * #692: one formula cell whose computed VALUE is an Excel error, as the recalc summary and `recalc
 * --json` name it: where, which code, and — when the evaluator raised the error with a diagnostic
 * (a lookup's miss echoing its call, a division's operands) — why. A reason is `None` for an error
 * that arrived as a plain value: `NA()`, an error literal, a precedent's error read through a
 * reference, or a cycle member's last-round value.
 */
final case class ErrorValueCell(
  sheet: SheetName,
  ref: ARef,
  error: CellError,
  reason: Option[String]
) derives CanEqual:
  /**
   * `Sales!B2 #N/A — VLOOKUP exact match not found: VLOOKUP(42, A1:A3, 2, FALSE)` — one line, the
   * reason bounded by [[ErrorValueCell.boundReason]] and the sheet name's control characters
   * replaced the same way (`SheetName` rejects only `:\/?*[]`, so an untrusted workbook's name can
   * carry an escape sequence as a key can; the name is never cut or collapsed, so it still tells
   * two sheets apart). [[reason]] and [[sheet]] keep the full text (a lookup key echoes the cell it
   * came from, up to 32,767 characters, newlines included); the rendering is what the one-line
   * summary and the CLI's text output can carry.
   */
  def render: String =
    val name = SheetName.quoteForFormula(ErrorValueCell.withoutControls(sheet.value))
    val at = s"$name!${ref.toA1} ${error.toExcel}"
    reason.fold(at)(why => s"$at — ${ErrorValueCell.boundReason(why)}")

object ErrorValueCell:

  /** The longest rendered reason in Unicode code points, including the `…` that marks a cut. */
  val MaxReasonLength: Int = 120

  /**
   * The control characters (the C0 and C1 blocks, `\p{Cc}`: CR, LF, tab, NEL, ESC, BEL, DEL, …) and
   * the Unicode line and paragraph separators `\s` leaves out, as a regex character class body.
   */
  private val Controls: String = "\\p{Cc}\\u2028\\u2029"

  /** Every run of whitespace and [[Controls]]. */
  private val ControlsAndWhitespace: Pattern = Pattern.compile(s"[\\s$Controls]+")

  /** One of [[Controls]]. */
  private val Control: Pattern = Pattern.compile(s"[$Controls]")

  /**
   * `text` with each control character and line separator a single space and nothing else touched:
   * how [[ErrorValueCell.render]] carries the sheet name, whose spaces are its own.
   */
  private def withoutControls(text: String): String = Control.matcher(text).replaceAll(" ")

  /**
   * A reason as the one-line summary carries it: every line break (CR, LF, NEL and the Unicode line
   * and paragraph separators), tab and other control character a single space — a lookup echoes its
   * key, so an untrusted workbook's ANSI or OSC escape sequence must not reach the terminal through
   * a summary the user never asked to see — runs of whitespace collapsed, then cut to
   * [[MaxReasonLength]] Unicode code points with a trailing `…`, keeping surrogate pairs whole.
   * [[ErrorValueCell.reason]] (and so the JSON `reason`) keeps the text as the cell holds it.
   */
  def boundReason(reason: String): String =
    val oneLine = ControlsAndWhitespace.matcher(reason).replaceAll(" ").trim
    if oneLine.codePointCount(0, oneLine.length) <= MaxReasonLength then oneLine
    else oneLine.substring(0, oneLine.offsetByCodePoints(0, MaxReasonLength - 1)) + "…"

/**
 * Result of a total, whole-workbook recalculation (`wb.recalculate()`).
 *
 * Evaluation is per-cell: a failing or cyclic formula is collected into `errors` and left uncached,
 * while every other formula — including those on the same sheet — still evaluates and caches.
 * Cross-sheet references are resolved against the workbook automatically.
 *
 * GH-344: Excel error VALUES are RESULTS, not failures. A formula computing #DIV/0! caches
 * `Formula(expr, Some(CellValue.Error(Div0)))`, writes as a `t="e"` cell (round-trip stable), and
 * its dependents read the error value exactly as Excel's do. Such cells appear in [[excelErrors]],
 * never in [[errors]].
 *
 * @param workbook
 *   The workbook with every successfully evaluated formula cached (`Formula(expr, Some(value))`) —
 *   including formulas whose computed value is an Excel error
 * @param evaluated
 *   Computed values per sheet for inspection without re-reading cells
 * @param errors
 *   Per-cell COULD-NOT-EVALUATE host failures only: parse errors, unknown functions, missing
 *   sheets, cycle participants, and cells blocked by a cycle
 * @param converged
 *   GH-454/GH-492: `cycles.forall(_.converged)` — false iff some cyclic component exhausted
 *   `maxIter` rounds without every member's |Δ| dropping below `maxChange`, or stalled (GH-537: a
 *   member failed every round, see [[SccReport.stalled]]). The last-round values are still kept
 *   (Excel semantics) but callers can gate instead of mistaking exhaustion for stationarity.
 *   Non-iterative runs (default `recalculate()`, or iterative settings on an acyclic workbook)
 *   report true vacuously.
 *
 * '''GH-492 — what `converged = true` now certifies.''' An iterative recalculation walks the SCC
 * condensation of the workbook graph ONCE in dependency-first order: a run of acyclic components
 * evaluates normally, each cyclic component fixpoints against the freshly computed values of its
 * precedents. By induction over that order, after the last component every cell holds its
 * GLOBAL-fixpoint value (within each component's `maxChange`), so `converged = true` means one more
 * whole-workbook pass would change nothing beyond that tolerance — every component would recognise
 * its input as a fixpoint in round 1 (exactly, and bit-for-bit, with
 * `IterativeCalc.seedFromCaches = false`). Before GH-492 the pass was split pre-order / one flat
 * Jacobi / post-order and `converged` certified only that the Jacobi loop had stopped moving —
 * mid-wavefront, against whatever caches the acyclic precedents happened to hold. Two honest
 * caveats survive: per-component tolerances compose across the condensation only up to error
 * amplification through the DAG, and dynamic (INDIRECT/OFFSET) edges are invisible to Tarjan, so a
 * dynamic cycle is neither iterated nor covered by this flag (see the GH-274 note on
 * `recalculate`).
 *
 * '''Seed dependence.''' With `IterativeCalc.seedFromCaches` (the default, Excel's behavior) the
 * fixpoint reached depends on the input workbook's cached values. For a contraction that is
 * immaterial; for a genuinely multi-fixpoint nonlinear cycle it is not, and
 * `recalculate(wb) != recalculate(stripCaches(wb))` is then a real, documented property — the same
 * exposure Excel has. Every cached value but an error seeds (#910); a member carrying a stale error
 * cache still heals from 0 rather than certifying its own poison.
 *
 * @param iterationsUsed
 *   GH-454/GH-492: `cycles.map(_.rounds).max` — the rounds run by the WORST component (0 when no
 *   iteration happened). Equals `maxIter` when any component exhausted; otherwise in (0, maxIter].
 *   GH-537: a component that STALLED (a member failing every round, see [[SccReport.stalled]]) can
 *   stop below `maxIter`, so `converged = false` with `iterationsUsed < maxIter` is possible — and
 *   means every unconverged component stalled rather than oscillated.
 * @param cycles
 *   GH-492: one [[SccReport]] per cyclic component actually iterated, sorted by the component's
 *   canonical key (its top-left member: sheet name, row, column). Empty on non-iterative and
 *   acyclic runs. Future diagnostics extend [[SccReport]], not this class.
 * @param errorReasons
 *   #692: the diagnostic the evaluator raised an error VALUE with, per cell that has one (see
 *   [[ErrorValueCell]]); read through [[errorCells]]
 */
final case class RecalcResult(
  workbook: Workbook,
  evaluated: Map[SheetName, Map[ARef, CellValue]],
  errors: Vector[CellEvalError],
  converged: Boolean = true,
  iterationsUsed: Int = 0,
  cycles: Vector[SccReport] = Vector.empty,
  errorReasons: Map[QualifiedRef, String] = Map.empty
) derives CanEqual:

  /** GH-492: the cyclic components that exhausted their budget — the offenders to name. */
  def unconverged: Vector[SccReport] = cycles.filterNot(_.converged)

  /**
   * GH-537: the ONE iterative verdict a caller gates on, `None` when every component converged (or
   * nothing iterated). The `xl` CLI prints it after `WARNING: iterative calculation ` in the
   * summary and again as the `--strict` reason, so the two can never contradict each other.
   *
   * Each number is taken from the components it describes, never from [[iterationsUsed]] (the worst
   * component overall, converged ones included):
   *   - any component EXHAUSTED its budget (values still moving at `maxIter`) →
   *     `exhausted 400 round(s) without converging (last values kept)` — the exhausted components'
   *     rounds, i.e. the budget; exhaustion stays the headline even beside a stall (the stalled
   *     component still says so in its own [[SccReport.verdict]])
   *   - otherwise every unconverged component STALLED →
   *     `stalled after 2 round(s): a cyclic member fails every round` — the round the stall was
   *     detected on; `2–5` when several components stalled on different rounds
   */
  def unconvergedVerdict: Option[String] = SccReport.unconvergedVerdict(unconverged)

  /**
   * GH-492: no cell failed to evaluate AND every cyclic component reached its fixpoint — the single
   * gate a caller can trust to mean "this workbook is at its global fixpoint".
   *
   * #678: a fixpoint whose members hold Excel error VALUES is still a fixpoint (Excel keeps the
   * error as a stable value), so it certifies; [[errorValuedCycles]] names those components and the
   * summary says so. Gate on [[excelErrors]] too when error values must fail a check.
   */
  def certified: Boolean = errors.isEmpty && converged

  /** #678: the converged cyclic components that settled with an Excel error on some member. */
  def errorValuedCycles: Vector[SccReport] = cycles.filter(c => c.converged && c.errorValued)

  /**
   * True when every formula in the workbook COMPUTED a value — possibly an Excel error value
   * (GH-344: check [[excelErrors]] to distinguish clean-with-error-cells from
   * clean-and-error-free).
   */
  def isClean: Boolean = errors.isEmpty

  /**
   * GH-344: formula cells whose computed VALUE is an Excel error (#DIV/0!, #N/A, ...) — data
   * conditions carried by the model, not evaluation failures. Deterministic order: sorted by (sheet
   * name, A1 reference).
   */
  def excelErrors: Vector[(SheetName, ARef, CellError)] =
    (for
      (sheet, cells) <- evaluated.toVector
      (ref, value) <- cells.toVector
      err <- carriedCellError(value).toList
    yield (sheet, ref, err)).sortBy((sheet, ref, _) => (sheet.value, ref.toA1))

  /**
   * #692: the first [[RecalcResult.MaxNamedErrorCells]] of [[excelErrors]] with their reasons — the
   * cells `recalc --json` names, in the same sorted order; the text [[summary]] names the first
   * [[RecalcResult.MaxSummaryErrorCells]] of them.
   */
  def errorCells: Vector[ErrorValueCell] =
    namedErrorCells(excelErrors, RecalcResult.MaxNamedErrorCells)

  private def namedErrorCells(
    all: Vector[(SheetName, ARef, CellError)],
    count: Int
  ): Vector[ErrorValueCell] =
    all.take(count).map { (sheet, ref, err) =>
      ErrorValueCell(sheet, ref, err, errorReasons.get(QualifiedRef(sheet, ref)))
    }

  /** The Excel error a computed value carries, if any (cached formula values included). */
  private def carriedCellError(value: CellValue): Option[CellError] =
    RecalcResult.carriedCellError(value)

  /**
   * Right(workbook) when clean, Left(errors) otherwise — for scripts that must not proceed on
   * partial results. Note (GH-344): error VALUES do not make a result unclean — gate on
   * [[excelErrors]] too when a script must also reject computed error cells.
   */
  def toEither: Either[Vector[CellEvalError], Workbook] =
    if isClean then Right(workbook) else Left(errors)

  /**
   * One-line recalculation summary — byte-identical to what the `xl` CLI prints after a
   * recalculating verb (ADR-017 §2.8), so scripts and the CLI report the same thing: formula count,
   * the computed-error-value count as a parenthetical (GH-344, only when > 0), the first three
   * could-not-evaluate failures rendered with their location (GH-352), and the iterative verdict
   * (GH-454: `maxIter` exhaustion keeps the last values with no error, so this line is where it
   * becomes visible).
   *
   * {{{
   * Recalculated 12 formulas
   * Recalculated 12 formulas (1 error value: Sales!B2 #N/A — VLOOKUP exact match not found: VLOOKUP(42, A1:B3, 2, FALSE))
   * Recalculated 12 formulas (12 error values: Sales!B2 #DIV/0! — Division by zero: A2 / 0; …; … and 9 more)
   * Recalculated 11 formulas; 1 error (Sales!B2: Formula error in 'NOSUCHFN(A1)': ...)
   * Recalculated 40 formulas; converged in 7 iterative round(s)
   * Recalculated 2 formulas (2 error values); converged in 2 iterative round(s), 1 cycle settled on error values
   * Recalculated 40 formulas; 2 errors (...); WARNING: iterative calculation stalled after 2 round(s): a cyclic member fails every round
   * }}}
   *
   * GH-537: when every unconverged component STALLED (see [[SccReport.stalled]]) the warning names
   * the stall — the failing member is among the errors listed on the same line — with the round the
   * stall was detected on, not the longest run of some converged component. If any component
   * genuinely oscillated to `maxIter`, exhaustion stays the headline. The text after `iterative
   * calculation ` is [[unconvergedVerdict]], the same string the `--strict` reason carries.
   *
   * #692: the error-value parenthetical names its cells — the first
   * [[RecalcResult.MaxSummaryErrorCells]] as [[ErrorValueCell.render]], `; `-separated, then `… and
   * N more` — so a summary can say which cell missed and why; [[errorCells]] carries the first
   * [[RecalcResult.MaxNamedErrorCells]] for `recalc --json` and the API.
   */
  def summary: String =
    val formulaCount = evaluated.valuesIterator.map(_.size).sum
    val formulasLabel = if formulaCount == 1 then "formula" else "formulas"
    val allErrorValues = excelErrors
    val errorValueCount = allErrorValues.size
    val errorValues =
      if errorValueCount == 0 then ""
      else
        val named =
          namedErrorCells(allErrorValues, RecalcResult.MaxSummaryErrorCells).map(_.render)
        val more =
          if errorValueCount > named.size then Vector(s"… and ${errorValueCount - named.size} more")
          else Vector.empty
        val label = if errorValueCount == 1 then "value" else "values"
        s" ($errorValueCount error $label: ${(named ++ more).mkString("; ")})"
    val settledOnErrors = errorValuedCycles.size match
      case 0 => ""
      case 1 => ", 1 cycle settled on error values"
      case k => s", $k cycles settled on error values"
    val convergence = unconvergedVerdict match
      case Some(verdict) => s"; WARNING: iterative calculation $verdict$settledOnErrors"
      case None if iterationsUsed > 0 =>
        s"; converged in $iterationsUsed iterative round(s)$settledOnErrors"
      case None => ""
    if isClean then s"Recalculated $formulaCount $formulasLabel$errorValues$convergence"
    else
      val maxShown = 3
      val shown = errors.take(maxShown).map(_.render).mkString("; ")
      val ellipsis = if errors.size > maxShown then "; ..." else ""
      val errorsLabel = if errors.size == 1 then "error" else "errors"
      s"Recalculated $formulaCount $formulasLabel$errorValues; ${errors.size} $errorsLabel ($shown$ellipsis)$convergence"

object RecalcResult:

  /**
   * #692: how many error-valued cells [[RecalcResult.errorCells]] carries, for `recalc --json` and
   * the API — a list an agent or script reads, so it affords ten.
   */
  val MaxNamedErrorCells: Int = 10

  /**
   * #692: how many of them the one-line text [[RecalcResult.summary]] names before `… and N more` —
   * the same three as the could-not-evaluate list, because every mutation verb prints the line and
   * each cell can carry a reason of [[ErrorValueCell.MaxReasonLength]] characters; `recalc --json`
   * and [[RecalcResult.errorCells]] keep [[MaxNamedErrorCells]].
   */
  val MaxSummaryErrorCells: Int = 3

  /** The Excel error a computed value carries, if any (cached formula values included). */
  private[eval] def carriedCellError(value: CellValue): Option[CellError] = value match
    case CellValue.Error(err) => Some(err)
    case CellValue.Formula(_, Some(cached), _) => carriedCellError(cached)
    case _ => None

  /**
   * [[cacheResultsWith]] that withdraws no cache downstream of a failure: for the uncached pass,
   * which promises every cached cell stays byte-identical (GH-468), and for a pass with nothing to
   * evaluate.
   */
  private[eval] def cacheResults(
    wb: Workbook,
    successful: Map[SheetName, Map[ARef, CellValue]],
    failures: Vector[CellEvalError],
    reasons: Map[QualifiedRef, String] = Map.empty
  ): RecalcResult =
    cacheResultsWith(wb, successful, failures, (_, _) => Set.empty, Vector.empty, reasons)

  /**
   * [[cacheResults]] with the invalidation walk supplied: `dependentsOf(failed, pinned)` is every
   * formula reachable from `failed` through readers, the failed cells excluded, never passing
   * through a pinned cell (#767: the compact graph answers it without a reverse map). The pin check
   * reuses `parses`, the pass's graph build (#790).
   *
   * #949: `dependentsOf` does not follow the edge that orders a reader of an array's other cell
   * after the anchor, since a failed anchor writes none of its cells and the reader reads the saved
   * value. An anchor that evaluated but is invalidated did write them, so everything downstream of
   * it, by every edge (`orderedDependentsOf`), is invalidated too.
   */
  private[eval] def cacheResultsWith(
    wb: Workbook,
    successful: Map[SheetName, Map[ARef, CellValue]],
    failures: Vector[CellEvalError],
    dependentsOf: (Set[QualifiedRef], Set[QualifiedRef]) => Set[QualifiedRef],
    cycleReports: Vector[SccReport],
    reasons: Map[QualifiedRef, String],
    parses: FormulaParses = FormulaParses.none,
    orderedDependentsOf: (Set[QualifiedRef], Set[QualifiedRef]) => Set[QualifiedRef] = (_, _) =>
      Set.empty
  ): RecalcResult =
    def formulaText(q: QualifiedRef): String =
      wb(q.sheet).toOption.fold(CellValue.Empty)(_.cells.valueAt(q.ref)) match
        case CellValue.Formula(expression, _, _) => expression
        case _ => q.ref.toA1

    val failedRefs = failures.iterator.map(e => QualifiedRef(e.sheet, e.ref)).toSet
    // #737: rollback must respect the same ownership boundary as a write. A failed
    // dynamic anchor cannot undo a CSE array's writes where their records intersect.
    // Only sheets with an invalidated spill need this check, once per sheet.
    lazy val overlaps = scala.collection.mutable.Map.empty[SheetName, Set[ARef]]
    def arrayRange(q: QualifiedRef): Option[CellRange] =
      wb(q.sheet).toOption.flatMap { sheet =>
        sheet.cells.valueAt(q.ref) match
          case CellValue.Formula(_, _, arr: FormulaKind.ArrayFormula) =>
            def ownsSpill = DynamicArrayAuthoring.storedSpill(q.ref, arr) &&
              !overlaps.getOrElseUpdate(q.sheet, DynamicArrayAuthoring.overlappingRecords(sheet))(
                q.ref
              )
            Option.when(!arr.isDynamicArray || ownsSpill)(arr.ref)
          case _ => None
      }
    // A guarded fallback is not a certified result when an upstream formula could not run.
    // Pinned external/table caches remain explicit boundaries of the recalculation contract.
    val invalid =
      if failedRefs.isEmpty then Set.empty[QualifiedRef]
      else
        val pinned = wb.sheets.iterator.flatMap { sheet =>
          sheet.cells.iterator.collect {
            case cell @ Cell(ref, _, _, _)
                if SheetEvaluator
                  .pinnedCache(cell.value, parses.parse(sheet.name, ref, _))
                  .isDefined =>
              QualifiedRef(sheet.name, ref)
          }
        }.toSet
        val reached = failedRefs ++ dependentsOf(failedRefs, pinned)
        val evaluatedArrays = (reached -- failedRefs).filter(arrayRange(_).isDefined)
        if evaluatedArrays.isEmpty then reached
        else reached ++ orderedDependentsOf(evaluatedArrays, pinned)
    val additionalErrors = (invalid -- failedRefs).toVector
      .sortBy(q => (q.sheet.value, q.ref.row.index0, q.ref.col.index0))
      .map(q =>
        CellEvalError(
          q.sheet,
          q.ref,
          XLError
            .FormulaError(formulaText(q), "Blocked by an upstream formula evaluation failure")
        )
      )
    val invalidBySheet = invalid.groupMap(_.sheet)(_.ref)
    // #949: an invalidated array's other cells keep their saved values too. Only its
    // constant cells: a formula of its own inside the range is kept or dropped through `invalid`
    val invalidArrays =
      invalid.toVector.flatMap(q => arrayRange(q).filter(_.cellCount > 1L).map(q.sheet -> _).toList)
    val evaluated =
      if invalid.isEmpty then successful
      else
        successful.map { (name, cells) =>
          val toClear = invalidBySheet.getOrElse(name, Set.empty)
          val arrays = invalidArrays.collect { case (`name`, range) => range }
          lazy val sheet = wb(name).toOption
          def isMember(ref: ARef): Boolean =
            arrays.nonEmpty && !sheet.exists(_.cells.valueAt(ref) match
              case _: CellValue.Formula => true
              case _ => false) && arrays.exists(_.contains(ref))
          name -> cells.filterNot((ref, _) => toClear.contains(ref) || isMember(ref))
        }
    // The components' canonical (grid) key: the same order `DependencyGraph.Scc` lists them in.
    val cycles =
      cycleReports.sortBy(r =>
        r.members.headOption.fold(("", 0, 0))((s, ref) => (s.value, ref.row.index0, ref.col.index0))
      )
    val converged = cycles.forall(_.converged)
    val iterationsUsed = cycles.map(_.rounds).maxOption.getOrElse(0)

    // Cache computed values into formula cells on the original sheets; failed cells stay
    // uncached (Excel recalculates them on open). Track per sheet whether any recomputed
    // value actually differs from the pre-existing cache (a newly cached cell — prior
    // cache None — counts as a change).
    val cachedSheets: Vector[(Sheet, Boolean, Set[ARef])] = wb.sheets.map { orig =>
      val toClear = invalidBySheet.getOrElse(orig.name, Set.empty)
      val cleared = SheetEvaluator.stripFormulaCaches(orig, toClear)
      val invalidated = toClear.exists(ref =>
        orig(ref).value match
          case CellValue.Formula(_, Some(_), _) => true
          case _ => false
      )
      // one store rebuild per sheet (#891): collect the rewritten records, then write them at once
      val refs = IArray.newBuilder[ARef]
      val values = IArray.newBuilder[CellValue]
      val members = Set.newBuilder[ARef]
      evaluated.getOrElse(orig.name, Map.empty).foreach { (ref, computed) =>
        cleared.cells.valueAt(ref) match
          // GH-430: a data-table cache is never rewritten by recalculation — pinned
          // evaluation echoes it, and an uncached record must stay uncached, not gain
          // a synthetic Some(Empty).
          case CellValue.Formula(_, _, _: FormulaKind.DataTable) => ()
          case f @ CellValue.Formula(_, cached, _) if !cached.contains(computed) =>
            refs += ref
            values += f.copy(cachedValue = Some(computed))
          case _: CellValue.Formula => ()
          // #949: an array's other cell, the only constant a pass computes
          case existing =>
            members += ref
            if existing != computed then
              refs += ref
              values += computed
      }
      val rewritten = refs.result()
      (
        cleared.withValues(rewritten, values.result()),
        invalidated || rewritten.nonEmpty,
        members.result()
      )
    }

    // Reinstall changed sheets via Workbook.put — not copy — so the surgical-write
    // ModificationTracker sees every sheet whose caches actually changed (GH-352). A raw
    // copy leaves disk-read workbooks looking untouched, and the writer then preserves
    // the original worksheet XML verbatim, silently dropping the new cached values.
    // Sheets whose recomputed caches all equal the existing ones are left alone: putting
    // them would mark them modified, forcing the writer to regenerate their XML and drop
    // any unparsed parts (pivot tables, slicers, ctrlProps) that can only survive via
    // byte-for-byte preservation.
    val workbookWithCaches =
      cachedSheets.foldLeft(wb) { case (acc, (cached, changed, _)) =>
        if changed then acc.put(cached) else acc
      }

    // #949: an array's other cells are written, but they are constants, not formulas: the
    // result (its formula count, its error values) is the formulas'
    val formulas = wb.sheets
      .zip(cachedSheets)
      .map { case (s, (_, _, members)) =>
        val cells = evaluated.getOrElse(s.name, Map.empty)
        s.name -> (if members.isEmpty then cells else cells -- members)
      }
      .toMap

    RecalcResult(
      workbook = workbookWithCaches,
      evaluated = formulas,
      errors = failures ++ additionalErrors,
      converged = converged,
      iterationsUsed = iterationsUsed,
      cycles = cycles,
      // a reason outlives neither its cell's value nor the invalidation above
      errorReasons = reasons.filter((q, _) => formulas.get(q.sheet).exists(_.contains(q.ref)))
    )

/**
 * Refresh a completed edit (#587). The returned workbook is the one to save. Its reported values,
 * error reasons and iteration verdict cover only the cells whose caches we refresh.
 *
 * A batch, structural edit or iterating book uses whole-book evaluation order. This lets a dirty
 * formula read freshly evaluated precedents, even when we preserve those precedents' saved caches.
 * An ordinary single-sheet write can evaluate just its dependents.
 */
private[xl] object Recalc:

  /**
   * Compare the final book with the original, including name bindings and CELL metadata. The caller
   * distinguishes content writes (pin their values) from structural edits that move cells.
   * `origins` maps renamed or added sheets' lower-case names to their original name, if any.
   */
  def afterEdits(
    before: Workbook,
    edited: Workbook,
    clock: Clock,
    pinWrites: Boolean = false,
    origins: Map[String, Option[String]] = Map.empty
  ): RecalcResult =
    // An unmerge or style clear can unblock a truncated spill. Its new cells are edits too (#935).
    val (book, _) = DynamicArrayAuthoring.respillTruncated(edited, clock)
    val changed = qualified(diffRefs(before, book, None))
    // A binding, format or width can change with no difference in any cell's text or cache.
    val seeds =
      changed ++ NameChanges.readers(before, book) ++ MetadataChanges.readers(before, book)
    val pinned =
      if !pinWrites then Set.empty[QualifiedRef]
      // The usual content edit needs only one diff. Renames can make a dirty cell look written.
      else if origins.isEmpty && before.sheets.map(_.name) == book.sheets.map(_.name) then changed
      else qualified(writtenRefs(before, book, origins))
    refresh(book, seeds, pinned, clock, DataTableSeeder.declaredIterative(book))

  /** A writer that already knows each edited cell can skip the workbook diff. */
  def afterWrite(
    edited: Workbook,
    sheet: SheetName,
    written: Set[ARef],
    clock: Clock
  ): RecalcResult =
    val (book, respilled) = DynamicArrayAuthoring.respillOnSheet(edited, sheet, clock)
    val modified = written ++ respilled
    DataTableSeeder.declaredIterative(book) match
      case None => DependentRecalculation.recalculateAfterEdit(book, sheet, modified, clock)
      case iterative =>
        refresh(
          book,
          modified.map(QualifiedRef(sheet, _)),
          written.map(QualifiedRef(sheet, _)),
          clock,
          iterative
        )

  private def qualified(refs: Map[SheetName, Set[ARef]]): Set[QualifiedRef] =
    refs.iterator.flatMap((name, rs) => rs.iterator.map(QualifiedRef(name, _))).toSet

  /** Compute the edit cone and the full pass from the same graph (#891). */
  private def refresh(
    book: Workbook,
    seeds: Set[QualifiedRef],
    pinned: Set[QualifiedRef],
    clock: Clock,
    iterative: Option[IterativeCalc]
  ): RecalcResult =
    val (result, dirty) =
      WorkbookEvaluator.recalculateWithEditCone(book, clock, iterative, seeds, pinned)
    val cone = dirty.groupMap(_.sheet)(_.ref)
    val written = applyConeCaches(book, result.workbook, cone)
    scopeToCone(result, cone, written)

  /**
   * Compare a renamed sheet with its old self to pin only explicit writes to array members (#949).
   * The XLSB writer also needs this comparison when the caller skips recalculation.
   */
  def writtenRefs(
    before: Workbook,
    after: Workbook,
    origins: Map[String, Option[String]]
  ): Map[SheetName, Set[ARef]] =
    diffRefs(before, after, Some(origins))

  /**
   * Match the edited sheet to its original (#949). An explicit rename or addition takes precedence
   * over a match by name, even when the batch reused an old name. Without a batch history, a sheet
   * renamed in place can be matched by position if its old name disappeared.
   */
  def oldSelf(
    before: Workbook,
    after: Workbook,
    origins: Map[String, Option[String]]
  ): (Sheet, Int) => Option[Sheet] =
    val previous = before.sheets.map(s => s.name -> s).toMap
    val current = after.sheets.iterator.map(_.name).toSet
    def named(name: String) = before.sheets.find(_.name.value.equalsIgnoreCase(name))
    (sheet, index) =>
      origins.get(sheetKey(sheet.name.value)) match
        case Some(origin) => origin.flatMap(named)
        case None =>
          previous.get(sheet.name).orElse {
            if origins.nonEmpty then None
            else before.sheets.lift(index).filterNot(s => current.contains(s.name))
          }

  def sheetKey(name: String): String = name.toLowerCase(java.util.Locale.ROOT)

  /**
   * Compare values (including rewritten formula text). With no origin map, a renamed or newly added
   * sheet is dirty in full. Only the pinning comparison matches a sheet across a rename.
   */
  private def diffRefs(
    before: Workbook,
    after: Workbook,
    origins: Option[Map[String, Option[String]]]
  ): Map[SheetName, Set[ARef]] =
    val previous = before.sheets.map(s => s.name -> s).toMap
    val matched = origins.map(oldSelf(before, after, _))
    after.sheets.iterator.zipWithIndex
      .map { (sheet, index) =>
        val old = matched.fold(previous.get(sheet.name))(_(sheet, index))
        old match
          case None => sheet.name -> sheet.cells.refs.toSet
          case Some(old) =>
            val refs = (old.cells.refs.toSet ++ sheet.cells.refs.toSet).filter { r =>
              old.cells.get(r).map(_.value) != sheet.cells.get(r).map(_.value)
            }
            sheet.name -> refs
      }
      .filter(_._2.nonEmpty)
      .toMap

  /**
   * Keep every cache outside the cone. Only call `put` on sheets whose values actually changed so
   * the surgical writer can preserve untouched worksheet XML, including unparsed parts (#468).
   */
  private def applyConeCaches(
    edited: Workbook,
    recalculated: Workbook,
    cone: Map[SheetName, Set[ARef]]
  ): Workbook =
    val fresh = recalculated.sheets.map(s => s.name -> s).toMap
    edited.sheets.foldLeft(edited) { (acc, sheet) =>
      fresh.get(sheet.name) match
        case None => acc
        case Some(freshSheet) =>
          val (updated, changed) =
            cone.getOrElse(sheet.name, Set.empty[ARef]).foldLeft((sheet, false)) {
              case ((s, dirty), r) =>
                freshSheet.cells.get(r).map(_.value) match
                  case Some(v) if !s.cells.get(r).map(_.value).contains(v) => (s.put(r, v), true)
                  case _ => (s, dirty)
            }
          if changed then acc.put(updated) else acc
    }

  /**
   * Report failures in the cone plus failures elsewhere that really did leave a formula without a
   * cache. A failure on an unrelated preserved cache must not trigger a strict refusal (#606).
   */
  private def scopeToCone(
    result: RecalcResult,
    cone: Map[SheetName, Set[ARef]],
    written: Workbook
  ): RecalcResult =
    def inCone(sheet: SheetName, ref: ARef): Boolean =
      cone.getOrElse(sheet, Set.empty[ARef]).contains(ref)
    def leftUncached(sheet: SheetName, ref: ARef): Boolean =
      written(sheet).toOption.flatMap(_.cells.get(ref)).map(_.value) match
        case Some(CellValue.Formula(_, None, _)) => true
        case _ => false
    val cycles = result.cycles.filter(_.members.exists(inCone))
    result.copy(
      workbook = written,
      errorReasons = result.errorReasons.filter((q, _) => inCone(q.sheet, q.ref)),
      evaluated = result.evaluated.map { (name, cells) =>
        val scope = cone.getOrElse(name, Set.empty[ARef])
        name -> cells.filter((r, _) => scope.contains(r))
      },
      errors = result.errors.filter(e => inCone(e.sheet, e.ref) || leftUncached(e.sheet, e.ref)),
      converged = cycles.forall(_.converged),
      iterationsUsed = cycles.map(_.rounds).maxOption.getOrElse(0),
      cycles = cycles
    )
