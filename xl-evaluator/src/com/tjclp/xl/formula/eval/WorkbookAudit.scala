package com.tjclp.xl.formula.eval

import scala.annotation.{experimental, unroll}

import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.{ArrayMode, Cell, CellError, CellValue, FormulaKind}
import com.tjclp.xl.formula.Clock
import com.tjclp.xl.formula.ast.{BinarySpine, TExpr}
import com.tjclp.xl.formula.functions.{
  ArgSpec,
  ArgValue,
  FunctionRegistry,
  FunctionSpecs,
  SumProductTail
}
import com.tjclp.xl.formula.printer.FormulaPrinter
import com.tjclp.xl.formula.graph.DependencyGraph
import com.tjclp.xl.formula.graph.DependencyGraph.{QualifiedRef, Scc}
import com.tjclp.xl.formula.parser.{FormulaParser, ParseError}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.{CalcPr, Workbook}

import scala.collection.mutable

/**
 * #678: one data table whose interior caches disagree with the corner formula re-evaluated at each
 * cell's input pair — the evaluation `xl recalc --tables` seeds with. The file is valid (Excel
 * never recomputes tables under `calcMode="autoNoTable"`, and xl's own edits leave interiors as
 * they were, the same parity), so this is an audit NOTE, not a finding: the numbers in the grid
 * describe an older model.
 *
 * @param sampled
 *   the interior cells re-evaluated, row-major: every cell of a small table, otherwise
 *   [[WorkbookAudit.DataTableSampleSize]] cells spread evenly over the interior (first and last
 *   included) — the check is bounded per table, and says which cells it looked at
 * @param stale
 *   the sampled cells whose cache differs from the re-evaluation: (cell, cached, recomputed)
 */
final case class StaleDataTable(
  sheet: SheetName,
  ref: CellRange,
  sampled: Vector[ARef],
  stale: Vector[(ARef, CellValue, CellValue)]
) derives CanEqual:

  /**
   * e.g. `3 of 8 sampled interior cells differ from the corner re-evaluated at their inputs (F10:
   * cached 2, recomputed 3; sampled F10, F11, …) — run xl recalc --tables`
   */
  def render: String =
    val shownSample = sampled.take(4).map(_.toA1).mkString(", ") +
      (if sampled.sizeIs > 4 then ", …" else "")
    val first = stale.headOption.fold("") { (r, cached, recomputed) =>
      s"${r.toA1}: cached ${StaleDataTable.show(cached)}, recomputed ${StaleDataTable.show(recomputed)}; "
    }
    s"${stale.size} of ${sampled.size} sampled interior cell(s) differ from the corner " +
      s"re-evaluated at their inputs (${first}sampled $shownSample) — run xl recalc --tables"

object StaleDataTable:
  /** A cell value as the audit prints it: a number plainly, an error as Excel spells it. */
  def show(value: CellValue): String = value match
    case CellValue.Number(n) => CriteriaKeys.numberText(n)
    case CellValue.Text(t) => s"\"$t\""
    case CellValue.Bool(b) => if b then "TRUE" else "FALSE"
    case CellValue.Error(e) => e.toExcel
    case other => other.toString

/**
 * ADR-017 §2.10: every reason a number in the workbook can be wrong, bucketed in one pass — what
 * `xl audit` prints and `wb.audit` returns.
 *
 * Findings (they make [[isClean]] false):
 *   - `errorCells` — a cached Excel error on a formula, or a bare error value
 *   - `uncachedFormulas` — formulas with no cached value (`xl recalc` fills them)
 *   - `unparseable` — formulas this evaluator cannot parse, each with the parser's one-line reason
 *   - `cycles` — the cyclic strongly connected components of the recalculation graph (#891: the
 *     cycles `recalc` isolates, with #504's precise lookup reads), when the file's `calcPr` does
 *     NOT enable iterative calculation (Excel shows such a book with a circular reference warning
 *     and zeros)
 *   - `unresolvedReaders` — formulas whose name references the static graph cannot resolve
 *     (GH-507); an unparseable formula is reported once, in `unparseable`
 *   - `unconvergedCycles` (#934) — with `calcPr.iterativeCalculation` on, the cyclic components
 *     that do not converge under the book's own iteration settings: they exhaust their rounds or
 *     stall, reported as `recalc` reports them ([[SccReport]]s worded by [[unconvergedVerdict]]).
 *     Each component is iterated with recalculation's engine and settings against the book's saved
 *     values (its members only, not a whole-book recalculation), and only when the book iterates
 *     and has a cyclic component
 *
 * Notes (reported, never findings): `iterativeCycles` (the cyclic components that converge when
 * `calcPr.iterativeCalculation` is on — an intentional circular model converges by design, so
 * `audit --fail-on-findings` must not fail it forever; every cycle lands in exactly one of
 * `cycles`, `unconvergedCycles` and `iterativeCycles`), `volatile` (a call to a function flagged
 * `FunctionFlags.volatile` — TODAY, NOW, RAND, RANDBETWEEN — read off the parsed call, GH-588,
 * directly or through defined names whose bodies make one, #678 — conservatively even when another
 * name chain exceeds [[NameWalk.MaxDepth]], #691), `dynamic` (INDIRECT/OFFSET readers,
 * [[DependencyGraph.dynamicCells]]), `externalRefs` (formulas touching another workbook, whose
 * caches are pinned) and the file's `calcPr`, and `staleDataTables` (#678; `dataTablesChecked` is
 * false when the caller skipped that note, #891 — it re-evaluates each table's corner, which on a
 * large circular model costs many recalculations).
 *
 * #865 adds four notes that mirror Excel's background error-checking rules (the green-triangle
 * warnings; [[ErrorChecks]] says exactly what each compares), each a cell with a one-line detail:
 * `inconsistentFormulas` ("Formula inconsistent with other formulas in the region"),
 * `formulasOmittingCells` ("Formula omits adjacent cells"), `numbersAsText` ("Number stored as
 * text") and `unlockedFormulas` ("Unlocked formula on a protected sheet"). They may be intentional
 * and leave the finding count unchanged.
 *
 * #949 adds `staleArrayMembers`, a note: the cells of a legacy (CSE) array other than its anchor
 * are constants in the file, so one whose value differs from what the anchor computes from the
 * book's saved values (or that is blank) shows an older model. Each anchor evaluates once; one
 * whose cone reads a volatile function, or that sits in a cycle, is not checked.
 *
 * Every bucket is in workbook order — sheet position, then row, then column — so two runs on the
 * same file print the same report. Pure and total.
 */
final case class WorkbookAudit(
  errorCells: Vector[(QualifiedRef, CellError)],
  uncachedFormulas: Vector[QualifiedRef],
  unparseable: Vector[(QualifiedRef, String)],
  volatile: Vector[QualifiedRef],
  dynamic: Vector[QualifiedRef],
  cycles: Vector[Scc],
  externalRefs: Vector[QualifiedRef],
  unresolvedReaders: Vector[QualifiedRef],
  calcPr: Option[CalcPr],
  iterativeCycles: Vector[Scc],
  staleDataTables: Vector[StaleDataTable] = Vector.empty,
  dataTablesChecked: Boolean = true,
  unconvergedCycles: Vector[SccReport] = Vector.empty,
  inconsistentFormulas: Vector[(QualifiedRef, String)] = Vector.empty,
  formulasOmittingCells: Vector[(QualifiedRef, String)] = Vector.empty,
  numbersAsText: Vector[(QualifiedRef, String)] = Vector.empty,
  sumproductTails: Vector[(QualifiedRef, String)] = Vector.empty,
  staleArrayMembers: Vector[(QualifiedRef, String)] = Vector.empty,
  @experimental @unroll unlockedFormulas: Vector[(QualifiedRef, String)] = Vector.empty
) derives CanEqual:

  /**
   * The number of findings: error cells, uncached and unparseable formulas, cycles, unresolved
   * names and unconverged iterative cycles.
   */
  def findings: Int =
    errorCells.size + uncachedFormulas.size + unparseable.size + cycles.size +
      unresolvedReaders.size + unconvergedCycles.size

  /**
   * No findings. Converging iterative cycles, volatile, dynamic and external references, `calcPr`
   * and the error-check notes (#865) do not count.
   */
  def isClean: Boolean = findings == 0

  /**
   * #934: the verdict of [[unconvergedCycles]] in `recalc`'s words
   * ([[RecalcResult.unconvergedVerdict]]), `None` when every iterative cycle converges.
   */
  def unconvergedVerdict: Option[String] = SccReport.unconvergedVerdict(unconvergedCycles)

  /**
   * The same audit seen from one sheet (`xl audit -s`): cell buckets keep that sheet's cells, a
   * cycle stays when any member is on the sheet, `calcPr` is workbook-wide and stays as it is.
   */
  def restrictTo(sheet: SheetName): WorkbookAudit =
    copy(
      errorCells = errorCells.filter(_._1.sheet == sheet),
      uncachedFormulas = uncachedFormulas.filter(_.sheet == sheet),
      unparseable = unparseable.filter(_._1.sheet == sheet),
      volatile = volatile.filter(_.sheet == sheet),
      dynamic = dynamic.filter(_.sheet == sheet),
      cycles = cycles.filter(_.members.exists(_.sheet == sheet)),
      externalRefs = externalRefs.filter(_.sheet == sheet),
      unresolvedReaders = unresolvedReaders.filter(_.sheet == sheet),
      iterativeCycles = iterativeCycles.filter(_.members.exists(_.sheet == sheet)),
      staleDataTables = staleDataTables.filter(_.sheet == sheet),
      unconvergedCycles = unconvergedCycles.filter(_.members.exists(_._1 == sheet)),
      inconsistentFormulas = inconsistentFormulas.filter(_._1.sheet == sheet),
      formulasOmittingCells = formulasOmittingCells.filter(_._1.sheet == sheet),
      numbersAsText = numbersAsText.filter(_._1.sheet == sheet),
      unlockedFormulas = unlockedFormulas.filter(_._1.sheet == sheet),
      sumproductTails = sumproductTails.filter(_._1.sheet == sheet),
      staleArrayMembers = staleArrayMembers.filter(_._1.sheet == sheet)
    )

object WorkbookAudit:

  /**
   * Upper-case names of the functions flagged `FunctionFlags.volatile` (GH-588) — informational;
   * the audit itself reads the flag off each parsed call, never this set.
   */
  lazy val volatileFunctions: Set[String] = FunctionRegistry.volatileFunctionNames.toSet

  val clean: WorkbookAudit = WorkbookAudit(
    errorCells = Vector.empty,
    uncachedFormulas = Vector.empty,
    unparseable = Vector.empty,
    volatile = Vector.empty,
    dynamic = Vector.empty,
    cycles = Vector.empty,
    externalRefs = Vector.empty,
    unresolvedReaders = Vector.empty,
    calcPr = None,
    iterativeCycles = Vector.empty
  )

  /**
   * #678: the most interior cells the data-table-stale note re-evaluates per table. Eight cells
   * spread over the interior catch a table left behind by a model change (every cell moves) at a
   * bounded cost on a 1000×1000 sensitivity grid.
   */
  val DataTableSampleSize: Int = 8

  /**
   * The audit with the system clock — the one a data table whose corner reads TODAY/NOW is
   * re-evaluated at (see [[of(wb:com\.tjclp\.xl\.workbooks\.Workbook,clock* the clocked variant]]).
   */
  def of(wb: Workbook): WorkbookAudit = of(wb, Clock.system)

  /** The audit, re-evaluating data-table corners (the stale-interior note) at `clock`. */
  def of(wb: Workbook, clock: Clock): WorkbookAudit = of(wb, clock, checkDataTables = true)

  /**
   * #891: the audit with or without the stale-data-table note. Without it (`checkDataTables =
   * false`) no corner is re-evaluated, `staleDataTables` is empty and `dataTablesChecked` says so;
   * every other bucket is the same.
   */
  def of(wb: Workbook, clock: Clock, checkDataTables: Boolean): WorkbookAudit =
    of(wb, clock, checkDataTables, RecalcCounters.disabled)

  /**
   * #891: the audit with an enabled [[RecalcCounters]], for the parse-count laws: the same audit,
   * with the graph build's and the data-table check's work added to `counters`.
   */
  private[formula] def of(
    wb: Workbook,
    clock: Clock,
    checkDataTables: Boolean,
    counters: RecalcCounters
  ): WorkbookAudit =
    // Reverse insertion so a duplicated sheet name keeps its FIRST position, like indexWhere.
    val position: Map[SheetName, Int] =
      wb.sheets.zipWithIndex.reverseIterator.map((sheet, i) => sheet.name -> i).toMap
    given Ordering[QualifiedRef] =
      Ordering.by(q =>
        (position.getOrElse(q.sheet, Int.MaxValue), q.ref.row.index0, q.ref.col.index0)
      )

    // #891: one graph and one parse of each formula for the whole audit — the recalculation
    // graph's build parses them; the scan and the dynamic and unresolved-reader classifications
    // read those parses, and the cycles and the data-table volatile cones come from the graph
    val recalcGraph =
      counters.time(RecalcCounters.Phase.GraphBuild)(RecalcGraph.build(wb, counters))
    val parses = recalcGraph.parses
    val viaName = volatileNames(wb)
    val scanned: Vector[Finding] = wb.sheets.iterator.flatMap { sheet =>
      sheet.cells.iterator.flatMap { case cell @ Cell(ref, _, _, _) =>
        classify(
          QualifiedRef(sheet.name, ref),
          cell.value,
          viaName(sheet.name, _, _),
          parses.parse(sheet.name, ref, _, counters)
        )
      }
    }.toVector
    val unparseable = scanned.collect { case Finding.Unparseable(q, message) => (q, message) }
    val unparseableRefs = unparseable.iterator.map(_._1).toSet
    // #891: the cycles a recalculation sees — the recalculation graph's components, with #504's
    // precise lookup reads — so `audit` never reports a cycle `recalc` does not have. They come
    // dependency-first; the report reads in workbook order like every other bucket
    val cyclic =
      recalcGraph.components.filter(_.cyclic).sortBy(scc => scc.members.sorted.headOption)
    // With iterative calculation on, a circular model is the file's declared intent, not a finding
    // — unless it does not converge under the file's own settings (#934)
    val iterative = wb.metadata.calcPr.exists(_.iterativeCalculation)
    val unconverged = unconvergedOf(wb, clock, cyclic, recalcGraph, counters)
    val unconvergedMembers = unconverged.map(_.members.toSet).toSet
    def memberPairs(scc: Scc): Set[(SheetName, ARef)] = scc.members.map(q => (q.sheet, q.ref)).toSet
    // #865: Excel's error-check rules, sheet by sheet in workbook order (row-major within each)
    val checks = wb.sheets.map(ErrorChecks.of)
    val maybeVolatile = scanned.iterator.collect {
      case Finding.Volatile(q) => q
      case Finding.MaybeVolatile(q) => q
    }.toSet

    WorkbookAudit(
      errorCells = scanned.collect { case Finding.ErrorValue(q, e) => (q, e) }.sortBy(_._1),
      uncachedFormulas = scanned.collect { case Finding.Uncached(q) => q }.sorted,
      unparseable = unparseable.sortBy(_._1),
      volatile = scanned.collect { case Finding.Volatile(q) => q }.sorted,
      dynamic = DependencyGraph.dynamicCells(wb, parses).toVector.sorted,
      cycles = if iterative then Vector.empty else cyclic,
      externalRefs = scanned.collect { case Finding.External(q) => q }.sorted,
      unresolvedReaders = DependencyGraph
        .unresolvedReaders(wb, parses)
        .iterator
        .filterNot(unparseableRefs)
        .toVector
        .sorted,
      calcPr = wb.metadata.calcPr,
      iterativeCycles =
        if iterative then cyclic.filterNot(scc => unconvergedMembers(memberPairs(scc)))
        else Vector.empty,
      staleDataTables =
        if !checkDataTables then Vector.empty
        else
          // #691: a name chain too deep to resolve may be volatile, so it exempts a table too
          staleDataTablesOf(wb, clock, recalcGraph, counters, maybeVolatile)
      ,
      dataTablesChecked = checkDataTables,
      unconvergedCycles = unconverged.sortBy(_.members.map((s, r) => QualifiedRef(s, r)).minOption),
      inconsistentFormulas = checks.flatMap(_.inconsistent),
      formulasOmittingCells = checks.flatMap(_.omitsAdjacent),
      numbersAsText = checks.flatMap(_.numbersAsText),
      unlockedFormulas = checks.flatMap(_.unlockedFormulas),
      sumproductTails = sumproductTailsOf(wb, clock, parses, counters),
      staleArrayMembers =
        staleArrayMembersOf(wb, clock, recalcGraph, maybeVolatile, cyclic.flatMap(_.members).toSet)
    )

  /**
   * #740: the SUMPRODUCT calls with whole-column (whole-row) arguments whose blank rows are not
   * counted the way Excel counts them, one note each (cell, what the call does). Two kinds: the
   * call reads no blank tail ([[SumProductTail.diagnose]], the reason the evaluator's plan declines
   * on, so the evaluator and this note cannot drift), so it sums only the rows up to the data; or
   * the tail is counted and its one blank row's product is an error (`B:B/C:C`), which the call
   * then returns. Read off the formulas and the defined names alone, except the second kind, which
   * evaluates the call once over the sheet's last row. Both are notes: the results can be exactly
   * what the author means, and the remedy (a bounded range) is the author's to choose.
   */
  private def sumproductTailsOf(
    wb: Workbook,
    clock: Clock,
    parses: com.tjclp.xl.formula.graph.FormulaParses,
    counters: RecalcCounters
  ): Vector[(QualifiedRef, String)] =
    wb.sheets.iterator.flatMap { sheet =>
      sheet.cells.iterator.flatMap { cell =>
        cell.value match
          case CellValue.Formula(text, _, kind) if !kind.isInstanceOf[FormulaKind.DataTable] =>
            val q = QualifiedRef(sheet.name, cell.ref)
            parses.parse(sheet.name, cell.ref, text, counters).toOption.toList.flatMap { expr =>
              sumproductCalls(expr).flatMap { (call, possibleArrays) =>
                val args = call.args.asInstanceOf[List[ArgSpec.SumProductArg]]
                SumProductTail.diagnose(args, possibleArrays) match
                  case Left(Some(reason @ SumProductTail.NoTail.NonUniformSheet)) =>
                    Some(
                      q -> s"XL may sum only the shared used area because ${reason.describe}"
                    )
                  case Left(Some(reason)) =>
                    Some(
                      q -> s"no blank tail: ${reason.describe}; the sum stops at the last row with data, short of Excel's whole column"
                    )
                  case Left(None) => None
                  case Right((tail, lines)) =>
                    blankTailError(wb, sheet.name, clock, tail, lines).map(e =>
                      q -> s"the blank rows' product is $e, so the call returns it; a bounded range ignores the blank tail"
                    )
              }
            }
          case _ => Nil
      }
    }.toVector

  /**
   * #758: keep the enclosing LET names that may be arrays at each SUMPRODUCT. Each value sees only
   * earlier bindings, and a nested LET can shadow a name without changing the outer scope. Never
   * evaluate a binding just to classify its shape.
   */
  private def sumproductCalls(expr: TExpr[?]): Vector[(TExpr.Call[?], Set[String])] =
    val calls = Vector.newBuilder[(TExpr.Call[?], Set[String])]
    def collect(e: TExpr[?], possibleArrays: Set[String]): Boolean =
      visitCalls(
        e,
        (_, _) => false,
        call =>
          if call.spec.name == "SUMPRODUCT" then calls += ((call, possibleArrays))
          false
        ,
        let =>
          val scope = let.bindings.foldLeft(possibleArrays) { case (prior, (name, value)) =>
            collect(value, prior)
            if SumProductTail.scalarBinding(value, prior) then prior - name else prior + name
          }
          collect(let.body, scope)
      )
    collect(expr, Set.empty)
    calls.result()

  /**
   * #740: the error the planned SUMPRODUCT returns over the one blank row (column) its tail counts,
   * None when it is a value. The call is printed over the blank line and evaluated on its sheet.
   */
  private def blankTailError(
    wb: Workbook,
    on: SheetName,
    clock: Clock,
    tail: SumProductTail.Tail,
    lines: List[ArgSpec.SumProductArg]
  ): Option[String] =
    import com.tjclp.xl.formula.eval.WorkbookEvaluator.evaluateFormula
    // the plan reads the sheet's last row (column) as the blank line: not when data reaches it
    val reachesEnd = wb(on).toOption.flatMap(_.usedRange).exists { used =>
      if tail.alongRows then used.rowEnd.index0 == com.tjclp.xl.addressing.Row.MaxIndex0
      else used.colEnd.index0 == com.tjclp.xl.addressing.Column.MaxIndex0
    }
    if reachesEnd then None
    else
      // a bare range location is read over the blank line too, as the evaluator's tail reads it
      val onLine = lines.map {
        case Left(TExpr.RangeLocation.Local(range, form)) =>
          Left(TExpr.RangeLocation.Local(tail.line(range), form))
        case Left(TExpr.RangeLocation.CrossSheet(sheet, range, form)) =>
          Left(TExpr.RangeLocation.CrossSheet(sheet, tail.line(range), form))
        case other => other
      }
      val text = FormulaPrinter.print(TExpr.Call(FunctionSpecs.sumproduct, onLine))
      wb.evaluateFormula(text, on.value, clock) match
        case Right(CellValue.Error(e)) => Some(e.toExcel)
        case _ => None

  /**
   * #949: the non-anchor cells of every legacy (CSE) array whose value differs from the element its
   * anchor computes from the book's saved values, or that are blank, in workbook order then
   * row-major. An anchor whose evaluation fails, keeps its saved value (an unloaded external book)
   * or reads a volatile function anywhere in its cone is not checked; nor is one in a cycle, whose
   * elements a recalculation's fixpoint does not rewrite.
   */
  private def staleArrayMembersOf(
    wb: Workbook,
    clock: Clock,
    graph: RecalcGraph,
    volatile: Set[QualifiedRef],
    cyclic: Set[QualifiedRef]
  ): Vector[(QualifiedRef, String)] =
    // the volatile cells and everything downstream of them, walked once for every anchor
    lazy val volatileCone: Set[QualifiedRef] =
      if volatile.isEmpty then Set.empty
      else volatile ++ graph.orderedDependents(volatile, Set.empty)
    wb.sheets.flatMap { sheet =>
      val anchors = sheet.cells.iterator.collect {
        case Cell(
              ref,
              CellValue.Formula(_, _, FormulaKind.ArrayFormula(range, _, _, ArrayMode.Legacy)),
              _,
              _
            ) if range.cellCount > 1L =>
          ref
      }.toVector
      anchors
        .flatMap { anchor =>
          val q = QualifiedRef(sheet.name, anchor)
          if cyclic(q) || volatileCone(q) then Vector.empty
          else
            SheetEvaluator.evaluateCellOutcome(
              sheet,
              anchor,
              Evaluator.instance,
              clock,
              Some(wb)
            ) match
              case Left(_) => Vector.empty
              case Right(outcome) =>
                outcome.members.flatMap { (member, computed) =>
                  val saved = sheet.cells.valueAt(member)
                  if saved != CellValue.Empty && sameValue(saved, computed, wb.metadata.date1904)
                  then Vector.empty
                  else
                    Vector(
                      QualifiedRef(sheet.name, member) ->
                        (s"cached ${showSaved(saved)}, the array at ${anchor.toA1} computes " +
                          s"${StaleDataTable.show(computed)} — run xl recalc")
                    )
                }
        }
        .sortBy((q, _) => (q.ref.row.index0, q.ref.col.index0)) // grid order, not hash order
    }

  private def showSaved(value: CellValue): String = value match
    case CellValue.Empty => "blank"
    case other => StaleDataTable.show(other)

  /**
   * #934: the components of `cyclic` that do not converge under `wb`'s iteration settings, each
   * iterated against the book's saved values with recalculation's engine and settings
   * ([[WorkbookEvaluator.convergenceAtCaches]]): the cost is the cycle members' rounds, not a
   * whole-book recalculation. Nothing runs unless the book iterates and has a cyclic component, so
   * an acyclic or non-iterating book costs nothing more.
   */
  private def unconvergedOf(
    wb: Workbook,
    clock: Clock,
    cyclic: Vector[Scc],
    graph: RecalcGraph,
    counters: RecalcCounters
  ): Vector[SccReport] =
    wb.metadata.calcPr.filter(_.iterativeCalculation).filter(_ => cyclic.nonEmpty) match
      case None => Vector.empty
      case Some(calcPr) =>
        WorkbookEvaluator
          .convergenceAtCaches(
            wb,
            clock,
            IterativeCalc.fromCalcPr(calcPr),
            cyclic.map(_.members),
            graph,
            counters
          )
          .filterNot(_.converged)

  /**
   * #678: every data table whose sampled interior disagrees with the `recalc --tables` evaluation,
   * in workbook order then record-ref row-major. Cells the evaluation cannot settle (a failing
   * corner, a skipped or oversized table) come back unchanged and never read as stale; an uncached
   * cell is `uncachedFormulas`' to report, not this note's.
   *
   * A table whose corner reads a volatile function (RAND, NOW, …), directly, through a defined
   * name, or anywhere in its cone, is never checked: every re-evaluation draws new values, so a
   * note would differ run to run and `recalc --tables` could never clear it. The `volatile` bucket
   * already names that cell. A too-deep name chain without a known volatile call (#691) also
   * exempts the table, without being listed as volatile.
   */
  private def staleDataTablesOf(
    wb: Workbook,
    clock: Clock,
    graph: RecalcGraph,
    counters: RecalcCounters,
    volatile: Set[QualifiedRef]
  ): Vector[StaleDataTable] =
    val declared = wb.sheets.flatMap(sheet => DataTableSeeder.dataTables(sheet).map(sheet -> _))
    // The recalculation graph may have narrowed a lookup on a selector a table substitutes. The
    // what-if pass covers every possible strip, so the exemption asks the graph that pass uses: a
    // volatile strip only another selector value reaches is in the table's cone all the same.
    lazy val whatIf =
      if graph.narrowsOnWhatIfInput then
        counters.time(RecalcCounters.Phase.GraphBuild)(
          RecalcGraph.build(wb, counters, whatIfSafe = true)
        )
      else graph
    val tables =
      if declared.isEmpty then declared
      else
        declared.filterNot { case (sheet, (_, kind)) =>
          readsVolatile(sheet.name, kind, whatIf, volatile)
        }
    if tables.isEmpty then Vector.empty
    else
      val seeded =
        DataTableSeeder.seedSample(wb, clock, sampleOf(_).iterator, whatIf, counters)
      val after = seeded.sheets.iterator.map(s => s.name -> s).toMap
      tables.flatMap { case (sheet, (interior, _)) =>
        val sampled = sampleOf(interior)
        val recomputedSheet = after.getOrElse(sheet.name, sheet)
        val stale = sampled.flatMap { ref =>
          (interiorCache(sheet, ref), interiorCache(recomputedSheet, ref)) match
            case (Some(cached), Some(recomputed))
                if !sameValue(cached, recomputed, wb.metadata.date1904) =>
              Vector((ref, cached, recomputed))
            case _ => Vector.empty
        }
        Option.when(stale.nonEmpty)(StaleDataTable(sheet.name, interior, sampled, stale))
      }

  /**
   * Whether the table's corner, or a cell it reads, calls a volatile function — over the cone
   * `recalc --tables` re-derives: the substituted input cells and everything only they read are
   * excluded, since what-if evaluation replaces each input with a row/column value (an input
   * `=RAND()` is never drawn, so its table is deterministic and still checked).
   */
  private def readsVolatile(
    sheet: SheetName,
    kind: FormulaKind.DataTable,
    graph: RecalcGraph,
    volatile: Set[QualifiedRef]
  ): Boolean =
    volatile.nonEmpty && {
      val (sources, inputs) = DataTableSeeder.whatIfEnds(kind)
      val srcQ = sources.map(QualifiedRef(sheet, _))
      val inputQ = inputs.map(QualifiedRef(sheet, _))
      val cone = graph.precedents(srcQ, inputQ) ++ srcQ
      (cone -- inputQ).exists(volatile)
    }

  /**
   * The cells the note re-evaluates: all of a small interior, else [[DataTableSampleSize]] cells at
   * evenly spaced row-major positions, first and last included.
   */
  private def sampleOf(interior: CellRange): Vector[ARef] =
    val width = interior.width.toLong
    val count = width * interior.height.toLong
    if count <= DataTableSampleSize then interior.cellsRowMajor.toVector
    else
      val startCol = interior.start.col.index0
      val startRow = interior.start.row.index0
      (0 until DataTableSampleSize).toVector
        .map(i => i.toLong * (count - 1) / (DataTableSampleSize - 1))
        .distinct
        .map(idx => ARef.from0(startCol + (idx % width).toInt, startRow + (idx / width).toInt))

  /**
   * An interior cell's cached value: a record's cache, a plain value; nothing for anything else.
   */
  private def interiorCache(sheet: Sheet, ref: ARef): Option[CellValue] =
    sheet.cells.get(ref).map(_.value).flatMap {
      case CellValue.Formula(_, cached, _: FormulaKind.DataTable) => cached
      case _: CellValue.Formula => None // a real formula in the interior: data-table-torn's class
      case CellValue.Empty => None
      case value => Some(value)
    }

  /**
   * Equal as a grid reader sees them: numbers within a relative 1e-9 (Excel's cache and xl's
   * re-evaluation may differ in the last binary digits — `0.1+0.2`), everything else exactly.
   */
  /**
   * Whether a saved value and a recomputed one agree. A date-time computes as a date but is saved
   * (and read back) as its serial in the book's date system, so dates compare as serials.
   */
  private def sameValue(a: CellValue, b: CellValue, date1904: Boolean): Boolean =
    def serial(v: CellValue): CellValue = v match
      case CellValue.DateTime(dt) =>
        CellValue.Number(BigDecimal(CellValue.dateTimeToExcelSerial(dt, date1904)))
      case other => other
    (serial(a), serial(b)) match
      case (CellValue.Number(x), CellValue.Number(y)) =>
        (x - y).abs <= RelativeTolerance * (BigDecimal(1).max(x.abs).max(y.abs))
      case (x, y) => x == y

  private val RelativeTolerance = BigDecimal("1E-9")

  /** One observation about one cell; a cell can yield several (an uncached volatile formula). */
  private enum Finding derives CanEqual:
    case ErrorValue(ref: QualifiedRef, error: CellError)
    case Uncached(ref: QualifiedRef)
    case Unparseable(ref: QualifiedRef, message: String)
    case Volatile(ref: QualifiedRef)

    /**
     * #691: no volatile call found directly or through names, but a chain is too deep to resolve,
     * so whether it is volatile is unknown — never listed (the cell is an unresolved reader), only
     * exempting a data table from the stale check.
     */
    case MaybeVolatile(ref: QualifiedRef)
    case External(ref: QualifiedRef)

  /**
   * `viaName(qualifier, name)`: whether the defined name a formula on the cell's sheet references
   * (sheet-qualified or not) reaches a volatile call — see [[volatileNames]].
   */
  private def classify(
    q: QualifiedRef,
    value: CellValue,
    viaName: (Option[SheetName], String) => NameWalk.Reach,
    parse: String => Either[ParseError, TExpr[?]]
  ): List[Finding] = value match
    case CellValue.Error(e) => List(Finding.ErrorValue(q, e))
    // A data-table record is a pinned value source: its cache is audited, its text never parsed
    case CellValue.Formula(_, cached, _: FormulaKind.DataTable) => cacheFindings(q, cached)
    case CellValue.Formula(text, cached, _) =>
      val parsed = parse(text) match
        case Left(err) => List(Finding.Unparseable(q, unparseableMessage(text, err)))
        case Right(expr) =>
          val volatile =
            if callsVolatile(expr, viaName(_, _) == NameWalk.Reach.Found) then
              List(Finding.Volatile(q))
            else if callsVolatile(expr, viaName(_, _) == NameWalk.Reach.TooDeep) then
              List(Finding.MaybeVolatile(q))
            else Nil
          val external = if TExpr.containsExternalRef(expr) then List(Finding.External(q)) else Nil
          volatile ++ external
      cacheFindings(q, cached) ++ parsed
    case _ => Nil

  /**
   * Cap on the formula text quoted into an unparseable entry — the same 80 characters `xl lint`'s
   * `formula-unparseable` finding quotes, so the two tools print one formula the same way.
   */
  private val UnparseableTextSample = 80

  /**
   * #676: `SUM(A1:A2: Unexpected end of formula at position 10` — the formula (capped at
   * [[UnparseableTextSample]] characters) and the parser's one-line reason, the form lint uses. The
   * multi-line caret rendering stays the parser's own (`ParseError.formatWithContext`): a report
   * listing many cells reads one line per cell, and an 8193-character formula is never echoed.
   */
  private def unparseableMessage(text: String, err: ParseError): String =
    // A formula typed with Alt+Enter carries newlines in <f>: flatten them (and tabs) so each cell
    // really is one line of the report.
    val flat = text.replaceAll("\\r\\n|[\\r\\n\\t]", " ")
    val shown =
      if flat.length > UnparseableTextSample then flat.take(UnparseableTextSample) + "…" else flat
    s"$shown: ${ParseError.describe(err)}"

  private def cacheFindings(q: QualifiedRef, cached: Option[CellValue]): List[Finding] =
    cached match
      case Some(CellValue.Error(e)) => List(Finding.ErrorValue(q, e))
      case Some(_) => Nil
      case None => List(Finding.Uncached(q))

  /**
   * Whether the expression calls a function flagged `FunctionFlags.volatile`, at any depth — the
   * one volatility predicate. A defined-name reference (an expression, or a range slot) is answered
   * by `viaName(qualifier, name)`, which applies this same predicate to the name's parsed body.
   */
  private def callsVolatile(
    expr: TExpr[?],
    viaName: (Option[SheetName], String) => Boolean
  ): Boolean = callsWhere(expr, viaName, _.flags.volatile)

  /**
   * Whether the expression calls a function whose spec satisfies `p`, at any depth, through the
   * same walk as [[callsVolatile]] (GH-711: SUMPRODUCT's blank tail asks it of the specs that draw
   * a random number).
   */
  private[formula] def callsWhere(
    expr: TExpr[?],
    viaName: (Option[SheetName], String) => Boolean,
    p: com.tjclp.xl.formula.functions.FunctionSpec[?] => Boolean
  ): Boolean = hasCallWhere(expr, viaName, call => p(call.spec))

  /**
   * [[callsWhere]] asked of the call itself, its arguments included (GH-746: SUMPRODUCT asks for a
   * reference-returning call over a range that reaches the sheet's edge).
   */
  private[formula] def hasCallWhere(
    expr: TExpr[?],
    viaName: (Option[SheetName], String) => Boolean,
    p: TExpr.Call[?] => Boolean
  ): Boolean =
    def go(e: TExpr[?]): Boolean =
      visitCalls(e, viaName, p, let => let.bindings.exists((_, v) => go(v)) || go(let.body))
    go(expr)

  /** Use the same call walk for predicates and for audit notes that need the enclosing LET. */
  private def visitCalls(
    expr: TExpr[?],
    viaName: (Option[SheetName], String) => Boolean,
    p: TExpr.Call[?] => Boolean,
    visitLet: TExpr.Let[?] => Boolean
  ): Boolean =
    def go(e: TExpr[?]): Boolean = visitCalls(e, viaName, p, visitLet)
    expr match
      case call: TExpr.Call[?] =>
        p(call) ||
        call.spec.argSpec.toValues(call.args).exists {
          case ArgValue.Expr(e) => go(e)
          case ArgValue.Range(TExpr.RangeLocation.Computed(e)) => go(e)
          case ArgValue.Range(TExpr.RangeLocation.Name(name, scope)) => viaName(scope, name)
          case _ => false
        }
      // GH-680: a chain's left spine in one loop, not one recursion per operator
      case chain @ (_: TExpr.Add | _: TExpr.Sub | _: TExpr.Mul | _: TExpr.Div | _: TExpr.Pow |
          _: TExpr.Concat | _: TExpr.Eq[?] | _: TExpr.Neq[?] | _: TExpr.Lt[?] | _: TExpr.Lte[?] |
          _: TExpr.Gt[?] | _: TExpr.Gte[?]) =>
        BinarySpine.existsOperand(chain)(go(_))
      case TExpr.ToInt(e) => go(e)
      case TExpr.UnaryPlus(e) => go(e)
      case TExpr.Percent(e) => go(e)
      case TExpr.DateToSerial(e) => go(e)
      case TExpr.DateTimeToSerial(e) => go(e)
      case let: TExpr.Let[?] => visitLet(let)
      case TExpr.Coerced(inner, _) => go(inner)
      case TExpr.NameRef(name) => viaName(None, name)
      case TExpr.SheetNameRef(qualifier, name) => viaName(Some(qualifier), name)
      case TExpr.Aggregate(_, TExpr.RangeLocation.Name(name, scope)) => viaName(scope, name)
      case _ => false

  /**
   * #678: whether a defined name, referenced from a formula on `from` (looked up from `qualifier`
   * when the reference is sheet-qualified), is volatile — its parsed body calls a volatile
   * function, directly or through further names. Resolution is the dependency graph's: the scoped
   * lookup, and a name's own references resolved from its defining sheet. An unknown or unparseable
   * name provides no positive evidence of volatility.
   *
   * #691: the walk is a [[NameWalk.Walk]] over resolved (definition, sheet) nodes, so a sheet-local
   * `X` defined as `T!X` reaches T's `X` instead of reading as a cycle, every name is visited once
   * however many formulas and paths reach it. A name reaching a volatile call remains volatile even
   * if another chain exceeds [[NameWalk.MaxDepth]]: lazy evaluation can skip or recover from that
   * branch. A too-deep chain without a known volatile call answers `TooDeep`. Each node's body is
   * parsed and scanned once, without recursing per name.
   */
  private def volatileNames(
    wb: Workbook
  ): (SheetName, Option[SheetName], String) => NameWalk.Reach =
    namesReaching(wb, callsVolatile)

  /**
   * [[volatileNames]] for any predicate `direct(expr, viaName)` over one expression: whether a
   * defined name, referenced from a formula on `from`, reaches an expression satisfying it.
   */
  private[formula] def namesReaching(
    wb: Workbook,
    direct: (TExpr[?], (Option[SheetName], String) => Boolean) => Boolean
  ): (SheetName, Option[SheetName], String) => NameWalk.Reach =
    if wb.metadata.definedNames.isEmpty then (_, _, _) => NameWalk.Reach.Absent
    else
      val resolve = NameWalk.resolver(wb)
      val parsed = mutable.HashMap.empty[String, Option[TExpr[?]]]
      // stepped once per node by the walk
      def step(node: NameWalk.Node): NameWalk.Step[NameWalk.Node] =
        parsed
          .getOrElseUpdate(
            node.definition.formula,
            FormulaParser.parseDefinition(node.definition.formula).toOption
          )
          .fold(NameWalk.Step.empty)(NameWalk.Step.of(_, node.sheet, resolve, direct))
      val walk = NameWalk.Walk(step)
      (from, qualifier, name) =>
        resolve(qualifier, name, from).fold(NameWalk.Reach.Absent)(walk(_).reach)
