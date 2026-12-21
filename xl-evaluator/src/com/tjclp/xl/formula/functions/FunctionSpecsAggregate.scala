package com.tjclp.xl.formula.functions

import com.tjclp.xl.cells.DateSystem
import com.tjclp.xl.formula.ast.{TExpr, ExprValue}
import com.tjclp.xl.formula.eval.{
  ColumnSlice,
  CriteriaKeys,
  IndexLookup,
  EvalError,
  Evaluator,
  CriteriaMatcher,
  PassCache,
  Aggregator,
  ArrayResult,
  ArrayArithmetic,
  NameWalk,
  RangeOperand,
  RecalcCounters,
  ScalarCoercion,
  WorkbookAudit
}
import com.tjclp.xl.formula.{Clock, Arity}

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row, SheetName}
import com.tjclp.xl.cells.{CellError, CellValue, FormulaKind}

trait FunctionSpecsAggregate extends FunctionSpecsBase:
  import ArgSpec.NumericArg

  // Import the ArgSpec for variadic numeric args
  protected given variadicNumeric: ArgSpec[List[NumericArg]] = ArgSpec.list[NumericArg]

  private type RowBounds = (Row, Row)
  private type ColBounds = (Column, Column)

  /**
   * The shared bound and the trimming rule it was computed under (GH-746: `edges`, any range
   * reaching the sheet's edge, or with `edges = false` whole columns and rows only). One value, so
   * [[constrainRange]] always trims by the rule its bound assumed.
   */
  private final case class SharedBounds(
    rows: Option[RowBounds],
    cols: Option[ColBounds],
    edges: Boolean
  )
  private val aggregateCountUnit = BigDecimal(1)

  /**
   * GH-337/GH-344: the propagated failure for a carried error element consumed by an aggregate —
   * the element's Excel error VALUE (surfacing as `Right(CellValue.Error(code))` at the result
   * boundary, Excel-exact), IFERROR-catchable, with a context naming the function.
   */
  private def propagatedElementError(fnName: String, err: CellError): EvalError =
    EvalError.ErrorValue(err, Some(s"$fnName: array element contains ${err.toExcel} error"))

  /**
   * GH-192: Compute shared bounds across all involved sheets for full-column/row optimization.
   *
   * We still enforce Excel's dimension rules on the original ranges, but we constrain full
   * column/row ranges to the union of used ranges across all involved sheets. This prevents
   * mismatched lengths after constraining while preserving performance. GH-712: SUMPRODUCT's
   * `constrainComputedRange` relies on that union across sheets to bound a computed reference (ROW
   * of `INDEX(Other!A:A,0)`) without knowing its sheet.
   *
   * This is the bound for several ranges that must line up (SUMPRODUCT's arrays, a criteria range
   * and its sum or average range), and for the criteria functions over one range. What it drops is
   * blank in every range, and added back where it counts: a blank criterion (`COUNTIF(B:B,"")`)
   * counts the dropped cells through [[blankCriteriaCount]], and SUMPRODUCT reads one dropped row
   * for all of them (`SumProductTail`). A reference folded on its own by an aggregate, AND or OR
   * reads [[usedArea]] instead, whose dropped cells only COUNTBLANK observes ([[blanksTrimmed]]).
   *
   * GH-746: a range that reaches the sheet's last row but starts below row 1 (`A2:A1048576`) is
   * trimmable too, as INDEX's `boundedReferenceValues` already treats it. It keeps its own start,
   * so once one is present no range is trimmed at the top: every range that reaches the edge ends
   * at one shared row (the last used row, or the lowest such start if that is further down) and
   * keeps its start, so ranges of different heights stay different heights (`A2:A1048576` against
   * `B:B` is still #VALUE!). Columns reaching XFD work the same way.
   *
   * That holds only when every range of more than one row reaches the edge: a range that stops
   * short of it can share an edge range's height (`B1:B1048575` beside `A2:A1048576`) without
   * sharing its rows, and trimming one but not the other would part them. Then nothing is trimmed
   * along that axis — the shared end is the sheet's last row — as before GH-746.
   */
  private def computeBounds(
    ctx: EvalContext,
    ranges: List[(CellRange, com.tjclp.xl.sheets.Sheet)],
    edges: Boolean = true
  ): SharedBounds =
    val hasFullColumn = ranges.exists(_._1.isFullColumn)
    val hasFullRow = ranges.exists(_._1.isFullRow)
    // the starts of the edge ranges that are not whole columns (rows): GH-746
    // (`edges = false`: whole columns and rows only, the bound before GH-746)
    val edgeRowStarts = ranges.collect {
      case (r, _) if edges && RangeEdges.reachesLastRow(r) && !r.isFullColumn =>
        r.rowStart.index0
    }
    val edgeColStarts = ranges.collect {
      case (r, _) if edges && RangeEdges.reachesLastColumn(r) && !r.isFullRow =>
        r.colStart.index0
    }
    if !hasFullColumn && !hasFullRow && edgeRowStarts.isEmpty && edgeColStarts.isEmpty then
      SharedBounds(None, None, edges)
    else
      // Computing usedRange scans every populated cell. Bounded ranges need no shared bounds, so
      // keep that scan entirely off their hot path; #767: a recalculation pass scans each sheet
      // once per structural generation (PassCache.usedRange)
      val usedRanges = ranges.flatMap((_, sheet) => usedRangeOf(ctx, sheet))
      val rowBounds =
        if edgeRowStarts.nonEmpty then
          val allReachEdge =
            ranges.forall((r, _) => r.height <= 1 || RangeEdges.reachesLastRow(r))
          val end =
            if allReachEdge then
              (usedRanges.map(_.rowEnd.index0) ++ edgeRowStarts).foldLeft(0)(Math.max)
            else Row.MaxIndex0
          Some((Row.from0(0), Row.from0(end)))
        else if hasFullColumn then
          if usedRanges.isEmpty then None
          else
            val minRow =
              usedRanges.foldLeft(Int.MaxValue)((acc, r) => Math.min(acc, r.rowStart.index0))
            val maxRow =
              usedRanges.foldLeft(Int.MinValue)((acc, r) => Math.max(acc, r.rowEnd.index0))
            Some((Row.from0(minRow), Row.from0(maxRow)))
        else None
      val colBounds =
        if edgeColStarts.nonEmpty then
          val allReachEdge =
            ranges.forall((r, _) => r.width <= 1 || RangeEdges.reachesLastColumn(r))
          val end =
            if allReachEdge then
              (usedRanges.map(_.colEnd.index0) ++ edgeColStarts).foldLeft(0)(Math.max)
            else Column.MaxIndex0
          Some((Column.from0(0), Column.from0(end)))
        else if hasFullRow then
          if usedRanges.isEmpty then None
          else
            val minCol =
              usedRanges.foldLeft(Int.MaxValue)((acc, r) => Math.min(acc, r.colStart.index0))
            val maxCol =
              usedRanges.foldLeft(Int.MinValue)((acc, r) => Math.max(acc, r.colEnd.index0))
            Some((Column.from0(minCol), Column.from0(maxCol)))
        else None
      SharedBounds(rowBounds, colBounds, edges)

  /**
   * GH-192: Constrain full-column/row ranges to shared bounds.
   *
   * If all sheets are empty (no usedRange), full-column/row ranges collapse to CellRange.empty.
   * GH-746: a range that reaches the sheet's last row (column) but starts below row 1 (column A)
   * keeps its start and takes the shared end (under a bound computed with `edges = false`, whole
   * columns and rows only, the rule before GH-746).
   */
  private def constrainRange(range: CellRange, bounds: SharedBounds): CellRange =
    val SharedBounds(rowBounds, colBounds, edges) = bounds
    if range.isFullColumn && rowBounds.isEmpty then CellRange.empty
    else if range.isFullRow && colBounds.isEmpty then CellRange.empty
    else
      val rowStart =
        if range.isFullColumn then rowBounds.map(_._1).getOrElse(range.rowStart) else range.rowStart
      val rowEnd =
        if SumProductTail.trimsRows(range, edges) then rowBounds.map(_._2).getOrElse(range.rowEnd)
        else range.rowEnd
      val colStart =
        if range.isFullRow then colBounds.map(_._1).getOrElse(range.colStart) else range.colStart
      val colEnd =
        if SumProductTail.trimsColumns(range, edges) then
          colBounds.map(_._2).getOrElse(range.colEnd)
        else range.colEnd

      if rowStart.index0 > rowEnd.index0 || colStart.index0 > colEnd.index0 then CellRange.empty
      else
        new CellRange(
          ARef(colStart, rowStart),
          ARef(colEnd, rowEnd),
          range.startAnchor,
          range.endAnchor
        )

  /**
   * GH-344 item 6: resolve-then-police for raw-range numeric extraction — resolve the cell to its
   * effective CellValue FIRST (recursively evaluating uncached formulas via
   * [[evalCellValueForMatch]], which also fixes the pre-GH-344 swallow where an uncached formula
   * recursing to an error mapped to None and vanished), THEN police carried errors: propagate as
   * the element's Excel error VALUE when the caller's policy says so, or skip (COUNT — an error is
   * not a number). Non-error values keep the numeric extract-or-skip semantics.
   */
  private def resolveNumericPolicing(
    targetSheet: com.tjclp.xl.sheets.Sheet,
    at: ARef,
    ctx: EvalContext,
    fnName: String,
    propagateErrors: Boolean
  ): Either[EvalError, Option[BigDecimal]] =
    evalCellValueForMatch(targetSheet, at, ctx).flatMap { resolved =>
      import ctx.given
      ArrayArithmetic.carriedError(resolved) match
        case Some(err) if propagateErrors => Left(propagatedElementError(fnName, err))
        case Some(_) => Right(None) // COUNT: errors are not numbers
        case None => Right(extractNumericValue(resolved))
    }

  // GH-187: Helper to coerce cell value to numeric, evaluating uncached formulas if needed.
  // Used by SUMPRODUCT which needs BigDecimal(0) for non-numeric values instead of None.
  // GH-344 item 6: carried error cells propagate as the error VALUE (the raw-range coerce-to-0
  // leniency produced wrong sums); non-error non-numerics keep coercing to 0.
  private def coerceToNumericWithEval(
    targetSheet: com.tjclp.xl.sheets.Sheet,
    at: ARef,
    ctx: EvalContext
  ): Either[EvalError, BigDecimal] =
    evalCellValueForMatch(targetSheet, at, ctx).flatMap { resolved =>
      import ctx.given
      ArrayArithmetic.carriedError(resolved) match
        case Some(err) => Left(propagatedElementError("SUMPRODUCT", err))
        case None => Right(coerceToNumeric(resolved))
    }

  // GH-187: Helper to evaluate cell value for criteria matching.
  // Evaluates uncached formulas before matching, returning the resolved CellValue, exactly as a
  // direct reference to the cell evaluates it: through the pass's memo (GH-346: once per pass;
  // #829: a cell whose evaluation is in progress is the circular reference at this read, never a
  // stack's worth of recursion — this fold reached it around the memo before), at its own position
  // and in its own mode, an uncached data-table interior reading as blank (GH-430).
  private def evalCellValueForMatch(
    targetSheet: com.tjclp.xl.sheets.Sheet,
    at: ARef,
    ctx: EvalContext
  ): Either[EvalError, CellValue] =
    rangeCellReader(targetSheet, ctx)(at)

  /**
   * Create a variadic aggregate function spec.
   *
   * Supports Excel-compatible syntax: SUM(1,2,3) / SUM(A1:A5,B1:B5) / SUM(A1,5,B1:B3)
   */
  @SuppressWarnings(Array("org.wartremover.warts.AsInstanceOf"))
  private def variadicAggregateSpec(
    name: String
  ): FunctionSpec[BigDecimal] { type Args = List[NumericArg] } =
    FunctionSpec.simple[BigDecimal, List[NumericArg]](
      name,
      Arity.atLeastOne,
      flags = FunctionFlags(returnsNumeric = true)
    ) { (args, ctx) =>
      Aggregator.lookup(name) match
        case None =>
          Left(EvalError.EvalFailed(s"Unknown aggregator: $name", None))
        case Some(agg) =>
          evalVariadicAggregate(agg, args, ctx)
    }

  /**
   * GH-395: the per-CELL triage shared by the raw-range fold and direct single-cell reference
   * arguments — COUNTA counts non-empty, COUNTBLANK counts blank (#731), numeric mode resolves the
   * effective value (recursively evaluating uncached formulas), polices carried errors per the
   * aggregator's policy (GH-344 item 6), then extracts-or-skips. Factored so =COUNT(A1, A2) with a
   * blank A2 triages A2 exactly like the 1×1 range =COUNT(A2:A2) would (Excel ignores it) instead
   * of coercing it to a genuine 0 through the scalar decode boundary.
   */
  private def triageCellForAggregate[A](
    agg: Aggregator[A],
    targetSheet: com.tjclp.xl.sheets.Sheet,
    at: ARef,
    ctx: EvalContext,
    acc: A
  ): Either[EvalError, A] =
    // GH-715: COUNTA reads the cell's record without evaluating it, and COUNTBLANK evaluates only an
    // uncached formula; a positioned evaluation's placement is still read, so its guard decides.
    // The pass's re-entry guard (#829) is not positioned: a record read is no re-entry
    ctx.placementGuard.filter(_.positioned) match
      case Some(guard) =>
        guard.check(targetSheet, at) match
          case Some(error) => Left(error)
          case None => triageRecord(agg, targetSheet, at, targetSheet.cells.valueAt(at), ctx, acc)
      case None => triageRecord(agg, targetSheet, at, targetSheet.cells.valueAt(at), ctx, acc)

  /**
   * One cell of a reference, folded by the aggregate's rule. `cellValue` is the record stored at
   * `at` (Empty when none is), handed in by the caller that already holds it: the fold over the
   * store's cells has it from its walk. The counts decide on it alone; a numeric fold resolves the
   * cell through [[rangeCellReader]], as a reference to it would (one read per cell folded, the
   * count the GH-736 pins measure).
   */
  private def triageRecord[A](
    agg: Aggregator[A],
    targetSheet: com.tjclp.xl.sheets.Sheet,
    at: ARef,
    cellValue: CellValue,
    ctx: EvalContext,
    acc: A
  ): Either[EvalError, A] =
    // #916: the counts decide on the record alone and never resolve the cell, so a read of the cell
    // a pass is evaluating (a range computed at run time that holds the formula's own cell) must
    // reach its guard here, as a numeric fold's read does through the cell reader
    val reentry =
      if agg.countsNonEmpty || agg.countsEmpty then
        ctx.placementGuard.filter(!_.positioned).flatMap(_.check(targetSheet, at))
      else None
    if reentry.nonEmpty then Left(reentry.getOrElse(notAReference(agg)))
    else if agg.countsNonEmpty then
      // COUNTA mode: count any non-empty cell
      cellValue match
        case CellValue.Empty => Right(acc)
        case _ => Right(agg.combine(acc, aggregateCountUnit))
    else if agg.countsEmpty then
      // COUNTBLANK mode: count empty cells and empty text (#731). An uncached formula is evaluated
      // to see whether its value is "". A formula xl cannot evaluate (an unknown function, a
      // cross-sheet reference without a workbook) is not blank, as Excel shows an error value in
      // such a cell; an uncached data table holds a number, so it is not evaluated. Only a
      // positioned evaluation's read of its placement (`CircularRef`) fails the whole count: a cell
      // in a cycle (the re-entry failure, #829, or a depth guard) reads as the cycle's value, not
      // blank, as a lookup reads a cyclic key (Excel computes over the cycle's value, 0)
      cellValue match
        case CellValue.Formula(_, None, _: FormulaKind.DataTable) => Right(acc)
        case CellValue.Formula(_, None, _) =>
          evalCellValueForMatch(targetSheet, at, ctx) match
            case Right(resolved) =>
              Right(if Aggregator.isEmptyText(resolved) then countBlank(agg, acc) else acc)
            case Left(err: EvalError.CircularRef) => Left(err)
            case Left(_) => Right(acc)
        case _ => Right(if Aggregator.isBlankForCount(cellValue) then countBlank(agg, acc) else acc)
    else
      // Standard numeric mode: resolve the effective value, police carried errors
      // per the aggregator's policy (GH-344 item 6), then extract-or-skip
      resolveNumericPolicing(
        targetSheet,
        at,
        ctx,
        agg.name,
        agg.propagatesErrors
      )
        .map {
          case Some(n) => agg.combine(acc, n)
          case None => acc
        }

  /** COUNTBLANK's `#VALUE!` for an argument that is a value or an array, not a reference (#731). */
  private def notAReference[A](agg: Aggregator[A]): EvalError =
    EvalError.ErrorValue(
      CellError.Value,
      Some(s"${agg.name} takes a reference, not a value or an array")
    )

  /** Whether `expr` is a spill reference (`x#`, stored `ANCHORARRAY(x)`), the operand of `#`. */
  private def isSpillReference(expr: TExpr[?]): Boolean = expr match
    case call: TExpr.Call[?] => call.spec.name == "ANCHORARRAY"
    case TExpr.Coerced(inner, _) => isSpillReference(inner)
    case _ => false

  /** One more blank cell counted by COUNTBLANK. */
  private def countBlank[A](agg: Aggregator[A], acc: A): A = agg.combine(acc, aggregateCountUnit)

  /**
   * The cells an aggregate folds for one reference: a whole column or row within the sheet's used
   * range ([[boundedToUsed]], the bound AND and OR read a reference by, so the two cannot drift),
   * `CellRange.empty` when the two do not meet; any other range as is. Every cell it drops lies
   * outside the used range, so it is blank: only COUNTBLANK observes them, and [[blanksTrimmed]]
   * counts them back.
   */
  private def usedArea(
    range: CellRange,
    targetSheet: com.tjclp.xl.sheets.Sheet,
    ctx: EvalContext
  ): CellRange =
    import ctx.given
    boundedToUsed(range, targetSheet, ctx).getOrElse(CellRange.empty)

  /**
   * GH-711: the cells of a whole-column or whole-row `range` that the used-area constraint dropped
   * (`constrained` is `range` after [[usedArea]]), above, below or beside the used range. All are
   * blank: COUNTBLANK counts them, as Excel does (`COUNTBLANK(B:B)` is 1048573 with B1:B3 filled
   * and with B5:B7 filled alike), and every other aggregate skips them (0). A whole sheet holds
   * 2^34 cells, past `Int`, so the count rides beside the accumulator as a `Long` and joins the
   * finalized result once ([[withBlanksTrimmed]]).
   */
  private def blanksTrimmed(
    agg: Aggregator[?],
    range: CellRange,
    constrained: CellRange
  ): Long =
    if agg.countsEmpty then cellsTrimmed(range, constrained) else 0L

  /**
   * GH-711/GH-192: how many cells of a whole-column or whole-row `range` a used-area bound dropped
   * (`constrained` is `range` after [[usedArea]] or [[constrainRange]]); 0 for any other range.
   * Each lies outside every involved sheet's used range, so each is blank.
   */
  private def cellsTrimmed(range: CellRange, constrained: CellRange): Long =
    if readsUsedRange(range) then range.cellCount - constrained.cellCount
    else 0L

  /**
   * GH-192: COUNTIF's and COUNTIFS' count of the trimmed blank cells: all of them when every
   * criterion matches a blank cell (`""`, `"="`), none otherwise (`"<>"`, `0`, `"<5"`), so
   * `COUNTIF(B:B,"")` counts every blank cell of the column, as Excel does. Only the COUNT family
   * needs it: SUMIF, AVERAGEIF, MAXIFS and MINIFS read a value cell, and a blank one adds nothing.
   */
  private def blankCriteriaCount(trimmed: Long, criteria: List[CriteriaMatcher.Criterion])(using
    DateSystem
  ): Long =
    if trimmed > 0L && criteria.forall(CriteriaMatcher.matches(CellValue.Empty, _)) then trimmed
    else 0L

  /**
   * A finalized aggregate with the [[blanksTrimmed]] count added: as is when nothing was trimmed,
   * so a fold that counts no blanks allocates nothing for it.
   */
  private def withBlanksTrimmed(result: BigDecimal, trimmed: Long): BigDecimal =
    if trimmed == 0L then result else result + BigDecimal(trimmed)

  /**
   * Fold one reference, a whole column or row within the sheet's used range ([[usedArea]]), into
   * the accumulator; the second component is [[blanksTrimmed]].
   */
  private def foldReference[A](
    agg: Aggregator[A],
    targetSheet: com.tjclp.xl.sheets.Sheet,
    range: CellRange,
    ctx: EvalContext,
    acc: A
  ): Either[EvalError, (A, Long)] =
    val constrained = usedArea(range, targetSheet, ctx)
    foldRawRange(agg, targetSheet, constrained, ctx, acc)
      .map((_, blanksTrimmed(agg, range, constrained)))

  /**
   * Fold one already-constrained reference, row-major. #891: the cells the store holds inside the
   * range are folded straight from its walk ([[foldStoredCells]]), one pass however sparse or dense
   * the range is; every position without a record is blank and is never visited (#736, #750). A
   * positioned evaluation reads every position instead ([[aggregateReadsPositions]]): an absent
   * cell can be its guarded placement.
   */
  private def foldRawRange[A](
    agg: Aggregator[A],
    targetSheet: com.tjclp.xl.sheets.Sheet,
    range: CellRange,
    ctx: EvalContext,
    initial: A
  ): Either[EvalError, A] =
    val positions = aggregateReadsPositions(
      ctx.placementGuard.exists(_.positioned),
      ctx.memo.fold(ArrayArithmetic.RangeRead.Auto)(_.rangeRead)
    )
    if positions then
      range.cells.foldLeft[Either[EvalError, A]](Right(initial)) {
        case (Left(err), _) => Left(err)
        case (Right(current), cellRef) =>
          triageCellForAggregate(agg, targetSheet, cellRef, ctx, current)
      }
    else foldStoredCells(agg, targetSheet, range, ctx, initial)

  /**
   * Whether an aggregate reads every position of a range rather than the cells stored in it: a
   * positioned evaluation always (its placement guard checks each position read), and a pass whose
   * range read is forced `Dense` (the laws that compare the two folds). Both folds give the same
   * value: a position without a record reads as Empty, which adds nothing to a numeric fold or to
   * COUNTA and one to COUNTBLANK, as [[foldStoredCells]] counts it.
   */
  private[formula] def aggregateReadsPositions(
    positioned: Boolean,
    read: ArrayArithmetic.RangeRead
  ): Boolean =
    positioned || (read match
      case ArrayArithmetic.RangeRead.Dense => true
      case ArrayArithmetic.RangeRead.Sparse | ArrayArithmetic.RangeRead.Auto => false)

  /**
   * The fold over the store's cells inside `range`, in the store's row-major order (the order the
   * positions are read in, so the first error met is the same one): one walk, and one read per
   * record met. COUNTBLANK also counts the positions that hold no record, in closed form: the
   * range's cell count less the records met (a style-only record is met, and counted as the blank
   * it is).
   */
  private def foldStoredCells[A](
    agg: Aggregator[A],
    targetSheet: com.tjclp.xl.sheets.Sheet,
    range: CellRange,
    ctx: EvalContext,
    initial: A
  ): Either[EvalError, A] =
    import ctx.given
    val cells = targetSheet.cells.inRange(range)
    @scala.annotation.tailrec
    def loop(acc: A, stored: Long): Either[EvalError, A] =
      if !cells.hasNext then
        Right(
          if agg.countsEmpty then agg.combineN(acc, aggregateCountUnit, range.cellCount - stored)
          else acc
        )
      else
        val cell = cells.next()
        triageRecord(agg, targetSheet, cell.ref, cell.value, ctx, acc) match
          case Right(next) => loop(next, stored + 1L)
          case Left(err) => Left(err)
    loop(initial, 0L)

  /**
   * GH-630: a direct argument that evaluated to an Excel error VALUE (the literal `#REF!`, `1/0`, a
   * call that failed with one) is triaged like an error cell met in a range: COUNT skips it (an
   * error is not a number — `COUNT(1,#N/A,2)` is 2), COUNTA counts it (it is not empty —
   * `COUNTA(#REF!)` is 1), every other aggregate propagates it (`SUM(1,#N/A)` is #N/A), and so does
   * COUNTBLANK, whose argument must be a range (`COUNTBLANK(#REF!)` is #REF!). Only the strict
   * boundary table ([[EvalError.toErrorValue]]) counts as an error value: a host failure (missing
   * workbook, cycle) stays loud whatever the aggregate.
   */
  private def triageErrorArgument[A](
    agg: Aggregator[A],
    acc: A,
    err: EvalError
  ): Either[EvalError, A] =
    EvalError
      .toErrorValue(err)
      .flatMap(_ => Aggregator.onErrorArgument(agg, acc))
      .toRight(err)

  /**
   * A non-numeric value passed straight to an aggregate (not read from a reference) by Excel's rule
   * for arguments typed into the list: a logical value is 1 or 0 and numeric text its number (COUNT
   * counts both), other text is `#VALUE!` (COUNT skips it). A range's text and logical cells are
   * skipped instead, by the range fold.
   */
  private def directValue[A](agg: Aggregator[A], acc: A, value: CellValue): Either[EvalError, A] =
    value match
      case CellValue.Bool(b) => Right(agg.combine(acc, if b then BigDecimal(1) else BigDecimal(0)))
      case CellValue.Text(s) =>
        ScalarCoercion.parseNumericText(s) match
          case Some(n) => Right(agg.combine(acc, n))
          case None if agg.propagatesErrors =>
            Left(
              EvalError.ErrorValue(CellError.Value, Some(s"${agg.name}: \"$s\" is not a number"))
            )
          case None => Right(acc)
      case CellValue.RichText(rt) => directValue(agg, acc, CellValue.Text(rt.toPlainText))
      case _ => Right(acc)

  /**
   * Fold an aggregate argument that evaluated to a value, not a reference: an array's elements, or
   * a scalar. COUNTBLANK takes a reference only (#731): a spill reference (`spill`, `x#`) counts
   * the spill's cells that hold `""`, an error value is that error (`COUNTBLANK(INDIRECT("zzz"))`
   * is `#REF!`), and any other value or array is `#VALUE!`, as Excel computes
   * `COUNTBLANK(IF({TRUE,FALSE},A1:A3,B1:B3))` and `COUNTBLANK(IF(TRUE,5,6))` in a single cell.
   */
  private def foldEvaluatedArg[A](
    agg: Aggregator[A],
    evaluated: Any,
    acc: A,
    spill: Boolean
  )(using DateSystem): Either[EvalError, A] =
    evaluated match
      case ar: ArrayResult if agg.countsEmpty && spill =>
        // a spill cell holds its element's value, a blank element spilling as 0: only "" is blank
        Right(ar.tally.foldLeft(acc) { case (current, (cellValue, n)) =>
          if cellValue != CellValue.Empty && Aggregator.isBlankForCount(cellValue) then
            agg.combineN(current, aggregateCountUnit, n)
          else current
        })
      case other if agg.countsEmpty =>
        // a reference function that failed (INDIRECT of a bad address, OFFSET off the grid)
        // returns its error as a value or a 1x1 array
        val single = other match
          case ar: ArrayResult => Option.when(ar.cellCount == 1L)(ar(0, 0))
          case scalar => Some(ArrayArithmetic.anyToCellValue(scalar))
        single.flatMap(ArrayArithmetic.carriedError) match
          case Some(err) => Left(EvalError.ErrorValue(err, Some(s"${agg.name}: ${err.toExcel}")))
          case None => Left(notAReference(agg))
      case ar: ArrayResult =>
        // #750: one step per group of equal cells, so a sparse array's fill folds in closed form
        ar.tally.foldLeft[Either[EvalError, A]](Right(acc)) {
          case (Left(err), _) => Left(err)
          case (Right(current), (cellValue, n)) => triageElements(agg, current, cellValue, n)
        }
      case value: BigDecimal =>
        // GH-395: a numeric scalar (literal, arithmetic result) is never blank: COUNTA counts it
        Right(
          if agg.countsNonEmpty then agg.combine(acc, aggregateCountUnit)
          else agg.combine(acc, value)
        )
      case other =>
        // GH-395: non-numeric scalars triage on their CellValue shape: a genuine CellValue.Empty
        // is NOT counted by COUNTA; the numeric-mode error policing is unchanged
        triageValue(agg, acc, ArrayArithmetic.anyToCellValue(other), typed = true)

  /**
   * `n` equal array elements into the accumulator ([[triageValue]] `n` times, untyped): counted or
   * combined with [[Aggregator.combineN]], so the cost does not grow with `n`.
   */
  private def triageElements[A](
    agg: Aggregator[A],
    acc: A,
    cellValue: CellValue,
    n: Long
  )(using DateSystem): Either[EvalError, A] =
    if n == 1L then triageValue(agg, acc, cellValue, typed = false)
    else if agg.countsNonEmpty then
      cellValue match
        case CellValue.Empty => Right(acc)
        case _ => Right(agg.combineN(acc, aggregateCountUnit, n))
    else if agg.countsEmpty then
      Right(
        if Aggregator.isBlankForCount(cellValue) then agg.combineN(acc, aggregateCountUnit, n)
        else acc
      )
    else
      ArrayArithmetic.carriedError(cellValue) match
        case Some(err) if agg.propagatesErrors => Left(propagatedElementError(agg.name, err))
        case Some(_) => Right(acc)
        case None =>
          extractNumericValue(cellValue) match
            case Some(v) => Right(agg.combineN(acc, v, n))
            case None => Right(acc)

  /**
   * One evaluated value into the accumulator: COUNTA counts it unless blank, COUNTBLANK only when
   * blank; the numeric aggregates propagate a carried error (COUNT skips it) and combine a number.
   * A value that is none of these is skipped as an array element, while a scalar `typed` into the
   * argument list follows Excel's rule for one ([[directValue]]: TRUE is 1, other text #VALUE!).
   */
  private def triageValue[A](
    agg: Aggregator[A],
    acc: A,
    cellValue: CellValue,
    typed: Boolean
  )(using DateSystem): Either[EvalError, A] =
    if agg.countsNonEmpty then
      cellValue match
        case CellValue.Empty => Right(acc)
        case _ => Right(agg.combine(acc, aggregateCountUnit))
    else if agg.countsEmpty then
      Right(if Aggregator.isBlankForCount(cellValue) then countBlank(agg, acc) else acc)
    else
      ArrayArithmetic.carriedError(cellValue) match
        case Some(err) if agg.propagatesErrors => Left(propagatedElementError(agg.name, err))
        case Some(_) => Right(acc) // COUNT: errors are not numbers
        case None =>
          extractNumericValue(cellValue) match
            case Some(n) => Right(agg.combine(acc, n))
            case None => if typed then directValue(agg, acc, cellValue) else Right(acc)

  /** Helper to evaluate variadic aggregates with proper type handling. */
  @SuppressWarnings(Array("org.wartremover.warts.AsInstanceOf"))
  private def evalVariadicAggregate[A](
    agg: Aggregator[A],
    args: List[NumericArg],
    ctx: EvalContext
  ): Either[EvalError, BigDecimal] =
    import ctx.given
    // Stream values into the aggregator's own accumulator. Aggregators that need to retain their
    // inputs (for example MEDIAN) do so in A; ordinary aggregates avoid an intermediate Vector.
    // The second component counts the blanks trimmed off whole columns and rows (GH-711)
    def foldAllArgs: Either[EvalError, (A, Long)] =
      args.foldLeft[Either[EvalError, (A, Long)]](Right((agg.empty, 0L))) {
        case (Left(err), _) => Left(err)
        case (Right((acc, trimmed)), arg) =>
          foldArg(acc, arg).map((next, more) => (next, trimmed + more))
      }

    def valueOnly(result: Either[EvalError, A]): Either[EvalError, (A, Long)] =
      result.map((_, 0L))

    // GH-669: every area of a union or intersection folds like a written range. COUNTBLANK takes
    // one range: several areas are #VALUE!, as in Excel
    def foldAreas(acc: A, areas: Vector[RangeOperand])(using
      DateSystem
    ): Either[EvalError, (A, Long)] =
      if agg.countsEmpty && areas.size > 1 then
        Left(
          EvalError.ErrorValue(
            CellError.Value,
            Some(s"${agg.name} takes one range, not a multi-area reference")
          )
        )
      else
        areas.foldLeft[Either[EvalError, (A, Long)]](Right((acc, 0L))) {
          case (Left(err), _) => Left(err)
          case (Right((current, trimmed)), RangeOperand(targetSheet, range)) =>
            foldReference(agg, targetSheet, range, ctx, current)
              .map((next, more) => (next, trimmed + more))
        }

    def foldArg(acc: A, arg: NumericArg)(using DateSystem): Either[EvalError, (A, Long)] =
      arg match
        case Left(location) =>
          // GH-630: an error in the RANGE slot (`COUNT(#REF!)` parses `#REF!` as a range argument,
          // like `SUM(#REF!)`) is triaged exactly like an error-valued direct argument
          ctx
            .resolveRange(location)
            .fold(
              // #942: a name defined as a union folds every area of its body
              err =>
                ReferenceOperators
                  .nameAreas(location, ctx)
                  .fold(valueOnly(triageErrorArgument(agg, acc, err)))(
                    _.fold(e => valueOnly(triageErrorArgument(agg, acc, e)), foldAreas(acc, _))
                  ),
              { case (targetSheet, range) => foldReference(agg, targetSheet, range, ctx, acc) }
            )
        // GH-395: direct single-cell references triage per-cell like a 1×1 range. In NumericArg
        // position Ref/SheetRef can ONLY arise from direct refs (asNumericExpr rewrites
        // PolyRef → Ref and SheetPolyRef → SheetRef; no other NumericArg source produces these
        // shapes), so matching them BEFORE the scalar evaluation keeps Excel's semantics: a
        // blank direct arg is ignored by COUNT/AVERAGE (not coerced to a genuine 0 by the
        // scalar decode), a text cell skips like the range fold, and COUNTBLANK still counts
        // the blank.
        case Right(TExpr.Ref(at, _, _)) =>
          valueOnly(triageCellForAggregate(agg, ctx.sheet, at, ctx, acc))
        case Right(TExpr.SheetRef(sheetName, at, _, _)) =>
          valueOnly(
            Evaluator
              .resolveRangeLocation(
                TExpr.RangeLocation.CrossSheet(sheetName, CellRange(at, at)),
                ctx.sheet,
                ctx.workbook
              )
              .flatMap { case (targetSheet, _) =>
                triageCellForAggregate(agg, targetSheet, at, ctx, acc)
              }
          )
        // GH-669: a union or intersection folds every area it denotes, each like a written range,
        // in either mode — resolved as one argument, so its first error is triaged once (GH-630).
        // COUNTBLANK takes one range: several areas are #VALUE!, as in Excel
        case Right(ReferenceOperators.OperatorCall(call)) =>
          ReferenceOperators
            .areas(Right(call.asInstanceOf[TExpr[Any]]), ctx)
            .fold(err => valueOnly(triageErrorArgument(agg, acc, err)), foldAreas(acc, _))
        case Right(expr) =>
          // GH-122: evaluate array-aware so a range-returning call (e.g. OFFSET) flattens into the
          // aggregate exactly like a literal range would; scalars keep their existing behavior.
          // GH-337: carried error ELEMENTS in the evaluated array fail loudly (per the
          // aggregator's propagatesErrors policy) instead of silently skipping — an error the
          // broadcast carried must not vanish into a wrong number. Raw-range arguments (the
          // Left(location) branch above) keep their pre-existing skip semantics.
          // GH-630: an argument that evaluated to an Excel error VALUE is triaged by the
          // aggregator's policy (`triageErrorArgument`), never propagated blindly.
          // An aggregate's argument is Excel's reference class: a reference folds whole, any other
          // expression is a value in a plain cell (`SUM(A1:A10*B1:B10)` in row 5 is A5*B5)
          ctx
            .evalReferenceArg(expr.asInstanceOf[TExpr[Any]])
            .fold(
              // #942: a name defined as a union is no one reference; it folds every area of its
              // body. Asked only once the name has failed, so a range name pays nothing
              err =>
                ReferenceOperators
                  .namedLocation(expr)
                  .flatMap(ReferenceOperators.nameAreas(_, ctx))
                  .fold(valueOnly(triageErrorArgument(agg, acc, err)))(
                    _.fold(e => valueOnly(triageErrorArgument(agg, acc, e)), foldAreas(acc, _))
                  ),
              {
                // a reference IF/CHOOSE selected, or a range name: folded like a written range
                case RangeOperand(targetSheet, range) =>
                  foldReference(agg, targetSheet, range, ctx, acc)
                case evaluated =>
                  valueOnly(foldEvaluatedArg(agg, evaluated, acc, isSpillReference(expr)))
              }
            )

    // The common workbook-recalc hot shape is one literal raw range. Its finalized immutable
    // result can be shared across formulas in this calculation generation when the target range
    // contains no uncached formula cells. Mixed/scalar/array arguments keep the exact streaming
    // fold above and are deliberately outside the cache's narrow safety proof.
    args match
      case List(Left(location)) =>
        ctx.resolveRange(location) match
          // GH-630: a slot that resolves to an error VALUE — `COUNT(#REF!)`, `COUNT(name)` with
          // the name bound to `#N/A` — has no range to memoize; it is triaged like any error
          // argument (COUNT 0, COUNTA 1, the rest propagate) and finalized
          case Left(err) =>
            ReferenceOperators.nameAreas(location, ctx) match
              // #942: a name defined as a union folds every area of its body
              case Some(found) =>
                found
                  .fold(
                    e => valueOnly(triageErrorArgument(agg, agg.empty, e)),
                    foldAreas(agg.empty, _)
                  )
                  .flatMap((acc, trimmed) =>
                    agg.finalizeWithError(acc).map(withBlanksTrimmed(_, trimmed))
                  )
              case None =>
                triageErrorArgument(agg, agg.empty, err).flatMap(agg.finalizeWithError)
          case Right((targetSheet, rawRange)) =>
            // Full-row/column aggregate semantics depend on the CURRENT sheet used bounds. Those
            // bounds may shrink when an earlier formula evaluates to Empty even though the formula
            // lies outside the referenced row/column, so resolve them before keying. Ordinary
            // bounded ranges skip usedRange entirely and use their declared geometry directly.
            val effectiveRange = usedArea(rawRange, targetSheet, ctx)

            def compute: Either[EvalError, BigDecimal] =
              foldRawRange(agg, targetSheet, effectiveRange, ctx, agg.empty)
                .flatMap(agg.finalizeWithError)

            // The memo keys the used-area fold only, and the trimmed blanks are added outside it, on
            // purpose: COUNTBLANK(A:A) and COUNTBLANK(A1:A3) over a used range of exactly A1:A3
            // share one cached fold (both read A1:A3) and still finalize to different counts, as
            // the trimmed count depends on the raw range. A whole column the used range misses keys
            // on CellRange.empty, which the target sheet still scopes.
            val folded = ctx.aggregateMemo match
              case Some(memo) =>
                memo.getOrCompute(
                  targetSheet,
                  effectiveRange,
                  agg.name,
                  Evaluator.AggregateMemoMode.FunctionCall
                )(compute)
              case None => compute
            folded.map(withBlanksTrimmed(_, blanksTrimmed(agg, rawRange, effectiveRange)))
      case _ =>
        foldAllArgs.flatMap((acc, trimmed) =>
          agg.finalizeWithError(acc).map(withBlanksTrimmed(_, trimmed))
        )

  /**
   * #767: what one criteria call counts. Its row matches are tallied locally and added to
   * `MatcherCalls` once; the call counts as `CriteriaIndexed` when it tested only the candidate
   * rows of the criteria indexes, else as `CriteriaScan`; a call whose every criterion is a numeric
   * `>`, `>=`, `<` or `<=` also counts as `CriteriaWindowOnly` (#920: answered by the order index
   * when it can be), and a call with no criterion either index can look up as
   * `CriteriaNotIndexable`. Confined to the thread running the call.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private final class CriteriaCall(val matches: RecalcCounters.Tally, counting: Boolean):
    private var indexed = false
    private var shape: Option[RecalcCounters.Counter] = None

    def answeredByIndex(): Unit = indexed = true

    /** Record the kind of the call's criteria, once they are parsed. */
    def criteria(parsed: List[CriteriaMatcher.Criterion]): Unit =
      shape =
        if !counting then None
        else if parsed.nonEmpty && parsed.forall(CriteriaKeys.isNumericWindow) then
          Some(RecalcCounters.Counter.CriteriaWindowOnly)
        else if parsed.exists(q =>
            CriteriaKeys.lookup(q).isDefined || CriteriaKeys.isNumericWindow(q)
          )
        then None
        else Some(RecalcCounters.Counter.CriteriaNotIndexable)

    def flush(counters: RecalcCounters): Unit =
      matches.flush()
      counters.increment(
        if indexed then RecalcCounters.Counter.CriteriaIndexed
        else RecalcCounters.Counter.CriteriaScan
      )
      shape.foreach(counters.increment)

  /**
   * #767: one criteria call (COUNTIF(S), SUMIF(S), AVERAGEIF(S), MINIFS, MAXIFS), timed as the
   * `Criteria` phase and counted by [[CriteriaCall]].
   */
  private def criteriaCall[A](ctx: EvalContext)(body: CriteriaCall => A): A =
    import ctx.given
    val counters = ctx.counters
    val call =
      new CriteriaCall(counters.tally(RecalcCounters.Counter.MatcherCalls), counters.enabled)
    // a defect thrown by `body` becomes a cell error in EvalDefect.xlGuard; its rows still count
    try counters.time(RecalcCounters.Phase.Criteria)(body(call))
    finally call.flush(counters)

  /** `CriteriaMatcher.matches`, tallied (#767). */
  private def matchCounted(
    call: CriteriaCall,
    value: CellValue,
    criterion: CriteriaMatcher.Criterion
  )(using DateSystem): Boolean =
    call.matches.increment()
    CriteriaMatcher.matches(value, criterion)

  /**
   * #767: the offsets a criteria call over `n` rows must test, ascending; `None` for every offset
   * `0 until n`.
   *
   * Offsets are listed only when every criteria range reads through a column slice and at least one
   * criterion is indexed: an equality criterion ([[CriteriaKeys.lookup]]) or a numeric window
   * ([[CriteriaKeys.window]], #920; the windows on one range merge into one interval,
   * [[IndexLookup.of]]). Then the candidates are the offsets every indexed lookup selects
   * ([[PassCache.candidates]]). Every candidate is still tested with `CriteriaMatcher.matches` for
   * every criterion, in order, so the call counts the same rows as testing every offset: an offset
   * left out matches no indexed criterion. The functions that use this read every criteria value
   * from a slice (never a `Left`) and compute only on matching rows, in ascending order, so they
   * add the same values in the same order and meet the same first error.
   */
  private def candidateOffsets(
    ctx: EvalContext,
    call: CriteriaCall,
    columns: List[(CriteriaColumn, CriteriaMatcher.Criterion)],
    n: Int
  ): Option[IndexedSeq[Int]] =
    import ctx.given
    call.criteria(columns.map(_._2))
    val sliced = columns.map((column, criterion) => column.sliced.map((_, criterion)))
    val pairs = IndexLookup.of(sliced.flatten.map { case ((slice, firstRow), criterion) =>
      (slice, firstRow, criterion)
    })
    if n <= 0 || sliced.exists(_.isEmpty) || pairs.isEmpty then None
    else
      ctx.aggregateMemo
        .flatMap(_.passCache)
        .filter(_.indexing)
        .flatMap(_.candidates(pairs, n))
        .map { offsets =>
          call.answeredByIndex()
          offsets
        }

  /**
   * #767: one criteria range of a criteria call, as its row loop reads it — from the pass's column
   * slice when the call may use one, else cell by cell as before ([[evalCellValueForMatch]]). A
   * slice holds no uncached formula, so where a scan would read `Right(cached)` or `Right(value)`
   * the slice reads the same value; every row is still tested with `CriteriaMatcher.matches`.
   */
  private sealed trait CriteriaColumn:
    /** The value at offset `idx` of the walked range, in its row-major order. */
    def at(idx: Int): Either[EvalError, CellValue]

    /** The slice read and the sheet row of offset 0, when the range reads through a slice. */
    def sliced: Option[(ColumnSlice, Int)]

    /** The value at `ref`, a cell of the walked range. */
    def atRef(ref: ARef): Either[EvalError, CellValue]

  private final class SlicedColumn(slice: ColumnSlice, firstRow: Int) extends CriteriaColumn:
    def at(idx: Int): Either[EvalError, CellValue] = Right(slice.valueAt(firstRow + idx))
    def atRef(ref: ARef): Either[EvalError, CellValue] = Right(slice.valueAt(ref.row.index0))
    def sliced: Option[(ColumnSlice, Int)] = Some((slice, firstRow))

  private final class ScannedColumn(
    sheet: com.tjclp.xl.sheets.Sheet,
    range: CellRange,
    ctx: EvalContext
  ) extends CriteriaColumn:
    // #891: the cell at an offset is arithmetic on the range's corner; copying the range into a
    // Vector of boxed refs (once per call, so once per fixpoint round of a data-table what-if)
    // cost as much as reading the cells
    // one reader per call: building it per cell cost a closure and eight context reads a row
    private val read = rangeCellReader(sheet, ctx)
    def at(idx: Int): Either[EvalError, CellValue] = read(cellAt(range, idx))
    def atRef(ref: ARef): Either[EvalError, CellValue] = read(ref)
    def sliced: Option[(ColumnSlice, Int)] = None

  /**
   * #767: the reader for the walked criteria range `range` on `sheet`, and whether the call wanted
   * a slice and was refused one (a `ScanFallbacks`). A slice serves a single-column range read by a
   * formula evaluated at its own pass slot outside a positioned evaluation (the pass's own re-entry
   * guard, #829, is not one), when the pass's [[PassCache]] has or can build one.
   *
   * #744: a range a name or LET computes (`OFFSET($A$1,0,0,COUNTA($A:$A),1)`) is served as a
   * written one is. `static` no longer decides it: the slice is built only when [[Readiness]] finds
   * every cell it holds final for this pass, and falls back to the scan otherwise, so it reads what
   * the scan reads however the range was found. Refusing it scanned the whole range on every call,
   * once per element of a lifted `COUNTIF(dyn,{1,2,3})`.
   */
  private def criteriaColumn(
    ctx: EvalContext,
    sheet: com.tjclp.xl.sheets.Sheet,
    range: CellRange,
    static: Boolean
  ): (CriteriaColumn, Boolean) =
    val positioned = ctx.placementGuard.exists(_.positioned)
    val answer =
      if range.width != 1 || range.height <= 0 || positioned then PassCache.SliceAnswer.Ineligible
      else
        ctx.aggregateMemo
          .flatMap(_.passCache)
          .fold(PassCache.SliceAnswer.Ineligible)(
            _.slice(
              sheet,
              range.colStart.index0,
              range.rowStart.index0,
              range.rowEnd.index0,
              ctx.passPosition
            )
          )
    answer match
      case PassCache.SliceAnswer.Use(slice) =>
        (SlicedColumn(slice, range.rowStart.index0), false)
      case PassCache.SliceAnswer.Refused => (ScannedColumn(sheet, range, ctx), true)
      case PassCache.SliceAnswer.Small | PassCache.SliceAnswer.Ineligible =>
        (ScannedColumn(sheet, range, ctx), false)

  /** The readers of a call's criteria ranges; one `ScanFallbacks` when any was refused a slice. */
  private def criteriaColumns(
    ctx: EvalContext,
    conditions: List[(com.tjclp.xl.sheets.Sheet, CellRange, CriteriaMatcher.Criterion, Boolean)]
  ): List[(CriteriaColumn, CriteriaMatcher.Criterion)] =
    val read = conditions.map { case (sheet, range, criterion, static) =>
      val (column, refused) = criteriaColumn(ctx, sheet, range, static)
      (column, criterion, refused)
    }
    if read.exists(_._3) then ctx.counters.increment(RecalcCounters.Counter.ScanFallbacks)
    read.map((column, criterion, _) => (column, criterion))

  /** [[criteriaColumn]] for a call with one criteria range, counting its fallback. */
  private def criteriaColumnOf(
    ctx: EvalContext,
    sheet: com.tjclp.xl.sheets.Sheet,
    range: CellRange,
    static: Boolean
  ): CriteriaColumn =
    val (column, refused) = criteriaColumn(ctx, sheet, range, static)
    if refused then ctx.counters.increment(RecalcCounters.Counter.ScanFallbacks)
    column

  /**
   * #767: the cells a one-range criteria call (COUNTIF, SUMIF, AVERAGEIF) tests, in row-major
   * order: every cell of `range`, or only the index's candidates ([[candidateOffsets]]).
   */
  private def visitedRefs(
    ctx: EvalContext,
    call: CriteriaCall,
    tests: CriteriaColumn,
    criterion: CriteriaMatcher.Criterion,
    range: CellRange
  ): Iterator[ARef] =
    candidateOffsets(ctx, call, List((tests, criterion)), range.size) match
      case Some(offsets) => offsets.iterator.map(cellAt(range, _))
      case None => range.cells

  /** The cell at offset `idx` of `range` in its row-major order ([[CellRange.cells]]). */
  private def cellAt(range: CellRange, idx: Int): ARef =
    ARef.from0(range.colStart.index0 + idx % range.width, range.rowStart.index0 + idx / range.width)

  private def evalCriteriaValues(
    ctx: EvalContext,
    conditions: RangeCriteriaList
  ): Either[EvalError, List[ExprValue]] =
    conditions
      .map { case (_, criteriaExpr) => evalValue(ctx, criteriaExpr) }
      .foldLeft[Either[EvalError, List[ExprValue]]](Right(List.empty)) { (acc, either) =>
        acc.flatMap(list => either.map(v => v :: list))
      }
      .map(_.reverse)

  private def parseConditions(
    conditions: RangeCriteriaList,
    criteriaValues: List[ExprValue]
  ): List[(TExpr.RangeLocation, CriteriaMatcher.Criterion)] =
    conditions
      .zip(criteriaValues)
      .map { case ((location, _), criteriaValue) =>
        (location, CriteriaMatcher.parse(criteriaValue))
      }

  /**
   * GH-394: resolve every (location, criterion) pair to its (sheet, range, criterion) triple
   * through the single resolution boundary — Name locations have no static range, so all dimension
   * math happens on the resolved shapes downstream.
   */
  private def resolveConditions(
    parsedConditions: List[(TExpr.RangeLocation, CriteriaMatcher.Criterion)],
    ctx: EvalContext
  ): Either[
    EvalError,
    List[(com.tjclp.xl.sheets.Sheet, CellRange, CriteriaMatcher.Criterion, Boolean)]
  ] =
    parsedConditions.foldLeft[Either[
      EvalError,
      List[(com.tjclp.xl.sheets.Sheet, CellRange, CriteriaMatcher.Criterion, Boolean)]
    ]](Right(List.empty)) {
      case (Left(err), _) => Left(err)
      case (Right(acc), (loc, criterion)) =>
        // #767: the flag says whether the slot resolved statically (no longer read, #744)
        ctx.resolveRangeTraced(loc).map { case (sheet, range, static) =>
          acc :+ (sheet, range, criterion, static)
        }
    }

  val sum: FunctionSpec[BigDecimal] { type Args = List[NumericArg] } =
    variadicAggregateSpec("SUM")

  val count: FunctionSpec[BigDecimal] { type Args = List[NumericArg] } =
    variadicAggregateSpec("COUNT")

  val counta: FunctionSpec[BigDecimal] { type Args = List[NumericArg] } =
    variadicAggregateSpec("COUNTA")

  val countblank: FunctionSpec[BigDecimal] { type Args = List[NumericArg] } =
    variadicAggregateSpec("COUNTBLANK")

  val average: FunctionSpec[BigDecimal] { type Args = List[NumericArg] } =
    variadicAggregateSpec("AVERAGE")

  val min: FunctionSpec[BigDecimal] { type Args = List[NumericArg] } =
    variadicAggregateSpec("MIN")

  val max: FunctionSpec[BigDecimal] { type Args = List[NumericArg] } =
    variadicAggregateSpec("MAX")

  val median: FunctionSpec[BigDecimal] { type Args = List[NumericArg] } =
    variadicAggregateSpec("MEDIAN")

  val stdev: FunctionSpec[BigDecimal] { type Args = List[NumericArg] } =
    variadicAggregateSpec("STDEV")

  val stdevp: FunctionSpec[BigDecimal] { type Args = List[NumericArg] } =
    variadicAggregateSpec("STDEVP")

  val variance: FunctionSpec[BigDecimal] { type Args = List[NumericArg] } =
    variadicAggregateSpec("VAR")

  val variancep: FunctionSpec[BigDecimal] { type Args = List[NumericArg] } =
    variadicAggregateSpec("VARP")

  // ===== GH-120: statistical functions over a single range =====

  /**
   * Collect numeric values from one range (standard numeric mode), for LARGE/SMALL/RANK/etc. GH-344
   * item 6: carried error cells always propagate here — every order statistic returns the error
   * VALUE when its data contains one (Excel).
   */
  private def collectRangeNumerics(
    location: TExpr.RangeLocation,
    ctx: EvalContext,
    fnName: String
  ): Either[EvalError, Vector[BigDecimal]] =
    ctx.resolveRange(location).flatMap { case (targetSheet, range) =>
      val bounds = computeBounds(ctx, List((range, targetSheet)))
      val constrainedRange = constrainRange(range, bounds)
      constrainedRange.cells
        .foldLeft[Either[EvalError, Vector[BigDecimal]]](Right(Vector.empty)) {
          case (Left(err), _) => Left(err)
          case (Right(values), cellRef) =>
            resolveNumericPolicing(
              targetSheet,
              cellRef,
              ctx,
              fnName,
              propagateErrors = true
            ).map {
              case Some(n) => values :+ n
              case None => values
            }
        }
    }

  /** LARGE(range, k) — k-th largest value (1-based). */
  val large: FunctionSpec[BigDecimal] { type Args = RangeIntArgs } =
    FunctionSpec.simple[BigDecimal, RangeIntArgs](
      "LARGE",
      Arity.Exact(2),
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.all)
    ) { (args, ctx) =>
      val (loc, kExpr) = args
      for
        nums <- collectRangeNumerics(loc, ctx, "LARGE")
        k <- ctx.evalExpr(kExpr)
        result <-
          val desc = nums.sorted.reverse
          if k >= 1 && k <= desc.length then Right(desc(k - 1))
          // GH-344: Excel #NUM! (op-level classification)
          else Left(EvalError.ErrorValue(CellError.Num, Some(s"LARGE: k=$k out of range")))
      yield result
    }

  /** SMALL(range, k) — k-th smallest value (1-based). */
  val small: FunctionSpec[BigDecimal] { type Args = RangeIntArgs } =
    FunctionSpec.simple[BigDecimal, RangeIntArgs](
      "SMALL",
      Arity.Exact(2),
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.all)
    ) { (args, ctx) =>
      val (loc, kExpr) = args
      for
        nums <- collectRangeNumerics(loc, ctx, "SMALL")
        k <- ctx.evalExpr(kExpr)
        result <-
          val asc = nums.sorted
          if k >= 1 && k <= asc.length then Right(asc(k - 1))
          // GH-344: Excel #NUM! (op-level classification)
          else Left(EvalError.ErrorValue(CellError.Num, Some(s"SMALL: k=$k out of range")))
      yield result
    }

  /** RANK(number, ref, [order]) — rank of number in ref; order 0/omitted = descending. */
  val rank: FunctionSpec[BigDecimal] { type Args = RankArgs } =
    FunctionSpec.simple[BigDecimal, RankArgs](
      "RANK",
      Arity.Range(2, 3),
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.all)
    ) { (args, ctx) =>
      val (numExpr, loc, orderOpt) = args
      for
        num <- ctx.evalExpr(numExpr)
        nums <- collectRangeNumerics(loc, ctx, "RANK")
        order <- orderOpt match
          case Some(e) => ctx.evalExpr(e)
          case None => Right(0)
        result <-
          if !nums.contains(num) then
            // GH-344: Excel #N/A (op-level classification)
            Left(EvalError.ErrorValue(CellError.NA, Some(s"RANK: $num not found in range")))
          else if order == 0 then Right(BigDecimal(nums.count(_ > num) + 1))
          else Right(BigDecimal(nums.count(_ < num) + 1))
      yield result
    }

  /** Excel PERCENTILE.INC linear interpolation over a sorted-ascending vector; None if invalid. */
  private def percentileInc(sortedAsc: Vector[BigDecimal], p: BigDecimal): Option[BigDecimal] =
    if sortedAsc.isEmpty || p < 0 || p > 1 then None
    else
      val n = sortedAsc.length
      if n == 1 then Some(sortedAsc(0))
      else
        val rank = p * BigDecimal(n - 1)
        val lo = rank.toInt
        if lo >= n - 1 then Some(sortedAsc(n - 1))
        else
          val frac = rank - BigDecimal(lo)
          Some(sortedAsc(lo) + frac * (sortedAsc(lo + 1) - sortedAsc(lo)))

  /** PERCENTILE(range, p) — p in [0,1], inclusive linear interpolation. */
  val percentile: FunctionSpec[BigDecimal] { type Args = RangeNumArgs } =
    FunctionSpec.simple[BigDecimal, RangeNumArgs](
      "PERCENTILE",
      Arity.Exact(2),
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.all)
    ) { (args, ctx) =>
      val (loc, pExpr) = args
      for
        nums <- collectRangeNumerics(loc, ctx, "PERCENTILE")
        p <- ctx.evalExpr(pExpr)
        result <- percentileInc(nums.sorted, p) match
          case Some(v) => Right(v)
          case None =>
            // GH-344: Excel #NUM! (op-level classification)
            Left(
              EvalError.ErrorValue(CellError.Num, Some(s"PERCENTILE: invalid p=$p or empty range"))
            )
      yield result
    }

  /** QUARTILE(range, quart) — quart 0..4 maps to PERCENTILE p = quart/4. */
  val quartile: FunctionSpec[BigDecimal] { type Args = RangeIntArgs } =
    FunctionSpec.simple[BigDecimal, RangeIntArgs](
      "QUARTILE",
      Arity.Exact(2),
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.all)
    ) { (args, ctx) =>
      val (loc, qExpr) = args
      for
        nums <- collectRangeNumerics(loc, ctx, "QUARTILE")
        q <- ctx.evalExpr(qExpr)
        result <-
          if q < 0 || q > 4 then
            // GH-344: Excel #NUM! (op-level classification)
            Left(EvalError.ErrorValue(CellError.Num, Some(s"QUARTILE: quart=$q must be 0-4")))
          else
            percentileInc(nums.sorted, BigDecimal(q) / 4) match
              case Some(v) => Right(v)
              // GH-344: Excel #NUM! (op-level classification)
              case None => Left(EvalError.ErrorValue(CellError.Num, Some("QUARTILE: empty range")))
      yield result
    }

  val sumif: FunctionSpec[BigDecimal] { type Args = SumIfArgs } =
    FunctionSpec.simple[BigDecimal, SumIfArgs](
      "SUMIF",
      Arity.Range(2, 3),
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.all)
    ) { (args, ctx) =>
      val (rangeLocation, criteria, sumRangeLocationOpt) = args
      criteriaCall(ctx) { call =>
        evalValue(ctx, criteria).flatMap { criteriaValue =>
          import ctx.given
          val criterion = CriteriaMatcher.parse(criteriaValue)
          val effectiveLocation = sumRangeLocationOpt.getOrElse(rangeLocation)

          // GH-192: Resolve target sheets for cross-sheet support BEFORE constraining.
          // GH-394: resolution now also yields the ranges (Name locations have no static range),
          // so the dimension validation moved after it — same Excel semantics, resolved shapes.
          for
            resolvedCriteria <- ctx.resolveRangeTraced(rangeLocation)
            resolvedSum <- ctx.resolveRange(effectiveLocation)
            (criteriaSheet, criteriaRange0, criteriaStatic) = resolvedCriteria
            (sumSheet, sumRangeAsWritten) = resolvedSum
            // GH-631: Excel sizes sum_range to range from its upper-left cell — SUMIF(A1:A10,">0",C1)
            // sums C1:C10 — never a dimension error
            sumRange0 = CriteriaRangeResize.resize(sumRangeAsWritten, criteriaRange0)
            result <- {
              val bounds = computeBounds(
                ctx,
                List(
                  (criteriaRange0, criteriaSheet),
                  (sumRange0, sumSheet)
                )
              )
              // GH-192: Constrain a full-column/row CRITERIA range to the shared used bounds — the
              // cells walked. The PAIRING below uses the unconstrained origins: `constrainRange`
              // clips only whole columns/rows, so `SUMIF(A:A, ">0", C4)` on a sheet used from row 3
              // walks A3.. while C4:C1048576 keeps its origin, and offsetting from the clipped A3
              // paired A3 with C4 instead of C6 (a silent wrong sum).
              val criteriaRange = constrainRange(criteriaRange0, bounds)
              val tests = criteriaColumnOf(ctx, criteriaSheet, criteriaRange, criteriaStatic)

              // GH-192: Use iterator-based folding (no .toList) for memory efficiency; #767: only
              // the index's candidate rows when it has them
              visitedRefs(ctx, call, tests, criterion, criteriaRange)
                .foldLeft[Either[EvalError, BigDecimal]](Right(BigDecimal(0))) {
                  case (Left(err), _) => Left(err)
                  case (Right(acc), testRef) =>
                    // Evaluate test cell value (may be uncached formula)
                    tests
                      .atRef(testRef)
                      .flatMap { testValue =>
                        // GH-631: the summed cell sits at the same offset from sum_range's origin as
                        // testRef from range's origin; one past the grid edge contributes nothing
                        CriteriaRangeResize.pairedCell(testRef, criteriaRange0, sumRange0) match
                          case Some(sumRef) if matchCounted(call, testValue, criterion) =>
                            resolveNumericPolicing(
                              sumSheet,
                              sumRef,
                              ctx,
                              "SUMIF",
                              propagateErrors = true
                            ).map {
                              case Some(n) => acc + n
                              case None => acc
                            }
                          case _ => Right(acc)
                      }
                }
            }
          yield result
        }
      }
    }

  val countif: FunctionSpec[BigDecimal] { type Args = CountIfArgs } =
    FunctionSpec.simple[BigDecimal, CountIfArgs](
      "COUNTIF",
      Arity.two,
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.all)
    ) { (args, ctx) =>
      val (rangeLocation, criteria) = args
      criteriaCall(ctx) { call =>
        evalValue(ctx, criteria).flatMap { criteriaValue =>
          import ctx.given
          val criterion = CriteriaMatcher.parse(criteriaValue)
          // GH-192: Resolve target sheet for cross-sheet support
          ctx.resolveRangeTraced(rangeLocation).flatMap {
            case (criteriaSheet, criteriaRange0, static) =>
              // GH-192: Constrain full-column/row ranges to used area for performance
              val bounds = computeBounds(ctx, List((criteriaRange0, criteriaSheet)))
              val constrainedRange = constrainRange(criteriaRange0, bounds)
              val tests = criteriaColumnOf(ctx, criteriaSheet, constrainedRange, static)
              // GH-192: Use iterator-based folding (no .toList) for memory efficiency
              val trimmed =
                blankCriteriaCount(cellsTrimmed(criteriaRange0, constrainedRange), List(criterion))
              visitedRefs(ctx, call, tests, criterion, constrainedRange)
                .foldLeft[Either[EvalError, Int]](Right(0)) {
                  case (Left(err), _) => Left(err)
                  case (Right(count), ref) =>
                    tests.atRef(ref).map { testValue =>
                      if matchCounted(call, testValue, criterion) then count + 1 else count
                    }
                }
                .map(count => BigDecimal(count.toLong + trimmed))
          }
        }
      }
    }

  val sumifs: FunctionSpec[BigDecimal] { type Args = SumIfsArgs } =
    FunctionSpec.simple[BigDecimal, SumIfsArgs](
      "SUMIFS",
      Arity.AtLeast(3),
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.all)
    ) { (args, ctx) =>
      val (sumRangeLocation, conditions) = args
      criteriaCall(ctx) { call =>
        import ctx.given
        evalCriteriaValues(ctx, conditions)
          .flatMap { criteriaValues =>
            val parsedConditions = parseConditions(conditions, criteriaValues)

            // GH-192: Resolve sum range and all criteria ranges to their target sheets FIRST.
            // GH-394: resolution now also yields the ranges (Name locations have no static
            // range), so the dimension validation runs on the resolved shapes.
            for
              resolvedSum <- ctx.resolveRange(sumRangeLocation)
              (sumSheet, sumRange0) = resolvedSum
              resolved <- resolveConditions(parsedConditions, ctx)
              _ <- resolved
                .collectFirst {
                  case (_, range, _, _)
                      if range.width != sumRange0.width || range.height != sumRange0.height =>
                    // GH-631: Excel's #VALUE! — the *IFS family never resizes
                    EvalError.ErrorValue(
                      CellError.Value,
                      Some(
                        s"SUMIFS: all ranges must have same dimensions (sum_range is ${sumRange0.height}×${sumRange0.width}, criteria_range is ${range.height}×${range.width})"
                      )
                    )
                }
                .map(Left(_))
                .getOrElse(Right(()))
              result <- {
                val bounds = computeBounds(
                  ctx,
                  (sumRange0, sumSheet) ::
                    resolved.map { case (sheet, range, _, _) => (range, sheet) }
                )
                // GH-192: Constrain full-column/row ranges to shared bounds
                val constrainedSumRange = constrainRange(sumRange0, bounds)
                val constrainedConditions = resolved.map { case (sheet, range, criterion, static) =>
                  (sheet, constrainRange(range, bounds), criterion, static)
                }

                // GH-192: index tracking over the row-major cells; #767: each criteria range reads
                // through a column slice when the pass has one for it
                val criteriaCells = criteriaColumns(ctx, constrainedConditions)
                val n = constrainedSumRange.size

                candidateOffsets(ctx, call, criteriaCells, n)
                  .getOrElse(0 until n)
                  .foldLeft[Either[EvalError, BigDecimal]](Right(BigDecimal(0))) {
                    case (Left(err), _) => Left(err)
                    case (Right(acc), idx) =>
                      // Check all conditions
                      val matchResult =
                        criteriaCells.foldLeft[Either[EvalError, Boolean]](Right(true)) {
                          case (Left(err), _) => Left(err)
                          case (Right(false), _) => Right(false) // Short-circuit
                          case (Right(true), (column, criterion)) =>
                            column.at(idx).map { testValue =>
                              matchCounted(call, testValue, criterion)
                            }
                        }
                      matchResult.flatMap { allMatch =>
                        if allMatch then
                          resolveNumericPolicing(
                            sumSheet,
                            cellAt(constrainedSumRange, idx),
                            ctx,
                            "SUMIFS",
                            propagateErrors = true
                          )
                            .map {
                              case Some(n) => acc + n
                              case None => acc
                            }
                        else Right(acc)
                      }
                  }
              }
            yield result
          }
      }
    }

  /**
   * GH-76: Collect the numeric values from `valueRangeLocation` at positions where ALL criteria
   * match. Mirrors the SUMIFS resolve/constrain/iterate pipeline but accumulates the matched values
   * (rather than summing) so MAXIFS/MINIFS can reduce them. Empty result = no matches.
   */
  private def collectIfsValues(
    valueRangeLocation: TExpr.RangeLocation,
    conditions: RangeCriteriaList,
    fnName: String,
    ctx: EvalContext
  ): Either[EvalError, Vector[BigDecimal]] =
    criteriaCall(ctx) { call =>
      evalCriteriaValues(ctx, conditions).flatMap { criteriaValues =>
        import ctx.given
        val parsedConditions = parseConditions(conditions, criteriaValues)
        // GH-394: resolve first (Name locations have no static range), then validate dimensions
        // on the resolved shapes
        for
          resolvedValue <- ctx.resolveRange(valueRangeLocation)
          (valueSheet, valueRange0) = resolvedValue
          resolved <- resolveConditions(parsedConditions, ctx)
          _ <- resolved
            .collectFirst {
              case (_, range, _, _)
                  if range.width != valueRange0.width || range.height != valueRange0.height =>
                // GH-631: Excel's #VALUE! — the *IFS family never resizes
                EvalError.ErrorValue(
                  CellError.Value,
                  Some(
                    s"$fnName: all ranges must have same dimensions (value_range is ${valueRange0.height}×${valueRange0.width}, criteria_range is ${range.height}×${range.width})"
                  )
                )
            }
            .map(Left(_))
            .getOrElse(Right(()))
          result <- {
            val bounds = computeBounds(
              ctx,
              (valueRange0, valueSheet) ::
                resolved.map { case (sheet, range, _, _) => (range, sheet) }
            )
            val constrainedValueRange = constrainRange(valueRange0, bounds)
            val constrainedConditions = resolved.map { case (sheet, range, criterion, static) =>
              (sheet, constrainRange(range, bounds), criterion, static)
            }
            // #767: each criteria range reads through a column slice when the pass has one for it
            val criteriaCells = criteriaColumns(ctx, constrainedConditions)
            val n = constrainedValueRange.size
            candidateOffsets(ctx, call, criteriaCells, n)
              .getOrElse(0 until n)
              .foldLeft[Either[EvalError, Vector[BigDecimal]]](Right(Vector.empty)) {
                case (Left(err), _) => Left(err)
                case (Right(acc), idx) =>
                  val matchResult =
                    criteriaCells.foldLeft[Either[EvalError, Boolean]](Right(true)) {
                      case (Left(err), _) => Left(err)
                      case (Right(false), _) => Right(false)
                      case (Right(true), (column, criterion)) =>
                        column.at(idx).map(tv => matchCounted(call, tv, criterion))
                    }
                  matchResult.flatMap { allMatch =>
                    if allMatch then
                      resolveNumericPolicing(
                        valueSheet,
                        cellAt(constrainedValueRange, idx),
                        ctx,
                        fnName,
                        propagateErrors = true
                      )
                        .map {
                          case Some(n) => acc :+ n
                          case None => acc
                        }
                    else Right(acc)
                  }
              }
          }
        yield result
      }
    }

  /** MAXIFS(max_range, criteria_range1, criteria1, ...) — max over matching cells, 0 if none. */
  val maxifs: FunctionSpec[BigDecimal] { type Args = SumIfsArgs } =
    FunctionSpec.simple[BigDecimal, SumIfsArgs](
      "MAXIFS",
      Arity.AtLeast(3),
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.all)
    ) { (args, ctx) =>
      val (valueRange, conditions) = args
      collectIfsValues(valueRange, conditions, "MAXIFS", ctx).map { vs =>
        if vs.isEmpty then BigDecimal(0) else vs.max
      }
    }

  /** MINIFS(min_range, criteria_range1, criteria1, ...) — min over matching cells, 0 if none. */
  val minifs: FunctionSpec[BigDecimal] { type Args = SumIfsArgs } =
    FunctionSpec.simple[BigDecimal, SumIfsArgs](
      "MINIFS",
      Arity.AtLeast(3),
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.all)
    ) { (args, ctx) =>
      val (valueRange, conditions) = args
      collectIfsValues(valueRange, conditions, "MINIFS", ctx).map { vs =>
        if vs.isEmpty then BigDecimal(0) else vs.min
      }
    }

  val countifs: FunctionSpec[BigDecimal] { type Args = CountIfsArgs } =
    FunctionSpec.simple[BigDecimal, CountIfsArgs](
      "COUNTIFS",
      Arity.AtLeast(2),
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.all)
    ) { (conditions, ctx) =>
      criteriaCall(ctx) { call =>
        import ctx.given
        evalCriteriaValues(ctx, conditions)
          .flatMap { criteriaValues =>
            val parsedConditions = parseConditions(conditions, criteriaValues)

            parsedConditions match
              case Nil => Right(BigDecimal(0))
              case _ =>
                // GH-192: Resolve all criteria ranges to their target sheets FIRST.
                // GH-394: resolution now also yields the ranges (Name locations have no static
                // range), so the dimension validation runs on the resolved shapes.
                resolveConditions(parsedConditions, ctx)
                  .flatMap { resolved =>
                    val dimensionError = resolved.headOption.flatMap { case (_, firstRange, _, _) =>
                      resolved.collectFirst {
                        case (_, range, _, _)
                            if range.width != firstRange.width ||
                              range.height != firstRange.height =>
                          // GH-631: Excel's #VALUE! — the *IFS family never resizes
                          EvalError.ErrorValue(
                            CellError.Value,
                            Some(
                              s"COUNTIFS: all ranges must have same dimensions (first is ${firstRange.height}×${firstRange.width}, this is ${range.height}×${range.width})"
                            )
                          )
                      }
                    }
                    dimensionError match
                      case Some(err) => Left(err)
                      case None => Right(resolved)
                  }
                  .flatMap { resolved =>
                    val bounds = computeBounds(
                      ctx,
                      resolved.map { case (sheet, range, _, _) =>
                        (range, sheet)
                      }
                    )
                    // GH-192: Constrain full-column/row ranges to shared bounds
                    val constrainedConditions = resolved.map {
                      case (sheet, range, criterion, static) =>
                        (sheet, constrainRange(range, bounds), criterion, static)
                    }
                    // the ranges share one shape and one bound, so each trimmed position is blank
                    // in every range: it counts when every criterion matches a blank. Each range's
                    // own trimmed count is taken; should they ever disagree, no trimmed cell is
                    // counted. That fallback is defensive and unreachable today: the dimension check
                    // gives every range the same height and width, so they are all whole columns
                    // (rows) or none, and the shared bound trims each by the same count (the
                    // agreeing COUNTIFS tests in WholeColumnBlankTailSpec never reach it)
                    val trimmedCounts = resolved
                      .zip(constrainedConditions)
                      .map { case ((_, range, _, _), (_, constrained, _, _)) =>
                        cellsTrimmed(range, constrained)
                      }
                      .distinct
                    val trimmed = trimmedCounts match
                      case List(count) => blankCriteriaCount(count, resolved.map(_._3))
                      case _ => 0L

                    // GH-192: index tracking over the row-major cells; #767: each criteria range
                    // reads through a column slice when the pass has one for it
                    val criteriaCells = criteriaColumns(ctx, constrainedConditions)
                    val refCount = constrainedConditions.headOption.map(_._2.size).getOrElse(0)

                    candidateOffsets(ctx, call, criteriaCells, refCount)
                      .getOrElse(0 until refCount)
                      .foldLeft[Either[EvalError, Int]](Right(0)) {
                        case (Left(err), _) => Left(err)
                        case (Right(count), idx) =>
                          // Check all conditions
                          val matchResult =
                            criteriaCells.foldLeft[Either[EvalError, Boolean]](Right(true)) {
                              case (Left(err), _) => Left(err)
                              case (Right(false), _) => Right(false) // Short-circuit
                              case (Right(true), (column, criterion)) =>
                                column.at(idx).map { testValue =>
                                  matchCounted(call, testValue, criterion)
                                }
                            }
                          matchResult.map { allMatch =>
                            if allMatch then count + 1 else count
                          }
                      }
                      .map(count => BigDecimal(count.toLong + trimmed))
                  }
          }
      }
    }

  val averageif: FunctionSpec[BigDecimal] { type Args = AverageIfArgs } =
    FunctionSpec.simple[BigDecimal, AverageIfArgs](
      "AVERAGEIF",
      Arity.Range(2, 3),
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.all)
    ) { (args, ctx) =>
      val (rangeLocation, criteria, avgRangeLocationOpt) = args
      criteriaCall(ctx) { call =>
        evalValue(ctx, criteria).flatMap { criteriaValue =>
          import ctx.given
          val criterion = CriteriaMatcher.parse(criteriaValue)
          val effectiveLocation = avgRangeLocationOpt.getOrElse(rangeLocation)

          // GH-192: Resolve target sheets for cross-sheet support BEFORE constraining.
          // GH-394: resolution now also yields the ranges (Name locations have no static range),
          // so the dimension validation moved after it — same Excel semantics, resolved shapes.
          for
            resolvedCriteria <- ctx.resolveRangeTraced(rangeLocation)
            resolvedAvg <- ctx.resolveRange(effectiveLocation)
            (criteriaSheet, criteriaRange0, criteriaStatic) = resolvedCriteria
            (avgSheet, avgRangeAsWritten) = resolvedAvg
            // GH-631: Excel sizes average_range to range from its upper-left cell, like SUMIF
            avgRange0 = CriteriaRangeResize.resize(avgRangeAsWritten, criteriaRange0)
            result <- {
              val bounds = computeBounds(
                ctx,
                List(
                  (criteriaRange0, criteriaSheet),
                  (avgRange0, avgSheet)
                )
              )
              // GH-192: the walked CRITERIA range is constrained; the pairing uses the unconstrained
              // origins (see SUMIF above)
              val criteriaRange = constrainRange(criteriaRange0, bounds)
              val tests = criteriaColumnOf(ctx, criteriaSheet, criteriaRange, criteriaStatic)

              // GH-192: Use iterator-based folding (no .toList) for memory efficiency; #767: only
              // the index's candidate rows when it has them
              visitedRefs(ctx, call, tests, criterion, criteriaRange)
                .foldLeft[Either[EvalError, (BigDecimal, Int)]](Right((BigDecimal(0), 0))) {
                  case (Left(err), _) => Left(err)
                  case (Right((accSum, accCount)), testRef) =>
                    // Evaluate test cell value (may be uncached formula)
                    tests
                      .atRef(testRef)
                      .flatMap { testValue =>
                        CriteriaRangeResize.pairedCell(testRef, criteriaRange0, avgRange0) match
                          case Some(avgRef) if matchCounted(call, testValue, criterion) =>
                            resolveNumericPolicing(
                              avgSheet,
                              avgRef,
                              ctx,
                              "AVERAGEIF",
                              propagateErrors = true
                            ).map {
                              case Some(n) => (accSum + n, accCount + 1)
                              case None => (accSum, accCount)
                            }
                          case _ => Right((accSum, accCount))
                      }
                }
                .flatMap { case (sum, count) =>
                  if count == 0 then
                    Left(EvalError.DivByZero("AVERAGEIF sum", "0 (no matching numeric cells)"))
                  else Right(sum / count)
                }
            }
          yield result
        }
      }
    }

  val averageifs: FunctionSpec[BigDecimal] { type Args = AverageIfsArgs } =
    FunctionSpec.simple[BigDecimal, AverageIfsArgs](
      "AVERAGEIFS",
      Arity.AtLeast(3),
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.all)
    ) { (args, ctx) =>
      val (avgRangeLocation, conditions) = args
      criteriaCall(ctx) { call =>
        import ctx.given
        evalCriteriaValues(ctx, conditions)
          .flatMap { criteriaValues =>
            val parsedConditions = parseConditions(conditions, criteriaValues)

            // GH-192: Resolve average range and all criteria ranges to their target sheets FIRST.
            // GH-394: resolution now also yields the ranges (Name locations have no static
            // range), so the dimension validation runs on the resolved shapes.
            for
              resolvedAvg <- ctx.resolveRange(avgRangeLocation)
              (avgSheet, avgRange0) = resolvedAvg
              resolved <- resolveConditions(parsedConditions, ctx)
              _ <- resolved
                .collectFirst {
                  case (_, range, _, _)
                      if range.width != avgRange0.width || range.height != avgRange0.height =>
                    // GH-631: Excel's #VALUE! — the *IFS family never resizes
                    EvalError.ErrorValue(
                      CellError.Value,
                      Some(
                        s"AVERAGEIFS: all ranges must have same dimensions (average_range is ${avgRange0.height}×${avgRange0.width}, criteria_range is ${range.height}×${range.width})"
                      )
                    )
                }
                .map(Left(_))
                .getOrElse(Right(()))
              result <- {
                val bounds = computeBounds(
                  ctx,
                  (avgRange0, avgSheet) ::
                    resolved.map { case (sheet, range, _, _) => (range, sheet) }
                )
                // GH-192: Constrain full-column/row ranges to shared bounds
                val constrainedAvgRange = constrainRange(avgRange0, bounds)
                val constrainedConditions = resolved.map { case (sheet, range, criterion, static) =>
                  (sheet, constrainRange(range, bounds), criterion, static)
                }

                // GH-192: index tracking over the row-major cells; #767: each criteria range reads
                // through a column slice when the pass has one for it
                val criteriaCells = criteriaColumns(ctx, constrainedConditions)

                val n = constrainedAvgRange.size
                candidateOffsets(ctx, call, criteriaCells, n)
                  .getOrElse(0 until n)
                  .foldLeft[Either[EvalError, (BigDecimal, Int)]](Right((BigDecimal(0), 0))) {
                    case (Left(err), _) => Left(err)
                    case (Right((accSum, accCount)), idx) =>
                      // Check all conditions
                      val matchResult =
                        criteriaCells.foldLeft[Either[EvalError, Boolean]](Right(true)) {
                          case (Left(err), _) => Left(err)
                          case (Right(false), _) => Right(false) // Short-circuit
                          case (Right(true), (column, criterion)) =>
                            column.at(idx).map { testValue =>
                              matchCounted(call, testValue, criterion)
                            }
                        }
                      matchResult.flatMap { allMatch =>
                        if allMatch then
                          resolveNumericPolicing(
                            avgSheet,
                            cellAt(constrainedAvgRange, idx),
                            ctx,
                            "AVERAGEIFS",
                            propagateErrors = true
                          )
                            .map {
                              case Some(n) => (accSum + n, accCount + 1)
                              case None => (accSum, accCount)
                            }
                        else Right((accSum, accCount))
                      }
                  }
                  .flatMap { case (sum, count) =>
                    if count == 0 then
                      Left(
                        EvalError.DivByZero("AVERAGEIFS sum", "0 (no matching numeric cells)")
                      )
                    else Right(sum / count)
                  }
              }
            yield result
          }
      }
    }

  /**
   * GH-197: Resolved array for SUMPRODUCT.
   *
   * Represents a resolved argument as either:
   *   - A range with its sheet reference for cell-by-cell access
   *   - A pre-computed numeric matrix from an evaluated expression
   */
  private sealed trait ResolvedArray:
    def rows: Int
    def cols: Int
    def valueAt(row: Int, col: Int, ctx: EvalContext): Either[EvalError, BigDecimal]

  private final case class RangeArray(
    sheet: com.tjclp.xl.sheets.Sheet,
    range: CellRange
  ) extends ResolvedArray:
    def rows: Int = range.height
    def cols: Int = range.width
    def valueAt(row: Int, col: Int, ctx: EvalContext): Either[EvalError, BigDecimal] =
      val ref = ARef.from0(range.colStart.index0 + col, range.rowStart.index0 + row)
      coerceToNumericWithEval(sheet, ref, ctx)

  private final case class MatrixArray(matrix: Vector[Vector[BigDecimal]]) extends ResolvedArray:
    def rows: Int = matrix.length
    def cols: Int = matrix.headOption.map(_.length).getOrElse(0)
    def valueAt(row: Int, col: Int, ctx: EvalContext): Either[EvalError, BigDecimal] =
      if row < 0 || row >= rows || col < 0 || col >= cols then
        Left(
          EvalError.EvalFailed(
            s"SUMPRODUCT: index out of bounds ($row, $col) for ${rows}x$cols matrix",
            None
          )
        )
      else Right(matrix(row)(col))

  /**
   * #750: an evaluated array holding a box of cells and a fill elsewhere (a whole-axis array): read
   * through the array.
   */
  private final case class SparseArray(array: ArrayResult) extends ResolvedArray:
    def rows: Int = array.rows
    def cols: Int = array.cols
    def valueAt(row: Int, col: Int, ctx: EvalContext): Either[EvalError, BigDecimal] =
      import ctx.given
      Right(coerceToNumeric(array(row, col)))

  /** #735: dense geometry and original error scans, without retaining a numeric matrix. */
  private final case class LazyDenseArray(array: ArrayResult) extends ResolvedArray:
    def rows: Int = array.rows
    def cols: Int = array.cols
    def valueAt(row: Int, col: Int, ctx: EvalContext): Either[EvalError, BigDecimal] =
      import ctx.given
      Right(coerceToNumeric(array(row, col)))

  /**
   * GH-197: an evaluated SUMPRODUCT argument as a numeric matrix: an array with boolean coercion, a
   * scalar as 1x1. GH-337: a carried error element fails loudly naming the code — coercing it to 0
   * would produce a wrong sum for the issue-cited =SUMPRODUCT((A1:A3<5)*1) case.
   */
  private def sumProductArray(value: Any)(using DateSystem): Either[EvalError, ResolvedArray] =
    value match
      case ar: ArrayResult =>
        ar.tally.map(_._1).collectFirst(Function.unlift(ArrayArithmetic.carriedError)) match
          case Some(err) => Left(propagatedElementError("SUMPRODUCT", err))
          case None if ar.hasLazyDenseBox => Right(LazyDenseArray(ar))
          case None if !ar.isDense => Right(SparseArray(ar))
          case None =>
            Right(
              MatrixArray(
                (0 until ar.rows).map { row =>
                  (0 until ar.cols).map(col => coerceToNumeric(ar(row, col))).toVector
                }.toVector
              )
            )
      case bd: BigDecimal => Right(MatrixArray(Vector(Vector(bd))))
      case b: Boolean =>
        Right(MatrixArray(Vector(Vector(if b then BigDecimal(1) else BigDecimal(0)))))
      case cv: CellValue =>
        ArrayArithmetic.carriedError(cv) match
          case Some(err) => Left(propagatedElementError("SUMPRODUCT", err))
          case None => Right(MatrixArray(Vector(Vector(coerceToNumeric(cv)))))
      case other =>
        Left(EvalError.TypeMismatch("SUMPRODUCT", "array or number", other.toString))

  /**
   * GH-711: whether a defined name, referenced from the formula's sheet, reaches a call that draws
   * a random number ([[SumProductTail.draws]]); a chain too deep to resolve counts as one. Built on
   * first use, so a SUMPRODUCT without a name reference never walks the name table.
   */
  private def drawsViaName(ctx: EvalContext): (Option[SheetName], String) => Boolean =
    def build(wb: com.tjclp.xl.workbooks.Workbook) =
      WorkbookAudit.namesReaching(wb, WorkbookAudit.callsWhere(_, _, SumProductTail.draws))
    // a recalculation generation builds the verdicts once for every formula; a lone evaluation
    // builds them for its own use
    lazy val reach =
      ctx.workbook.map(wb => ctx.aggregateMemo.fold(build(wb))(_.namesReachingDraw(wb, build)))
    (qualifier, name) =>
      reach.exists(r => r(ctx.sheet.name, qualifier, name) != NameWalk.Reach.Absent)

  /**
   * The sum over a `rows` × `cols` shape of the arguments' element-wise products. #750: when an
   * argument is a [[SparseArray]], a raw range argument is read through its populated box too
   * ([[sparseRanges]]), so a whole-axis range beside a whole-axis expression is never walked
   * position by position. When every argument is then sparse, only the cells inside some argument's
   * box are walked, a cost bounded by the boxes' total area whatever their placement (two one-cell
   * boxes in opposite corners of `A:XFD` walk two cells): the boxes' edges cut the shape into a
   * grid of tiles, each wholly inside or wholly outside every box, and a tile outside all of them
   * adds its cells' product of the fills in closed form ([[fillProducts]]).
   */
  private def sumOfProducts(
    arrays: List[ResolvedArray],
    rows: Int,
    cols: Int,
    ctx: EvalContext
  ): Either[EvalError, BigDecimal] =
    sparseRanges(arrays, ctx).flatMap { resolved =>
      import ctx.given
      val sparse = resolved.collect { case s: SparseArray => s }
      if resolved.isEmpty || sparse.size < resolved.size then
        sumOverBox(resolved, 0, rows, 0, cols, ctx)
      else
        val boxes = sparse.collect {
          case s if s.array.boxRows > 0 && s.array.boxCols > 0 =>
            (
              s.array.boxTop,
              s.array.boxTop + s.array.boxRows,
              s.array.boxLeft,
              s.array.boxLeft + s.array.boxCols
            )
        }
        val rowCuts = (boxes.flatMap(b => List(b._1, b._2)) ++ List(0, rows)).distinct.sorted
        val colCuts = (boxes.flatMap(b => List(b._3, b._4)) ++ List(0, cols)).distinct.sorted
        val rowBands = rowCuts.zip(rowCuts.drop(1))
        val colBands = colCuts.zip(colCuts.drop(1))
        val outside = fillProducts(sparse.map(_.array.fill), rows, cols, rowBands, colBands)
        val tiles = for
          (rb, ri) <- rowBands.zipWithIndex
          (cb, ci) <- colBands.zipWithIndex
        yield (rb, cb, ri, ci)
        tiles.foldLeft[Either[EvalError, BigDecimal]](Right(BigDecimal(0))) {
          case (Left(err), _) => Left(err)
          case (Right(acc), ((top, bottom), (left, right), ri, ci)) =>
            // the cuts include every box edge, so a tile is inside a box iff its corner is
            val inBox = boxes.exists((t, b, l, r) => top >= t && top < b && left >= l && left < r)
            if inBox then sumOverBox(resolved, top, bottom, left, right, ctx).map(acc + _)
            else Right(acc + outside(ri, ci))
        }
    }

  /**
   * #750: beside a [[SparseArray]], each raw range argument read the way array mode reads a range
   * ([[readRangeArray]]) when array mode would read it through its populated box
   * ([[ArrayArithmetic.readsPositionally]] says no: it has more positions than its sheet has cells,
   * or most of it lies past the sheet's extent), so it becomes a [[SparseArray]] too. A range array
   * mode reads position by position is kept (the shape, shared by every argument, then bounds the
   * walk by the sheet), and so is every argument when none is sparse: each range is already bounded
   * to the used area, and the walk is the one it has always been.
   */
  private def sparseRanges(
    arrays: List[ResolvedArray],
    ctx: EvalContext
  ): Either[EvalError, List[ResolvedArray]] =
    import ctx.given
    if !arrays.exists { case _: SparseArray => true; case _ => false } then Right(arrays)
    else
      arrays.foldLeft[Either[EvalError, List[ResolvedArray]]](Right(List.empty)) {
        case (Left(err), _) => Left(err)
        case (Right(acc), RangeArray(sheet, range))
            if !ArrayArithmetic.readsPositionally(range, sheet) =>
          readRangeArray(range, sheet, ctx).flatMap(sumProductArray).map(acc :+ _)
        case (Right(acc), other) => Right(acc :+ other)
      }

  /**
   * #750: for each tile of the grid cut by `rowBands` × `colBands` that lies outside every box, the
   * sum over its cells of the product of the arrays' fills. Each fill is one value, or one per row
   * or per column, so a cell's product is `K · R(row) · C(col)` (the constant fills' product, the
   * row fills' product in its row, the column fills' in its column), and a tile's sum is `K ·
   * ΣR[band] · ΣC[band]`. Every cell of such a tile is outside every box, so each fill entry read
   * there is a real one (an entry is Empty only where its row or column has no cell outside its
   * box). The band sums cost one pass over each axis.
   */
  private def fillProducts(
    fills: List[ArrayResult.Fill],
    rows: Int,
    cols: Int,
    rowBands: List[(Int, Int)],
    colBands: List[(Int, Int)]
  )(using DateSystem): (Int, Int) => BigDecimal =
    // the product of the fills along one axis, entry by entry; None when no fill varies along it
    def axisProducts(
      of: PartialFunction[ArrayResult.Fill, scala.collection.immutable.IndexedSeq[CellValue]]
    ) =
      val varying = fills.collect(of)
      if varying.isEmpty then None
      else
        Some((i: Int) =>
          varying.foldLeft(BigDecimal(1))((acc, vs) =>
            acc * coerceToNumeric(vs.lift(i).getOrElse(CellValue.Empty))
          )
        )
    def bandSums(products: Option[Int => BigDecimal], bands: List[(Int, Int)])(using DateSystem) =
      bands.map { (from, until) =>
        products match
          case None => BigDecimal(math.max(until - from, 0))
          case Some(ps) => (from until until).foldLeft(BigDecimal(0))(_ + ps(_))
      }.toVector
    val constant = fills.foldLeft(BigDecimal(1)) {
      case (acc, ArrayResult.Fill.Const(v)) => acc * coerceToNumeric(v)
      case (acc, _) => acc
    }
    val rowSums = bandSums(axisProducts({ case ArrayResult.Fill.ByRow(vs) => vs }), rowBands)
    val colSums = bandSums(axisProducts({ case ArrayResult.Fill.ByCol(vs) => vs }), colBands)
    (ri, ci) => constant * rowSums(ri) * colSums(ci)

  /**
   * The sum of the arguments' element-wise products over rows `[top, bottom)` × `[left, right)`.
   */
  private def sumOverBox(
    arrays: List[ResolvedArray],
    top: Int,
    bottom: Int,
    left: Int,
    right: Int,
    ctx: EvalContext
  )(using DateSystem): Either[EvalError, BigDecimal] =
    (top until bottom).foldLeft[Either[EvalError, BigDecimal]](Right(BigDecimal(0))) {
      case (Left(err), _) => Left(err)
      case (Right(acc), row) =>
        (left until right).foldLeft[Either[EvalError, BigDecimal]](Right(acc)) {
          case (Left(err), _) => Left(err)
          case (Right(rowAcc), col) =>
            arrays
              .foldLeft[Either[EvalError, BigDecimal]](Right(BigDecimal(1))) {
                case (Left(err), _) => Left(err)
                case (Right(product), arr) => arr.valueAt(row, col, ctx).map(v => product * v)
              }
              .map(product => rowAcc + product)
        }
    }

  /** GH-746: the functions whose reference SUMPRODUCT's shared bound cannot see or bound. */
  private val OpaqueReferenceFunctions = Set("OFFSET", "INDIRECT")

  val sumproduct: FunctionSpec[BigDecimal] { type Args = SumProductArgs } =
    FunctionSpec.simple[BigDecimal, SumProductArgs](
      "SUMPRODUCT",
      Arity.atLeastOne,
      flags = FunctionFlags(returnsNumeric = true, arrayArguments = ArrayArguments.All)
    ) { (args, ctx) =>
      import ctx.given
      import com.tjclp.xl.formula.ast.TExpr

      args match
        case Nil => Right(BigDecimal(0))
        case _ =>
          // GH-197: First collect ALL ranges from both locations and expressions for bounds calc
          val allRangesWithSheets: Either[EvalError, List[(CellRange, com.tjclp.xl.sheets.Sheet)]] =
            args.foldLeft[Either[EvalError, List[(CellRange, com.tjclp.xl.sheets.Sheet)]]](
              Right(List.empty)
            ) {
              case (Left(err), _) => Left(err)
              case (Right(acc), Left(loc)) =>
                // Range location argument
                ctx.resolveRange(loc).map { case (sheet, range) =>
                  acc :+ (range, sheet)
                }
              case (Right(acc), Right(expr)) =>
                // Expression argument - collect ranges from AST. #755: a computed reference whose
                // range is known before evaluation counts as that range, not as the range it is
                // computed from (A2:INDEX(A:A,1048576) as A2:A1048576, not A:A), so the bound and
                // the blank tail see the rows it reads
                val exprRanges = TExpr.collectRanges(SumProductTail.writtenReferences(expr))
                exprRanges
                  .foldLeft[Either[EvalError, List[(CellRange, com.tjclp.xl.sheets.Sheet)]]](
                    Right(acc)
                  ) {
                    case (Left(err), _) => Left(err)
                    case (Right(innerAcc), (sheetOpt, range)) =>
                      sheetOpt match
                        case Some(sheetName) =>
                          // Cross-sheet range - resolve sheet
                          ctx.workbook match
                            case Some(wb) =>
                              wb(sheetName) match
                                case Right(targetSheet) => Right(innerAcc :+ (range, targetSheet))
                                case Left(_) =>
                                  Left(
                                    EvalError.EvalFailed(
                                      s"Sheet '$sheetName' not found",
                                      Some("SUMPRODUCT")
                                    )
                                  )
                            case None =>
                              Left(
                                EvalError.EvalFailed(
                                  "Cross-sheet reference requires workbook context",
                                  Some("SUMPRODUCT")
                                )
                              )
                        case None =>
                          // Local range - use current sheet
                          Right(innerAcc :+ (range, ctx.sheet))
                  }
            }

          allRangesWithSheets.flatMap { rangesWithSheets =>
            // GH-192/197: Compute shared bounds across ALL ranges (locations + expressions)
            def sharedBounds(edges: Boolean)(using DateSystem): SharedBounds =
              if rangesWithSheets.nonEmpty then computeBounds(ctx, rangesWithSheets, edges)
              else SharedBounds(None, None, edges)
            val bounds = sharedBounds(edges = true)

            // GH-746: whether the bound trimmed a range that reaches the edge from below row 1
            // (column A). Those ranges read every row before GH-746, so where the blank tail
            // cannot be added back for them, the sum is taken the way it was then (below)
            val edgeTrimmed = rangesWithSheets.exists { (r, _) =>
              !r.isFullColumn && !r.isFullRow &&
              RangeEdges.reachesEdge(r) &&
              constrainRange(r, bounds).cellCount < r.cellCount
            }

            // the trimmed sum under `bounds` (computed with `edges = false`: the bound before
            // GH-746), with the blank tail when it can be added (None when rows were dropped but the
            // tail could not be read). A failure says whether it is this call's own dimension check
            // (true): the arguments came back at different shapes, which an error from inside an
            // argument (a nested SUMPRODUCT's included) never is
            def sumUnder(
              bounds: SharedBounds
            )(using DateSystem): Either[(EvalError, Boolean), (BigDecimal, Option[BigDecimal])] =
              val edges = bounds.edges

              // A computed reference takes the shared extent only for axes represented in the
              // static inputs. No discovered whole axis is different from an empty used extent:
              // INDEX(namedColumn,0) still materializes by its own reference rules. The extent is
              // sheet-agnostic on purpose: computeBounds unions the used ranges of every sheet the
              // operands name, and every operand takes that one extent, so a computed reference on
              // any sheet (ROW(INDEX(Other!A:A,0))) lines up with A:A here; its sheet is not needed.
              // GH-746: "whole axis" is any range that reaches the sheet's last row (column), as for
              // the static ranges in computeBounds
              val boundsColumns =
                rangesWithSheets.exists(r => SumProductTail.trimsRows(r._1, edges))
              val boundsRows =
                rangesWithSheets.exists(r => SumProductTail.trimsColumns(r._1, edges))
              def constrainComputedRange(range: CellRange)(using DateSystem): CellRange =
                if (SumProductTail.trimsRows(range, edges) && boundsColumns) ||
                  (SumProductTail.trimsColumns(range, edges) && boundsRows)
                then constrainRange(range, bounds)
                else range

              // Helper to constrain ranges in expressions
              def constrainExprRanges(expr: TExpr[Any])(using DateSystem): TExpr[Any] =
                TExpr.transformRanges(
                  expr,
                  { (sheetOpt, range) =>
                    constrainRange(range, bounds)
                  }
                )

              // GH-197: Resolve each argument to a ResolvedArray with bounded ranges
              val resolvedResult: Either[EvalError, List[ResolvedArray]] =
                args.foldLeft[Either[EvalError, List[ResolvedArray]]](Right(List.empty)) {
                  case (Left(err), _) => Left(err)
                  case (Right(acc), Left(loc)) =>
                    // Range location - resolve to sheet and constrain
                    ctx.resolveRange(loc).map { case (sheet, range) =>
                      acc :+ RangeArray(sheet, constrainRange(range, bounds))
                    }
                  case (Right(acc), Right(expr)) =>
                    // GH-197: Expression - constrain ranges, then evaluate with array support
                    val boundedExpr = constrainExprRanges(expr)
                    ctx.evalBoundedArrayExpr(boundedExpr, constrainComputedRange).flatMap { value =>
                      sumProductArray(value).map(acc :+ _)
                    }
                }

              // GH-711/GH-192: the rows (or columns) the shared bound trimmed off are blank in every
              // argument, so each adds one same product: the arguments read over one blank row.
              // Excel sums every one (SUMPRODUCT(--(A:A="")) counts each blank row, an IF condition
              // over A:A tests each), so the trimmed sum gains count × that product. Only when every
              // argument spans the trimmed axis and reads one row there at the trimmed width; any
              // other shape (a bounded range, a shape-sensitive ROW(A:A)) keeps the trimmed sum.
              def blankTailSum(rows: Int, cols: Int)(using
                DateSystem
              ): Either[EvalError, Option[BigDecimal]] =
                SumProductTail.sum[ResolvedArray](
                  rangesWithSheets.map(_._1),
                  (bounds.rows, bounds.cols),
                  args,
                  rows,
                  cols,
                  ctx.resolveRange(_),
                  drawsViaName(ctx),
                  line => ctx.evalArrayExpr(line).flatMap(sumProductArray),
                  RangeArray(_, _),
                  arr => (arr.rows, arr.cols),
                  sumOfProducts(_, _, _, ctx),
                  edges,
                  ctx.bindings
                )

              resolvedResult.left.map((_, false)).flatMap { resolved =>
                resolved match
                  case Nil => Right((BigDecimal(0), Some(BigDecimal(0))))
                  case first :: rest =>
                    // Validate dimensions match
                    // GH-344 4b: SUMPRODUCT keeps exact-dimension enforcement — Excel raises
                    // #VALUE! here, never the broadcast #N/A padding
                    val dimensionError = rest.collectFirst {
                      case arr if arr.rows != first.rows || arr.cols != first.cols =>
                        EvalError.ErrorValue(
                          CellError.Value,
                          Some(
                            s"SUMPRODUCT: all arrays must have same dimensions (first is ${first.rows}×${first.cols}, got ${arr.rows}×${arr.cols})"
                          )
                        )
                    }

                    dimensionError match
                      case Some(err) => Left((err, true))
                      case None =>
                        // Compute final dimensions
                        val finalRows = resolved.headOption.map(_.rows).getOrElse(0)
                        val finalCols = resolved.headOption.map(_.cols).getOrElse(0)
                        sumOfProducts(resolved, finalRows, finalCols, ctx)
                          .flatMap { sum =>
                            blankTailSum(finalRows, finalCols).map(tail => (sum, tail))
                          }
                          .left
                          .map((_, false))
              }

            // GH-746: an edge range the bound trimmed whose blank tail cannot be added (ROW over
            // it, a whole column in a range slot beside it) would lose its blank rows' products, so
            // the sum is taken as before GH-746, every row of it read. Only where that fails by
            // misaligning (`misaligned`: the failure GH-746 fixes, INDEX over the same rows bounded
            // while the written range is not) does the trimmed sum stand, the same limit whole
            // columns have; any other error is Excel's for those rows (`1/A2:A1048576` over a
            // blank is #DIV/0!) and stands. An error under the new bound stands too: it keeps
            // every range's start, so a shape mismatch there is Excel's
            // (`SUMPRODUCT(A:A*INDEX(B2:B1048576,0))` is #N/A however the data lies). This
            // evaluates SUMPRODUCT twice where the tail is not read; a tail plan that reads those
            // shapes (#755) would make the second pass rare.
            def total(
              result: Either[(EvalError, Boolean), (BigDecimal, Option[BigDecimal])]
            )(using DateSystem): Either[EvalError, BigDecimal] =
              result.left.map(_._1).map((sum, tail) => sum + tail.getOrElse(BigDecimal(0)))

            // GH-746: an argument that draws a random number (RAND, RANDBETWEEN, directly or
            // through a name) gets no blank tail and would be evaluated twice below, so it is
            // summed as before GH-746, once, every row read
            lazy val draws = args.exists {
              case Right(expr) =>
                WorkbookAudit.callsWhere(expr, drawsViaName(ctx), SumProductTail.draws)
              case Left(_) => false
            }

            // GH-746: the full read misaligns only where an argument computes a reference over a
            // range that reaches the edge (INDEX(B2:B1048576,0), B5:INDEX(B:B,…), XLOOKUP, OFFSET):
            // that reference stops at the used rows while the written ranges beside it do not. Its
            // failure is then SUMPRODUCT's dimension #VALUE!, or the #N/A that pads the shorter side
            // of an operator. Any other error, or an #N/A without such a reference (a lookup range,
            // `MATCH(A2:A1048576,C:C,0)` over a blank), is Excel's for those rows
            lazy val computesEdgeReference = args.exists {
              case Right(expr) =>
                WorkbookAudit.hasCallWhere(
                  expr,
                  (_, _) => false,
                  call =>
                    call.spec match
                      // its own arguments only: a nested call is visited on its own by the walk
                      case _: FunctionSpec.Referencing[?, ?] =>
                        call.spec.argSpec.toValues(call.args).exists {
                          case ArgValue.Range(TExpr.RangeLocation.Local(r, _)) =>
                            RangeEdges.reachesEdge(r)
                          case ArgValue.Range(TExpr.RangeLocation.CrossSheet(_, r, _)) =>
                            RangeEdges.reachesEdge(r)
                          case ArgValue.Expr(TExpr.RangeRef(r, _)) => RangeEdges.reachesEdge(r)
                          case ArgValue.Expr(TExpr.SheetRange(_, r, _)) => RangeEdges.reachesEdge(r)
                          case _ => false
                        }
                      case _ => false
                )
              case Left(_) => false
            }
            def misaligned(err: EvalError, ownDimensionCheck: Boolean)(using DateSystem): Boolean =
              ownDimensionCheck || (err match
                case EvalError.ErrorValue(CellError.NA, _) => computesEdgeReference
                case _ => false)

            // GH-746: the shared bound reaches an edge range only as a value the arguments read
            // (an expression position, trimmed with the written ranges) or as the reference
            // INDEX, XLOOKUP or `:` computes (bounded through `constrainComputedRange`). In any
            // other function's range slot it keeps every row while the trimmed ranges beside it do
            // not, even when the same range is also read as a value: FILTER(B2:B1048576,…) or SORT
            // returns all of it, and OFFSET, INDIRECT or a defined name builds a range the bound
            // never sees. Such a SUMPRODUCT is summed as before GH-746, every row read, which also
            // keeps a lookup range's genuine error (MATCH(…,C:C,0))
            lazy val unboundedRead = args.exists {
              case Right(expr) =>
                WorkbookAudit.hasCallWhere(
                  expr,
                  (_, _) => true,
                  call =>
                    val opaque = OpaqueReferenceFunctions.contains(call.spec.name.toUpperCase)
                    val bounded = call.spec match
                      case _: FunctionSpec.Referencing[?, ?] => !opaque
                      case _ => false
                    opaque || (!bounded && call.spec.argSpec.toValues(call.args).exists {
                      case ArgValue.Range(TExpr.RangeLocation.Local(r, _)) =>
                        RangeEdges.reachesEdge(r)
                      case ArgValue.Range(TExpr.RangeLocation.CrossSheet(_, r, _)) =>
                        RangeEdges.reachesEdge(r)
                      case ArgValue.Range(_) => true
                      case _ => false
                    })
                )
              case Left(TExpr.RangeLocation.Local(_, _)) |
                  Left(TExpr.RangeLocation.CrossSheet(_, _, _)) =>
                false
              case Left(_) => true
            }

            // Run after sheet resolution so an unknown sheet remains an error.
            SumProductTail.wholePositionSum(args) match
              case Some(sum) => Right(sum)
              case None if edgeTrimmed && (draws || unboundedRead) =>
                total(sumUnder(sharedBounds(edges = false)))
              case None =>
                sumUnder(bounds) match
                  case Right((sum, Some(tail))) => Right(sum + tail)
                  case Right((sum, None)) if edgeTrimmed =>
                    sumUnder(sharedBounds(edges = false)) match
                      case Left((err, own)) if misaligned(err, own) => Right(sum)
                      case whole => total(whole)
                  case other => total(other)
          }
    }
