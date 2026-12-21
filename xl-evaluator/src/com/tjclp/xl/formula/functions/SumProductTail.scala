package com.tjclp.xl.formula.functions

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row, SheetName}
import com.tjclp.xl.formula.ast.{BinarySpine, TExpr}
import com.tjclp.xl.formula.eval.{ArrayResult, EvalError, RangeOperand, WorkbookAudit}
import com.tjclp.xl.sheets.Sheet

/**
 * GH-711/GH-192: the blank tail of SUMPRODUCT over whole columns (or whole rows). The shared bound
 * keeps only the rows inside every involved sheet's used range; every row it drops lies outside all
 * of them, so it is blank in every argument and adds the same product. SUMPRODUCT reads the
 * arguments once over one such row ([[Tail.line]]) and adds `count` × that product to the trimmed
 * sum, so `SUMPRODUCT(--(A:A=""))` counts every blank row, as Excel does.
 *
 * GH-746: the same holds for a range that reaches the sheet's last row (column) but starts below
 * row 1 (column A): `A2:A1048576` keeps its start and loses the blank rows below the shared end.
 */
private[formula] object SumProductTail:

  /**
   * Whether the shared bound trims `range` along rows: any range reaching the last row, or with
   * `edges = false` only a whole column (the rule before GH-746, which SUMPRODUCT falls back to).
   */
  def trimsRows(range: CellRange, edges: Boolean): Boolean =
    if edges then RangeEdges.reachesLastRow(range) else range.isFullColumn

  /** [[trimsRows]] along columns: a range reaching the last column, or only a whole row. */
  def trimsColumns(range: CellRange, edges: Boolean): Boolean =
    if edges then RangeEdges.reachesLastColumn(range) else range.isFullRow

  /**
   * What the bound dropped: how many rows (columns), along which axis, how many it kept of each
   * range that reaches the edge (the extent the trimmed arguments have), and how to read any one of
   * them, a one-row (one-column) range in place of each range that reaches the edge. For a whole
   * sheet, count cells, keep both dimensions (rows in kept, columns in keptWidth) and read a square
   * sample of blank cells.
   */
  final case class Tail(
    count: Long,
    kept: Long,
    alongRows: Boolean,
    edges: Boolean,
    line: CellRange => CellRange,
    keptWidth: Option[Int] = None,
    sampleSide: Int = 1
  ):
    def wholeSheet: Boolean = keptWidth.isDefined

    /**
     * Whether the bound trims `range` along the trimmed axis, over more than one row (column): the
     * one-row line itself never is, even when it is the sheet's last row.
     */
    def spans(range: CellRange): Boolean =
      if wholeSheet then isSheet(range)
      else if alongRows then trimsRows(range, edges) && range.height > 1
      else trimsColumns(range, edges) && range.width > 1

  private def isSheet(r: CellRange): Boolean = r.isFullColumn && r.isFullRow

  /**
   * #758: when every trimmed range is the whole sheet, the cells outside the shared used rectangle
   * are blank in every argument. Count the complement once, including the corners. On each axis
   * take the sample before the used extent if it fits there, at the far end otherwise.
   *
   * When the used rectangle is one cell, a scalar and an array trimmed to that cell have the same
   * shape. Sample 2×2 instead: the array must follow both dimensions. An unselected sheet reference
   * in IF or an unused LET binding leaves its scalar result 1×1.
   */
  private def sheetTail(
    bounds: (Option[(Row, Row)], Option[(Column, Column)]),
    edges: Boolean
  ): Option[Tail] =
    val rows = bounds._1.fold(0)((lo, hi) => hi.index0 - lo.index0 + 1)
    val cols = bounds._2.fold(0)((lo, hi) => hi.index0 - lo.index0 + 1)
    val total = (Row.MaxIndex0 + 1L) * (Column.MaxIndex0 + 1L)
    val dropped = total - rows.toLong * cols
    Option.when(dropped > 0L) {
      val side = if rows == 1 && cols == 1 then 2 else 1
      val row = if bounds._1.exists(_._1.index0 >= side) then 0 else Row.MaxIndex0 + 1 - side
      val col = if bounds._2.exists(_._1.index0 >= side) then 0 else Column.MaxIndex0 + 1 - side
      val blank = CellRange(ARef.from0(col, row), ARef.from0(col + side - 1, row + side - 1))
      Tail(
        dropped,
        rows.toLong,
        alongRows = true,
        edges,
        r => if isSheet(r) then blank else r,
        keptWidth = Some(cols),
        sampleSide = side
      )
    }

  /**
   * The tail of SUMPRODUCT's `ranges` under its shared bounds (the kept rows, the kept columns):
   * None when nothing was dropped, when whole columns and whole rows mix (the dropped cells then
   * form no whole rows), or when the ranges reaching the edge start at different rows (columns):
   * those are different heights, so no single kept extent stands for all of them.
   */
  def of(
    ranges: List[CellRange],
    bounds: (Option[(Row, Row)], Option[(Column, Column)]),
    edges: Boolean = true
  ): Option[Tail] =
    val columns = ranges.exists(trimsRows(_, edges))
    val rows = ranges.exists(trimsColumns(_, edges))
    // the one start the edge ranges share along the axis, if they share one
    def commonStart(starts: List[Int]): Option[Int] = starts.distinct match
      case List(start) => Some(start)
      case _ => None
    // the first index outside the kept [lo, hi], and how many of `total` lie outside it
    def outside(kept: Option[(Int, Int)], total: Int): Option[(Int, Long)] =
      kept match
        case None => Some((0, total.toLong))
        case Some((lo, hi)) =>
          val dropped = total.toLong - (hi - lo + 1)
          Option.when(dropped > 0L)((if lo > 0 then 0 else hi + 1, dropped))
    if columns && rows then
      val trimmed = ranges.filter(r => trimsRows(r, edges) || trimsColumns(r, edges))
      if trimmed.forall(isSheet) then sheetTail(bounds, edges) else None
    else if !columns && !rows then None
    else if columns then
      val total = Row.MaxIndex0 + 1
      for
        start <- commonStart(ranges.filter(trimsRows(_, edges)).map(_.rowStart.index0))
        (blank, dropped) <- outside(bounds._1.map((lo, hi) => (lo.index0, hi.index0)), total)
      yield Tail(
        dropped,
        total.toLong - dropped - start,
        alongRows = true,
        edges,
        r =>
          if trimsRows(r, edges) then
            CellRange(ARef.from0(r.colStart.index0, blank), ARef.from0(r.colEnd.index0, blank))
          else r
      )
    else
      val total = Column.MaxIndex0 + 1
      for
        start <- commonStart(ranges.filter(trimsColumns(_, edges)).map(_.colStart.index0))
        (blank, dropped) <- outside(bounds._2.map((lo, hi) => (lo.index0, hi.index0)), total)
      yield Tail(
        dropped,
        total.toLong - dropped - start,
        alongRows = false,
        edges,
        r =>
          if trimsColumns(r, edges) then
            CellRange(ARef.from0(blank, r.rowStart.index0), ARef.from0(blank, r.rowEnd.index0))
          else r
      )

  /**
   * The volatile functions that draw anew on every evaluation (RAND, RANDBETWEEN): reading the
   * blank line would be a second draw. TODAY and NOW are volatile across recalculations but read
   * the evaluation's one clock, so a second read is the same value and they keep the tail
   * (`SUMPRODUCT(--(A:A<TODAY()))` counts the blank rows as `--(A:A<45000)` does). A volatile spec
   * outside [[ClockReads]] counts as a draw until classified; a drift law pins both sets against
   * the registry's volatile specs.
   */
  val ClockReads: Set[String] = Set("TODAY", "NOW")

  /** Whether `spec` draws: volatile, and not one of the [[ClockReads]]. */
  def draws(spec: FunctionSpec[?]): Boolean =
    spec.flags.volatile && !ClockReads.contains(spec.name.toUpperCase)

  /**
   * #755: a computed reference whose range is known before evaluation, written as that range
   * ([[ReferenceOperators.exactReference]]): `INDEX(A:A,0)` as `A:A`, `A1:INDEX(A:A,1048576)` as
   * `A1:A1048576`. SUMPRODUCT trims such a reference to the shared extent as it trims the written
   * range (`constrainComputedRange`), so the plan reads it the same way and moves it onto the blank
   * line. Other computed references (OFFSET, INDIRECT, XLOOKUP) are None and stay as they are, so
   * an argument reading a whole column only through one has no tail.
   *
   * The positions are folded for cell A1: only ROW() and COLUMN() read the formula's own cell, so a
   * call that reads either stays computed (`INDEX(A:A,ROW()):A1048576` is not `A1:A1048576` in C5).
   * Both callers rely on this, [[plan]] and SUMPRODUCT's range collection.
   */
  private def written(call: TExpr.Call[?]): Option[TExpr[?]] =
    if !ReferenceOperators.isReferenceShape(call) ||
      WorkbookAudit.callsWhere(call, (_, _) => false, _.flags.boundsReferenceAxis)
    then None
    else
      ReferenceOperators
        .exactReference(call, Some(ARef.from0(0, 0)))
        .map((sheet, range) =>
          sheet.fold[TExpr[?]](TExpr.RangeRef(range))(TExpr.SheetRange(_, range))
        )

  /**
   * #755: `expr` with each computed reference [[written]] as its range, only where SUMPRODUCT's
   * trimming reaches ([[TExpr.transformRanges]]: operators, selectors, lifted slots). Inside a
   * range slot (`SUM(INDEX(B:B,0))`) the call stays: it is one fixed reference there, as
   * `SUM(B:B)`. So does a LET binding, which the body may read in a range slot
   * (`LET(t,INDEX(B:B,0),--(A:A<MAX(t)))`).
   */
  private[formula] def writtenReferences[A](expr: TExpr[A]): TExpr[A] =
    TExpr.transformRanges(expr, (_, range) => range, written)

  // GH-732: unused positions are distinct even on an empty sheet. The evaluator and the
  // audit both need to know when a single ROW or COLUMN has an exact whole-axis sum.
  def wholePositionSum(args: List[ArgSpec.SumProductArg]): Option[BigDecimal] =
    def triangular(n: Int): BigDecimal = BigDecimal(n.toLong * (n + 1L) / 2L)

    def direct(expr: TExpr[?]): Option[CellRange] = expr match
      case TExpr.RangeRef(range, _) => Some(range)
      case TExpr.SheetRange(_, range, _) => Some(range)
      case _ => None

    // An exact dependency envelope alone is not enough: an error endpoint in a union
    // or range can add no dependencies and still make the expression fail. Only fold
    // an INDEX whose first argument is itself a directly written range.
    def positionRange(expr: TExpr[?]): Option[CellRange] = expr match
      case index: TExpr.Call[?] if index.spec eq FunctionSpecs.index =>
        val knownBase = index.spec.argSpec.toValues(index.args).headOption.exists {
          case ArgValue.Range(TExpr.RangeLocation.Local(_, _)) => true
          case ArgValue.Range(TExpr.RangeLocation.CrossSheet(_, _, _)) => true
          case ArgValue.Expr(input) => direct(input).nonEmpty
          case _ => false
        }
        if knownBase then direct(writtenReferences(expr)) else None
      case _ => direct(expr)

    args match
      case List(Right(call: TExpr.Call[?])) if call.spec.flags.boundsReferenceAxis =>
        call.spec.argSpec.toValues(call.args) match
          case List(ArgValue.Expr(arg)) =>
            positionRange(arg).flatMap { range =>
              if (call.spec eq FunctionSpecs.row) && range.isFullColumn then
                Some(triangular(range.height))
              else if (call.spec eq FunctionSpecs.column) && range.isFullRow then
                Some(triangular(range.width))
              else None
            }
          case _ => None
      case _ => None

  /**
   * The arguments to read over the blank line, decided before anything is evaluated: each
   * expression with its trimmed whole columns on the line, a range location as is (its caller maps
   * it). None — no tail, the trimmed sum stands — unless all hold:
   *   - the trimmed arguments' extent along the axis (`trimmedExtent`) is the kept one, so no
   *     argument came back at another height.
   *   - every argument reads the axis only through the line: a range location that runs it
   *     (`spansLocation`), or an expression that reads at least one whole column (row) as a value
   *     and has every one it reads as a value moved onto the line by its transform
   *     ([[TExpr.collectValueRanges]]). A whole column left whole in an expression position
   *     (`ROW(A:A)`, which an array context may spread over every row) could vary from row to row,
   *     so it rules the tail out on its own. A whole column in a range slot (SUM's, COUNTIF's
   *     range, a lookup's table) is one fixed reference the function consumes, the same for every
   *     row, so it may stay: `1/COUNTIF(A:A,A:A)` moves its criterion and keeps its range.
   *     `SUMPRODUCT(SUM(A:A))` reads no whole column as a value, so it has no tail.
   *   - no argument also reads a bounded range running more than one row (column) along the axis as
   *     a value: beside a whole column it is another height, which a selector may pick
   *     (`IF(A1>0,B:B,C1:C5)`) and no single blank row stands for.
   *   - no argument reads a reference's position along the axis (a call flagged
   *     [[FunctionFlags.boundsReferenceAxis]]: ROW, COLUMN). SUMPRODUCT's shared extent reaches
   *     into ROW(A:A) (GH-712), so its whole column moves onto the line like any other, but the
   *     line's one row stands for no blank row's number: `(A:A="")*ROW(A:A)` varies from row to
   *     row, so it keeps the trimmed sum.
   *   - no argument draws a random number ([[draws]]), directly or through a defined name
   *     (`drawsViaName`): reading the line evaluates every non-range part of the argument a second
   *     time, and `RAND()` must draw once.
   */
  def plan(
    tail: Tail,
    args: List[ArgSpec.SumProductArg],
    trimmedExtent: Int,
    spansLocation: TExpr.RangeLocation => Boolean,
    drawsViaName: (Option[SheetName], String) => Boolean = (_, _) => false,
    bindings: Map[String, Any] = Map.empty
  ): Option[List[ArgSpec.SumProductArg]] =
    if trimmedExtent.toLong == tail.kept then
      planArgs(
        tail,
        args,
        spansLocation,
        drawsViaName,
        name => bindings.get(name).forall(scalar)
      ).toOption
    else None

  /**
   * #740: why SUMPRODUCT's whole-column arguments get no blank tail, one reason per way the plan
   * declines before anything is evaluated. [[plan]] and the audit's note ([[diagnose]]) read the
   * same classification, so they cannot drift.
   */
  enum NoTail derives CanEqual:
    /** whole columns and whole rows in one call: the dropped cells form no whole rows */
    case MixedAxes

    /** the arguments' whole columns start at different rows, so no one extent stands for all */
    case DifferentStarts

    /** an argument draws a random number (RAND, RANDBETWEEN), directly or through a name */
    case RandomDraw

    /** an argument reads a whole column only in a range slot (`SUM(A:A)`): no row varies */
    case NoWholeColumnValue

    /** a whole column stays whole in a value position (`ROW(A:A)`): it may vary row to row */
    case WholeColumnKept

    /** a bounded multi-row range beside a whole column (`IF(A1>0,B:B,C1:C5)`) */
    case BoundedBeside

    /** an argument reads a row or column number (ROW, COLUMN), which varies from row to row */
    case PositionRead

    /** A computed binding or independent array may change the product across omitted cells. */
    case NonUniformSheet

    /** The reason in a sentence, for the audit. */
    def describe: String = this match
      case MixedAxes => "whole columns are mixed with whole rows"
      case DifferentStarts => "the whole columns start at different rows"
      case RandomDraw => "an argument draws a random number (RAND or RANDBETWEEN)"
      case NoWholeColumnValue => "a whole column is read only inside a function's range argument"
      case WholeColumnKept => "a whole column is used as a value that varies by row (ROW(A:A))"
      case BoundedBeside => "a bounded range sits beside the whole column"
      case PositionRead => "an argument reads a row or column number (ROW, COLUMN)"
      case NonUniformSheet =>
        "the arguments do not guarantee the same product at every blank cell of the sheet"

  private def scalar(value: Any): Boolean = value match
    case a: ArrayResult => a.cellCount == 1L
    case r: RangeOperand => r.range.cellCount == 1L
    case _ => true

  /** An enclosing LET value is fixed before SUMPRODUCT, so its ranges cannot follow the sample. */
  private[formula] def scalarBinding(value: TExpr[?], possibleArrays: Set[String]): Boolean =
    uniformSheet(value, name => !possibleArrays(name), allowRanges = false)

  /**
   * #758: matching the sample's dimensions does not prove that each omitted cell has the same
   * product. Accept only scalar operands and operations acting element by element on the sheet. In
   * particular, sampling a computed LET binding can change an aggregate over it, and a selector can
   * choose an unrelated array that happens to have the sample's shape.
   */
  private def uniformSheet(
    expr: TExpr[?],
    bindingScalar: String => Boolean,
    allowRanges: Boolean = true
  ): Boolean =
    def safe(e: TExpr[?]): Boolean = e match
      case TExpr.Lit(value) => scalar(value)
      case _: TExpr.Ref[?] | _: TExpr.PolyRef | _: TExpr.SheetRef[?] | _: TExpr.SheetPolyRef |
          _: TExpr.ErrorLit | TExpr.Missing =>
        true
      // planArgs checked range placement only inside the arguments, not in an enclosing LET.
      case _: TExpr.RangeRef | _: TExpr.SheetRange => allowRanges
      case TExpr.BindingRef(name) => bindingScalar(name)
      case TExpr.CoercedBindingRef(name, _) => bindingScalar(name)
      case TExpr.Let(values, body) =>
        // The parser substitutes a bare range at its uses. Other bindings are evaluated once
        // inside the sampled expression, so only a scalar literal is safe here.
        values.forall {
          case (_, _: TExpr.RangeRef | _: TExpr.SheetRange) => true
          case (_, TExpr.Lit(value)) => scalar(value)
          case _ => false
        } && safe(body)
      case call: TExpr.Call[?] =>
        val flags = call.spec.flags
        (flags.selector || flags.lift == ArrayLift.all) &&
        call.spec.argSpec.toValues(call.args).forall {
          case ArgValue.Expr(arg) => safe(arg)
          case _ => false
        }
      case TExpr.Coerced(value, _) => safe(value)
      case TExpr.UnaryPlus(value) => safe(value)
      case TExpr.Percent(value) => safe(value)
      case TExpr.ToInt(value) => safe(value)
      case TExpr.DateToSerial(value) => safe(value)
      case TExpr.DateTimeToSerial(value) => safe(value)
      case chain if BinarySpine.isBinary(chain) => !BinarySpine.existsOperand(chain)(x => !safe(x))
      case _ => false
    safe(expr)

  /** [[plan]] without the extent check: the lines, or the reason the plan declines. */
  private def planArgs(
    tail: Tail,
    args: List[ArgSpec.SumProductArg],
    spansLocation: TExpr.RangeLocation => Boolean,
    drawsViaName: (Option[SheetName], String) => Boolean,
    bindingScalar: String => Boolean
  ): Either[NoTail, List[ArgSpec.SumProductArg]] =
    def extent(r: CellRange): Int = if tail.alongRows then r.height else r.width
    def readsLineOnly(expr: TExpr[?], line: TExpr[?]): Option[NoTail] =
      val before = TExpr.collectValueRanges(expr).map(_._2)
      val after = TExpr.collectValueRanges(line).map(_._2)
      if !before.exists(tail.spans) then Some(NoTail.NoWholeColumnValue)
      else if after.exists(tail.spans) then Some(NoTail.WholeColumnKept)
      // Check the original operands for bounded ranges, so the 2×2 sample itself is allowed.
      else if tail.wholeSheet then
        Option.when(before.exists(r => !isSheet(r) && r.cellCount > 1L))(NoTail.BoundedBeside)
      else if after.exists(extent(_) > 1) then Some(NoTail.BoundedBeside)
      else None
    val lines: List[Either[NoTail, ArgSpec.SumProductArg]] = args.map {
      case Left(location) =>
        Either.cond(spansLocation(location), Left(location), NoTail.BoundedBeside)
      case Right(expr) =>
        // #755: a computed reference with a known range reads as that range; the replacements are
        // plain ranges in the positions the walk reaches, so the line is the written form's
        val writtenExpr = writtenReferences(expr)
        val line = TExpr.transformRanges(writtenExpr, (_, r) => tail.line(r))
        val drawsNone = !WorkbookAudit.callsWhere(expr, drawsViaName, draws)
        val readsNoPosition =
          !WorkbookAudit.callsWhere(expr, (_, _) => false, _.flags.boundsReferenceAxis)
        readsLineOnly(writtenExpr, line) match
          case Some(reason) => Left(reason)
          case None if !drawsNone => Left(NoTail.RandomDraw)
          case None if !readsNoPosition => Left(NoTail.PositionRead)
          case None if tail.wholeSheet && !uniformSheet(writtenExpr, bindingScalar) =>
            Left(NoTail.NonUniformSheet)
          case None => Right(Right(line))
    }
    lines.collectFirst { case Left(reason) => reason } match
      case Some(reason) => Left(reason)
      case None => Right(lines.collect { case Right(arg) => arg })

  /**
   * #740: the reason SUMPRODUCT's `args` would get no blank tail, read off the formula alone
   * (nothing evaluated): `Left(None)` when nothing is skipped that could change the sum,
   * `Left(Some( reason))` when the plan declines, otherwise the tail and the planned arguments,
   * read over the blank line (its caller maps the bare range locations). Nothing is skipped when:
   *   - no argument has a true whole column (row) in a value position (`A:A`, not `A2:A1048576`:
   *     the evaluator reads every row of an edge range that starts below row 1, GH-746), or
   *   - the plan declines but an argument is a bare whole-column range or a bare name: a blank cell
   *     multiplies the product by 0, so every skipped row adds 0 and the trimmed sum is Excel's. (A
   *     planned tail with such an argument is still read, for an error in it.)
   * The blank row the plan reads is the last one, blank unless the sheet's used range reaches it.
   */
  def diagnose(
    args: List[ArgSpec.SumProductArg],
    possibleArrays: Set[String]
  ): Either[Option[NoTail], (Tail, List[ArgSpec.SumProductArg])] =
    val ranges: List[CellRange] = args.flatMap {
      case Left(TExpr.RangeLocation.Local(range, _)) => List(range)
      case Left(TExpr.RangeLocation.CrossSheet(_, range, _)) => List(range)
      case Left(_) => Nil
      case Right(expr) => TExpr.collectRanges(writtenReferences(expr)).map(_._2)
    }
    def wholeAxis(r: CellRange): Boolean = r.isFullColumn || r.isFullRow
    // a whole column the call reads only inside a function's range slot (SUMPRODUCT(SUM(A:A))) is
    // one exact reference: nothing is skipped, so only value positions count here
    val values: List[CellRange] = args.flatMap {
      case Left(TExpr.RangeLocation.Local(range, _)) => List(range)
      case Left(TExpr.RangeLocation.CrossSheet(_, range, _)) => List(range)
      case Left(_) => Nil
      case Right(expr) => TExpr.collectValueRanges(writtenReferences(expr)).map(_._2)
    }
    val bare = args.exists {
      case Left(TExpr.RangeLocation.Local(range, _)) => wholeAxis(range)
      case Left(TExpr.RangeLocation.CrossSheet(_, range, _)) => wholeAxis(range)
      case Left(_: TExpr.RangeLocation.Name) => true
      case Right(_: TExpr.NameRef | _: TExpr.SheetNameRef) => true
      case _ => false
    }
    if !values.exists(wholeAxis) || wholePositionSum(args).nonEmpty then Left(None)
    else
      val none: (Option[(Row, Row)], Option[(Column, Column)]) = (None, None)
      of(ranges, none) match
        case None =>
          val columns = ranges.exists(trimsRows(_, true))
          val rows = ranges.exists(trimsColumns(_, true))
          Left(Some(if columns == rows then NoTail.MixedAxes else NoTail.DifferentStarts))
        case Some(base) =>
          // the line is the sheet's last row (column), blank unless the used range reaches it
          val tail = base.copy(line =
            r =>
              if base.wholeSheet then base.line(r)
              else if !trimsEdge(r, base) then r
              else if base.alongRows then
                CellRange(
                  ARef.from0(r.colStart.index0, Row.MaxIndex0),
                  ARef.from0(r.colEnd.index0, Row.MaxIndex0)
                )
              else
                CellRange(
                  ARef.from0(Column.MaxIndex0, r.rowStart.index0),
                  ARef.from0(Column.MaxIndex0, r.rowEnd.index0)
                )
          )
          val spans: TExpr.RangeLocation => Boolean = {
            case TExpr.RangeLocation.Local(range, _) => tail.spans(range)
            case TExpr.RangeLocation.CrossSheet(_, range, _) => tail.spans(range)
            case _ => false
          }
          planArgs(tail, args, spans, (_, _) => false, name => !possibleArrays(name)) match
            case Right(lines) => Right((tail, lines))
            case Left(reason) => Left(Option.unless(bare)(reason))

  private def trimsEdge(r: CellRange, tail: Tail): Boolean =
    if tail.alongRows then trimsRows(r, tail.edges) else trimsColumns(r, tail.edges)

  /**
   * The tail SUMPRODUCT adds to its trimmed sum: [[of]] its ranges under their shared bounds,
   * [[plan]]ned against the trimmed arguments' shape (`trimmedRows` × `trimmedCols`), then the
   * planned arguments read over the blank line, multiplied element-wise, summed and counted once
   * per dropped row. None when there is no tail, the plan declines, or the line does not come back
   * as one row (column) at the trimmed width: SUMPRODUCT then keeps the trimmed sum, or (GH-746)
   * reads an edge range's every row. Each range location resolves once (`resolve`); `line` reads a
   * planned expression as SUMPRODUCT reads an argument, `rangeArray` a range location on the line,
   * `shape` an array's rows × columns, and `sumOfProducts` sums the products over a shape.
   */
  def sum[A](
    ranges: List[CellRange],
    bounds: (Option[(Row, Row)], Option[(Column, Column)]),
    args: List[ArgSpec.SumProductArg],
    trimmedRows: Int,
    trimmedCols: Int,
    resolve: TExpr.RangeLocation => Either[EvalError, (Sheet, CellRange)],
    drawsViaName: (Option[SheetName], String) => Boolean,
    line: TExpr[Any] => Either[EvalError, A],
    rangeArray: (Sheet, CellRange) => A,
    shape: A => (Int, Int),
    sumOfProducts: (List[A], Int, Int) => Either[EvalError, BigDecimal],
    edges: Boolean = true,
    bindings: Map[String, Any] = Map.empty
  ): Either[EvalError, Option[BigDecimal]] =
    val none: Either[EvalError, Option[BigDecimal]] = Right(None)
    of(ranges, bounds, edges).filter(_.keptWidth.forall(_ == trimmedCols)).fold(none) { tail =>
      val located: Map[TExpr.RangeLocation, (Sheet, CellRange)] =
        args
          .collect { case Left(loc) => loc }
          .distinct
          .flatMap { loc =>
            resolve(loc).toOption.map(loc -> _)
          }
          .toMap
      plan(
        tail,
        args,
        if tail.alongRows then trimmedRows else trimmedCols,
        loc => located.get(loc).exists((_, range) => tail.spans(range)),
        drawsViaName,
        bindings
      ).fold(none) { lineArgs =>
        lineArgs
          .foldLeft[Either[EvalError, List[A]]](Right(List.empty)) {
            case (Left(err), _) => Left(err)
            // the plan accepted only locations that resolved and run the axis
            case (Right(acc), Left(loc)) =>
              located
                .get(loc)
                .toRight(EvalError.EvalFailed("SUMPRODUCT: unresolved blank line", None))
                .map((sheet, range) => acc :+ rangeArray(sheet, tail.line(range)))
            // the line evaluates every non-range part of the argument a second time (a lookup, a
            // criteria count): once per SUMPRODUCT, not per row, and never a draw, which the plan
            // rules out
            case (Right(acc), Right(expr)) => line(expr).map(acc :+ _)
          }
          .flatMap { lines =>
            val (lineRows, lineCols) = lines.headOption.map(shape).getOrElse((0, 0))
            val aligned =
              lines.forall(shape(_) == (lineRows, lineCols)) &&
                (if tail.wholeSheet then lineRows == tail.sampleSide && lineCols == tail.sampleSide
                 else if tail.alongRows then
                   lineRows == 1 && (trimmedRows == 0 || lineCols == trimmedCols)
                 else lineCols == 1 && (trimmedCols == 0 || lineRows == trimmedRows))
            if aligned then
              sumOfProducts(lines, lineRows, lineCols).map { p =>
                // Each of a sheet sample's cells contributes the same product.
                val product = if tail.sampleSide == 1 then p else p / (lineRows * lineCols)
                Some(product * BigDecimal(tail.count))
              }
            else none
          }
      }
    }
