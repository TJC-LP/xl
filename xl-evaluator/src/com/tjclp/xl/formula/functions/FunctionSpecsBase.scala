package com.tjclp.xl.formula.functions

import com.tjclp.xl.cells.DateSystem
import com.tjclp.xl.formula.ast.{TExpr, ExprValue, BindingCoercion}
import com.tjclp.xl.formula.eval.{
  EvalError,
  Evaluator,
  ArrayArithmetic,
  ArrayResult,
  CriteriaKeys,
  CriteriaMatcher,
  ColumnSlice,
  EqIndex,
  PassCache,
  RangeOperand,
  RecalcCounters,
  ScalarCoercion
}
import com.tjclp.xl.formula.parser.ParseError
import com.tjclp.xl.formula.{Clock, Arity}

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.cells.{CellError, CellValue}
import java.time.LocalDate

trait FunctionSpecsBase:
  protected given numericExpr: ArgSpec[TExpr[BigDecimal]] = ArgSpec.expr[BigDecimal]
  protected given stringExpr: ArgSpec[TExpr[String]] = ArgSpec.expr[String]
  protected given intExpr: ArgSpec[TExpr[Int]] = ArgSpec.expr[Int]
  protected given booleanExpr: ArgSpec[TExpr[Boolean]] = ArgSpec.expr[Boolean]
  protected given cellValueExpr: ArgSpec[TExpr[CellValue]] = ArgSpec.expr[CellValue]
  protected given dateExpr: ArgSpec[TExpr[LocalDate]] = ArgSpec.expr[LocalDate]
  protected given rangeLocation: ArgSpec[TExpr.RangeLocation] = ArgSpec.rangeLocation

  @SuppressWarnings(Array("org.wartremover.warts.AsInstanceOf"))
  protected given anyExpr: ArgSpec[TExpr[Any]] with
    def describeParts: List[String] = List("value")

    def parse(
      args: List[TExpr[?]],
      pos: Int,
      fnName: String
    ): Either[ParseError, (TExpr[Any], List[TExpr[?]])] =
      args match
        // GH-603/GH-654: an omitted argument in a value position is Excel's blank, read as 0 on
        // EVERY evaluation route — `IF(TRUE,,5)` is 0 and so is the TRUE branch of the spilled
        // `IF(A1:A2>1,,5)` — so the slot coerces here rather than in one evaluator entry point.
        // The printer sees through Coerced, so the slot still prints empty.
        case TExpr.Missing :: tail =>
          Right(
            (
              TExpr.Coerced[Any](TExpr.Missing.asInstanceOf[TExpr[Any]], BindingCoercion.Numeric),
              tail
            )
          )
        case head :: tail => Right((head.asInstanceOf[TExpr[Any]], tail))
        case Nil =>
          Left(ParseError.InvalidArguments(fnName, pos, describe, "0 arguments"))

    def toValues(args: TExpr[Any]): List[ArgValue] =
      List(ArgValue.Expr(args))

    // a value slot takes any element: offered to the flagged functions (criteria, MATCH/TEXT
    // values); IF branches, CHOOSE and OFFSET's anchor are Any slots too, but those functions
    // carry their own array semantics and are never flagged
    override def scalarSlots(args: TExpr[Any]): List[(TExpr[?], LiftSlot)] =
      List((args, LiftSlot.Value))

    override def replaceScalarSlots(
      args: TExpr[Any],
      replacements: List[TExpr[?]]
    ): (TExpr[Any], List[TExpr[?]]) =
      replacements match
        case head :: rest => (head.asInstanceOf[TExpr[Any]], rest)
        case Nil => (args, Nil)

    def map(
      args: TExpr[Any]
    )(
      mapExpr: TExpr[?] => TExpr[?],
      mapRange: TExpr.RangeLocation => TExpr.RangeLocation
    ): TExpr[Any] =
      mapExpr(args).asInstanceOf[TExpr[Any]]

  type UnaryNumeric = TExpr[BigDecimal]
  type BinaryNumeric = (TExpr[BigDecimal], TExpr[BigDecimal])
  type BinaryNumericOpt = (TExpr[BigDecimal], Option[TExpr[BigDecimal]])
  type UnaryText = TExpr[String]
  type BinaryTextInt = (TExpr[String], TExpr[Int])
  type TextIntInt = (TExpr[String], TExpr[Int], TExpr[Int])
  type FindArgs = (TExpr[String], TExpr[String], Option[TExpr[Int]])
  type SubstituteArgs = (TExpr[String], TExpr[String], TExpr[String], Option[TExpr[Int]])
  type TextArgs = (TExpr[Any], TExpr[String])
  type TextList = List[TExpr[String]]
  type UnaryBoolean = TExpr[Boolean]
  type BooleanList = List[TExpr[Boolean]]
  type UnaryCellValue = TExpr[CellValue]
  type UnaryRange = TExpr.RangeLocation

  // Variadic numeric: Either a range (aggregated) or a single numeric expression
  // Used for Excel-compatible SUM(1,2,3) / SUM(A1:A5,B1:B5) / SUM(A1,5,B1:B3)
  type NumericArg = Either[TExpr.RangeLocation, TExpr[BigDecimal]]
  type VariadicNumeric = List[NumericArg]
  type RangeCriteriaList = List[(TExpr.RangeLocation, TExpr[Any])]
  type SumIfArgs = (TExpr.RangeLocation, TExpr[Any], Option[TExpr.RangeLocation])
  type CountIfArgs = (TExpr.RangeLocation, TExpr[Any])
  type SumIfsArgs = (TExpr.RangeLocation, RangeCriteriaList)
  type CountIfsArgs = RangeCriteriaList
  type AverageIfArgs = (TExpr.RangeLocation, TExpr[Any], Option[TExpr.RangeLocation])
  type AverageIfsArgs = (TExpr.RangeLocation, RangeCriteriaList)
  type DateInt = (TExpr[LocalDate], TExpr[Int])
  type DatePairUnit = (TExpr[LocalDate], TExpr[LocalDate], TExpr[String])
  // GH-394: holiday args are RangeLocations (sheet-qualified ranges and defined names resolve
  // at evaluation through Evaluator.resolveRangeLocation, like every range-typed slot)
  type DatePairOptRange = (TExpr[LocalDate], TExpr[LocalDate], Option[TExpr.RangeLocation])
  type DateIntOptRange = (TExpr[LocalDate], TExpr[Int], Option[TExpr.RangeLocation])
  type DatePairOptBasis = (TExpr[LocalDate], TExpr[LocalDate], Option[TExpr[Int]])
  // #723: value_if_false is optional; IF(FALSE, x) is the logical FALSE
  type IfArgs = (TExpr[Boolean], TExpr[Any], Option[TExpr[Any]])
  // GH-120 statistical functions over a range
  type RangeIntArgs = (TExpr.RangeLocation, TExpr[Int])
  type RankArgs = (TExpr[BigDecimal], TExpr.RangeLocation, Option[TExpr[Int]])
  type RangeNumArgs = (TExpr.RangeLocation, TExpr[BigDecimal])
  // GH-76 dynamic arrays (spill engine)
  type SequenceArgs =
    (TExpr[Int], Option[TExpr[Int]], Option[TExpr[BigDecimal]], Option[TExpr[BigDecimal]])
  type SortArgs = (TExpr.RangeLocation, Option[TExpr[Int]], Option[TExpr[Int]])
  type UniqueArgs = (TExpr.RangeLocation, Option[TExpr[Boolean]], Option[TExpr[Boolean]])
  // GH-580: `include` is a range OR an array-valued expression (B1:B3>1, (A1:A3="x")*(B1:B3>0))
  type FilterArgs = (TExpr.RangeLocation, ArgSpec.SumProductArg, Option[TExpr[Any]])
  // GH-122 OFFSET: anchor ref + row/col offsets + optional height/width
  type OffsetArgs = (AnyExpr, TExpr[Int], TExpr[Int], Option[TExpr[Int]], Option[TExpr[Int]])
  // GH-274 INDIRECT: ref_text + optional a1 flag (FALSE = R1C1, documented-unsupported)
  type IndirectArgs = (TExpr[String], Option[TExpr[Boolean]])
  type IfErrorArgs = (TExpr[CellValue], TExpr[CellValue])
  type NoArgs = EmptyTuple
  type DateTripleInt = (TExpr[Int], TExpr[Int], TExpr[Int])
  type UnaryDate = TExpr[LocalDate]
  type AnyExpr = TExpr[Any]
  // GH-394: cashflow/date ranges are RangeLocations — `=XIRR(S!A1:B1, S!A2:B2)` and named
  // ranges resolve at evaluation; the CellRange-taking public builders wrap RangeLocation.Local.
  // #964: each cash-flow slot also takes an array constant (ArgSpec.ValuesArg)
  type NpvArgs = (TExpr[BigDecimal], ArgSpec.NpvValue, List[ArgSpec.NpvValue])
  type IrrArgs = (ArgSpec.ValuesArg, Option[TExpr[BigDecimal]])
  type VlookupArgs = (TExpr[CellValue], TExpr.RangeLocation, TExpr[Int], Option[TExpr[Boolean]])
  // GH-197: Changed to accept both ranges AND array expressions
  type SumProductArgs = List[ArgSpec.SumProductArg]
  // #670: every lookup_value slot is a CellValue slot (as VLOOKUP's always was), so a blank
  // reference — read directly or as a lifted element — stays blank and matches nothing instead of
  // reading 0 (LibreOffice: MATCH, XMATCH, XLOOKUP and LOOKUP of a blank are #N/A, lifted too)
  type XLookupArgs = (
    TExpr[CellValue],
    TExpr.RangeLocation,
    TExpr.RangeLocation,
    Option[AnyExpr],
    Option[TExpr[Int]],
    Option[TExpr[Int]]
  )
  // GH-669: the array is a location, a union/intersection (area_num picks an area) or an array
  // constant; the fourth slot is area_num
  type IndexArgs = (
    ReferenceOperators.Operand,
    TExpr[BigDecimal],
    Option[TExpr[BigDecimal]],
    Option[TExpr[BigDecimal]]
  )
  type MatchArgs = (TExpr[CellValue], TExpr.RangeLocation, Option[TExpr[BigDecimal]])
  // #670(d): LOOKUP(lookup_value, lookup_vector|array, [result_vector])
  type LookupArgs = (TExpr[CellValue], TExpr.RangeLocation, Option[TExpr.RangeLocation])
  // #670(d): XMATCH(lookup_value, lookup_array, [match_mode], [search_mode])
  type XMatchArgs = (TExpr[CellValue], TExpr.RangeLocation, Option[TExpr[Int]], Option[TExpr[Int]])
  type AddressArgs = (
    TExpr[BigDecimal],
    TExpr[BigDecimal],
    Option[TExpr[BigDecimal]],
    Option[TExpr[Boolean]],
    Option[TExpr[String]]
  )
  // GH-424 CELL: info_type + optional positional reference (never evaluated — its address is
  // the datum)
  type CellArgs = (TExpr[String], Option[AnyExpr])
  // GH-476 HYPERLINK: link_location + optional friendly_name (the displayed text)
  type HyperlinkArgs = (TExpr[String], Option[TExpr[String]])
  type XnpvArgs = (TExpr[BigDecimal], ArgSpec.ValuesArg, ArgSpec.ValuesArg)
  type XirrArgs = (ArgSpec.ValuesArg, ArgSpec.ValuesArg, Option[TExpr[BigDecimal]])
  type TvmArgs = (
    TExpr[BigDecimal],
    TExpr[BigDecimal],
    TExpr[BigDecimal],
    Option[TExpr[BigDecimal]],
    Option[TExpr[BigDecimal]]
  )
  type RateArgs = (
    TExpr[BigDecimal],
    TExpr[BigDecimal],
    TExpr[BigDecimal],
    Option[TExpr[BigDecimal]],
    Option[TExpr[BigDecimal]],
    Option[TExpr[BigDecimal]]
  )
  // GH-605 RRI: nper, pv, fv — three required numbers
  type RriArgs = (TExpr[BigDecimal], TExpr[BigDecimal], TExpr[BigDecimal])

  @SuppressWarnings(Array("org.wartremover.warts.AsInstanceOf"))
  protected def evalAny(ctx: EvalContext, expr: TExpr[?]): Either[EvalError, Any] =
    // Resolve PolyRef/SheetPolyRef to typed Ref before evaluation.
    // This fixes cell references used as criteria in SUMIFS, COUNTIF, etc.
    // GH-476: asResolvedValueExpr pushes through the transparent UnaryPlus wrapper too, so the
    // house `=+Sheet!Ref` style resolves in Any-typed argument positions (=IF(1=1,+S2!G1,0)).
    val resolved = expr match
      case _: TExpr.PolyRef | _: TExpr.SheetPolyRef | _: TExpr.UnaryPlus[?] =>
        TExpr.asResolvedValueExpr(expr)
      case other => other
    ctx.evalExpr[Any](resolved.asInstanceOf[TExpr[Any]])

  /**
   * GH-333: evaluate an argument array-aware, materializing bare ranges.
   *
   * Unlike evalAny (whose scalar boundary collapses arrays and, in a plain cell, intersects bare
   * ranges), this yields ArrayResults for range-shaped arguments and array-producing expressions —
   * the IF branch/condition convention in array mode, mirroring the evaluator's own evalMaybeArray
   * operand handling.
   */
  @SuppressWarnings(Array("org.wartremover.warts.AsInstanceOf"))
  protected def evalMaybeArrayArg(ctx: EvalContext, expr: TExpr[?]): Either[EvalError, Any] =
    expr match
      case TExpr.RangeRef(range, _) =>
        readRangeArray(range, ctx.sheet, ctx)
      case TExpr.SheetRange(sheetName, range, _) =>
        Evaluator
          .resolveRangeLocation(
            TExpr.RangeLocation.CrossSheet(sheetName, range),
            ctx.sheet,
            ctx.workbook
          )
          .flatMap { case (targetSheet, _) =>
            readRangeArray(range, targetSheet, ctx)
          }
      // GH-476: the house `=+Sheet!Ref` style resolves here too (asResolvedValueExpr pushes
      // through the transparent UnaryPlus), as it does for evalAny
      case _: TExpr.PolyRef | _: TExpr.SheetPolyRef | _: TExpr.UnaryPlus[?] =>
        ctx.evalArrayExpr(TExpr.asResolvedValueExpr(expr).asInstanceOf[TExpr[Any]])
      case other =>
        ctx.evalArrayExpr(other.asInstanceOf[TExpr[Any]])

  /**
   * The IF / IFS condition and NOT's operand, a value position: array-aware in array mode (it
   * broadcasts), a value in a plain cell — its references implicitly intersected with the formula's
   * cell, an array value read at its top-left, as Excel computes a legacy formula.
   */
  protected def evalCondition(ctx: EvalContext, expr: TExpr[?]): Either[EvalError, Any] =
    if ctx.arrayMode || (ctx.liftsConstantSelector && Evaluator.isArrayConstant(peelCoerced(expr)))
    then evalMaybeArrayArg(ctx, expr)
    else evalAny(ctx, expr)

  @scala.annotation.tailrec
  private def peelCoerced(expr: TExpr[?]): TExpr[?] = expr match
    case TExpr.Coerced(inner, _) => peelCoerced(inner)
    case other => other

  /**
   * The value IF, IFS, CHOOSE or SWITCH selects: the reference itself when the call feeds a
   * reference position (Excel's IF and CHOOSE return references, so `SUM(IF(A1:A10>2,A1:A10,0))`
   * sums the whole range, and `SUM(IF(TRUE,C1,0))` skips a text C1 as a range would); array-aware
   * in array mode; otherwise a value.
   */
  @SuppressWarnings(Array("org.wartremover.warts.AsInstanceOf"))
  protected def evalSelected(ctx: EvalContext, expr: TExpr[?]): Either[EvalError, Any] =
    if ctx.selectsReference then ctx.evalReference(expr.asInstanceOf[TExpr[Any]])
    else if ctx.arrayMode then evalMaybeArrayArg(ctx, expr)
    else evalAny(ctx, expr)

  /**
   * What a reference-returning function (OFFSET, INDIRECT, INDEX) evaluates to for the reference it
   * computed: `whole` — the range's values — in array mode; in a plain cell's value position, the
   * implicitly intersected cell (`=INDIRECT("A1:A10")*2` in row 5 reads A5), `#VALUE!` where the
   * formula's row or column does not cross the range. A reference position asks the function for
   * its reference instead ([[FunctionSpec.reference]]).
   */
  protected def referenceResult(
    range: CellRange,
    target: com.tjclp.xl.sheets.Sheet,
    ctx: EvalContext
  )(
    whole: => Either[EvalError, ArrayResult]
  ): Either[EvalError, ArrayResult] =
    if ctx.arrayMode || ctx.selectsReference then whole
    else
      Evaluator
        .implicitIntersection(range, ctx.currentCell)
        .flatMap(at => extractRangeAsMatrixEval(CellRange(at, at), target, ctx).map(ArrayResult(_)))

  /**
   * Sheet bounds shared by references, lookups and aggregates (#747): the cell store's summaries
   * answer them without a scan (#891).
   */
  protected def usedRangeOf(ctx: EvalContext, sheet: com.tjclp.xl.sheets.Sheet): Option[CellRange] =
    sheet.usedRange

  /**
   * The values of a reference a function returns (INDEX, XLOOKUP, the `:` operator), at the
   * reference's own shape — rows × columns equal ROWS × COLUMNS, blanks included, so array
   * arithmetic against a constant of that width lines up. The one exception is an axis that runs to
   * the sheet's last row or column (`A:A`, `B5:B1048576`, `2:2`): it stops where the used range
   * does (one cell when they do not meet), so `INDEX(A:A,0)` or `XLOOKUP(k,ids,B:B)` costs the
   * data, not a million blanks. SUMPRODUCT supplies a shared extent for whole axes, including
   * leading blanks and empty ranges; apply it after reference resolution to keep INDEX's origin.
   */
  protected def boundedReferenceValues(
    ref: RangeOperand,
    ctx: EvalContext
  ): Either[EvalError, ArrayResult] =
    val RangeOperand(targetSheet, original) = ref
    val reference = ctx.boundArrayRange(original)
    // SUMPRODUCT's shared extent can leave no cells: a whole axis bounded by static ranges that
    // hold none is `CellRange.empty` (start past end, a non-positive height or width). Decided
    // first, before any corner is computed from it.
    if reference.height <= 0 || reference.width <= 0 then Right(ArrayResult.empty)
    else
      // `usedRange` scans every populated cell: read it only for an axis that reaches the sheet's
      // edge, never for a bounded reference (as SUMPRODUCT's computeBounds keeps it off that path)
      val used = if readsUsedRange(reference) then usedRangeOf(ctx, targetSheet) else None
      def end(lo: Int, hi: Int, sheetLast: Int, usedEnd: => Option[Int]): Int =
        if hi < sheetLast then hi
        else math.max(lo, math.min(hi, usedEnd.getOrElse(lo)))
      val rowEnd = end(
        reference.rowStart.index0,
        reference.rowEnd.index0,
        Row.MaxIndex0,
        used.map(_.rowEnd.index0)
      )
      val colEnd = end(
        reference.colStart.index0,
        reference.colEnd.index0,
        Column.MaxIndex0,
        used.map(_.colEnd.index0)
      )
      val selected = CellRange(reference.start, ARef.from0(colEnd, rowEnd))
      readRangeArray(selected, targetSheet, ctx)

  /**
   * Whether [[boundedReferenceValues]] reads the sheet's used range for `reference`: only when an
   * axis runs to the sheet's last row or column, the one place its result depends on it. A bounded
   * reference never pays for the scan (b65bde0: 10k bounded XLOOKUPs on a 210k-cell sheet went from
   * 93.5 s to 0.27 s); `ComputedReferenceSpec` pins this predicate.
   */
  private[formula] def readsUsedRange(reference: CellRange): Boolean =
    RangeEdges.reachesEdge(reference)

  /**
   * A reference's values at its full shape, as array mode reads a range: position by position when
   * the range has no more positions than the sheet has cells, otherwise only its box of populated
   * cells, every other position the array's Empty fill ([[ArrayArithmetic.readRange]], #750).
   * Either way the cost is the smaller of the range and the sheet.
   */
  protected def readRangeArray(
    range: CellRange,
    targetSheet: com.tjclp.xl.sheets.Sheet,
    ctx: EvalContext
  ): Either[EvalError, ArrayResult] =
    ArrayArithmetic.readRange(
      range,
      targetSheet,
      rangeCellReader(targetSheet, ctx),
      Some(ctx.passMemo)
    )

  /**
   * A reference-returning function's value from what its [[FunctionSpec.reference]] computed: the
   * value it computed instead of a reference (a `#REF!`) as is, a reference by [[referenceResult]]
   * with `whole` materializing it.
   */
  protected def referencedValue(located: Either[ArrayResult, RangeOperand], ctx: EvalContext)(
    whole: RangeOperand => Either[EvalError, ArrayResult]
  ): Either[EvalError, ArrayResult] =
    located match
      case Left(value) => Right(value)
      case Right(ref) => referenceResult(ref.range, ref.sheet, ctx)(whole(ref))

  /**
   * A reference IF, IFS, CHOOSE or SWITCH selected, read as the array a broadcast needs: IFS's
   * remaining pairs under an array condition, when the IFS feeds a reference position in array mode
   * (the `@` operand).
   */
  protected def materializeOperand(ctx: EvalContext, value: Any): Either[EvalError, Any] =
    value match
      case RangeOperand(target, range) => readRangeArray(range, target, ctx)
      case other => Right(other)

  /**
   * A whole column or row bounded to the sheet's used range (None when the two do not meet); any
   * other range as is. Cells outside the used range are blank either way. The one used-area bound
   * for a reference read on its own: AND and OR, the aggregates (`FunctionSpecsAggregate.usedArea`,
   * where COUNTBLANK counts the dropped cells back) and a materialized reference all read it.
   */
  protected def boundedToUsed(
    range: CellRange,
    target: com.tjclp.xl.sheets.Sheet,
    ctx: EvalContext
  ): Option[CellRange] =
    if range.isFullColumn || range.isFullRow then usedRangeOf(ctx, target).flatMap(range.intersect)
    else Some(range)

  /** A range reference, seen through the coercion a typed slot wraps it in. */
  protected def bareRange(expr: TExpr[?]): Option[TExpr[?]] = expr match
    case r @ (_: TExpr.RangeRef | _: TExpr.SheetRange) => Some(r)
    case TExpr.Coerced(inner, _) => bareRange(inner)
    case _ => None

  /**
   * GH-603/GH-654: whether an argument slot was left EMPTY in the source (`SORT(rng,,-1)`): the
   * parser's `TExpr.Missing`, possibly under the coercion a typed slot wrapped it in.
   */
  protected def isEmptySlot(expr: TExpr[?]): Boolean = expr match
    case TExpr.Missing => true
    case TExpr.Coerced(inner, _) => isEmptySlot(inner)
    case _ => false

  /**
   * GH-654: the dynamic-array and reference functions read an empty optional slot as OMITTED —
   * Excel tests the argument's presence there, not its value — so `OFFSET(A1,0,0,,2)` keeps the
   * anchor's height, `SEQUENCE(3,,5)` is 5,6,7, `SORT(rng,,-1)` sorts by its first column and
   * `XLOOKUP(x,a,b,,0)` is `#N/A` when nothing matches (an explicit 0 in each of those slots is an
   * error). Classic functions read the same slot as a blank VALUE (see `ArgSpec.option`):
   * `VLOOKUP(x,rng,2,)` is an exact match, `MATCH(x,rng,)` too, `LOG(10,)` has base 0. Both rules
   * verified against LibreOffice's recalculation.
   */
  protected def unlessOmitted[A](arg: Option[TExpr[A]]): Option[TExpr[A]] =
    arg.filterNot(isEmptySlot)

  protected def rangeCellReader(
    targetSheet: com.tjclp.xl.sheets.Sheet,
    ctx: EvalContext
  ): ARef => Either[EvalError, CellValue] =
    Evaluator.cellValueReader(
      targetSheet,
      ctx.clock,
      ctx.workbook,
      ctx.depth,
      ctx.rng,
      ctx.passMemo,
      ctx.workbookPath,
      ctx.aggregateMemo
    )

  protected def extractRangeAsMatrixEval(
    range: CellRange,
    targetSheet: com.tjclp.xl.sheets.Sheet,
    ctx: EvalContext
  ): Either[EvalError, Vector[Vector[CellValue]]] =
    ArrayArithmetic.rangeToMatrixEval(range, rangeCellReader(targetSheet, ctx))

  /**
   * The part of a lookup range a search walks. A full column or row (`A:A`, `2:2`) is cut off where
   * the sheet's used range ends: the cells past it are blank, which no lookup mode matches, so
   * `LOOKUP(x,A:A,B:B)` costs the data rather than a million blanks (`None` when the two do not
   * meet). A bounded range is itself: `Sheet.usedRange` scans every populated cell, so clipping a
   * bounded range would cost the whole sheet on every call — and on every element of a lifted
   * lookup value — where walking its declared cells costs the range; the rule
   * `FunctionSpecsAggregate.computeBounds` and `FunctionSpecsArray.boundedToUsed` follow. The
   * range's start is kept, so positions within the result are the range's own.
   */
  protected def lookupRangeExtent(
    range: CellRange,
    targetSheet: com.tjclp.xl.sheets.Sheet,
    ctx: EvalContext
  ): Option[CellRange] =
    if range.isFullColumn || range.isFullRow then
      usedRangeOf(ctx, targetSheet).flatMap { used =>
        val rowEnd = math.min(range.rowEnd.index0, used.rowEnd.index0)
        val colEnd = math.min(range.colEnd.index0, used.colEnd.index0)
        if rowEnd < range.rowStart.index0 || colEnd < range.colStart.index0 then None
        else Some(CellRange(range.start, ARef.from0(colEnd, rowEnd)))
      }
    else Some(range)

  /**
   * A lookup range's values (rows of cells) over its [[lookupRangeExtent]]: a full column or row
   * materialised up to the sheet's used range, a bounded range in full. Each key reads as
   * [[LookupLine]] reads it: a key that fails to evaluate is its error value, a non-match.
   */
  protected def lookupRangeValues(
    range: CellRange,
    targetSheet: com.tjclp.xl.sheets.Sheet,
    ctx: EvalContext
  ): Either[EvalError, Vector[Vector[CellValue]]] =
    lookupRangeExtent(range, targetSheet, ctx) match
      case None => Right(Vector.empty)
      case Some(extent) =>
        // each key as a lookup reads it (LookupLine.key, GH-715): a failing key is its error value
        val keys = (extent.width.toLong * extent.height).toInt
        LookupLine(extent, keys, targetSheet, rangeCellReader(targetSheet, ctx)).storedKeys
          .map(_.grouped(extent.width).toVector)

  /**
   * #692: XLOOKUP/XMATCH's exact search (match_mode 0, or 2, through [[exactMatcher]]) in
   * search_mode's direction, through [[LookupLine.findExact]]: the first key in search order that
   * matches. search_mode 2 / -2 (the binary searches) are answered by the same walk in their
   * direction, which agrees on the sorted data they require (GH-55).
   */
  protected def exactLookupPosition(
    range: CellRange,
    targetSheet: com.tjclp.xl.sheets.Sheet,
    ctx: EvalContext,
    lookup: ExprValue,
    wildcards: Boolean,
    searchMode: Int,
    static: Boolean
  ): Either[EvalError, Option[Int]] =
    import ctx.given
    lookupLine(range, targetSheet, ctx, static)
      .findExact(forward = searchMode >= 0, lookup, wildcards)

  /**
   * The exact lookup plane's test of a key, one for MATCH type 0, XMATCH and XLOOKUP (match_mode 0
   * or 2), and exact VLOOKUP and HLOOKUP (#693): numbers, text and logicals never cross
   * ([[matchesLookupExact]]). With `wildcards` — MATCH type 0, exact VLOOKUP/HLOOKUP and match_mode
   * 2, as desktop Excel applies them — a text lookup value is read with the lookup escape grammar
   * ([[CriteriaMatcher.lookupPattern]], #774): with no unescaped wildcard left it is compared
   * exactly after every `~x` becomes `x`, otherwise only a text key (empty text included, never a
   * blank) can match the pattern. Without them (XMATCH/XLOOKUP match_mode 0) the value is compared
   * as written.
   */
  protected def exactMatcher(lookup: ExprValue, wildcards: Boolean)(using
    xlDateSystem: DateSystem = DateSystem.Excel1900
  ): CellValue => Boolean =
    lookup match
      case ExprValue.Text(text) if wildcards =>
        CriteriaMatcher.lookupPattern(text) match
          case CriteriaMatcher.LookupPattern.Literal(literal) =>
            val value = ExprValue.Text(literal)
            cv => matchesLookupExact(cv, value)
          case CriteriaMatcher.LookupPattern.Pattern(wildcard) =>
            cv => CriteriaMatcher.matches(cv, wildcard)
      case other => cv => matchesLookupExact(cv, other)

  /**
   * #1148: the value [[exactMatcher]] compares keys with when it is a plain equality (a number, a
   * logical, or text read literally), so an equality index can narrow the keys; `None` for a
   * wildcard pattern or any other lookup value.
   */
  protected def exactLiteral(lookup: ExprValue, wildcards: Boolean): Option[ExprValue] =
    lookup match
      case ExprValue.Text(text) if wildcards =>
        CriteriaMatcher.lookupPattern(text) match
          case CriteriaMatcher.LookupPattern.Literal(literal) => Some(ExprValue.Text(literal))
          case CriteriaMatcher.LookupPattern.Pattern(_) => None
      case text: ExprValue.Text => Some(text)
      case number: ExprValue.Number => Some(number)
      case bool: ExprValue.Bool => Some(bool)
      case _ => None

  /**
   * #693: MATCH, VLOOKUP and HLOOKUP read a blank lookup value as the number 0, as desktop Excel
   * does (`MATCH(blank,r,0)` finds the 0 key, never a blank one).
   */
  protected def blankLookupAsZero(lookup: ExprValue): ExprValue =
    lookup match
      case ExprValue.Cell(CellValue.Empty) => ExprValue.Number(BigDecimal(0))
      case other => other

  /**
   * A lookup's read of a key cell: a failure to evaluate it is the Excel error it carries, or
   * `#VALUE!` for any other failure, so a failing key is a non-match and never fails the lookup. A
   * `CircularRef` stays a failure: it is a positioned evaluation's guard reporting a read of its
   * placement (see [[LookupLine]]). The result cell is narrower ([[lookupResultValue]]).
   */
  protected def lookupCellValue(read: Either[EvalError, CellValue]): Either[EvalError, CellValue] =
    read match
      case Left(cycle: EvalError.CircularRef) => Left(cycle)
      case Left(other) =>
        Right(CellValue.Error(EvalError.toCellError(other).getOrElse(CellError.Value)))
      case value => value

  /**
   * GH-715: the value VLOOKUP and HLOOKUP return from their result cell, read as a reference reads
   * it. An Excel error the cell computes is that error (`=1/0` there is `#DIV/0!`). A result cell
   * in a cycle (no placement guard: [[Evaluator.isCycleFailure]]) is `#VALUE!`, as a key in a cycle
   * is a non-match. Every other failure propagates, the placement guard's `CircularRef` included: a
   * failure with no Excel error of its own (an unknown function, an internal failure) is never
   * laundered into a spreadsheet `#VALUE!`, exactly as a plain reference to the cell would fail.
   */
  protected def lookupResultValue(
    read: Either[EvalError, CellValue]
  ): Either[EvalError, CellValue] =
    read match
      case Left(error) =>
        EvalError.toErrorValue(error) match
          case Some(code) => Right(CellValue.Error(code))
          case None if Evaluator.isCycleFailure(error) => Right(CellValue.Error(CellError.Value))
          case None => Left(error)
      case value => value

  /**
   * The keys MATCH, VLOOKUP/HLOOKUP and XLOOKUP search: the cells of a range in row-major order,
   * position `i` the `i`-th. Each key is read lazily, in search order, the way a reference reads
   * its cell, so an uncached formula evaluates (GH-715). A key whose evaluation fails is a
   * non-matching key (its Excel error, or `#VALUE!` for any other failure), so a broken cell after
   * the match changes nothing. That includes a key in a cycle: evaluating it trips the recursion
   * guard, an `EvalFailed`, and the lookup reads past it, much as Excel computes the lookup over
   * the cycle's value. A `CircularRef` propagates instead. Reading a cell raises one only from a
   * positioned evaluation's placement guard (`xl eval --at`), which reports the read of the
   * placement; no lookup may answer around that. Every other `CircularRef` comes from the
   * dependency graph, before any cell is read.
   *
   * A cell holding a constant or a cached formula is read directly; only an uncached formula goes
   * through the evaluating reader.
   *
   * Positions from `stored` on lie past the sheet's used range ([[lookupLine]]): blank, never read,
   * and found only when a blank key matches.
   */
  protected final class LookupLine(
    range: CellRange,
    stored: Int,
    sheet: com.tjclp.xl.sheets.Sheet,
    read: ARef => Either[EvalError, CellValue],
    column: () => Option[(ColumnSlice, EqIndex)] = () => None
  ):
    val size: Int = math.min(range.width.toLong * range.height, Int.MaxValue.toLong).toInt

    /** The cell at position `i`. */
    def at(i: Int): ARef =
      ARef.from0(range.colStart.index0 + i % range.width, range.rowStart.index0 + i / range.width)

    def key(i: Int): Either[EvalError, CellValue] =
      if i >= stored then Right(CellValue.Empty)
      else
        val ref = at(i)
        sheet.cells.valueAt(ref) match
          case CellValue.Formula(_, None, _) =>
            lookupCellValue(read(ref))
          case CellValue.Formula(_, Some(cached), _) => Right(cached)
          case value => Right(value)

    /**
     * The first position, forward or backward, whose key `matches`, reading no key past it. Past
     * `stored` the keys are blank, so one question settles them all.
     */
    def find(forward: Boolean)(matches: CellValue => Boolean): Either[EvalError, Option[Int]] =
      val readable = math.min(stored, size)
      lazy val blankMatches = size > readable && matches(CellValue.Empty)
      @scala.annotation.tailrec
      def scan(i: Int): Either[EvalError, Option[Int]] =
        if i < 0 || i >= readable then Right(None)
        else
          key(i) match
            case Left(error) => Left(error)
            case Right(value) if matches(value) => Right(Some(i))
            case Right(_) => scan(if forward then i + 1 else i - 1)
      if forward then scan(0).map(_.orElse(Option.when(blankMatches)(readable)))
      else if blankMatches then Right(Some(size - 1))
      else scan(readable - 1)

    /**
     * #1148: [[find]] with [[exactMatcher]]'s test, answered from the pass's equality index of the
     * column when it has one. The index narrows the keys to those that can match (a literal number,
     * logical or text; a wildcard pattern, a row range and a call the pass cannot slice scan), and
     * the unchanged matcher judges each, so the position is the one the scan finds. A slice holds
     * no uncached formula, so no key the scan would have computed is skipped.
     */
    def findExact(forward: Boolean, lookup: ExprValue, wildcards: Boolean)(using
      DateSystem
    ): Either[EvalError, Option[Int]] =
      val matches = exactMatcher(lookup, wildcards)
      val keys =
        if range.width == 1 then
          exactLiteral(lookup, wildcards).flatMap(v =>
            CriteriaKeys.lookup(CriteriaMatcher.Exact(v))
          )
        else None
      keys.flatMap(k => column().map((slice, index) => (k, slice, index))) match
        case Some((k, slice, index)) =>
          val top = range.rowStart.index0
          Right(
            index
              .firstMatch(k, top, range.rowEnd.index0, forward)(row => matches(slice.valueAt(row)))
              .map(_ - top)
          )
        case None => find(forward)(matches)

    /** The keys before `stored`, for the approximate modes: no lookup plane compares a blank. */
    def storedKeys: Either[EvalError, Vector[CellValue]] =
      (0 until math.min(stored, size)).foldLeft[Either[EvalError, Vector[CellValue]]](
        Right(Vector.empty)
      )((acc, i) => acc.flatMap(keys => key(i).map(keys :+ _)))

  /**
   * [[LookupLine]] over `range` on `targetSheet`. A row or column that runs to the sheet's edge
   * (`A:A`, `1:1`) is clipped to the used range, asked for once, so a whole-column lookup costs the
   * data rather than a million reads. A bounded range never asks for the used range: that scan is
   * per call (#720). A two-dimensional range is not clipped: MATCH and XLOOKUP take vectors, and
   * VLOOKUP/HLOOKUP build their line from the table's key column or row.
   */
  protected def lookupLine(
    range: CellRange,
    targetSheet: com.tjclp.xl.sheets.Sheet,
    ctx: EvalContext,
    static: Boolean = false
  ): LookupLine =
    val column = range.width == 1 && range.rowEnd.index0 == Row.MaxIndex0
    val row = range.height == 1 && range.colEnd.index0 == Column.MaxIndex0
    val all = math.min(range.width.toLong * range.height, Int.MaxValue.toLong).toInt
    val stored =
      if !column && !row then all
      else
        usedRangeOf(ctx, targetSheet).fold(0) { used =>
          if column then
            if range.colStart.index0 < used.colStart.index0 ||
              range.colStart.index0 > used.colEnd.index0
            then 0
            else math.max(0, used.rowEnd.index0 - range.rowStart.index0 + 1)
          else if range.rowStart.index0 < used.rowStart.index0 ||
            range.rowStart.index0 > used.rowEnd.index0
          then 0
          else math.max(0, used.colEnd.index0 - range.colStart.index0 + 1)
        }
    LookupLine(
      range,
      math.min(stored, all),
      targetSheet,
      rangeCellReader(targetSheet, ctx),
      () => exactColumn(range, targetSheet, ctx, static)
    )

  /**
   * #1148: the column slice and its equality index that serve an exact lookup over `range`, when
   * the pass can supply them: a single-column range read by a formula evaluated at its own pass
   * slot outside a positioned evaluation, as a criteria call's ([[FunctionSpecsAggregate]]). #744:
   * a computed range (a dynamic name, a LET reference) qualifies as a written one does; `static` no
   * longer decides it, since the slice's own readiness check keeps its values the scan's.
   */
  private def exactColumn(
    range: CellRange,
    targetSheet: com.tjclp.xl.sheets.Sheet,
    ctx: EvalContext,
    static: Boolean
  ): Option[(ColumnSlice, EqIndex)] =
    import ctx.given
    if range.width != 1 || range.height <= 0 || ctx.placementGuard.exists(_.positioned)
    then None
    else
      ctx.aggregateMemo.flatMap(_.passCache).flatMap { cache =>
        cache.lookupSlice(
          targetSheet,
          range.colStart.index0,
          range.rowStart.index0,
          range.rowEnd.index0,
          ctx.passPosition
        ) match
          case PassCache.SliceAnswer.Use(slice) =>
            cache.lookupEqIndex(slice).map { index =>
              ctx.counters.increment(RecalcCounters.Counter.LookupIndexed)
              (slice, index)
            }
          case _ => None
      }

  /** Normalize an evaluated value to an ArrayResult (scalars become 1x1). */
  protected def toCellArray(value: Any): ArrayResult = value match
    case arr: ArrayResult => arr
    case scalar => ArrayResult.single(ArrayArithmetic.anyToCellValue(scalar))

  protected def evalValue(ctx: EvalContext, expr: TExpr[?]): Either[EvalError, ExprValue] =
    evalAny(ctx, expr).map(ExprValue.from)

  /**
   * A value-returning function exposes a selected cell's cache, not its formula record.
   * Recalculation keeps records so spill references can still find their anchors; nested consumers
   * (TEXT, SUM, …) must receive the value before the final-cell boundary. Uncached records stay
   * unknown, and blanks and errors keep their existing value semantics.
   */
  @annotation.tailrec
  protected final def unwrapCachedValue(value: CellValue): CellValue = value match
    case CellValue.Formula(_, Some(cached), _) => unwrapCachedValue(cached)
    case other => other

  protected def toCellValue(value: ExprValue): CellValue =
    value match
      case ExprValue.Cell(cv) => unwrapCachedValue(cv)
      case ExprValue.Text(s) => CellValue.Text(s)
      case ExprValue.Number(n) => CellValue.Number(n)
      case ExprValue.Bool(b) => CellValue.Bool(b)
      case ExprValue.Date(d) => CellValue.DateTime(d.atStartOfDay())
      case ExprValue.DateTime(dt) => CellValue.DateTime(dt)
      case ExprValue.Opaque(other) => CellValue.Text(other.toString)

  /**
   * GH-307: total integer-argument extraction for ExprValue-evaluated arguments (EDATE/EOMONTH
   * months, WORKDAY days, YEARFRAC basis, XLOOKUP modes).
   *
   * Replaces the silent `toInt` (non-numeric → 0 → garbage results). Conventions come from the
   * shared ScalarCoercion Integer table: fractionals TRUNCATE toward zero (Excel truncates
   * months/days), numeric text parses ("3" → 3), booleans are TRUE = 1 / FALSE = 0, anything else
   * is a clean per-cell error naming the function (Excel: #VALUE!).
   */
  protected def toIntArg(fnName: String, value: ExprValue)(using
    xlDateSystem: DateSystem = DateSystem.Excel1900
  ): Either[EvalError, Int] =
    val raw = value match
      case ExprValue.Number(n) => n
      case ExprValue.Text(s) => s
      case ExprValue.Bool(b) => b
      case ExprValue.Date(d) => d
      case ExprValue.DateTime(dt) => dt
      case ExprValue.Cell(cv) => cv
      case ExprValue.Opaque(other) => other
    ScalarCoercion.coerce(s"$fnName integer argument", raw, BindingCoercion.Integer).flatMap {
      case i: Int => Right(i)
      case other =>
        Left(EvalError.TypeMismatch(s"$fnName integer argument", "integer", s"$other"))
    }

  protected def coerceToNumeric(value: CellValue)(using
    xlDateSystem: DateSystem = DateSystem.Excel1900
  ): BigDecimal =
    value match
      case CellValue.Number(n) => n
      case CellValue.Bool(b) => ArrayArithmetic.boolToNumeric(b)
      case CellValue.DateTime(dt) => summon[DateSystem].serialNumber(dt)
      case CellValue.Formula(_, Some(cached), _) => coerceToNumeric(cached)
      case _ => BigDecimal(0)

  /**
   * Extract numeric value from CellValue, handling formulas with cached results.
   *
   * GH-449: a DateTime cell yields its Excel serial — dates ARE numbers in Excel's aggregate
   * positions (=MIN/MAX over a date column are the earliest/latest date, =COUNT counts them,
   * =SUM sums the serials), mirroring TExprDecoders.decodeNumeric. Booleans stay skipped: Excel's
   * range aggregates ignore logicals, which is why this is not simply coerceToNumeric.
   */
  protected def extractNumericValue(value: CellValue)(using
    xlDateSystem: DateSystem = DateSystem.Excel1900
  ): Option[BigDecimal] =
    value match
      case CellValue.Number(n) => Some(n)
      case CellValue.DateTime(dt) => Some(summon[DateSystem].serialNumber(dt))
      case CellValue.Formula(_, Some(cached), _) => extractNumericValue(cached)
      case _ => None

  /** Extract the anchor ARef from a reference expression (cell ref, or the start of a range). */
  protected def extractARef(expr: TExpr[?]): Option[ARef] =
    expr match
      case TExpr.PolyRef(ref, _) => Some(ref)
      case TExpr.Ref(ref, _, _) => Some(ref)
      case TExpr.SheetPolyRef(_, ref, _) => Some(ref)
      case TExpr.SheetRef(_, ref, _, _) => Some(ref)
      case TExpr.RangeRef(range, _) => Some(range.start)
      case TExpr.SheetRange(_, range, _) => Some(range.start)
      case _ => None

  /**
   * GH-662: the typed `#N/A` a lookup raises when nothing matches. Left channel per the GH-344
   * charter (RANK's not-found precedent), so IFNA/ISNA/ERROR.TYPE see the code and an unguarded
   * miss promotes to a cached `#N/A` at the CellValue boundary, where the context becomes the
   * cell's reason in the recalc summary (#692). Every lookup's miss travels this one channel:
   * VLOOKUP/HLOOKUP/MATCH, LOOKUP and XMATCH (#670), XLOOKUP (#692).
   */
  protected def lookupNotFound(context: String): EvalError =
    EvalError.ErrorValue(CellError.NA, Some(context))

  /**
   * #692: XLOOKUP/XMATCH's match_mode (-1, 0, 1, 2) — a mode outside its table is Excel's
   * documented `#VALUE!`, for both functions alike.
   */
  protected def matchModeError(fn: String, value: Int, call: => String): Either[EvalError, Unit] =
    lookupModeError(fn, "match_mode", Set(-1, 0, 1, 2), "-1, 0, 1 or 2", value, call)

  /** #692: XLOOKUP/XMATCH's search_mode (1, -1, 2, -2), as [[matchModeError]]. */
  protected def searchModeError(fn: String, value: Int, call: => String): Either[EvalError, Unit] =
    lookupModeError(fn, "search_mode", Set(-2, -1, 1, 2), "1, -1, 2 or -2", value, call)

  /** `call` is by name: the rendered call is built only for the diagnostic of a bad mode. */
  private def lookupModeError(
    fn: String,
    label: String,
    allowed: Set[Int],
    spelled: String,
    value: Int,
    call: => String
  ): Either[EvalError, Unit] =
    if allowed.contains(value) then Right(())
    else
      Left(
        EvalError.ErrorValue(CellError.Value, Some(s"$fn: $label $value is not $spelled: $call"))
      )

  /**
   * One rendering of a lookup value for the lookup diagnostics (the call echoed in the context).
   */
  protected def renderLookupValue(value: ExprValue)(using
    xlDateSystem: DateSystem = DateSystem.Excel1900
  ): String = value match
    case ExprValue.Text(s) => s
    // #665: the one number → text rule, so a diagnostic never says `999.0` where `&` says `999`
    case ExprValue.Number(n) => ScalarCoercion.numberText(n)
    case ExprValue.Bool(b) => renderBoolean(b)
    // unreachable after normalizeLookupValue (dates become serials); rendered as `&` would
    case ExprValue.Date(d) => ScalarCoercion.dateSerialText(d)
    case ExprValue.DateTime(dt) => ScalarCoercion.dateSerialText(dt)
    // a blank renders empty and an error as its code, never the case-class toString ("Empty")
    case ExprValue.Cell(cv) => com.tjclp.xl.display.NumFmtFormatter.generalText(cv)
    case ExprValue.Opaque(other) => other.toString

  /** Excel's spelling of a logical in the lookup diagnostics (range_lookup, a boolean key). */
  protected def renderBoolean(b: Boolean): String = if b then "TRUE" else "FALSE"

  /**
   * #670(a): an error-typed lookup_value is the lookup's answer — `VLOOKUP(1/0,…)` is `#DIV/0!`,
   * whatever the table holds and whatever XLOOKUP's if_not_found says (LibreOffice agrees). Takes a
   * value already passed through [[normalizeLookupValue]], so a cached error is seen too.
   */
  protected def lookupValueError(fn: String, lookup: ExprValue): Either[EvalError, Unit] =
    lookup match
      case ExprValue.Cell(CellValue.Error(err)) =>
        Left(EvalError.ErrorValue(err, Some(s"$fn: lookup_value is ${err.toExcel}")))
      case _ => Right(())

  /**
   * A key as the lookup planes compare it: a cached formula's value, a date as its serial, rich
   * text as its plain text.
   */
  private def lookupKey(cv: CellValue)(using DateSystem): CellValue = cv match
    case CellValue.Formula(_, Some(cached), _) => lookupKey(cached)
    case CellValue.DateTime(dt) => CellValue.Number(summon[DateSystem].serialNumber(dt))
    case CellValue.RichText(rt) => CellValue.Text(rt.toPlainText)
    case other => other

  /** The comparison plane of a key or lookup value: numbers, text and logicals never cross. */
  private def lookupPlane(cv: CellValue): Option[Int] = cv match
    case CellValue.Number(_) => Some(0)
    case CellValue.Text(_) => Some(1)
    case CellValue.Bool(_) => Some(2)
    case _ => None

  /**
   * #670(g): how a key compares with the lookup value in the approximate modes — numbers with
   * numbers (dates as serials), text with text case-insensitively (the ordering `<` uses), logicals
   * with logicals. A key of another plane — blank, error, numeric text against a number — is None
   * and skipped, as Excel's approximate modes skip it (`VLOOKUP("25",A1:B5,2,TRUE)` over numbers is
   * `#N/A` in LibreOffice too).
   */
  private def compareLookupKey(cv: CellValue, lookup: ExprValue)(using DateSystem): Option[Int] =
    val lookupCell = lookup match
      case ExprValue.Number(n) => Some(CellValue.Number(n))
      case ExprValue.Text(s) => Some(CellValue.Text(s))
      case ExprValue.Bool(b) => Some(CellValue.Bool(b))
      case _ => None
    val key = lookupKey(cv)
    lookupCell
      .filter(l => lookupPlane(l).isDefined && lookupPlane(l) == lookupPlane(key))
      .flatMap(l => ArrayArithmetic.compareCellValues(key, l).toOption)
      .map(Integer.signum)

  /**
   * #670(g): the approximate search every lookup shares, over `keys` in search order (position,
   * value): the key closest to the lookup value on the side `direction` allows (-1: the largest key
   * ≤ it; 1: the smallest key ≥ it), an equal key being the closest. `lastOnTie` picks among equal
   * keys: the binary-search family (VLOOKUP/HLOOKUP/MATCH/LOOKUP over sorted data) lands on the
   * last of a run of duplicates, the linear XLOOKUP/XMATCH on the first in search order
   * (LibreOffice: `MATCH(20,{10,20,20,30},1)` is 3, `XMATCH(20,{10,20,20,30},-1)` 2).
   *
   * XLOOKUP's whole-column search (`xlookupIndex`) relies on `lastOnTie = false` keeping the FIRST
   * equal key in search order: it lets one blank stand for every position past the used range.
   * Change the tie rule and that stand-in must change with it.
   */
  protected def approximateMatch(
    keys: Seq[(Int, CellValue)],
    lookup: ExprValue,
    direction: Int,
    lastOnTie: Boolean
  )(using xlDateSystem: DateSystem = DateSystem.Excel1900): Option[Int] =
    keys
      .flatMap { case (pos, cv) =>
        compareLookupKey(cv, lookup)
          .filter(c => c == 0 || c == direction)
          .map(_ => (pos, lookupKey(cv)))
      }
      .foldLeft(Option.empty[(Int, CellValue)]) { (best, candidate) =>
        best match
          case None => Some(candidate)
          case Some((_, bestKey)) =>
            val order = ArrayArithmetic.compareCellValues(candidate._2, bestKey).getOrElse(0)
            val closer = if direction < 0 then order > 0 else order < 0
            if closer || (order == 0 && lastOnTie) then Some(candidate) else best
      }
      .map(_._1)

  /**
   * GH-467: normalize a lookup value for MATCH/XLOOKUP comparison. Cell-ref lookup values arrive as
   * ExprValue.Cell and must be dereferenced to their underlying scalar before comparing (the
   * literal `"k2"` and a ref to a cell holding `"k2"` must behave identically); date/datetime
   * lookup values coerce to their Excel serial — dates ARE numbers in Excel's comparison plane
   * (mirroring GH-449's dateTimeToExcelSerial coercion at numeric boundaries).
   */
  protected def normalizeLookupValue(value: ExprValue)(using
    xlDateSystem: DateSystem = DateSystem.Excel1900
  ): ExprValue =
    value match
      case ExprValue.Cell(CellValue.Number(n)) => ExprValue.Number(n)
      case ExprValue.Cell(CellValue.Text(s)) => ExprValue.Text(s)
      case ExprValue.Cell(CellValue.RichText(rt)) => ExprValue.Text(rt.toPlainText)
      case ExprValue.Cell(CellValue.Bool(b)) => ExprValue.Bool(b)
      case ExprValue.Cell(CellValue.DateTime(dt)) =>
        ExprValue.Number(summon[DateSystem].serialNumber(dt))
      case ExprValue.Cell(CellValue.Formula(_, Some(cached), _)) =>
        normalizeLookupValue(ExprValue.Cell(cached))
      case ExprValue.Date(d) =>
        ExprValue.Number(summon[DateSystem].serialNumber(d.atStartOfDay()))
      case ExprValue.DateTime(dt) =>
        ExprValue.Number(summon[DateSystem].serialNumber(dt))
      case other => other

  /**
   * GH-467: exact equality for the lookup plane, over a lookup value already passed through
   * [[normalizeLookupValue]]. Total and blank-safe: a blank cell matches nothing (a default-equal
   * fallback here made blanks "match" every lookup value, shifting MATCH positions over ranges with
   * holes), mismatched types match nothing (`"10"` never finds 10, nor 1 TRUE), DateTime cells
   * compare by their Excel serial so date lookups find date columns, and rich text is text
   * ([[ScalarCoercion.cellText]], #775).
   */
  protected def matchesLookupExact(cv: CellValue, lookup: ExprValue)(using
    xlDateSystem: DateSystem = DateSystem.Excel1900
  ): Boolean =
    (cv, lookup) match
      case (CellValue.Number(n), ExprValue.Number(v)) => n == v
      case (CellValue.DateTime(dt), ExprValue.Number(v)) =>
        summon[DateSystem].serialNumber(dt) == v
      case (CellValue.Bool(b), ExprValue.Bool(v)) => b == v
      case (CellValue.Formula(_, Some(cached), _), v) => matchesLookupExact(cached, v)
      case (key, ExprValue.Text(v)) => ScalarCoercion.cellText(key).exists(_.equalsIgnoreCase(v))
      case _ => false

  /** Validate that two ranges have the same dimensions. */
  protected def validateDimensions(
    range1: CellRange,
    range2: CellRange,
    fnName: String,
    range1Name: String,
    range2Name: String
  ): Either[EvalError, Unit] =
    if range1.width != range2.width || range1.height != range2.height then
      Left(
        EvalError.EvalFailed(
          s"$fnName: $range1Name and $range2Name must have same dimensions " +
            s"(${range1.height}×${range1.width} vs ${range2.height}×${range2.width})",
          Some(s"$fnName(${range1.toA1}, ..., ${range2.toA1})")
        )
      )
    else Right(())
