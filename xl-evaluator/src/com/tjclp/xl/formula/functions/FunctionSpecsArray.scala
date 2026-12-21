package com.tjclp.xl.formula.functions

import com.tjclp.xl.formula.ast.TExpr
import com.tjclp.xl.formula.eval.{
  ArrayResult,
  CriteriaKeys,
  EvalError,
  Evaluator,
  RangeOperand,
  ScalarCoercion
}
import com.tjclp.xl.formula.parser.FormulaParser
import com.tjclp.xl.formula.Arity

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row, SheetName}
import com.tjclp.xl.cells.{CellValue, CellError}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.syntax.*

/**
 * Array function specifications (TRANSPOSE, etc.).
 *
 * These functions return ArrayResult which can be "spilled" into adjacent cells when evaluated as
 * array formulas.
 */
trait FunctionSpecsArray extends FunctionSpecsBase:

  /**
   * TRANSPOSE(array)
   *
   * Transposes a range, swapping rows and columns.
   *
   * Example:
   *   - TRANSPOSE(A1:C2) with 2 rows × 3 cols returns 3 rows × 2 cols
   *   - Input: [[1,2,3],[4,5,6]] → Output: [[1,4],[2,5],[3,6]]
   */
  val transpose: FunctionSpec[ArrayResult] { type Args = UnaryRange } =
    FunctionSpec.simple[ArrayResult, UnaryRange]("TRANSPOSE", Arity.one) { (location, ctx) =>
      ctx.resolveRange(location).flatMap { case (targetSheet, range) =>
        readRangeArray(range, targetSheet, ctx).map(_.transpose)
      }
    }

  /**
   * OFFSET(reference, rows, cols, [height], [width])
   *
   * Returns the range `rows`/`cols` away from the base reference, on the base's sheet, sized
   * height×width (each defaults to the base's own, as in Excel: `OFFSET(A2:A5,0,1)` is B2:B5). The
   * base is any reference: a cell or range, either on another sheet, a defined name bound to one or
   * computing one (a dynamic range), or a function returning one (`OFFSET(INDEX(A:B,0,2),1,0)`).
   * OFFSET returns a reference ([[FunctionSpec.reference]]): whole in a reference position
   * (`SUM(OFFSET(…))`, `ROWS(OFFSET(…))`), its values in array mode (a whole column bounded to the
   * sheet's used range, as INDIRECT bounds "A:A"), and intersected in a plain cell's value
   * position. Out-of-bounds or non-positive size yields #REF!.
   *
   * GH-301: dynamic by default. #792: a literal window also declares its exact geometry. Only the
   * workbook graph can prove that recording those edges is safe for a particular reader.
   */
  val offset: FunctionSpec[ArrayResult] { type Args = OffsetArgs } =
    FunctionSpec.referencing[ArrayResult, OffsetArgs](
      "OFFSET",
      Arity.Range(3, 5),
      flags = FunctionFlags(dynamicDeps = true),
      envelope = Some(offsetEnvelope)
    )((args, ctx) => offsetReference(args, ctx).map(_.merge)) { (args, ctx) =>
      offsetReference(args, ctx).flatMap(
        referencedValue(_, ctx)(ref => materializeBounded(ref.range, ref.sheet, ctx))
      )
    }

  /**
   * #792: a written reference and literal integers, including the parser's `0 - n` for `-n`. Leave
   * computed bases, coercions and arithmetic to evaluation. Test both far edges in Long before
   * constructing either corner, even for an Int.MaxValue displacement or size.
   */
  private def offsetEnvelope(
    args: OffsetArgs,
    of: ReferenceOperators.Operand => ReferenceOperators.Envelope,
    at: Option[ARef]
  ): ReferenceOperators.Envelope =
    import ReferenceOperators.Envelope
    def literal(e: TExpr[Int]): Option[Int] = e match
      case TExpr.Lit(n: Int) => Some(n)
      case TExpr.UnaryPlus(inner) => literal(inner)
      case TExpr.ToInt(TExpr.Sub(TExpr.Lit(z), TExpr.Lit(n)))
          if z.signum == 0 && n.signum >= 0 && n.isValidInt =>
        Some(-n.toInt)
      case _ => None
    def size(slot: Option[TExpr[Int]], default: Int): Option[Int] =
      unlessOmitted(slot).fold(Option(default))(literal)

    val (base, rows, cols, height, width) = args
    val window = for
      reader <- at
      location <- offsetLocation(base)
      (sheet, range) <- ReferenceOperators.staticShape(location)
      dy <- literal(rows)
      dx <- literal(cols)
      h <- size(height, range.height)
      w <- size(width, range.width)
      row = range.rowStart.index0.toLong + dy
      col = range.colStart.index0.toLong + dx
      if h > 0 && w > 0 && row >= 0 && col >= 0 &&
        row + h - 1 <= Row.MaxIndex0 && col + w - 1 <= Column.MaxIndex0
      box = CellRange(
        ARef.from0(col.toInt, row.toInt),
        ARef.from0((col + w - 1).toInt, (row + h - 1).toInt)
      )
      if sheet.isDefined || !box.contains(reader)
    yield Envelope.Exact(Vector((sheet, box)), covered = true)
    window.getOrElse(Envelope.Unknown)

  /** The reference OFFSET returns, or the `#REF!` it computes instead. */
  private def offsetReference(
    args: OffsetArgs,
    ctx: EvalContext
  ): Either[EvalError, Either[ArrayResult, RangeOperand]] =
    val (refExpr, rowsExpr, colsExpr, hSlot, wSlot) = args
    // GH-654: `OFFSET(A1,0,0,,2)` — an empty height/width is omitted (an explicit 0 is #REF!)
    val hOpt = unlessOmitted(hSlot)
    val wOpt = unlessOmitted(wSlot)
    for
      base <- offsetBase(refExpr, ctx)
      RangeOperand(target, reference) = base
      dRows <- ctx.evalExpr(rowsExpr)
      dCols <- ctx.evalExpr(colsExpr)
      // Excel: an omitted height or width is the base reference's own
      height <- hOpt.map(e => ctx.evalExpr(e)).getOrElse(Right(reference.height))
      width <- wOpt.map(e => ctx.evalExpr(e)).getOrElse(Right(reference.width))
    yield
      val r0 = reference.rowStart.index0 + dRows
      val c0 = reference.colStart.index0 + dCols
      if height < 1 || width < 1 ||
        r0 < 0 || c0 < 0 ||
        r0 + height - 1 > Row.MaxIndex0 || c0 + width - 1 > Column.MaxIndex0
      then Left(ArrayResult.single(CellValue.Error(CellError.Ref)))
      else
        Right(
          RangeOperand(
            target,
            CellRange(ARef.from0(c0, r0), ARef.from0(c0 + width - 1, r0 + height - 1))
          )
        )

  /**
   * The reference OFFSET moves from. A written reference or a name bound to one resolves directly;
   * anything else — a name computing a reference, a function returning one — is evaluated for its
   * reference. A base that denotes no reference is `#VALUE!`, as in Excel; a literal that cannot be
   * one stays the loud failure it always was.
   */
  @SuppressWarnings(Array("org.wartremover.warts.AsInstanceOf"))
  private def offsetBase(expr: TExpr[?], ctx: EvalContext): Either[EvalError, RangeOperand] =
    def computed: Either[EvalError, RangeOperand] =
      ctx.evalReference(expr.asInstanceOf[TExpr[Any]]).flatMap {
        case ref: RangeOperand => Right(ref)
        case other => Left(notABase(other))
      }
    offsetLocation(expr) match
      case Some(location: TExpr.RangeLocation.Name) =>
        Evaluator.resolveRangeLocation(location, ctx.sheet, ctx.workbook) match
          case Right((target, range)) => Right(RangeOperand(target, range))
          case Left(_) => computed
      case Some(location) =>
        Evaluator
          .resolveRangeLocation(location, ctx.sheet, ctx.workbook)
          .map((target, range) => RangeOperand(target, range))
      case None if computesReference(expr) => computed
      case None =>
        Left(EvalError.EvalFailed("OFFSET requires a cell reference", Some("OFFSET(...)")))

  /** A written reference, or a defined name, as OFFSET's base. None for any other argument. */
  private def offsetLocation(expr: TExpr[?]): Option[TExpr.RangeLocation] = expr match
    case TExpr.Ref(at, _, _) => Some(TExpr.RangeLocation.Local(CellRange(at, at)))
    case TExpr.PolyRef(at, _) => Some(TExpr.RangeLocation.Local(CellRange(at, at)))
    case TExpr.SheetRef(sheet, at, _, _) =>
      Some(TExpr.RangeLocation.CrossSheet(sheet, CellRange(at, at)))
    case TExpr.SheetPolyRef(sheet, at, _) =>
      Some(TExpr.RangeLocation.CrossSheet(sheet, CellRange(at, at)))
    case TExpr.RangeRef(range, form) => Some(TExpr.RangeLocation.Local(range, form))
    case TExpr.SheetRange(sheet, range, form) =>
      Some(TExpr.RangeLocation.CrossSheet(sheet, range, form))
    case TExpr.NameRef(name) => Some(TExpr.RangeLocation.Name(name, None))
    case TExpr.SheetNameRef(qualifier, name) =>
      Some(TExpr.RangeLocation.Name(name, Some(qualifier)))
    case TExpr.Coerced(inner, _) => offsetLocation(inner)
    case _ => None

  /**
   * A computed base that is no reference: the error value it computed (INDIRECT's #REF!), else
   * #VALUE!.
   */
  private def notABase(value: Any): EvalError = value match
    case ar: ArrayResult if ar.rows == 1 && ar.cols == 1 => notABase(ar(0, 0))
    case CellValue.Error(err) => EvalError.ErrorValue(err)
    case _ => EvalError.ErrorValue(CellError.Value, Some("OFFSET: the base is not a reference"))

  /** An argument that may evaluate to a reference: a call, a LET name, a LET. */
  private def computesReference(expr: TExpr[?]): Boolean = expr match
    case _: TExpr.Call[?] | _: TExpr.BindingRef | _: TExpr.CoercedBindingRef[?] | _: TExpr.Let[?] =>
      true
    case TExpr.Coerced(inner, _) => computesReference(inner)
    case _ => false

  /**
   * A range's values, a whole column or row bounded to the sheet's used range (the empty array when
   * the two do not meet): cells past the used range are blank either way, so the cost follows the
   * data rather than the reference.
   */
  private def materializeBounded(
    range: CellRange,
    target: Sheet,
    ctx: EvalContext
  ): Either[EvalError, ArrayResult] =
    boundedToUsed(range, target, ctx) match
      case None => Right(ArrayResult.empty)
      case Some(r) => readRangeArray(r, target, ctx)

  /**
   * INDIRECT(ref_text, [a1])
   *
   * GH-274: resolves A1-style text ("B5", "A1:B10", "$A$1", "A:A", "Sheet2!A1", "'My Sheet'!A1") to
   * a reference at evaluation time. Returned as an ArrayResult (the OFFSET mechanism), so it
   * collapses to a scalar when 1×1, composes with aggregates (SUM(INDIRECT(...))), broadcasts in
   * array arithmetic, and spills standalone. Unresolvable, non-reference, or out-of-grid text is
   * the #REF! VALUE (total — never a thrown exception). Full column/row text is bounded to the
   * target sheet's used range; resolved ranges are capped at 1,048,576 cells. R1C1 mode (a1=FALSE)
   * is a documented-unsupported evaluation error: the cell stays uncached so Excel computes the
   * true value on open (deliberately NOT #REF! — a valid R1C1 string is not an invalid reference).
   *
   * Dependency semantics: the static graph sees only INDIRECT's arguments (e.g. A1 in
   * `=INDIRECT(A1)`), never its resolved target — see `DependencyGraph.dynamicCells` and the
   * deferred-bucket ordering in `WorkbookEvaluator.recalcSheet`.
   */
  val indirect: FunctionSpec[ArrayResult] { type Args = IndirectArgs } =
    FunctionSpec.referencing[ArrayResult, IndirectArgs](
      "INDIRECT",
      Arity.Range(1, 2),
      flags = FunctionFlags(dynamicDeps = true)
    )((args, ctx) => indirectReference(args, ctx).map(_.merge)) { (args, ctx) =>
      indirectReference(args, ctx).flatMap(
        referencedValue(_, ctx)(ref => materializeWhole(ref.range, ref.sheet, ctx))
      )
    }

  /** The reference INDIRECT's text names, or the `#REF!` it computes instead. */
  private def indirectReference(
    args: IndirectArgs,
    ctx: EvalContext
  ): Either[EvalError, Either[ArrayResult, RangeOperand]] =
    val (refTextExpr, a1Opt) = args
    for
      refText <- ctx.evalExpr(refTextExpr)
      a1 <- a1Opt.map(e => ctx.evalExpr(e)).getOrElse(Right(true))
      result <-
        if !a1 then
          Left(
            EvalError.EvalFailed(
              "INDIRECT: R1C1 reference style (a1=FALSE) is not supported",
              Some(s"INDIRECT(\"$refText\", FALSE)")
            )
          )
        else resolveIndirect(refText.trim, ctx)
    yield result

  /** Maximum number of cells INDIRECT will materialize (SEQUENCE-guard parity). */
  private val MaxIndirectCells = ArrayResult.MaxCells

  /** The #REF! VALUE result (Excel parity for unresolvable ref_text — not an eval failure). */
  private def indirectRefError: Either[EvalError, Either[ArrayResult, RangeOperand]] =
    Right(Left(ArrayResult.single(CellValue.Error(CellError.Ref))))

  /**
   * Resolve INDIRECT ref_text to the reference it names.
   *
   * Reuses FormulaParser (anchors, full columns/rows, quoted sheet names, grid bounds, GH-56
   * nesting cap all inherited) and whitelists the parsed AST down to reference shapes. Any other
   * shape — literals, expressions, calls, defined names, external-workbook or structured references
   * — is #REF!. A sheet name that fails workbook lookup is also #REF! (the name is data; deliberate
   * divergence from SheetRef's config-style error). Qualified text WITHOUT a workbook context is a
   * config error (Left), matching cross-sheet reference behavior.
   */
  private def resolveIndirect(
    text: String,
    ctx: EvalContext
  ): Either[EvalError, Either[ArrayResult, RangeOperand]] =
    if text.isEmpty then indirectRefError
    else
      FormulaParser.parse("=" + text) match
        case Left(_) => indirectRefError
        case Right(expr) =>
          whitelistedReference(expr) match
            case None => indirectRefError
            case Some((None, range)) => Right(Right(RangeOperand(ctx.sheet, range)))
            case Some((Some(sheetName), range)) =>
              ctx.workbook match
                case None => Left(Evaluator.missingWorkbookError(text, isRange = true))
                case Some(wb) =>
                  wb(sheetName) match
                    case Left(_) => indirectRefError
                    case Right(target) => Right(Right(RangeOperand(target, range)))

  /** Whitelist a parsed AST down to (optional sheet, range); None for any non-reference shape. */
  private def whitelistedReference(expr: TExpr[?]): Option[(Option[SheetName], CellRange)] =
    expr match
      case TExpr.Ref(at, _, _) => Some((None, CellRange(at, at)))
      case TExpr.PolyRef(at, _) => Some((None, CellRange(at, at)))
      case TExpr.RangeRef(range, _) => Some((None, range))
      case TExpr.SheetRef(sheet, at, _, _) => Some((Some(sheet), CellRange(at, at)))
      case TExpr.SheetPolyRef(sheet, at, _) => Some((Some(sheet), CellRange(at, at)))
      case TExpr.SheetRange(sheet, range, _) => Some((Some(sheet), range))
      case _ => None

  /**
   * Bound (full column/row → used range), cap, and materialize the resolved range.
   *
   * A full column/row over an empty sheet collapses to the empty array (SUM → 0, the GH-192
   * `CellRange.empty` convention). The cell cap rejects huge non-full ranges BEFORE materializing —
   * anti-OOM, totality preserved as a Left.
   */
  private def materializeWhole(
    range: CellRange,
    target: Sheet,
    ctx: EvalContext
  ): Either[EvalError, ArrayResult] =
    boundedToUsed(range, target, ctx) match
      case None => Right(ArrayResult.empty)
      case Some(r) =>
        if r.width.toLong * r.height.toLong > MaxIndirectCells then
          Left(EvalError.EvalFailed("INDIRECT: resolved range exceeds 1,048,576 cells", None))
        else readRangeArray(r, target, ctx)

  /**
   * SEQUENCE(rows, [cols], [start], [step])
   *
   * Generates a row-major grid of sequential numbers. Defaults: cols=1, start=1, step=1.
   */
  val sequence: FunctionSpec[ArrayResult] { type Args = SequenceArgs } =
    FunctionSpec.simple[ArrayResult, SequenceArgs]("SEQUENCE", Arity.Range(1, 4)) { (args, ctx) =>
      val (rowsExpr, colsSlot, startSlot, stepSlot) = args
      // GH-654: `SEQUENCE(3,,5)` is 5,6,7 — an empty slot is omitted (an explicit 0 is an error)
      val colsOpt = unlessOmitted(colsSlot)
      val startOpt = unlessOmitted(startSlot)
      val stepOpt = unlessOmitted(stepSlot)
      for
        nRows <- ctx.evalExpr(rowsExpr)
        nCols <- colsOpt.map(e => ctx.evalExpr(e)).getOrElse(Right(1))
        start <- startOpt.map(e => ctx.evalExpr(e)).getOrElse(Right(BigDecimal(1)))
        step <- stepOpt.map(e => ctx.evalExpr(e)).getOrElse(Right(BigDecimal(1)))
        result <-
          if nRows < 1 || nCols < 1 then
            Left(EvalError.EvalFailed("SEQUENCE: rows and columns must be >= 1", None))
          else if nRows.toLong * nCols.toLong > ArrayResult.MaxCells then
            Left(EvalError.EvalFailed("SEQUENCE: result exceeds 1,048,576 cells", None))
          else
            val values = (0 until nRows).toVector.map { r =>
              (0 until nCols).toVector.map { c =>
                (CellValue.Number(start + step * BigDecimal(r * nCols + c)): CellValue)
              }
            }
            Right(ArrayResult(values))
      yield result
    }

  /**
   * SORT(array, [sort_index], [sort_order])
   *
   * Sorts the rows of a range by a 1-based column index (default 1). sort_order 1 = ascending
   * (default), -1 = descending. Sort key: numbers < text (case-insensitive) < booleans < errors;
   * blank keys come LAST in both directions and ties keep their source order, as in Excel and in
   * `Sheet.sort` (GH-596). An empty slot is an omitted one: `SORT(rng,,-1)` sorts by the first
   * column (GH-654).
   */
  val sortFn: FunctionSpec[ArrayResult] { type Args = SortArgs } =
    FunctionSpec.simple[ArrayResult, SortArgs]("SORT", Arity.Range(1, 3)) { (args, ctx) =>
      val (location, idxSlot, orderSlot) = args
      val idxOpt = unlessOmitted(idxSlot)
      val orderOpt = unlessOmitted(orderSlot)
      for
        sortIndex <- idxOpt.map(e => ctx.evalExpr(e)).getOrElse(Right(1))
        sortOrder <- orderOpt.map(e => ctx.evalExpr(e)).getOrElse(Right(1))
        resolved <- ctx.resolveRange(location)
        (targetSheet, range) = resolved
        matrix <- extractRangeAsMatrixEval(range, targetSheet, ctx)
        result <-
          val width = matrix.headOption.map(_.size).getOrElse(0)
          val colIdx = sortIndex - 1
          if matrix.isEmpty then Right(ArrayResult(matrix))
          else if colIdx < 0 || colIdx >= width then
            Left(EvalError.EvalFailed(s"SORT: sort_index $sortIndex is outside 1..$width", None))
          else
            // GH-596/GH-654: reversing the ascending result put blanks FIRST and reversed ties;
            // the comparator flips only the comparison between two non-blank keys (sortWith is
            // stable, so equal keys keep their source order either way)
            val descending = sortOrder < 0
            Right(
              ArrayResult(
                matrix.sortWith((a, b) => compareSortCells(a(colIdx), b(colIdx), descending) < 0)
              )
            )
      yield result
    }

  /**
   * UNIQUE(array, [by_col], [exactly_once])
   *
   * Returns distinct rows (or columns when by_col=TRUE), preserving first-seen order. When
   * exactly_once=TRUE, returns only the rows that occur exactly once. Text comparison is
   * case-insensitive (Excel parity).
   */
  val unique: FunctionSpec[ArrayResult] { type Args = UniqueArgs } =
    FunctionSpec.simple[ArrayResult, UniqueArgs]("UNIQUE", Arity.Range(1, 3)) { (args, ctx) =>
      val (location, byColSlot, onceSlot) = args
      // GH-654: `UNIQUE(rng,,TRUE)` — an empty slot is omitted, like SORT's and FILTER's
      val byColOpt = unlessOmitted(byColSlot)
      val onceOpt = unlessOmitted(onceSlot)
      for
        byCol <- byColOpt.map(e => ctx.evalExpr(e)).getOrElse(Right(false))
        exactlyOnce <- onceOpt.map(e => ctx.evalExpr(e)).getOrElse(Right(false))
        resolved <- ctx.resolveRange(location)
        (targetSheet, range) = resolved
        matrix0 <- extractRangeAsMatrixEval(range, targetSheet, ctx)
      yield
        val matrix = if byCol then matrix0.transpose else matrix0
        val resultRows =
          if exactlyOnce then
            val keys = matrix.map(_.map(cellKey))
            val counts = keys.groupBy(identity).view.mapValues(_.size).toMap
            matrix.zip(keys).collect { case (row, k) if counts.getOrElse(k, 0) == 1 => row }
          else
            matrix
              .foldLeft((Vector.empty[Vector[CellValue]], Set.empty[Vector[String]])) {
                case ((acc, seen), row) =>
                  val k = row.map(cellKey)
                  if seen.contains(k) then (acc, seen) else (acc :+ row, seen + k)
              }
              ._1
        ArrayResult(if byCol then resultRows.transpose else resultRows)
    }

  /**
   * FILTER(array, include, [if_empty])
   *
   * Keeps the rows of `array` whose corresponding entry in `include` is truthy (TRUE or a non-zero
   * number); a one-row `include` as wide as `array` keeps columns instead. GH-580: `include` is
   * either a range of precomputed flags or any array-valued expression — the canonical Excel
   * spelling `B1:B3>1`, `(A1:A3="x")*(B1:B3>0)`, a call returning an array — evaluated elementwise
   * through the same machinery as SUMPRODUCT. An `include` whose shape matches neither the rows nor
   * the columns of `array` is `#VALUE!`, as in Excel. When both match — a one-row array with a 1×1
   * include (`FILTER(A1:C1,D1)`) — the row rule wins and the flag keeps or drops the whole row; the
   * branch order below is that choice. Returns `if_empty` (or #N/A) when nothing matches.
   */
  val filterFn: FunctionSpec[ArrayResult] { type Args = FilterArgs } =
    FunctionSpec.simple[ArrayResult, FilterArgs]("FILTER", Arity.Range(2, 3)) { (args, ctx) =>
      val (arrayLoc, includeArg, ifEmptySlot) = args
      // GH-654: `FILTER(a,i,)` — an empty if_empty is omitted (Excel errors on no match, it does
      // not return a blank)
      val ifEmptyOpt = unlessOmitted(ifEmptySlot)
      def ifEmpty: Either[EvalError, ArrayResult] =
        ifEmptyOpt match
          case Some(expr) => evalValue(ctx, expr).map(v => ArrayResult.single(toCellValue(v)))
          case None => Right(ArrayResult.single(CellValue.Error(CellError.NA)))
      for
        resolvedArray <- ctx.resolveRange(arrayLoc)
        (arraySheet, arrayRange) = resolvedArray
        matrix <- extractRangeAsMatrixEval(arrayRange, arraySheet, ctx)
        include <- includeArg match
          case Left(includeLoc) =>
            ctx.resolveRange(includeLoc).flatMap { case (includeSheet, includeRange) =>
              extractRangeAsMatrixEval(includeRange, includeSheet, ctx)
            }
          // GH-654: a bare cell (`=FILTER(A1:C1,D1)`) arrives as an unresolved PolyRef —
          // evalMaybeArrayArg resolves it to its 1×1 value like every other array-aware slot
          case Right(expr) =>
            evalMaybeArrayArg(ctx, expr).flatMap(toCellArray(_).toDense("FILTER include"))
        result <-
          val rows = matrix.size
          val cols = matrix.headOption.map(_.size).getOrElse(0)
          val includeRows = include.size
          val includeCols = include.headOption.map(_.size).getOrElse(0)
          if includeRows == rows && includeCols == 1 then
            val flags = include.map(row => row.headOption.exists(isTruthy))
            val kept = matrix.zip(flags).collect { case (row, true) => row }
            if kept.nonEmpty then Right(ArrayResult(kept)) else ifEmpty
          else if includeRows == 1 && includeCols == cols then
            val flags = include.headOption.getOrElse(Vector.empty).map(isTruthy)
            if flags.exists(identity) then
              Right(ArrayResult(matrix.map(row => row.zip(flags).collect { case (v, true) => v })))
            else ifEmpty
          else
            Left(
              EvalError.ErrorValue(
                CellError.Value,
                Some(
                  s"FILTER: include is ${includeRows}x$includeCols but array is ${rows}x$cols"
                )
              )
            )
      yield result
    }

  /**
   * Sort key: numbers (by value) < text (case-insensitive; rich text by its plain text, #775) <
   * booleans < everything else.
   */
  private def cellSortKey(cv: CellValue): (Int, BigDecimal, String) =
    cv match
      case CellValue.Number(n) => (0, n, "")
      case CellValue.Bool(b) => (2, if b then BigDecimal(1) else BigDecimal(0), "")
      case CellValue.Formula(_, Some(c), _) => cellSortKey(c)
      case other =>
        ScalarCoercion
          .cellText(other)
          .fold((3, BigDecimal(0), ""))(s => (1, BigDecimal(0), s.toLowerCase))

  /** GH-596: a blank key is excluded from the ordering and appended, in both directions. */
  private def isBlankSortValue(cv: CellValue): Boolean =
    cv match
      case CellValue.Empty => true
      case CellValue.Formula(_, Some(c), _) => isBlankSortValue(c)
      case _ => false

  private val sortKeyOrdering: Ordering[(Int, BigDecimal, String)] =
    Ordering.Tuple3[Int, BigDecimal, String]

  /**
   * SORT's key comparison: blanks last whatever the direction, the direction applied only between
   * two non-blank keys (the rule `Sheet.sort` follows, GH-596).
   */
  private def compareSortCells(a: CellValue, b: CellValue, descending: Boolean): Int =
    (isBlankSortValue(a), isBlankSortValue(b)) match
      case (true, true) => 0
      case (true, false) => 1
      case (false, true) => -1
      case (false, false) =>
        val cmp = sortKeyOrdering.compare(cellSortKey(a), cellSortKey(b))
        if descending then -cmp else cmp

  /**
   * Canonical equality key for UNIQUE (case-insensitive text, rich text by its plain text (#775),
   * normalized numbers).
   */
  private def cellKey(cv: CellValue): String =
    cv match
      case CellValue.Number(n) => "n:" + CriteriaKeys.numberText(n)
      case CellValue.Bool(b) => "b:" + b
      case CellValue.Empty => "e:"
      case CellValue.Formula(_, Some(c), _) => cellKey(c)
      case other => ScalarCoercion.cellText(other).fold("o:" + other.toString)("t:" + _.toLowerCase)

  /** Truthiness for FILTER include flags. */
  private def isTruthy(cv: CellValue): Boolean =
    cv match
      case CellValue.Bool(b) => b
      case CellValue.Number(n) => n.signum != 0
      case CellValue.Formula(_, Some(c), _) => isTruthy(c)
      case _ => false
