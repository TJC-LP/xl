package com.tjclp.xl.formula.functions

import com.tjclp.xl.cells.DateSystem
import com.tjclp.xl.formula.ast.{BindingCoercion, TExpr, ExprValue}
import com.tjclp.xl.formula.eval.{ArrayResult, DateText, EvalError, RangeOperand, ScalarCoercion}
import com.tjclp.xl.formula.parser.ParseError
import com.tjclp.xl.formula.{Clock, Arity}

import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.cells.{Cell, CellError, CellValue}
import java.time.LocalDate
import scala.util.control.NonFatal

/**
 * GH-388: containment for numeric blowups in financial math.
 *
 * Newton–Raphson divergence can push BigDecimal scales past `Int.MaxValue`
 * (`java.lang.ArithmeticException` from `checkScale`), and NaN/Infinity doubles explode in
 * `BigDecimal.apply` (`NumberFormatException`). Totality requires those to surface as a contained
 * per-cell result — never as an exception unwinding `recalculate()`. Same precedent as the
 * `ArrayArithmetic.pow` guard. #670(h): the result is Excel's `#NUM!` (what it caches for an
 * overflowing or undefined financial result), like the non-convergence path.
 */
private[functions] object NumericGuard:
  def contained[A](fn: String, usage: String)(
    body: => Either[EvalError, A]
  ): Either[EvalError, A] =
    try body
    catch
      case NonFatal(_) =>
        Left(EvalError.ErrorValue(CellError.Num, Some(s"$fn diverged (numeric overflow): $usage")))

/**
 * #954: the fallback IRR and XIRR use when Newton from the guess fails (no convergence, zero slope,
 * numeric overflow). Excel still finds a rate for flows such as -100, 50 (-50%), where a Newton
 * step from 10% overshoots past -100% and runs away.
 *
 * Two stages, both bounded:
 *   1. [[brackets]] samples the NPV on a grid of `ln(1 + rate)` around the guess, outward one step
 *      at a time on each side, and yields the intervals whose ends differ in sign, nearest the
 *      guess first. Rates stay above -100%, where the NPV is continuous, so a sign change always
 *      holds a root. Sampling uses a `Double` NPV; ±Infinity counts by its sign, NaN and an exact
 *      0.0 carry none. IRR samples through [[signSafe]] (#971), which rescales a sample that
 *      underflowed, so a rate in such a range stays visible. XIRR's samples cannot all underflow
 *      (the first non-zero flow is undiscounted), and where its terms overflow its BigDecimal NPV
 *      overflows too, so it samples plainly.
 *   2. [[refine]] narrows that bracket with safeguarded Newton (`rtsafe`): a Newton step is taken
 *      only when it lands inside the bracket and is under half the step before last, otherwise the
 *      bracket is bisected. It stops at the caller's tolerance, the same one Newton uses, within
 *      [[MaxRefineIterations]] steps. A bracket it rejects (equal signs in BigDecimal) hands the
 *      search back to stage 1.
 *
 * Flows whose NPV never changes sign have no rate, and the caller keeps its `#NUM!`.
 */
private[functions] object RateSolver:
  // ±20 in ln(1 + rate) around the guess: from -99.9999998% up to ~e^20, 401 samples at most
  private val Step = 0.1
  private val MaxSteps = 200
  private val MaxRefineIterations = 100

  /**
   * Root of `f` nearest `guess`, or None when no bracket refines to a root or the guess is ≤ -100%.
   * A bracket whose ends `refine` finds equally signed in BigDecimal (a Double sample that rounded
   * the wrong way) does not end the search: the scan goes on to the next one.
   */
  def fallback(
    guess: BigDecimal,
    fDouble: Double => Double,
    f: BigDecimal => BigDecimal,
    df: BigDecimal => BigDecimal,
    tolerance: BigDecimal,
    stopAtNaN: Boolean = false
  ): Option[BigDecimal] =
    brackets(guess.toDouble, fDouble, stopAtNaN)
      .flatMap { case (lo, hi) => refine(BigDecimal(lo), BigDecimal(hi), f, df, tolerance) }
      .nextOption()

  /**
   * Sign-change intervals `(lo, hi)` (as rates, `lo < hi`), nearest `guess` first, sampled lazily.
   *
   * A crossing is a sign change between the current sample and the last SIGNED sample on the same
   * side. NaN carries no sign, and neither does an exact 0.0: in Double it is usually an underflow
   * (leading zero periods push `x^n` below the smallest Double), not a root. A true root on a grid
   * point is still bracketed by the signed samples either side of it. An overflowed sample keeps
   * its sign (with 1 + rate > 0 the dominant term decides it), so ±Infinity counts.
   */
  def brackets(
    guess: Double,
    f: Double => Double,
    stopAtNaN: Boolean = false
  ): Iterator[(Double, Double)] =
    val center = math.log1p(guess)
    if guess <= -1.0 || !center.isFinite then Iterator.empty
    else
      def rateAt(j: Int): Double = math.expm1(center + j * Step)
      def signed(v: Double): Boolean = !v.isNaN && v != 0.0
      def changes(last: Option[(Int, Double)], v: Double): Option[Int] =
        last.collect { case (j, w) if signed(v) && (w < 0.0) != (v < 0.0) => j }
      def keep(last: Option[(Int, Double)], j: Int, v: Double): Option[(Int, Double)] =
        if signed(v) then Some((j, v)) else last

      val fCenter = f(rateAt(0))
      val start = keep(None, 0, fCenter)
      // State: next step k, and the last signed sample above and below the guess. Each step
      // evaluates one point on each side and yields the crossings it closes.
      Iterator
        .unfold((1, start, start)) { case (k, above, below) =>
          // #1007: with `stopAtNaN`, a NaN sample (two overflowed terms of opposite sign) ends the
          // scan: the NPV cannot be evaluated there, and desktop Excel answers #NUM! rather than
          // reading past it to a rate far from the guess
          if k > MaxSteps || (stopAtNaN && fCenter.isNaN) then None
          else
            val fUp = f(rateAt(k))
            val fDown = f(rateAt(-k))
            if stopAtNaN && (fUp.isNaN || fDown.isNaN) then None
            else
              val up = changes(above, fUp).map(j => (rateAt(j), rateAt(k)))
              // `below` stores its grid index as -k (j ≤ 0), so its sample is rateAt(j)
              val down = changes(below, fDown).map(j => (rateAt(-k), rateAt(j)))
              Some((up.toList ++ down.toList, (k + 1, keep(above, k, fUp), keep(below, -k, fDown))))
        }
        .flatten

  /** Safeguarded Newton inside `[lo, hi]`, whose ends must bracket a root of `f`. */
  def refine(
    lo: BigDecimal,
    hi: BigDecimal,
    f: BigDecimal => BigDecimal,
    df: BigDecimal => BigDecimal,
    tolerance: BigDecimal
  ): Option[BigDecimal] =
    val zero = BigDecimal(0)
    val two = BigDecimal(2)
    val fLo = f(lo)
    val fHi = f(hi)
    if fLo == zero then Some(lo)
    else if fHi == zero then Some(hi)
    else if fLo.signum == fHi.signum then None
    else
      // Orient so that f(neg) < 0 < f(pos); neg may lie above pos.
      val (neg0, pos0) = if fLo < zero then (lo, hi) else (hi, lo)

      // rtsafe: a Newton step is taken only when it lands inside the bracket AND is less than
      // half the step before last. Otherwise the bracket is bisected, so the bracket shrinks at
      // least geometrically: on the convex side of a steep NPV, in-bracket Newton steps alone
      // can crawl far slower than bisection.
      @annotation.tailrec
      def loop(
        iter: Int,
        x: BigDecimal,
        neg: BigDecimal,
        pos: BigDecimal,
        lastStep: BigDecimal,
        stepBeforeLast: BigDecimal
      ): Option[BigDecimal] =
        if iter >= MaxRefineIterations then None
        else
          val fx = f(x)
          if fx == zero then Some(x)
          else
            val (nNeg, nPos) = if fx < zero then (x, pos) else (neg, x)
            val low = nNeg.min(nPos)
            val high = nNeg.max(nPos)
            val dfx = df(x)
            val newton =
              if dfx == zero || (two * fx).abs > (stepBeforeLast * dfx).abs then None
              else Some(x - fx / dfx).filter(n => n > low && n < high)
            val next = newton.getOrElse((low + high) / two)
            val step = (next - x).abs
            if step <= tolerance || (high - low) <= tolerance then Some(next)
            else loop(iter + 1, next, nNeg, nPos, step, lastStep)

      val width = (hi - lo).abs
      loop(0, (lo + hi) / two, neg0, pos0, width, width)

  /**
   * #971: the scan's NPV sample `Σ flows(i) / (1 + rate)^times(i)`, from `plain` unless that is 0.0
   * or NaN, which carry no sign; those are rescaled so the sign survives.
   *
   * In Double the whole NPV underflows to 0.0 over a range of rates when the schedule opens with
   * many zero periods (`x^1100` with `x = 1/(1+rate) < 1`). That sample has no sign, so a rate
   * inside the range is invisible to [[brackets]]. The rescaled sample works in log space: each
   * term is `sign · exp(ln|flow| - time · ln(1 + rate) - m)`, with `m` the largest exponent, so the
   * largest term is ±1 and the sum keeps the NPV's sign. Only the sign is used, so the scale does
   * not matter. Any other `plain` sample (±Infinity included) is returned as is, so every bracket
   * the scan already found is unchanged.
   */
  def signSafe(
    plain: Double => Double,
    flows: => Array[Double],
    times: => Array[Double]
  ): Double => Double =
    lazy val terms: (Array[Double], Array[Double], Array[Double]) =
      val fs = flows
      val ts = times
      val live = fs.indices.filter(i => fs(i) != 0.0 && fs(i).isFinite).toArray
      (
        live.map(i => math.signum(fs(i))),
        live.map(i => math.log(math.abs(fs(i)))),
        live.map(i => ts(i))
      )
    def rescaled(rate: Double): Double =
      val (signs, logs, ts) = terms
      val l = math.log1p(rate)
      val exponents = Array.tabulate(logs.length)(i => logs(i) - ts(i) * l)
      val m = exponents.foldLeft(Double.NegativeInfinity)(math.max)
      exponents.indices.foldLeft(0.0)((acc, i) => acc + signs(i) * math.exp(exponents(i) - m))
    rate =>
      val v = plain(rate)
      // ±Infinity already carries the right sign (the dominant term's), so only 0.0 and NaN are
      // rescaled: an O(n) pass of exp per sample is paid only where the sign was lost
      if v.isNaN || v == 0.0 then rescaled(rate) else v

/**
 * #670(h): a financial function's argument failure as Excel's `#NUM!` — XIRR/XNPV over values and
 * dates of different counts, IRR/XIRR without a sign change, a Newton step with no slope — so the
 * cell caches the error value (visible to IFERROR and ERROR.TYPE) instead of reading as uncached.
 */
private[functions] def numError(detail: String, usage: String): EvalError =
  EvalError.ErrorValue(CellError.Num, Some(s"$detail: $usage"))

/**
 * #964: where a cash flow or date came from — a cell of a range, or the nth element of an array.
 */
private enum FlowAt derives CanEqual:
  case At(ref: ARef)
  case Element(n: Int)

  def label: String = this match
    case At(ref) => ref.toA1
    case Element(n) => s"array element $n"

trait FunctionSpecsFinancialCashflow extends FunctionSpecsBase:
  /**
   * A cash-flow argument's cells in row-major order, each with the place its messages name: a
   * range's cells by address; #964: an array constant's elements as cells at their offset in the
   * array, named "array element n" (Excel reads both alike), as are the elements of a LET name
   * bound to an array value.
   */
  private def flowCells(
    arg: ArgSpec.ValuesArg,
    ctx: EvalContext
  ): Either[EvalError, Vector[(Cell, FlowAt)]] =
    import ctx.given
    // a LET name bound to an array value, not a reference (LET(x, {-100,50}, IRR(x))): its
    // elements, as INDEX reads such a binding
    def boundArray(location: TExpr.RangeLocation)(using DateSystem): Option[ArrayResult] =
      location match
        case TExpr.RangeLocation.Binding(name) =>
          ctx.bindings.get(name).collect { case array: ArrayResult => array }
        case _ => None
    arg match
      case ArgSpec.ValuesArg.Range(location) =>
        boundArray(location) match
          case Some(array) => Right(arrayCells(array))
          case None =>
            ctx.resolveRange(location).flatMap { case (targetSheet, range) =>
              rangeCells(targetSheet, range, ctx)
            }
      case ArgSpec.ValuesArg.Constant(expr) =>
        ctx.evalArrayExpr(expr).map(value => arrayCells(toCellArray(value)))

  /** A resolved range's cells in row-major order, each named by its address. */
  private def rangeCells(
    targetSheet: com.tjclp.xl.sheets.Sheet,
    range: CellRange,
    ctx: EvalContext
  ): Either[EvalError, Vector[(Cell, FlowAt)]] =
    val readCell = rangeCellReader(targetSheet, ctx)
    range.cellsRowMajor.foldLeft[Either[EvalError, Vector[(Cell, FlowAt)]]](
      Right(Vector.empty)
    ) { (result, at) =>
      result.flatMap(cells => readCell(at).map(value => cells :+ (Cell(at, value), FlowAt.At(at))))
    }

  /** An array's elements as cells at their offset in it, row-major, named "array element n". */
  private def arrayCells(array: ArrayResult)(using DateSystem): Vector[(Cell, FlowAt)] =
    Vector
      .tabulate(array.rows, array.cols) { (row, col) =>
        (
          Cell(ARef.from0(col, row), array(row, col)),
          FlowAt.Element(row * array.cols + col + 1)
        )
      }
      .flatten

  /**
   * Resolve before applying the function's skip policy: an unevaluated formula is never a blank.
   * NPV's documented range policy also skips Excel error VALUES; host failures stay Left.
   */
  private def numericValues(
    function: String,
    arg: ArgSpec.ValuesArg,
    ctx: EvalContext
  ): Either[EvalError, List[BigDecimal]] =
    import ctx.given
    flowCells(arg, ctx).flatMap(numbersFromCells(function, _, skipErrors = function == "NPV"))

  /**
   * `skipErrors`: NPV's range policy skips Excel error VALUES (#1102: desktop Excel returns them);
   * a computed array (#972) propagates them, as Excel does.
   */
  private def numbersFromCells(
    function: String,
    cells: Vector[(Cell, FlowAt)],
    skipErrors: Boolean
  )(using DateSystem): Either[EvalError, List[BigDecimal]] =
    Right(cells).flatMap { cells =>
      cells
        .foldLeft[Either[EvalError, List[BigDecimal]]](Right(Nil)) { case (result, (cell, at)) =>
          result.flatMap { values =>
            cell.value match
              case CellValue.Empty | CellValue.Text(_) | CellValue.RichText(_) |
                  CellValue.Bool(_) =>
                Right(values)
              case CellValue.Error(_) if skipErrors => Right(values)
              case CellValue.Error(error) => Left(EvalError.ErrorValue(error, Some(function)))
              case _ =>
                TExpr
                  .numericIn(cell)
                  .left
                  .map { error =>
                    at match
                      case FlowAt.At(ref) => EvalError.CodecFailed(ref, error)
                      // an array element has no cell: name its place, not a made-up address
                      case FlowAt.Element(_) =>
                        EvalError.ErrorValue(
                          CellError.Value,
                          Some(s"$function: invalid cash flow at ${at.label}")
                        )
                  }
                  .map(_ :: values)
          }
        }
        .map(_.reverse)
    }

  /**
   * #972: a value argument written as an expression. An array result (`SEQUENCE(3)`, a CHOOSE or IF
   * returning a range) contributes its numbers as a reference does; a scalar is one period and is
   * coerced as a value typed directly: a number, a logical, numeric text; anything else is #VALUE!,
   * an error value is that error.
   */
  private def directNumbers(
    expr: TExpr[Any],
    ctx: EvalContext
  ): Either[EvalError, List[BigDecimal]] =
    import ctx.given
    // an argument in Excel's reference class, as SUM's: a reference (a range name, a LET name, a
    // cell or range IF/CHOOSE selects) is read as a written range; any other expression is a
    // value: intersected with the formula's row in a plain cell, whole in an array formula
    ctx.evalReferenceArg(expr).flatMap {
      case RangeOperand(targetSheet, range) =>
        rangeCells(targetSheet, range, ctx).flatMap(
          numbersFromCells("NPV", _, skipErrors = true)
        )
      case array: ArrayResult =>
        numbersFromCells("NPV", arrayCells(array), skipErrors = false)
      case scalar =>
        ScalarCoercion.coerce("NPV value", scalar, BindingCoercion.Numeric).flatMap {
          case n: BigDecimal => Right(List(n))
          case other => Left(EvalError.TypeMismatch("NPV value", "number", s"$other"))
        }
    }

  /**
   * NPV's value argument: a reference or array, else (a LET or defined name holding a number)
   * direct.
   */
  private def npvNumbers(
    value: ArgSpec.NpvValue,
    ctx: EvalContext
  ): Either[EvalError, List[BigDecimal]] =
    value match
      case ArgSpec.NpvValue.Direct(expr) => directNumbers(expr, ctx)
      case ArgSpec.NpvValue.Flows(values) =>
        val asValue: Option[TExpr[?]] = values match
          case ArgSpec.ValuesArg.Range(TExpr.RangeLocation.Binding(name)) =>
            Some(TExpr.BindingRef(name))
          case ArgSpec.ValuesArg.Range(TExpr.RangeLocation.Name(name, scope)) =>
            Some(scope.fold[TExpr[?]](TExpr.NameRef(name))(TExpr.SheetNameRef(_, name)))
          case _ => None
        numericValues("NPV", values, ctx).left.flatMap(error =>
          asValue.fold[Either[EvalError, List[BigDecimal]]](Left(error))(expr =>
            directNumbers(expr.asInstanceOf[TExpr[Any]], ctx)
          )
        )

  /**
   * GH-499: validate each original pair before filtering unused rows. The Boolean: the first row's
   * amount is blank or 0 (XIRR only, #991).
   *
   * #985/#991, desktop Excel (16.115, Mac): XIRR skips a row whose amount is blank or 0, whatever
   * its date (a blank date included); XNPV reads every row, so a blank pair after the first is
   * `#NUM!`, a blank first date `#VALUE!`, and a date that is text `#VALUE!` (XIRR reads date text,
   * #956). XNPV reads a date of `=""` as 0.
   */
  private def datedValues(
    function: String,
    valuesArg: ArgSpec.ValuesArg,
    datesArg: ArgSpec.ValuesArg,
    ctx: EvalContext
  ): Either[EvalError, (List[BigDecimal], List[Long], Boolean)] =
    import ctx.given
    // Excel: differing counts are #NUM!, a value or date it cannot read #VALUE!
    def mismatched(message: String): EvalError =
      EvalError.ErrorValue(CellError.Num, Some(s"$function: $message"))
    def invalid(message: String): EvalError =
      EvalError.ErrorValue(CellError.Value, Some(s"$function: $message"))
    val isXnpv = function == "XNPV"

    def amountOf(cell: Cell, at: FlowAt): Either[EvalError, BigDecimal] =
      cell.value match
        case CellValue.Error(error) => Left(EvalError.ErrorValue(error, Some(function)))
        case _ =>
          TExpr.numericIn(cell).left.map(_ => invalid(s"invalid cash flow at ${at.label}"))

    def dateOf(cell: Cell, at: FlowAt): Either[EvalError, Long] =
      cell.value match
        case CellValue.Error(error) => Left(EvalError.ErrorValue(error, Some(function)))
        case other =>
          // #956: date text, typed or a formula's text, is the date it spells, as in Excel (XIRR);
          // numeric text stays refused (docs/LIMITATIONS.md). #970: in the book's date system,
          // like every other serial here. #985: XNPV refuses date text, except the empty text,
          // which it reads as 0
          val text = ScalarCoercion.cellText(other)
          val fromText =
            if isXnpv then text.filter(_.isEmpty).map(_ => BigDecimal(0))
            else text.flatMap(DateText.serial)
          fromText match
            case Some(serial) => Right(wholeDays(serial))
            case None =>
              TExpr
                .asDateIn(cell)
                .left
                .map(_ => invalid(s"invalid date at ${at.label}"))
                .map(decoded => dateSerial(other, decoded))

    for
      values <- flowCells(valuesArg, ctx)
      dates <- flowCells(datesArg, ctx)
      pairs <-
        if values.size != dates.size then
          Left(mismatched("values and dates must have the same length"))
        // an entirely blank dates range stays the empty-range #NUM! (#670h)
        else if isXnpv && dates.headOption.exists { case (d, _) => d.value == CellValue.Empty } &&
          dates.exists { case (d, _) => d.value != CellValue.Empty }
        then Left(invalid("the first date is blank"))
        else
          values
            .zip(dates)
            .foldLeft[Either[EvalError, List[(BigDecimal, Long)]]](Right(Nil)) {
              case (result, ((valueCell, valueAt), (dateCell, dateAt))) =>
                result.flatMap { acc =>
                  val valueBlank = valueCell.value == CellValue.Empty
                  val dateBlank = dateCell.value == CellValue.Empty
                  def misaligned =
                    mismatched(
                      "values and dates must have the same length and aligned positions " +
                        s"(${valueAt.label}, ${dateAt.label})"
                    )
                  if isXnpv && (valueBlank || dateBlank) then Left(misaligned)
                  else if valueBlank && dateBlank then Right(acc)
                  // XIRR: a blank amount is an unused row, its date still read
                  else if valueBlank then dateOf(dateCell, dateAt).map(_ => acc)
                  // XIRR: a blank date is unused only on a zero amount
                  else if dateBlank then
                    amountOf(valueCell, valueAt)
                      .flatMap(value => if value.signum == 0 then Right(acc) else Left(misaligned))
                  else
                    for
                      value <- amountOf(valueCell, valueAt)
                      date <- dateOf(dateCell, dateAt)
                    yield (value, date) :: acc
                }
            }
            .map(_.reverse)
      firstUnused = !isXnpv && values.headOption.exists { case (cell, at) =>
        cell.value == CellValue.Empty || amountOf(cell, at).exists(_.signum == 0)
      }
    yield
      val (amounts, serials) = pairs.unzip
      (amounts, serials, firstUnused)

  /**
   * #963: the serial day number of a dates-range cell that [[TExpr.decodeAsDate]] accepted. Excel
   * computes XIRR and XNPV on serials truncated to whole days, so a day count is a difference of
   * serials and includes the phantom 1900-02-29 (serial 60) for dates before 1900-03-01. A number
   * is its own serial; a LocalDate cannot hold serial 60 and would make 59 and 60 the same day.
   */
  private def dateSerial(value: CellValue, decoded: LocalDate)(using DateSystem): Long =
    value match
      case CellValue.Number(n) => wholeDays(n)
      case CellValue.Formula(_, Some(CellValue.Number(n)), _) => wholeDays(n)
      case _ => wholeDays(summon[DateSystem].serialNumber(decoded.atStartOfDay))

  /**
   * #963: whether a flow with a non-zero amount is dated before the first row's date, which Excel's
   * XIRR refuses with `#NUM!`. Desktop Excel (16.115, Mac) ignores a zero amount's date (unused
   * rows of a cash-flow block often carry 0 on a 0 or placeholder date; its XNPV does not), and
   * makes no such check when the first row's amount is 0 or blank ([[firstAmountUnusedRate]]).
   */
  private def precedesFirstDate(
    values: List[BigDecimal],
    dates: List[Long]
  ): Boolean =
    values.zip(dates).headOption.exists { case (firstValue, first) =>
      firstValue.signum != 0 &&
      values.zip(dates).exists((value, date) => date < first && value.signum != 0)
    }

  /**
   * #991: what desktop Excel (16.115, Mac) returns from XIRR when the first row's amount is blank
   * or 0 and the flows are otherwise valid, whatever they are: a rate of 2.98E-09, not the rate the
   * remaining flows solve to. A quirk copied as observed; seen on Mac only, with the default guess
   * and with 0.2 and 0.05.
   */
  private val firstAmountUnusedRate: BigDecimal = BigDecimal("2.98023223876953E-09")

  /** Excel truncates a date serial to whole days; the decoder has refused negative serials. */
  private def wholeDays(serial: BigDecimal): Long =
    serial.setScale(0, BigDecimal.RoundingMode.DOWN).toLong

  val npv: FunctionSpec[BigDecimal] { type Args = NpvArgs } =
    FunctionSpec.simple[BigDecimal, NpvArgs](
      "NPV",
      Arity.Range(2, 255),
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.all)
    ) { (args, ctx) =>
      val (rateExpr, first, rest) = args
      val usage = "NPV(rate, value1, [value2], ...)"
      ctx.evalExpr(rateExpr).flatMap { rate =>
        val onePlusR = BigDecimal(1) + rate
        // #972: every value argument, in order, is one series: a reference or array contributes
        // its numbers, a value written directly is one period (#1094 below)
        (first :: rest)
          .foldLeft[Either[EvalError, Vector[BigDecimal]]](Right(Vector.empty)) { (result, value) =>
            result.flatMap { cashFlows =>
              npvNumbers(value, ctx).map(cashFlows ++ _)
            }
          }
          .flatMap { cashFlows =>
            if onePlusR == BigDecimal(0) then
              // #1094: Excel divides by (1 + rate)^i, so a rate of -1 is #DIV/0!
              Left(
                EvalError.ErrorValue(
                  CellError.Div0,
                  Some(s"NPV: rate = -1 would require division by zero: $usage")
                )
              )
            else
              NumericGuard.contained("NPV", usage) {
                Right(cashFlows.zipWithIndex.foldLeft(BigDecimal(0)) { case (acc, (cf, idx)) =>
                  acc + cf / onePlusR.pow(idx + 1)
                })
              }
          }
      }
    }

  val irr: FunctionSpec[BigDecimal] { type Args = IrrArgs } =
    FunctionSpec.simple[BigDecimal, IrrArgs](
      "IRR",
      Arity.Range(1, 2),
      flags = FunctionFlags(returnsNumeric = true)
    ) { (args, ctx) =>
      val (range, guessOpt) = args
      numericValues("IRR", range, ctx).flatMap { cashFlows =>
        if cashFlows.isEmpty || !cashFlows.exists(_ < 0) || !cashFlows.exists(_ > 0) then
          Left(
            numError(
              "IRR requires at least one positive and one negative cash flow",
              "IRR(values[, guess])"
            )
          )
        else
          val guessEither: Either[EvalError, BigDecimal] =
            guessOpt match
              case Some(guessExpr) => ctx.evalExpr(guessExpr)
              case None => Right(BigDecimal("0.1"))

          guessEither.flatMap { guess0 =>
            val maxIter = 50
            val tolerance = BigDecimal("1e-7")
            val one = BigDecimal(1)

            def npvAt(rate: BigDecimal): BigDecimal =
              val onePlusR = one + rate
              cashFlows.zipWithIndex.foldLeft(BigDecimal(0)) { case (acc, (cf, idx)) =>
                if idx == 0 then acc + cf
                else acc + cf / onePlusR.pow(idx)
              }

            def dNpvAt(rate: BigDecimal): BigDecimal =
              val onePlusR = one + rate
              cashFlows.zipWithIndex.foldLeft(BigDecimal(0)) { case (acc, (cf, idx)) =>
                if idx == 0 then acc
                else acc - (idx * cf) / onePlusR.pow(idx + 1)
              }

            @annotation.tailrec
            def loop(iter: Int, r: BigDecimal): Either[EvalError, BigDecimal] =
              if iter >= maxIter then
                // GH-344: Excel #NUM! for non-convergence (op-level classification)
                Left(
                  EvalError.ErrorValue(
                    CellError.Num,
                    Some(s"IRR did not converge after $maxIter iterations")
                  )
                )
              else
                val f = npvAt(r)
                val df = dNpvAt(r)
                if df == BigDecimal(0) then
                  Left(
                    numError(
                      "IRR derivative is zero; cannot continue iteration",
                      "IRR(values[, guess])"
                    )
                  )
                else
                  val next = r - f / df
                  if (next - r).abs <= tolerance then Right(next)
                  else loop(iter + 1, next)

            // Horner in x = 1/(1+rate), for the fallback's bracket scan. The flows are converted
            // once, and only if the fallback runs: BigDecimal.toDouble per sample dominated the scan.
            lazy val flowsDouble: Array[Double] = cashFlows.map(_.toDouble).toArray
            lazy val flowsLastFirst: Array[Double] = flowsDouble.reverse
            def npvPlain(rate: Double): Double =
              val x = 1.0 / (1.0 + rate)
              flowsLastFirst.foldLeft(0.0)((acc, cf) => cf + x * acc)
            // #971: a sample that underflows to 0.0 is rescaled so its sign survives
            val npvDouble = RateSolver.signSafe(
              npvPlain,
              flowsDouble,
              Array.tabulate(flowsDouble.length)(_.toDouble)
            )

            val usage = "IRR(values[, guess])"
            // #954: Newton first, so every rate it already finds is unchanged
            NumericGuard.contained("IRR", usage)(loop(0, guess0)).left.flatMap { newtonError =>
              NumericGuard.contained("IRR", usage)(
                RateSolver
                  .fallback(guess0, npvDouble, npvAt, dNpvAt, tolerance)
                  .toRight(newtonError)
              )
            }
          }
      }
    }

  val xnpv: FunctionSpec[BigDecimal] { type Args = XnpvArgs } =
    FunctionSpec.simple[BigDecimal, XnpvArgs](
      "XNPV",
      Arity.three,
      flags = FunctionFlags(returnsNumeric = true)
    ) { (args, ctx) =>
      val (rateExpr, valuesRange, datesRange) = args
      for
        rate <- ctx.evalExpr(rateExpr)
        flows <- datedValues("XNPV", valuesRange, datesRange, ctx)
        (values, dates, _) = flows
        result <- {
          if values.isEmpty || dates.isEmpty then
            Left(
              numError(
                "XNPV requires non-empty values and dates ranges",
                "XNPV(rate, values, dates)"
              )
            )
          else if values.length != dates.length then
            Left(
              numError(
                s"XNPV: values (${values.length}) and dates (${dates.length}) must have same length",
                "XNPV(rate, values, dates)"
              )
            )
          else if dates.headOption.exists(first => dates.exists(_ < first)) then
            // #963: a date before the starting date is #NUM!, whatever its amount (desktop Excel
            // agrees; XIRR, below, ignores a zero amount's date)
            Left(numError("XNPV: a date precedes the first date", "XNPV(rate, values, dates)"))
          else
            dates match
              case date0 :: _ =>
                NumericGuard.contained("XNPV", "XNPV(rate, values, dates)") {
                  val onePlusR = BigDecimal(1) + rate
                  val npv =
                    values.zip(dates).foldLeft(BigDecimal(0)) { case (acc, (value, date)) =>
                      val yearFraction = BigDecimal(date - date0) / BigDecimal(365)
                      val discountFactor = math.pow(onePlusR.toDouble, yearFraction.toDouble)
                      acc + value / BigDecimal(discountFactor)
                    }
                  Right(npv)
                }
              case Nil =>
                Left(numError("XNPV: dates cannot be empty", "XNPV(rate, values, dates)"))
        }
      yield result
    }

  val xirr: FunctionSpec[BigDecimal] { type Args = XirrArgs } =
    FunctionSpec.simple[BigDecimal, XirrArgs](
      "XIRR",
      Arity.Range(2, 3),
      flags = FunctionFlags(returnsNumeric = true)
    ) { (args, ctx) =>
      import ctx.given
      val (valuesRange, datesRange, guessOpt) = args
      for
        flows <- datedValues("XIRR", valuesRange, datesRange, ctx)
        (values, dates, firstUnused) = flows
        result <- {
          if values.isEmpty || dates.isEmpty then
            Left(
              numError(
                "XIRR requires non-empty values and dates ranges",
                "XIRR(values, dates[, guess])"
              )
            )
          else if values.length != dates.length then
            Left(
              numError(
                s"XIRR: values (${values.length}) and dates (${dates.length}) must have same length",
                "XIRR(values, dates[, guess])"
              )
            )
          else if !values.exists(_ < 0) || !values.exists(_ > 0) then
            Left(
              numError(
                "XIRR requires at least one positive and one negative cash flow",
                "XIRR(values, dates[, guess])"
              )
            )
          else
            val guessEither: Either[EvalError, BigDecimal] =
              guessOpt match
                case Some(guessExpr) => ctx.evalExpr(guessExpr)
                case None => Right(BigDecimal("0.1"))

            def solve(guess0: BigDecimal): Either[EvalError, BigDecimal] = {
              val maxIter = 100
              val tolerance = BigDecimal("1e-7")
              // #963: days count from the first non-zero flow, so an ignored zero row on a distant
              // date does not scale the solve (the rate is the same)
              values.zip(dates).collectFirst { case (v, d) if v.signum != 0 => d } match
                case Some(date0) =>
                  val yearFractions: List[BigDecimal] = dates.map { date =>
                    BigDecimal(date - date0) / BigDecimal(365)
                  }

                  def xnpvAt(rate: BigDecimal): BigDecimal =
                    val onePlusR = BigDecimal(1) + rate
                    values.zip(yearFractions).foldLeft(BigDecimal(0)) { case (acc, (cf, yf)) =>
                      val discountFactor = math.pow(onePlusR.toDouble, yf.toDouble)
                      acc + cf / BigDecimal(discountFactor)
                    }

                  def dXnpvAt(rate: BigDecimal): BigDecimal =
                    val onePlusR = BigDecimal(1) + rate
                    values.zip(yearFractions).foldLeft(BigDecimal(0)) { case (acc, (cf, yf)) =>
                      val discountFactor = math.pow(onePlusR.toDouble, (yf + 1).toDouble)
                      acc - (yf * cf) / BigDecimal(discountFactor)
                    }

                  @annotation.tailrec
                  def loop(iter: Int, r: BigDecimal): Either[EvalError, BigDecimal] =
                    if iter >= maxIter then
                      // GH-344: Excel #NUM! for non-convergence (op-level classification)
                      Left(
                        EvalError.ErrorValue(
                          CellError.Num,
                          Some(s"XIRR did not converge after $maxIter iterations")
                        )
                      )
                    else
                      val f = xnpvAt(r)
                      val df = dXnpvAt(r)
                      if df.abs < BigDecimal("1e-10") then
                        Left(
                          numError(
                            "XIRR derivative is near zero; cannot continue iteration",
                            "XIRR(values, dates[, guess])"
                          )
                        )
                      else
                        val next = r - f / df
                        if (next - r).abs <= tolerance then Right(next)
                        else loop(iter + 1, next)

                  // Converted once, and only if the fallback runs
                  lazy val cfDouble: Array[Double] = values.map(_.toDouble).toArray
                  lazy val yfDouble: Array[Double] = yearFractions.map(_.toDouble).toArray
                  def xnpvDouble(rate: Double): Double =
                    cfDouble.indices.foldLeft(0.0) { (acc, i) =>
                      // a zero amount adds nothing: 0.0 / 0.0 would be a NaN that #1007's
                      // stop-at-NaN reads as overflow
                      if cfDouble(i) == 0.0 then acc
                      else acc + cfDouble(i) / math.pow(1.0 + rate, yfDouble(i))
                    }

                  val usage = "XIRR(values, dates[, guess])"
                  // #954: Newton first, so every rate it already finds is unchanged
                  NumericGuard.contained("XIRR", usage)(loop(0, guess0)).left.flatMap {
                    newtonError =>
                      NumericGuard.contained("XIRR", usage)(
                        RateSolver
                          .fallback(
                            guess0,
                            xnpvDouble,
                            xnpvAt,
                            dXnpvAt,
                            tolerance,
                            stopAtNaN = true
                          )
                          .toRight(newtonError)
                      )
                  }
                case None =>
                  Left(numError("XIRR: no non-zero cash flow", "XIRR(values, dates[, guess])"))
            }

            // #963: the guess is read before the date order, so its error wins (desktop Excel)
            guessEither.flatMap { guess0 =>
              if firstUnused then Right(firstAmountUnusedRate)
              else if precedesFirstDate(values, dates) then
                // #NUM! when a non-zero flow precedes the first date (see precedesFirstDate);
                // later dates may otherwise come in any order
                Left(
                  numError("XIRR: a date precedes the first date", "XIRR(values, dates[, guess])")
                )
              else solve(guess0)
            }
        }
      yield result
    }
