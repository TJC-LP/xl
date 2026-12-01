package com.tjclp.xl.formula.functions

import com.tjclp.xl.formula.ast.{TExpr, ExprValue}
import com.tjclp.xl.formula.eval.{DateText, EvalError}
import com.tjclp.xl.formula.parser.ParseError
import com.tjclp.xl.formula.{Clock, Arity}

import com.tjclp.xl.addressing.CellRange
import com.tjclp.xl.cells.{CellError, CellValue, DateSystem}
import java.time.LocalDate
import java.time.temporal.ChronoUnit

trait FunctionSpecsDateTime extends FunctionSpecsBase:
  /**
   * GH-307: total month arithmetic for EDATE/EOMONTH — LocalDate.plusMonths throws past year
   * 999,999,999, so extreme (but Int-valid) month counts become a clean per-cell error.
   */
  private def shiftMonths(
    fnName: String,
    date: LocalDate,
    months: Int
  ): Either[EvalError, LocalDate] =
    scala.util.Try(date.plusMonths(months.toLong)).toEither.left.map { ex =>
      EvalError.EvalFailed(s"$fnName: month offset $months is out of range: ${ex.getMessage}", None)
    }

  /**
   * GH-405: holiday collection uses the serial-COERCING decoder (decodeAsDate) — holidays authored
   * as DateTime re-read from xlsx as raw serial Numbers, and the strict decodeDate silently dropped
   * them (NETWORKDAYS/WORKDAY quietly ignored the holiday: a wrong count, not even an error).
   * GH-394: the argument is a RangeLocation — sheet-qualified holiday ranges and defined names
   * resolve through the single boundary and read their TARGET sheet's cells.
   */
  private def holidaySet(
    locationOpt: Option[TExpr.RangeLocation],
    ctx: EvalContext
  ): Either[EvalError, Set[LocalDate]] =
    locationOpt match
      case None => Right(Set.empty)
      case Some(location) =>
        ctx.resolveRange(location).map { case (targetSheet, range) =>
          import ctx.given
          range.cells
            .map(ref => targetSheet(ref))
            // Blank cells stay SKIPS in range folds — a blank holiday cell must not become a
            // phantom 1900-01-01 holiday via decodeAsDate's scalar Empty arm
            .filterNot(_.value == CellValue.Empty)
            .flatMap(cell => TExpr.asDateIn(cell).toOption)
            .toSet
        }

  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def countWorkingDays(
    earlier: LocalDate,
    later: LocalDate,
    holidays: Set[LocalDate]
  ): Int =
    var count = 0
    var current = earlier
    while !current.isAfter(later) do
      val dayOfWeek = current.getDayOfWeek
      if dayOfWeek != java.time.DayOfWeek.SATURDAY &&
        dayOfWeek != java.time.DayOfWeek.SUNDAY &&
        !holidays.contains(current)
      then count += 1
      current = current.plusDays(1)
    count

  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def addWorkingDays(
    start: LocalDate,
    daysValue: Int,
    holidays: Set[LocalDate]
  ): LocalDate =
    var remaining = daysValue
    var current = start
    val direction = if remaining >= 0 then 1L else -1L

    while remaining != 0 do
      current = current.plusDays(direction)
      val dayOfWeek = current.getDayOfWeek
      if dayOfWeek != java.time.DayOfWeek.SATURDAY &&
        dayOfWeek != java.time.DayOfWeek.SUNDAY &&
        !holidays.contains(current)
      then remaining -= direction.toInt
    current

  val today: FunctionSpec[LocalDate] { type Args = NoArgs } =
    FunctionSpec.simple[LocalDate, NoArgs](
      "TODAY",
      Arity.none,
      flags = FunctionFlags(returnsDate = true, volatile = true)
    ) { (_, ctx) =>
      Right(ctx.clock.today())
    }

  val now: FunctionSpec[java.time.LocalDateTime] { type Args = NoArgs } =
    FunctionSpec.simple[java.time.LocalDateTime, NoArgs](
      "NOW",
      Arity.none,
      flags = FunctionFlags(returnsTime = true, volatile = true)
    ) { (_, ctx) =>
      Right(ctx.clock.now())
    }

  val date: FunctionSpec[LocalDate] { type Args = DateTripleInt } =
    FunctionSpec.simple[LocalDate, DateTripleInt](
      "DATE",
      Arity.three,
      flags = FunctionFlags(returnsDate = true, lift = ArrayLift.all)
    ) { (args, ctx) =>
      import ctx.given
      val (yearExpr, monthExpr, dayExpr) = args
      for
        y <- ctx.evalExpr(yearExpr)
        m <- ctx.evalExpr(monthExpr)
        d <- ctx.evalExpr(dayExpr)
        result <- normalizeDate(y, m, d)
      yield result
    }

  /**
   * GH-562: Excel's DATE normalization. Month and day are OFFSETS from January 1 of the year, not
   * validated fields: a month above 12 rolls into later years (DATE(2026,13,1) is 2027-01-01, the
   * month-spine idiom `=DATE(YEAR(x),MONTH(x)+1,1)` on a December), a month below 1 rolls back
   * (DATE(2008,-3,2) is 2007-09-02), and days overflow or underflow the month the same way
   * (DATE(2008,1,35) is 2008-02-04; DATE(2008,1,-15) is 2007-12-16). A year from 0 to 1899 is
   * offset by 1900, as in Excel; a year outside 0..9999 or a result outside the 1900 date system
   * (before 1900-01-01 or after 9999-12-31) is #NUM!. #970: in a 1904 book the system starts on
   * 1904-01-01, so an earlier result is #NUM! there.
   */
  private def normalizeDate(y: Int, m: Int, d: Int)(using
    system: DateSystem
  ): Either[EvalError, LocalDate] =
    val firstDay = if system.is1904 then LocalDate.of(1904, 1, 1) else LocalDate.of(1900, 1, 1)
    def numError = Left(EvalError.ErrorValue(CellError.Num, Some(s"DATE($y, $m, $d)")))
    val year = if y >= 0 && y <= 1899 then y + 1900 else y
    if year < 1900 || year > 9999 then numError
    else
      scala.util
        .Try(LocalDate.of(year, 1, 1).plusMonths(m.toLong - 1).plusDays(d.toLong - 1))
        .toOption match
        case Some(date) if !date.isBefore(firstDay) && date.getYear <= 9999 =>
          Right(date)
        case _ => numError

  /**
   * #953: DATEVALUE(date_text) is the serial of the date the text spells, in Excel's US forms
   * ([[DateText]]): `=DATEVALUE("12/31/2028")` is 47118. It takes text only: a number, a date cell
   * or a logical reaches it as text (`"47118"`, `"TRUE"`) that spells no date, so `#VALUE!`, as in
   * Excel.
   */
  val datevalue: FunctionSpec[BigDecimal] { type Args = UnaryText } =
    FunctionSpec.simple[BigDecimal, UnaryText](
      "DATEVALUE",
      Arity.one,
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.all)
    ) { (textExpr, ctx) =>
      ctx.evalExpr(textExpr).flatMap { text =>
        import ctx.given
        DateText
          .serial(text)
          .toRight(
            EvalError.ErrorValue(CellError.Value, Some(s"DATEVALUE: '$text' is not a date"))
          )
      }
    }

  val year: FunctionSpec[BigDecimal] { type Args = UnaryDate } =
    FunctionSpec.simple[BigDecimal, UnaryDate](
      "YEAR",
      Arity.one,
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.all)
    ) { (expr, ctx) =>
      ctx.evalExpr(expr).map(date => BigDecimal(date.getYear))
    }

  val month: FunctionSpec[BigDecimal] { type Args = UnaryDate } =
    FunctionSpec.simple[BigDecimal, UnaryDate](
      "MONTH",
      Arity.one,
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.all)
    ) { (expr, ctx) =>
      ctx.evalExpr(expr).map(date => BigDecimal(date.getMonthValue))
    }

  val day: FunctionSpec[BigDecimal] { type Args = UnaryDate } =
    FunctionSpec.simple[BigDecimal, UnaryDate](
      "DAY",
      Arity.one,
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.all)
    ) { (expr, ctx) =>
      ctx.evalExpr(expr).map(date => BigDecimal(date.getDayOfMonth))
    }

  val eomonth: FunctionSpec[LocalDate] { type Args = DateInt } =
    FunctionSpec.simple[LocalDate, DateInt](
      "EOMONTH",
      Arity.two,
      flags = FunctionFlags(returnsDate = true, lift = ArrayLift.arraysOnly)
    ) { (args, ctx) =>
      import ctx.given
      val (startDateExpr, monthsExpr) = args
      for
        date <- ctx.evalExpr(startDateExpr)
        monthsRaw <- evalValue(ctx, monthsExpr)
        monthsValue <- toIntArg("EOMONTH", monthsRaw)
        result <- shiftMonths("EOMONTH", date, monthsValue).map { targetMonth =>
          targetMonth.withDayOfMonth(targetMonth.lengthOfMonth)
        }
      yield result
    }

  val edate: FunctionSpec[LocalDate] { type Args = DateInt } =
    FunctionSpec.simple[LocalDate, DateInt](
      "EDATE",
      Arity.two,
      flags = FunctionFlags(returnsDate = true, lift = ArrayLift.arraysOnly)
    ) { (args, ctx) =>
      import ctx.given
      val (startDateExpr, monthsExpr) = args
      for
        date <- ctx.evalExpr(startDateExpr)
        monthsRaw <- evalValue(ctx, monthsExpr)
        monthsValue <- toIntArg("EDATE", monthsRaw)
        result <- shiftMonths("EDATE", date, monthsValue)
      yield result
    }

  val datedif: FunctionSpec[BigDecimal] { type Args = DatePairUnit } =
    FunctionSpec.simple[BigDecimal, DatePairUnit](
      "DATEDIF",
      Arity.three,
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.all)
    ) { (args, ctx) =>
      val (startDateExpr, endDateExpr, unitExpr) = args
      for
        start <- ctx.evalExpr(startDateExpr)
        end <- ctx.evalExpr(endDateExpr)
        unitStr <- ctx.evalExpr(unitExpr)
        result <- unitStr.toUpperCase match
          case "Y" =>
            Right(BigDecimal(ChronoUnit.YEARS.between(start, end)))
          case "M" =>
            Right(BigDecimal(ChronoUnit.MONTHS.between(start, end)))
          case "D" =>
            // #983: Excel subtracts serials, which count the phantom 1900-02-29 (serial 60)
            Right(BigDecimal(serialDay(end) - serialDay(start)))
          case "MD" =>
            val daysDiff = end.getDayOfMonth - start.getDayOfMonth
            val adjustedDays =
              if daysDiff >= 0 then daysDiff
              else
                val prevMonthLength = end.minusMonths(1).lengthOfMonth
                val effectiveStartDay = math.min(start.getDayOfMonth, prevMonthLength)
                prevMonthLength - effectiveStartDay + end.getDayOfMonth
            Right(BigDecimal(adjustedDays))
          case "YM" =>
            val monthsDiff = end.getMonthValue - start.getMonthValue
            val adjustedMonths = if monthsDiff < 0 then 12 + monthsDiff else monthsDiff
            val finalMonths =
              if end.getDayOfMonth < start.getDayOfMonth then (adjustedMonths - 1 + 12) % 12
              else adjustedMonths
            Right(BigDecimal(finalMonths))
          case "YD" =>
            val startAdjusted = start.withYear(end.getYear)
            val days =
              if startAdjusted.isAfter(end) then
                ChronoUnit.DAYS.between(startAdjusted.minusYears(1), end)
              else ChronoUnit.DAYS.between(startAdjusted, end)
            Right(BigDecimal(days))
          case other =>
            Left(
              EvalError.EvalFailed(
                s"DATEDIF: invalid unit '$other'. Valid units: Y, M, D, MD, YM, YD",
                Some("DATEDIF(start, end, unit)")
              )
            )
      yield result
    }

  /**
   * #983: a date's whole 1900-system serial. Dates before 1900-03-01 are one lower than their
   * distance from the epoch, because Excel counts a phantom 1900-02-29 (serial 60) that a
   * `LocalDate` cannot hold: 1900-01-01 is 1, 1900-02-28 is 59, 1900-03-01 is 61.
   */
  private def serialDay(date: LocalDate): Long =
    val raw = ChronoUnit.DAYS.between(LocalDate.of(1899, 12, 30), date)
    if raw < 61L then raw - 1L else raw

  val networkdays: FunctionSpec[BigDecimal] { type Args = DatePairOptRange } =
    FunctionSpec.simple[BigDecimal, DatePairOptRange](
      "NETWORKDAYS",
      Arity.Range(2, 3),
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.arraysOnly)
    ) { (args, ctx) =>
      val (startDateExpr, endDateExpr, holidaysOpt) = args
      for
        start <- ctx.evalExpr(startDateExpr)
        end <- ctx.evalExpr(endDateExpr)
        holidays <- holidaySet(holidaysOpt, ctx)
      yield
        val (earlier, later) = if start.isBefore(end) then (start, end) else (end, start)
        val count = countWorkingDays(earlier, later, holidays)
        BigDecimal(if start.isBefore(end) || start.isEqual(end) then count else -count)
    }

  val workday: FunctionSpec[LocalDate] { type Args = DateIntOptRange } =
    FunctionSpec.simple[LocalDate, DateIntOptRange](
      "WORKDAY",
      Arity.Range(2, 3),
      flags = FunctionFlags(returnsDate = true, lift = ArrayLift.arraysOnly)
    ) { (args, ctx) =>
      import ctx.given
      val (startDateExpr, daysExpr, holidaysOpt) = args
      for
        start <- ctx.evalExpr(startDateExpr)
        daysRaw <- evalValue(ctx, daysExpr)
        daysValue <- toIntArg("WORKDAY", daysRaw)
        holidays <- holidaySet(holidaysOpt, ctx)
      yield addWorkingDays(start, daysValue, holidays)
    }

  val yearfrac: FunctionSpec[BigDecimal] { type Args = DatePairOptBasis } =
    // GH-653: rendered by the default slot printer like every other function. The earlier custom
    // renderFn dropped an explicit basis 0 (`YEARFRAC(a, b, 0)` reprinted as `YEARFRAC(a, b)`, so
    // parse ∘ print was not the identity and a drag rewrote the user's text) and spelled an empty
    // slot as `a, )` instead of `a,)`.
    FunctionSpec.simple[BigDecimal, DatePairOptBasis](
      "YEARFRAC",
      Arity.Range(2, 3),
      flags = FunctionFlags(returnsNumeric = true, lift = ArrayLift.arraysOnly)
    ) { (args, ctx) =>
      import ctx.given
      val (startDateExpr, endDateExpr, basisOpt) = args
      val basisValueEither = basisOpt match
        case Some(expr) => evalValue(ctx, expr).flatMap(toIntArg("YEARFRAC", _))
        case None => Right(0)
      for
        start <- ctx.evalExpr(startDateExpr)
        end <- ctx.evalExpr(endDateExpr)
        basisValue <- basisValueEither
        result <- yearFraction(start, end, basisValue)
      yield result
    }

  /** Last day of February (Feb 28, or Feb 29 in a leap year). */
  private def isLastDayOfFebruary(date: LocalDate): Boolean =
    date.getMonthValue == 2 && date.getDayOfMonth == date.lengthOfMonth

  /** 30/360 day count: 360 days/year, 30 days/month, with pre-adjusted day-of-month values. */
  private def days360(start: LocalDate, d1: Int, end: LocalDate, d2: Int): Int =
    (end.getYear - start.getYear) * 360 + (end.getMonthValue - start.getMonthValue) * 30 +
      (d2 - d1)

  /**
   * Excel-compatible YEARFRAC for bases 0-4.
   *
   * Semantics follow Excel as reverse-engineered by David A. Wheeler
   * (https://dwheeler.com/yearfrac/) and the ODF OpenFormula v1.2 date-basis definitions (§4.11.7);
   * LibreOffice ships the same algorithm for Excel interop (GetYearFrac in
   * sc/source/core/tool/interpr2.cxx). Excel normalizes argument order first, so the result is
   * always non-negative: YEARFRAC(b, a) = YEARFRAC(a, b).
   */
  private def yearFraction(
    startDate: LocalDate,
    endDate: LocalDate,
    basis: Int
  ): Either[EvalError, BigDecimal] =
    val (start, end) =
      if startDate.isAfter(endDate) then (endDate, startDate) else (startDate, endDate)
    basis match
      case 0 =>
        // US (NASD) 30/360. Rule order matters: February end-of-month adjustments
        // apply BEFORE the 31st-day adjustments (ODFF v1.2 §4.11.7 basis 0):
        //   1. d1 and d2 both last day of February -> d2 = 30
        //   2. d1 last day of February            -> d1 = 30
        //   3. d2 = 31 and adjusted d1 >= 30      -> d2 = 30
        //   4. d1 = 31                            -> d1 = 30
        val startLastFeb = isLastDayOfFebruary(start)
        val d1 = if startLastFeb || start.getDayOfMonth == 31 then 30 else start.getDayOfMonth
        val d2 =
          if startLastFeb && isLastDayOfFebruary(end) then 30
          else if end.getDayOfMonth == 31 && d1 >= 30 then 30
          else end.getDayOfMonth
        Right(BigDecimal(days360(start, d1, end, d2)) / BigDecimal(360))
      case 1 =>
        // Excel "Actual/actual" — deliberately NOT ISDA Act/Act (no per-year proration).
        // Per Wheeler's reverse-engineering, Excel picks a single denominator:
        //  * span at most one calendar year (y1 == y2, or y2 == y1+1 with
        //    (m1, d1) on/after (m2, d2)): 366 when the single year is leap, when the
        //    span crosses Feb 29, or when the end date IS Feb 29; otherwise 365.
        //    Hence every exact one-year span yields exactly 1.0.
        //  * span over one year: the average length of all calendar years touched,
        //    days(Jan1(y1)..Jan1(y2+1)) / (y2 - y1 + 1).
        val days = ChronoUnit.DAYS.between(start, end)
        val y1 = start.getYear
        val y2 = end.getYear
        val withinOneYear =
          y1 == y2 || (y2 == y1 + 1 &&
            (start.getMonthValue > end.getMonthValue ||
              (start.getMonthValue == end.getMonthValue &&
                start.getDayOfMonth >= end.getDayOfMonth)))
        if withinOneYear then
          val leapDenominator =
            if y1 == y2 then java.time.Year.isLeap(y1)
            else
              (java.time.Year.isLeap(y1) && start.getMonthValue <= 2) ||
              (java.time.Year.isLeap(y2) &&
                (end.getMonthValue > 2 ||
                  (end.getMonthValue == 2 && end.getDayOfMonth == 29)))
          Right(BigDecimal(days) / BigDecimal(if leapDenominator then 366 else 365))
        else
          val yearCount = y2 - y1 + 1
          // Total days in calendar years y1..y2. Computed as Jan1(y1)..Jan1(y2) plus the
          // length of y2 so no date outside the input years is ever constructed (totality).
          val totalDays =
            ChronoUnit.DAYS.between(LocalDate.of(y1, 1, 1), LocalDate.of(y2, 1, 1)) +
              end.lengthOfYear
          // days / (totalDays / yearCount), as a single exact division
          Right(BigDecimal(days * yearCount) / BigDecimal(totalDays))
      case 2 =>
        Right(BigDecimal(ChronoUnit.DAYS.between(start, end)) / BigDecimal(360))
      case 3 =>
        Right(BigDecimal(ChronoUnit.DAYS.between(start, end)) / BigDecimal(365))
      case 4 =>
        // European 30E/360: only the 31st is pulled back to 30; no February rules.
        val d1 = math.min(30, start.getDayOfMonth)
        val d2 = math.min(30, end.getDayOfMonth)
        Right(BigDecimal(days360(start, d1, end, d2)) / BigDecimal(360))
      case other =>
        Left(
          EvalError.EvalFailed(
            s"YEARFRAC: invalid basis $other. Valid values: 0-4",
            Some("YEARFRAC(start, end, [basis])")
          )
        )
