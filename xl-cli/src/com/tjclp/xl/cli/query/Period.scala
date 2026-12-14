package com.tjclp.xl.cli.query

import java.time.LocalDate

import scala.util.matching.Regex

/**
 * A reporting period as a question or a header names it: any of year, quarter, month, half, a
 * special span (`LTM`, `YTD`) and a flavor (`A` actual, `B` budget, `E` estimate). Pure.
 */
final case class Period(
  year: Option[Int] = None,
  quarter: Option[Int] = None,
  month: Option[Int] = None,
  half: Option[Int] = None,
  special: Option[String] = None,
  flavor: Option[Char] = None
) derives CanEqual:

  /** Whether any time field is set (a flavor alone is not a time). */
  def hasTime: Boolean =
    year.isDefined || quarter.isDefined || month.isDefined || half.isDefined || special.isDefined

  def isEmpty: Boolean = !hasTime && flavor.isEmpty

  /** The resolved period without its flavor: what the period-ambiguity rule compares. */
  def resolved: Period = copy(flavor = None)

  /** The fields combined, or `None` when one is set on both sides with different values. */
  def merge(other: Period): Option[Period] =
    def pick[A](a: Option[A], b: Option[A]): Option[Option[A]] = (a, b) match
      case (Some(x), Some(y)) => Option.when(x == y)(a)
      case _ => Some(a.orElse(b))
    for
      y <- pick(year, other.year)
      q <- pick(quarter, other.quarter)
      m <- pick(month, other.month)
      h <- pick(half, other.half)
      s <- pick(special, other.special)
      f <- pick(flavor, other.flavor)
    yield Period(y, q, m, h, s, f)

  /** `Q3 2025`, `Mar 2025`, `FY2025`, `2025E`, `LTM`, `H1 2026`, `Budget`. */
  def show: String =
    val months = Vector("Jan", "Feb", "Mar", "Apr", "May", "Jun") ++
      Vector("Jul", "Aug", "Sep", "Oct", "Nov", "Dec")
    val flavorWord = flavor.map {
      case 'A' => "Actual"
      case 'B' => "Budget"
      case _ => "Estimate"
    }
    val time = (month, quarter, half, year) match
      case (Some(m), _, _, y) => (months.lift(m - 1).toList ++ y.map(_.toString)).mkString(" ")
      case (_, Some(q), _, y) => (s"Q$q" :: y.map(_.toString).toList).mkString(" ")
      case (_, _, Some(h), y) => (s"H$h" :: y.map(_.toString).toList).mkString(" ")
      case (_, _, _, Some(y)) => s"FY$y"
      case _ => ""
    (special.toList ++ Option.when(time.nonEmpty)(time).toList ++ flavorWord.toList).mkString(" ")

object Period:

  val empty: Period = Period()

  def ofYear(year: Int): Period = Period(year = Some(year))

  def ofDate(date: LocalDate): Period =
    Period(year = Some(date.getYear), month = Some(date.getMonthValue))

  /** An integer cell value that reads as a year header. */
  def isYear(n: BigDecimal): Boolean = n.isWhole && n >= 1990 && n <= 2100

  /**
   * The period a header's shown text is when the text is nothing but a year (`2025`, `2025E`,
   * `FY2018B`, `FY'18B`, `CY2018`): a year and maybe a flavor; no month, quarter, half or span, and
   * no other word or number.
   */
  def shownYear(text: String): Option[Period] =
    val (p, rest) = extract(Labels.clean(text))
    p.filter(pp =>
      pp.year.isDefined && pp.month.isEmpty && pp.quarter.isEmpty && pp.half.isEmpty &&
        pp.special.isEmpty
    ).filter(_ => !rest.exists(_.isLetterOrDigit))

  private def fullYear(digits: String): Int =
    val n = digits.toInt
    if digits.length == 2 then 2000 + n else n

  private def flavorOf(suffix: String): Option[Char] =
    Option(suffix).filter(_.nonEmpty).map(_.toLowerCase.head).map {
      case 'a' => 'A'
      case 'b' | 'p' => 'B'
      case _ => 'E'
    }

  private val monthNames: Vector[String] =
    Vector("jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec")

  private val yearPart = "(?:\\s*['’-]?\\s*(?:fy|cy)?\\s*(\\d{4}|\\d{2}))?"
  private val quarterRx: Regex =
    s"\\b(?:q([1-4])|([1-4])q)(?:\\s*(?:fy|cy))?$yearPart([abepf])?\\b".r
  private val halfRx: Regex = s"\\bh([12])$yearPart\\b".r
  private val monthRx: Regex =
    ("\\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|" +
      "sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\\.?" +
      "(?:\\s*(\\d{4})|\\s*['’-]\\s*(\\d{2}))?\\b").r
  private val isoMonthRx: Regex = "\\b((?:19|20)\\d{2})-(0?[1-9]|1[0-2])\\b".r
  private val fiscalYearRx: Regex =
    "\\b(?:fiscal\\s+year|fy|cy)\\s*['’]?\\s*(\\d{4}|\\d{2})([abepf])?\\b".r
  private val bareYearRx: Regex = "\\b((?:19|20)\\d{2}|2100)([abepf])?\\b".r
  private val specialRx: Regex = "\\b(ltm|ttm|ytd)\\b".r
  private val scenarioRx: Regex =
    "\\b(actuals?|budget(?:ed)?|plan|forecast|estimates?|estimated|projected)\\b".r

  private def scenario(word: String): Char =
    if word.startsWith("actual") then 'A'
    else if word.startsWith("budget") || word == "plan" then 'B'
    else 'E'

  /** Each recogniser, in order: the regex and how a match becomes a period fragment. */
  private val recognisers: Vector[(Regex, Regex.Match => Period)] = Vector(
    quarterRx -> { m =>
      val q = Option(m.group(1)).orElse(Option(m.group(2))).map(_.toInt)
      Period(quarter = q, year = Option(m.group(3)).map(fullYear), flavor = flavorOf(m.group(4)))
    },
    halfRx -> { m =>
      Period(half = Some(m.group(1).toInt), year = Option(m.group(2)).map(fullYear))
    },
    isoMonthRx -> { m => Period(year = Some(m.group(1).toInt), month = Some(m.group(2).toInt)) },
    monthRx -> { m =>
      val month = monthNames.indexOf(m.group(1).take(3)) + 1
      val year = Option(m.group(2)).orElse(Option(m.group(3))).map(fullYear)
      Period(month = Some(month), year = year)
    },
    fiscalYearRx -> { m =>
      Period(year = Some(fullYear(m.group(1))), flavor = flavorOf(m.group(2)))
    },
    bareYearRx -> { m => Period(year = Some(m.group(1).toInt), flavor = flavorOf(m.group(2))) },
    specialRx -> { m => Period(special = Some(if m.group(1) == "ytd" then "YTD" else "LTM")) },
    scenarioRx -> { m => Period(flavor = Some(scenario(m.group(1)))) }
  )

  /**
   * The period named in lowercase, [[Labels.clean]]ed `text` and the text without it. Fragments
   * merge (`Q3` + `FY25`, `2025` + `Actual`); a fragment that contradicts an earlier one is still
   * removed from the text but does not change the period.
   */
  def extract(text: String): (Option[Period], String) =
    val (period, rest) = recognisers.foldLeft((empty, text)) { case ((acc, remaining), (rx, mk)) =>
      val found = rx.findAllMatchIn(remaining).toVector
      val merged = found.foldLeft(acc)((p, m) => p.merge(mk(m)).getOrElse(p))
      (merged, if found.isEmpty then remaining else rx.replaceAllIn(remaining, " "))
    }
    (Option.unless(period.isEmpty)(period), rest.trim)

  /**
   * How well a header period `h` answers the query period `q`: the factor (0 = no match) and
   * whether the answer is underspecified (the question gave no year, the header has one).
   */
  def compat(q: Period, h: Period): (Double, Boolean) =
    def differ[A](a: Option[A], b: Option[A]): Boolean = a.isDefined && b.isDefined && a != b
    val quarterOfMonth = h.month.map(m => (m - 1) / 3 + 1)
    val halfOfQuarter = h.quarter.orElse(quarterOfMonth).map(qq => (qq - 1) / 2 + 1)
    val granularity: Double =
      if q.month.isDefined then
        if h.month.isDefined then if differ(q.month, h.month) then 0.0 else 1.0 else 0.0
      else if q.quarter.isDefined then
        // A quarter label (also under a quarter-end date, `Sep-25 / Q3 2025`) before a month
        if h.quarter.isDefined then if differ(q.quarter, h.quarter) then 0.0 else 1.0
        else if h.month.isDefined then if quarterOfMonth == q.quarter then 0.4 else 0.0
        else 0.0
      else if q.half.isDefined then
        if h.quarter.isDefined || h.month.isDefined then
          if halfOfQuarter == q.half then 0.4 else 0.0
        else if h.half.isDefined then if differ(q.half, h.half) then 0.0 else 1.0
        else 0.0
      else if q.year.isDefined && (h.month.isDefined || h.quarter.isDefined || h.half.isDefined)
      then 0.4
      else 1.0
    val special =
      if q.special == h.special then 1.0 else 0.0
    val year =
      if differ(q.year, h.year) then 0.0
      else if q.year.isDefined && h.year.isEmpty then 0.8
      else if q.year.isEmpty && h.year.isDefined then 0.9
      else 1.0
    val flavor =
      if differ(q.flavor, h.flavor) then 0.0
      // An unlabeled column is fair as an actual, not as a budget or estimate
      else if q.flavor.isDefined && h.flavor.isEmpty then
        if q.flavor.contains('A') then 0.8 else 0.45
      else 1.0
    val factor = granularity * special * year * flavor
    (factor, factor > 0.0 && q.year.isEmpty && h.year.isDefined)
