package com.tjclp.xl.cli.query

import munit.FunSuite

class PeriodSpec extends FunSuite:

  private def parse(text: String): Option[Period] = Period.extract(Labels.clean(text))._1

  private def year(y: Int, f: Option[Char] = None) = Some(Period(year = Some(y), flavor = f))
  private def quarter(q: Int, y: Option[Int]) = Some(Period(quarter = Some(q), year = y))
  private def month(m: Int, y: Option[Int]) = Some(Period(month = Some(m), year = y))

  test("years") {
    Vector("FY2025", "FY25", "FY 2025", "Fiscal Year 2025", "CY2025", "2025").foreach { t =>
      assertEquals(parse(t), year(2025), t)
    }
    assertEquals(parse("2025A"), year(2025, Some('A')))
    assertEquals(parse("2025E"), year(2025, Some('E')))
    assertEquals(parse("2025B"), year(2025, Some('B')))
    assertEquals(parse("FY25E"), year(2025, Some('E')))
    assertEquals(parse("FY25 Total"), year(2025))
  }

  test("quarters") {
    Vector("Q3 2025", "Q3-25", "Q3'25", "Q3 FY25", "3Q25", "3Q 2025").foreach { t =>
      assertEquals(parse(t), quarter(3, Some(2025)), t)
    }
    assertEquals(parse("Q3"), quarter(3, None))
  }

  test("months, halves, LTM, YTD and scenario words") {
    Vector("Mar-25", "March 2025", "2025-03").foreach(t =>
      assertEquals(parse(t), month(3, Some(2025)), t)
    )
    assertEquals(parse("Mar"), month(3, None))
    assertEquals(parse("March"), month(3, None))
    assertEquals(parse("H1"), Some(Period(half = Some(1))))
    assertEquals(parse("LTM"), Some(Period(special = Some("LTM"))))
    assertEquals(parse("TTM"), Some(Period(special = Some("LTM"))))
    assertEquals(parse("YTD"), Some(Period(special = Some("YTD"))))
    assertEquals(parse("Actual"), Some(Period(flavor = Some('A'))))
    assertEquals(parse("Budget"), Some(Period(flavor = Some('B'))))
    assertEquals(parse("Forecast"), Some(Period(flavor = Some('E'))))
    // "mar" inside a word is not March
    assertEquals(parse("Gross Margin %"), None)
  }

  test("fragments merge; the text keeps what is not a period") {
    val (p, rest) = Period.extract(Labels.clean("Q3 2026 budget revenue"))
    assertEquals(p, Some(Period(year = Some(2026), quarter = Some(3), flavor = Some('B'))))
    assertEquals(rest, "revenue")
  }

  test("compatibility table") {
    val q3_25 = Period(year = Some(2025), quarter = Some(3))
    assertEquals(Period.compat(q3_25, Period(year = Some(2024), quarter = Some(3)))._1, 0.0)
    assertEquals(Period.compat(q3_25, Period(year = Some(2025)))._1, 0.0) // h coarser
    assertEquals(Period.compat(Period(year = Some(2025)), q3_25)._1, 0.4) // h finer
    assertEquals(Period.compat(q3_25, Period(quarter = Some(3)))._1, 0.8) // q has a year, h none
    assertEquals(Period.compat(Period(quarter = Some(3)), q3_25), (0.9, true)) // underspecified
    val flavored = q3_25.copy(flavor = Some('B'))
    // an unlabeled column is fair as an actual, not as a budget
    assertEquals(Period.compat(flavored, q3_25)._1, 0.45)
    assertEquals(Period.compat(q3_25.copy(flavor = Some('A')), q3_25)._1, 0.8)
    assertEquals(Period.compat(flavored, q3_25.copy(flavor = Some('A')))._1, 0.0)
    assertEquals(Period.compat(q3_25, q3_25), (1.0, false))
    // a month inside the quarter is finer; outside it, no match
    assertEquals(Period.compat(q3_25, Period(year = Some(2025), month = Some(8)))._1, 0.4)
    assertEquals(Period.compat(q3_25, Period(year = Some(2025), month = Some(12)))._1, 0.0)
    // a quarter-end date over its quarter label: the quarter decides
    val sepQ3 = Period(year = Some(2025), quarter = Some(3), month = Some(9))
    assertEquals(Period.compat(q3_25, sepQ3)._1, 1.0)
    assertEquals(Period.compat(q3_25.copy(quarter = Some(2)), sepQ3)._1, 0.0)
  }

  test("year headers with a scenario suffix (`F` is forecast); a text that is only a year") {
    assertEquals(parse("FY2018B"), year(2018, Some('B')))
    assertEquals(parse("FY'18B"), year(2018, Some('B')))
    assertEquals(parse("2018E"), year(2018, Some('E')))
    assertEquals(parse("FY18A"), year(2018, Some('A')))
    assertEquals(parse("FY18F"), year(2018, Some('E')))
    assertEquals(Period.shownYear("FY2018B"), year(2018, Some('B')))
    assertEquals(Period.shownYear("FY'19E"), year(2019, Some('E')))
    assertEquals(Period.shownYear("Dec 2018"), None)
    assertEquals(Period.shownYear("2,018.0"), None)
    assertEquals(Period.shownYear("FY2018 Revenue"), None)
  }
