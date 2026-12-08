package com.tjclp.xl.cli.query

import munit.FunSuite

import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.cli.read.CellRecord

@SuppressWarnings(Array("org.wartremover.warts.OptionPartial"))
class RankingSpec extends FunSuite:

  private def cand(
    file: String,
    sheet: String,
    a1: String,
    value: Double,
    score: Double,
    formula: Option[String] = None,
    period: Option[Period] = None,
    under: Boolean = false
  ): Candidate =
    val ref = ARef.parse(a1).toOption.get
    val name = SheetName.unsafe(sheet)
    val number = CellValue.Number(BigDecimal(value))
    val cv = formula.fold[CellValue](number)(f => CellValue.Formula(f, Some(number)))
    Candidate(
      file,
      name,
      0,
      ref,
      CellRecord.of(name, ref, cv, None, Some(false), None),
      score,
      None,
      None,
      period,
      under,
      Some(false)
    )

  test("link collapse: a cell that only points at another banded cell folds into it") {
    val origin = cand("a.xlsx", "P&L", "E42", 47.1, 0.9, Some("SUM(E35:E38)"))
    val link = cand("a.xlsx", "Summary", "E18", 47.1, 0.9, Some("'P&L'!E42"))
    val r = Ranking.rank(Vector(link, origin), 5, runnersUp = false)
    assertEquals(r.status, QueryStatus.Ok)
    assertEquals(r.answer.map(_.candidate.qualified), Some("'P&L'!E42"))
    assertEquals(r.answer.map(_.alsoAt), Some(Vector("Summary!E18")))
    assertEquals(
      Ranking.bareReference(link),
      Some(SheetName.unsafe("P&L") -> ARef.parse("E42").toOption.get)
    )
  }

  test("agreeing duplicates are one fact, kept at the formula cell") {
    val constant = cand("a.xlsx", "Data", "B2", 10, 0.95)
    val formula = cand("b.xlsx", "Data", "C3", 10, 0.95, Some("A1+A2"))
    val r = Ranking.rank(Vector(constant, formula), 5, runnersUp = false, foldAcrossFiles = true)
    assertEquals(r.status, QueryStatus.Ok)
    assertEquals(r.answer.map(_.candidate.file), Some("b.xlsx"))
    assertEquals(r.answer.map(_.alsoAt), Some(Vector("a.xlsx:Data!B2")))
  }

  test("equal values in different workbooks fold only for one company or a copy of one book") {
    val a = cand("acme.xlsx", "Data", "B2", 10, 0.95)
    val b = cand("cobalt.xlsx", "Data", "B2", 10, 0.95)
    val copy = cand("old/acme.xlsx", "Data", "B2", 10, 0.95)
    assertEquals(Ranking.rank(Vector(a, b), 5, runnersUp = false).status, QueryStatus.Ambiguous)
    assertEquals(Ranking.rank(Vector(a, copy), 5, runnersUp = false).status, QueryStatus.Ok)
  }

  test("the list takes the best cell of each workbook first") {
    val lbo = (1 to 5).toVector.map(i => cand("lbo.xlsx", "P", s"B$i", i, 0.9 - i * 0.01))
    val pnl = cand("pnl.xlsx", "P", "C9", 99, 0.8)
    val r = Ranking.rank(lbo :+ pnl, 3, runnersUp = false)
    assertEquals(r.candidates.map(_.candidate.file), Vector("lbo.xlsx", "pnl.xlsx", "lbo.xlsx"))
  }

  test("two different values within the margin: ambiguous, close_scores") {
    val gross = cand("c.xlsx", "Financials", "F10", 0.52, 0.67)
    val ebitda = cand("c.xlsx", "Financials", "F13", 0.26, 0.67)
    val r = Ranking.rank(Vector(ebitda, gross), 5, runnersUp = false)
    assertEquals(r.status, QueryStatus.Ambiguous)
    assertEquals(r.reason, Some(QueryReason.CloseScores))
    assertEquals(r.answer, None)
    assertEquals(r.candidates.map(_.candidate.ref.toA1), Vector("F10", "F13"))
  }

  test("an open year matching two periods: ambiguous, period") {
    val y25 = Some(Period(year = Some(2025), quarter = Some(3)))
    val y26 = Some(Period(year = Some(2026), quarter = Some(3)))
    val a = cand("pnl.xlsb", "P&L", "E10", 88.9, 0.87, period = y25, under = true)
    val b = cand("budget.xlsx", "Budget", "H5", 109.6, 0.9, period = y26, under = true)
    val r = Ranking.rank(Vector(a, b), 5, runnersUp = false)
    assertEquals(r.reason, Some(QueryReason.Period))
    assertEquals(r.candidates.map(_.candidate.file).toSet, Set("pnl.xlsb", "budget.xlsx"))
  }

  test("a clear winner is ok; runners-up only when asked; nothing above MIN is not_found") {
    val best = cand("a.xlsx", "S", "B2", 1, 1.0)
    val other = cand("a.xlsx", "S", "B3", 2, 0.7)
    assertEquals(Ranking.rank(Vector(best, other), 5, runnersUp = false).candidates, Vector.empty)
    assertEquals(
      Ranking.rank(Vector(best, other), 5, runnersUp = true).candidates.map(_.candidate),
      Vector(other)
    )
    val none = Ranking.rank(Vector(cand("a.xlsx", "S", "B2", 1, 0.4)), 5, runnersUp = false)
    assertEquals(none.status, QueryStatus.NotFound)
    assertEquals(none.reason, Some(QueryReason.NoLabel))
  }

  test("near matches (a weak word unmatched) count only when no candidate matches every word") {
    val full = cand("a.xlsx", "S", "B2", 1, 0.6)
    val near = cand("a.xlsx", "S", "B3", 2, 0.8).copy(unmatched = Vector("balance"))
    assertEquals(
      Ranking.rank(Vector(full, near), 5, runnersUp = false).answer.map(_.candidate.ref.toA1),
      Some("B2")
    )
    assertEquals(
      Ranking.rank(Vector(near), 5, runnersUp = false).answer.map(_.candidate.ref.toA1),
      Some("B3")
    )
  }

  test("bare references: `=+Sheet!$E$42` and `=(D5)` are links; arithmetic is not") {
    val s = SheetName.unsafe("Dashboard")
    val e42 = ARef.parse("E42").toOption.get
    assertEquals(Ranking.bareTarget("=+Summary!$E$42", s), Some(SheetName.unsafe("Summary") -> e42))
    assertEquals(Ranking.bareTarget("=('P&L'!E42)", s), Some(SheetName.unsafe("P&L") -> e42))
    assertEquals(Ranking.bareTarget("=(E42)", s), Some(s -> e42))
    assertEquals(Ranking.bareTarget("=Summary!E42*2", s), None)
    assertEquals(Ranking.bareTarget("=E42+E43", s), None)
  }
