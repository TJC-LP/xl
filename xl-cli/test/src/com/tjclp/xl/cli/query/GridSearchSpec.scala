package com.tjclp.xl.cli.query

import java.time.LocalDate

import cats.effect.IO
import munit.CatsEffectSuite

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, CellRange, Column}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.cli.read.SheetSource
import com.tjclp.xl.sheets.ColumnProperties
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.numfmt.NumFmt

@SuppressWarnings(Array("org.wartremover.warts.OptionPartial", "org.wartremover.warts.IterableOps"))
class GridSearchSpec extends CatsEffectSuite:

  private def at(a1: String): ARef = ARef.parse(a1).toOption.get

  extension (s: Sheet)
    private def t(a1: String, v: String): Sheet = s.put(at(a1), CellValue.Text(v))
    private def n(a1: String, v: Double): Sheet = s.put(at(a1), CellValue.Number(BigDecimal(v)))

  private def search(
    sheet: Sheet,
    question: String,
    merges: Boolean = true,
    recalc: Boolean = false
  ): IO[Vector[Candidate]] =
    val plain = Workbook(Vector(sheet))
    val wb = if recalc then plain.recalculate().workbook else plain
    val source = SheetSource.inMemory(wb)
    val ctx = SheetContext(
      "book.xlsx",
      sheet.name,
      0,
      Labels.tokens(sheet.name.value),
      Vector.empty,
      merges,
      true
    )
    source.usedRange(sheet.name).flatMap { used =>
      source
        .grid(sheet.name, used.get)
        .map(g => GridSearch.search(g, QueryText.parse(question, Set.empty), ctx))
    }

  test("merged two-row header: the quarter under a fiscal-year merge") {
    val sheet = Sheet("P&L")
      .t("B1", "Acme Robotics")
      .t("C3", "Fiscal Year 2025")
      .merge(CellRange.parse("C3:F3").toOption.get)
      .t("C4", "Q1")
      .t("D4", "Q2")
      .t("E4", "Q3")
      .t("F4", "Q4")
      .t("B6", "Total Revenue")
      .n("C6", 1)
      .n("D6", 2)
      .n("E6", 3)
      .n("F6", 4)
    search(sheet, "Q3 2025 revenue").map { cs =>
      val best = cs.head
      assertEquals(best.ref.toA1, "E6")
      assertEquals(best.columnLabel.map(_.parents.map(_.text)), Some(Vector("Fiscal Year 2025")))
      assertEquals(best.period.map(_.show), Some("Q3 2025"))
      assert(math.abs(best.score - 0.97) < 1e-9, best.score.toString)
      // another year finds nothing
    } *> search(sheet, "Q3 2026 revenue").map(cs => assertEquals(cs, Vector.empty))
  }

  test("transposed table: dates down column A are the row labels") {
    val months = CellStyle.default.withNumFmt(NumFmt.Custom("mmm-yy"))
    val sheet =
      (1 to 3).foldLeft(Sheet("Monthly").t("A4", "Month").t("B4", "Revenue").t("C4", "COGS")) {
        (s, m) =>
          s.put(ARef.from1(1, m + 4), LocalDate.of(2025, m, 1), months)
            .n(s"B${m + 4}", m * 10.0)
            .n(s"C${m + 4}", m.toDouble)
      }
    search(sheet, "revenue March 2025").map { cs =>
      assertEquals(cs.headOption.map(_.ref.toA1), Some("B7"))
      assertEquals(cs.headOption.map(_.score), Some(1.0))
    }
  }

  test("key-value row: the nearest number to the right, no column label") {
    val sheet = Sheet("Assumptions")
      .t("B2", "Entry EV / EBITDA multiple")
      .n("C2", 9.5)
      .t("D2", "x")
      .t("B3", "Exit EV / EBITDA multiple")
      .n("C3", 9.0)
      .t("B4", "Sponsor equity %")
      .n("C4", 0.6)
    search(sheet, "entry EV/EBITDA multiple").map { cs =>
      assertEquals(cs.map(_.ref.toA1), Vector("C2"))
      assertEquals(cs.headOption.flatMap(_.columnLabel), None)
    } *> search(sheet, "sponsor equity").map { cs =>
      assertEquals(cs.map(_.ref.toA1), Vector("C4"))
      assert(cs.head.score < 0.9, "the % is an unexplained extra token")
    }
  }

  test("a label repeated down its column is data: each hit scores 1/sqrt(k)") {
    val sheet = (2 to 5).foldLeft(Sheet("Detail").t("A1", "Region").t("B1", "Units")) { (s, r) =>
      s.t(s"A$r", "West").n(s"B$r", r.toDouble)
    }
    search(sheet, "West units").map { cs =>
      assertEquals(cs.size, 4)
      cs.foreach(c => assert(math.abs(c.score - 0.5) < 1e-9, c.score.toString))
    }
  }

  test("parents: never from the row-label column; fill-right when merges are unknown") {
    val sheet = Sheet("Data")
      .t("A1", "Acme 2024 summary")
      .t("B2", "FY2025")
      .t("B3", "Q1")
      .t("C3", "Q2")
      .t("A4", "Revenue")
      .n("B4", 10)
      .n("C4", 20)
    search(sheet, "revenue Q2 2025", merges = false).map { cs =>
      // C3's parent is B2 by fill-right; A1 (the title, in the label column) is ignored
      assertEquals(cs.headOption.map(_.ref.toA1), Some("C4"))
      assertEquals(cs.headOption.map(_.score), Some(1.0))
    } *> search(sheet, "revenue Q2 2025", merges = true).map { cs =>
      // with merges known, B2 does not cover column C: the year is missing, not wrong
      assertEquals(cs.headOption.map(_.ref.toA1), Some("C4"))
      assertEquals(cs.headOption.map(_.score), Some(0.8))
    }
  }

  test("no period in the question: one underspecified candidate per period column") {
    val sheet = Sheet("Projections")
      .t("B3", "2025A")
      .t("C3", "2026E")
      .t("A4", "Free cash flow")
      .n("B4", 1)
      .n("C4", 2)
    search(sheet, "free cash flow").map { cs =>
      assertEquals(cs.map(_.ref.toA1).toSet, Set("B4", "C4"))
      assert(cs.forall(_.underspecified))
    }
  }

  test("hidden value cell: found, flagged hidden and scored down") {
    val sheet = Sheet("Returns")
      .t("A2", "MOIC")
      .n("B2", 2.5)
      .setColumnProperties(Column.from0(1), ColumnProperties(hidden = true))
    search(sheet, "moic").map { cs =>
      assertEquals(cs.headOption.map(_.ref.toA1), Some("B2"))
      assertEquals(cs.headOption.flatMap(_.hidden), Some(true))
      assertEqualsDouble(cs.headOption.map(_.score).getOrElse(0.0), 0.7, 1e-9)
    }
  }

  test("formula period headers count by their cached value; a year shown as 2,025.0 does not") {
    val sheet = Sheet("Projections")
      .n("B3", 2025)
      .put(at("C3"), CellValue.Formula("B3+1", None))
      .t("A4", "Revenue")
      .n("B4", 10)
      .n("C4", 20)
    val money = CellStyle.default.withNumFmt(NumFmt.Custom("#,##0.0"))
    val notYear = Sheet("Notes").t("A1", "Units").put(at("B1"), BigDecimal(2025), money)
    search(sheet, "revenue 2026", recalc = true).map { cs =>
      assertEquals(cs.headOption.map(_.ref.toA1), Some("C4"))
    } *> search(notYear, "units 2025", recalc = true).map { cs =>
      assertEquals(cs, Vector.empty)
    }
  }

  test("unit note: from the row label; the sheet title's note apart, never on a percent") {
    val sheet = Sheet("P&L")
      .t("A1", "Income Statement ($ in millions)")
      .t("B3", "FY2025")
      .t("A4", "Revenue")
      .n("B4", 10)
      .t("A5", "Shipments (000s)")
      .n("B5", 7)
      .t("A6", "EBITDA Margin %")
      .n("B6", 0.3)
    search(sheet, "revenue 2025").map { cs =>
      assertEquals(cs.headOption.flatMap(_.unit), None)
      assertEquals(cs.headOption.flatMap(_.sheetUnit), Some("$ in millions"))
    } *> search(sheet, "shipments 2025").map { cs =>
      assertEquals(cs.headOption.flatMap(_.unit), Some("000s"))
      assertEquals(cs.headOption.flatMap(_.sheetUnit), None)
    } *> search(sheet, "ebitda margin 2025").map { cs =>
      assertEquals(cs.headOption.map(_.ref.toA1), Some("B6"))
      assertEquals(cs.headOption.flatMap(_.unit), None)
      assertEquals(cs.headOption.flatMap(_.sheetUnit), None)
    }
  }

  test("unit note: another row's label or unit cell is never the sheet's") {
    val kpis = Sheet("KPIs")
      .t("A1", "Board KPI Summary")
      .t("B4", "Q3 2025")
      .t("A5", "Revenue ($mm)")
      .n("B5", 250)
      .t("A6", "On-time delivery %")
      .n("B6", 0.947)
    val assumptions = Sheet("Assumptions")
      .t("B2", "Transaction Assumptions")
      .t("B5", "LTM EBITDA")
      .n("C5", 180)
      .t("D5", "$mm")
      .t("B6", "Entry EV / EBITDA multiple")
      .n("C6", 9.5)
      .t("D6", "x")
      .t("B7", "Tax rate")
      .n("C7", 0.25)
    search(kpis, "on-time delivery % Q3 2025").map { cs =>
      assertEquals(
        cs.headOption.map(c => (c.ref.toA1, c.unit, c.sheetUnit)),
        Some(("B6", None, None))
      )
    } *> search(kpis, "revenue Q3 2025").map { cs =>
      assertEquals(cs.headOption.flatMap(_.unit), Some("$mm"))
    } *> search(assumptions, "tax rate").map { cs =>
      assertEquals(
        cs.headOption.map(c => (c.ref.toA1, c.unit, c.sheetUnit)),
        Some(("C7", None, None))
      )
    } *> search(assumptions, "entry multiple").map { cs =>
      assertEquals(cs.headOption.flatMap(_.unit), Some("x"))
    } *> search(assumptions, "LTM EBITDA").map { cs =>
      assertEquals(cs.headOption.flatMap(_.unit), Some("$mm"))
    }
  }

  test("unit note: a percent row or column takes no unit from the other side or the sheet") {
    val kpis = Sheet("KPIs")
      .t("A1", "Board KPI Summary ($ in millions)")
      .t("B3", "FY2025 ($mm)")
      .t("C3", "Q3 2025")
      .t("D3", "YoY %")
      .t("A4", "Revenue ($mm)")
      .n("B4", 250)
      .n("C4", 66)
      .n("D4", 0.08)
      .t("A5", "Revenue")
      .n("B5", 250)
      .t("A6", "EBITDA margin %")
      .n("B6", 0.21)
    def units(q: String) =
      search(kpis, q).map(_.headOption.map(c => (c.ref.toA1, c.unit, c.sheetUnit)))
    for
      yoy <- units("revenue YoY %")
      margin <- units("EBITDA margin % FY2025")
      plain <- units("revenue FY2025")
      quarter <- units("revenue Q3 2025")
    yield
      assertEquals(yoy, Some(("D4", None, None)))
      assertEquals(margin, Some(("B6", None, None)))
      assertEquals(plain.flatMap(_._2), Some("$mm"))
      assertEquals(quarter, Some(("C4", Some("$mm"), None)))
  }

  test("unit note: a column header (`FY2024 ($mm)`) is never the sheet's note") {
    val sheet = Sheet("KPIs")
      .t("A1", "Orion KPIs")
      .t("B3", "FY2024 ($mm)")
      .t("C3", "YoY %")
      .t("A4", "Revenue")
      .n("B4", 100)
      .n("C4", 0.1)
      .t("A5", "Customers")
      .n("B5", 40)
    search(sheet, "revenue YoY %").map { cs =>
      assertEquals(
        cs.headOption.map(c => (c.ref.toA1, c.unit, c.sheetUnit)),
        Some(("C4", None, None))
      )
    } *> search(sheet, "customers").map { cs =>
      assertEquals(cs.headOption.map(c => (c.unit, c.sheetUnit)), Some((None, None)))
    }
  }

  test("unit cell: the first text cell along the row, in a column headed `Unit` or nothing") {
    val sheet = Sheet("Credit")
      .t("B3", "Q1 2025")
      .t("C3", "Q2 2025")
      .t("D3", "Q3 2025")
      .t("A4", "Net debt / EBITDA")
      .n("B4", 3.2)
      .n("C4", 3.1)
      .n("D4", 2.9)
      .t("E4", "x")
    search(sheet, "net debt / EBITDA Q1 2025").map { cs =>
      assertEquals(cs.headOption.map(c => (c.ref.toA1, c.unit)), Some(("B4", Some("x"))))
    }
  }

  test("unit cell: a tick in a `Comment` column is not a unit; a unit note right of the title is") {
    val sheet = Sheet("Credit")
      .t("A1", "Norma — Credit stats")
      .t("F1", "($ in thousands)")
      .t("B4", "Q1 2025")
      .t("C4", "Q2 2025")
      .t("D4", "Unit")
      .t("E4", "Comment")
      .t("A5", "Interest cover")
      .n("B5", 4.1)
      .n("C5", 4.3)
      .t("D5", "x")
      .t("A6", "Covenant headroom")
      .n("B6", 80)
      .n("C6", 85)
      .t("E6", "x")
    def units(q: String) =
      search(sheet, q).map(_.headOption.map(c => (c.ref.toA1, c.unit, c.sheetUnit)))
    for
      headroom <- units("covenant headroom Q2 2025")
      cover <- units("interest cover Q2 2025")
    yield
      assertEquals(headroom, Some(("C6", None, Some("$ in thousands"))))
      assertEquals(cover, Some(("C5", Some("x"), None)))
  }

  test("a quarter label under a quarter-end date answers the quarter in full") {
    val sheet = Sheet("Quarterly")
      .put(at("B3"), CellValue.DateTime(LocalDate.of(2025, 6, 30).atStartOfDay))
      .put(at("C3"), CellValue.DateTime(LocalDate.of(2025, 9, 30).atStartOfDay))
      .t("B4", "Q2 2025")
      .t("C4", "Q3 2025")
      .t("A5", "Revenue")
      .n("B5", 10)
      .n("C5", 12)
    search(sheet, "revenue Q3 2025").map { cs =>
      assertEquals(
        cs.headOption.map(c => (c.ref.toA1, c.score, c.period.map(_.show))),
        Some(("C5", 1.0, Some("Q3 2025")))
      )
    }
  }

  test("a quarter merged over its months names the total, not the months") {
    val sheet = Sheet("By Quarter")
      .t("B3", "Q3 2025")
      .merge(CellRange.parse("B3:E3").toOption.get)
      .t("B4", "Jul")
      .t("C4", "Aug")
      .t("D4", "Sep")
      .t("E4", "Total")
      .t("A5", "Revenue")
      .n("B5", 16)
      .n("C5", 17)
      .n("D5", 18)
      .n("E5", 51)
    search(sheet, "revenue Q3 2025").map { cs =>
      assertEquals(cs.headOption.map(_.ref.toA1), Some("E5"))
      assert(cs.drop(1).forall(_.score < 0.5), cs.map(c => (c.ref.toA1, c.score)).toString)
    }
  }

  test("a header cell (a hit, or a period such as `Actual`) is not an answer") {
    val sheet = Sheet("Budget vs Actual")
      .t("B3", "Q3 2026")
      .merge(CellRange.parse("B3:D3").toOption.get)
      .t("A4", "Variance")
      .t("B4", "Actual")
      .t("C4", "Budget")
      .t("D4", "Var")
      .t("A5", "Revenue")
      .n("B5", 11)
      .n("C5", 10)
      .n("D5", 1)
    search(sheet, "Q3 2026 budget variance").map { cs =>
      assert(!cs.exists(_.ref.row.index0 == 3), cs.map(_.ref.toA1).toString)
    }
  }

  test("a year-like data row is not a header when its column's header names another year") {
    val sheet = Sheet("Model")
      .n("B3", 2023)
      .n("C3", 2024)
      .n("D3", 2025)
      .t("A4", "Units sold")
      .n("B4", 2025)
      .n("C4", 2040)
      .n("D4", 2060)
      .t("A5", "Revenue")
      .n("B5", 100)
      .n("C5", 110)
      .n("D5", 121)
    search(sheet, "revenue 2025").map { cs =>
      assertEquals(cs.map(_.ref.toA1), Vector("D5"))
    }
  }

  test("a period column that names what it holds (`Var`) is not flavoured by the file name") {
    val sheet = Sheet("Budget vs Actual")
      .t("B3", "Q3 2026")
      .merge(CellRange.parse("B3:D3").toOption.get)
      .t("B4", "Actual")
      .t("C4", "Budget")
      .t("D4", "Var")
      .t("A5", "Revenue")
      .n("B5", 11)
      .n("C5", 10)
      .n("D5", 1)
    val wb = SheetSource.inMemory(Workbook(Vector(sheet)))
    val ctx = SheetContext(
      "everline_budget_2026.xlsx",
      sheet.name,
      0,
      Labels.tokens(sheet.name.value),
      Labels.tokens("everline budget 2026"),
      true,
      true
    )
    wb.usedRange(sheet.name).flatMap(u => wb.grid(sheet.name, u.get)).map { g =>
      // either scenario word fits a variance column, at the same small cost
      Vector("actual", "budget").foreach { word =>
        val q = QueryText.parse(s"Q3 2026 $word revenue variance", Set.empty)
        assertEquals(
          GridSearch.search(g, q, ctx).headOption.map(c => (c.ref.toA1, c.score)),
          Some(("D5", 0.8))
        )
      }
    }
  }

  test("a variance column takes only a scenario its header row names; a `Total` column none") {
    val sheet = Sheet("Quarterly")
      .t("B3", "Q3 2026")
      .merge(CellRange.parse("B3:D3").toOption.get)
      .t("B4", "Actual")
      .t("C4", "Budget")
      .t("D4", "Var")
      .t("A5", "Revenue")
      .n("B5", 11)
      .n("C5", 10)
      .n("D5", 1)
    val total = Sheet("Summary")
      .t("B3", "FY25 Total")
      .t("A4", "Revenue")
      .n("B4", 536)
    def best(s: Sheet, q: String) = search(s, q).map(_.headOption.map(c => (c.ref.toA1, c.score)))
    for
      actual <- best(sheet, "Q3 2026 actual revenue variance")
      budget <- best(sheet, "Q3 2026 budget revenue variance")
      forecast <- search(sheet, "Q3 2026 forecast revenue variance")
      fy <- search(total, "budget revenue FY25")
    yield
      assertEquals(actual, Some(("D5", 0.8)))
      assertEquals(budget, Some(("D5", 0.8)))
      assert(forecast.forall(_.score < 0.5), forecast.map(c => (c.ref.toA1, c.score)).toString)
      assert(fy.forall(_.score < 0.5), fy.map(c => (c.ref.toA1, c.score)).toString)
  }

  test("a variance column takes only the scenarios of its own group, not its whole header row") {
    // `Q1 2026: Actual | Budget | Var` and `Q2 2026: Forecast | Budget | Var` in one header row
    val sheet = Sheet("Mixed")
      .t("B3", "Q1 2026")
      .merge(CellRange.parse("B3:D3").toOption.get)
      .t("E3", "Q2 2026")
      .merge(CellRange.parse("E3:G3").toOption.get)
      .t("B4", "Actual")
      .t("C4", "Budget")
      .t("D4", "Var")
      .t("E4", "Forecast")
      .t("F4", "Budget")
      .t("G4", "Var")
      .t("A5", "Revenue")
      .n("B5", 50)
      .n("C5", 48)
      .n("D5", 2)
      .n("E5", 55)
      .n("F5", 52)
      .n("G5", 3)
    // with merges unknown, `Q1 2026` fills right up to `Q2 2026`: the same groups
    def check(merges: Boolean): IO[Unit] =
      def best(q: String) =
        search(sheet, q, merges = merges).map(_.headOption.map(c => (c.ref.toA1, c.score)))
      def weak(q: String) = search(sheet, q, merges = merges).map { cs =>
        assert(
          cs.forall(_.score < 0.5),
          s"$q (merges=$merges): " + cs.map(c => (c.ref.toA1, c.score))
        )
      }
      for
        q1Actual <- best("Q1 2026 actual revenue variance")
        q1Budget <- best("Q1 2026 budget revenue variance")
        q2Forecast <- best("Q2 2026 forecast revenue variance")
        q2Budget <- best("Q2 2026 budget revenue variance")
        _ <- weak("Q1 2026 forecast revenue variance")
        _ <- weak("Q2 2026 actual revenue variance")
      yield
        assertEquals(q1Actual, Some(("D5", 0.8)), s"merges=$merges")
        assertEquals(q1Budget, Some(("D5", 0.8)), s"merges=$merges")
        assertEquals(q2Forecast, Some(("G5", 0.8)), s"merges=$merges")
        assertEquals(q2Budget, Some(("G5", 0.8)), s"merges=$merges")
    check(merges = true) *> check(merges = false)
  }

  test("a label repeated twice in its column (statement and reconciliation) is not penalised") {
    val sheet = Sheet("P&L")
      .t("B3", "FY2025")
      .t("A4", "Net Income")
      .n("B4", 10)
      .t("A6", "Net Income")
      .n("B6", 10)
    search(sheet, "net income 2025").map { cs =>
      assertEquals(cs.map(_.score).distinct, Vector(1.0))
    }
  }
