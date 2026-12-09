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

  // --- layouts: block headings, weak words, cadence, year groups, year formats, data tables ----

  private val monthYear = CellStyle.default.withNumFmt(NumFmt.Custom("mmm-yy"))
  private def styled(s: Sheet, a1: String, v: Double, code: String): Sheet =
    s.put(
      at(a1),
      CellValue.Number(BigDecimal(v)),
      CellStyle.default.withNumFmt(NumFmt.Custom(code))
    )
  private def dates(s: Sheet, row: Int, firstCol: Int, ds: Vector[LocalDate], code: String) =
    val st = CellStyle.default.withNumFmt(NumFmt.Custom(code))
    ds.zipWithIndex.foldLeft(s)((acc, d) => acc.put(ARef.from1(firstCol + d._2, row), d._1, st))
  private def eom(y: Int, m: Int) = java.time.YearMonth.of(y, m).atEndOfMonth
  private def scores(cs: Vector[Candidate]) = cs.map(c => (c.ref.toA1, c.score))

  private val debtBlocks = Sheet("Debt")
    .t("B1", "Pembroke Packaging")
    .t("C4", "FY2025")
    .t("D4", "FY2026")
    .t("B6", "First Lien Debt")
    .t("B7", "Beginning")
    .n("C7", 400)
    .n("D7", 380)
    .t("B8", "Ending")
    .n("C8", 380)
    .n("D8", 355)
    .t("B10", "First Lien Debt, Net of Cash")
    .t("B11", "Less: Cash")
    .n("C11", 45)
    .n("D11", 52)
    .t("B12", "Ending")
    .n("C12", 335)
    .n("D12", 303)
    .t("B14", "Second Lien Notes")
    .t("B15", "Ending")
    .n("C15", 150)
    .n("D15", 150)

  test("a section heading covers words the row label leaves open; the exact heading wins") {
    for
      exact <- search(debtBlocks, "first lien debt ending FY2026")
      longer <- search(debtBlocks, "first lien debt net of cash ending FY2026")
      none <- search(debtBlocks, "third lien ending FY2026")
    yield
      assertEquals(exact.head.ref.toA1, "D8")
      assert(math.abs(exact.head.score - 0.95) < 1e-9, scores(exact).toString)
      // two of the five heading words were not asked: 0.95 x (1 - 0.4 x 2/5)
      assertEquals(exact.find(_.ref.toA1 == "D12").map(c => math.round(c.score * 1000)), Some(798L))
      assertEquals(longer.head.ref.toA1, "D12")
      assertEquals(longer.head.score, 0.95)
      assertEquals(none, Vector.empty)
  }

  test("a row label under several headings is one label per heading, not a data column") {
    search(debtBlocks, "ending FY2026").map { cs =>
      assertEquals(scores(cs).toSet, Set(("D8", 1.0), ("D12", 1.0), ("D15", 1.0)))
    }
  }

  test("`% Margin` reads the row above it as its parent") {
    val sheet = Sheet("P&L")
      .t("A1", "Acme Robotics")
      .t("B3", "FY2025")
      .t("A4", "Revenue")
      .n("B4", 100)
      .t("A5", "Gross Profit")
      .n("B5", 40)
      .t("A6", "% Margin")
      .n("B6", 0.4)
      .t("A7", "EBITDA")
      .n("B7", 20)
      .t("A8", "% Margin")
      .n("B8", 0.2)
    for
      gross <- search(sheet, "gross profit % margin 2025")
      both <- search(sheet, "% margin 2025")
    yield
      assertEquals(scores(gross), Vector(("B6", 0.95)))
      assertEquals(both.map(_.ref.toA1).toSet, Set("B6", "B8"))
  }

  test("a heading that names LTM gives it to its rows; a plain question skips them") {
    val months = Vector(eom(2026, 1), eom(2026, 2), eom(2026, 3))
    val sheet = dates(Sheet("Model").t("A1", "Larkspur Supply"), 4, 2, months, "mmm-yy")
      .t("A6", "I. Monthly Financials")
      .t("A7", "EBITDA")
      .n("B7", 10)
      .n("C7", 11)
      .n("D7", 12)
      .t("A9", "II. Rolling LTM Financials")
      .t("A10", "EBITDA")
      .n("B10", 100)
      .n("C10", 110)
      .n("D10", 120)
    for
      ltm <- search(sheet, "LTM EBITDA Mar 2026")
      plain <- search(sheet, "EBITDA Mar 2026")
    yield
      assertEquals(scores(ltm), Vector(("D10", 1.0)))
      assertEquals(scores(plain), Vector(("D7", 1.0)))
  }

  test("a title row is no heading") {
    val months = Vector(eom(2026, 1), eom(2026, 2), eom(2026, 3))
    val sheet = dates(Sheet("Model").t("A1", "Rolling LTM summary"), 3, 2, months, "mmm-yy")
      .t("A4", "EBITDA")
      .n("B4", 10)
      .n("C4", 11)
      .n("D4", 12)
    for
      plain <- search(sheet, "EBITDA Mar 2026")
      ltm <- search(sheet, "LTM EBITDA Mar 2026")
    yield
      assertEquals(scores(plain), Vector(("D4", 1.0)))
      assertEquals(ltm, Vector.empty)
  }

  test("weak words: one or two may go unmatched (x0.8 each) when the labels are exact") {
    val sheet = Sheet("Credit")
      .t("A1", "Pembroke Packaging")
      .t("B3", "FY2025")
      .t("A4", "Senior Debt")
      .n("B4", 100)
      .t("A5", "Cash")
      .n("B5", 20)
    for
      one <- search(sheet, "cash balance 2025")
      two <- search(sheet, "cash ending balance 2025")
      three <- search(sheet, "cash ending balance amount 2025")
      strong <- search(sheet, "highest cash 2025")
      extra <- search(sheet, "total debt 2025")
    yield
      assertEquals(scores(one), Vector(("B5", 0.8)))
      assertEquals(one.head.unmatched, Vector("balance"))
      assertEquals(two.map(c => math.round(c.score * 100)), Vector(64L))
      assertEquals(three, Vector.empty)
      assertEquals(strong, Vector.empty)
      // `Senior` is a word the question did not ask: no near match
      assertEquals(extra, Vector.empty)
  }

  test("quarter subtotals labelled by the quarter-end month; quarterly columns with no Q label") {
    val subtotals =
      dates(
        Sheet("Monthly").t("A1", "Larkspur"),
        4,
        2,
        Vector(7, 8, 9, 9).map(eom(2026, _)),
        "mmm-yy"
      )
        .t("A5", "Revenue")
        .n("B5", 10)
        .n("C5", 20)
        .n("D5", 30)
        .n("E5", 60)
    val quarterly =
      dates(
        Sheet("Summary").t("A1", "Marlow"),
        4,
        2,
        Vector(3, 6, 9, 12).map(eom(2026, _)),
        "mmm-yy"
      )
        .t("A5", "Revenue")
        .n("B5", 1)
        .n("C5", 2)
        .n("D5", 3)
        .n("E5", 4)
    def best(cs: Vector[Candidate]) =
      cs.filter(_.score >= Ranking.Min).map(c => (c.ref.toA1, c.score))
    for
      q3 <- search(subtotals, "revenue Q3 2026")
      sep <- search(subtotals, "revenue Sep 2026")
      qq3 <- search(quarterly, "revenue Q3 2026")
      qsep <- search(quarterly, "revenue Sep 2026")
      year <- search(quarterly, "revenue FY2026")
    yield
      assertEquals(best(q3), Vector(("E5", 1.0)))
      assertEquals(q3.head.period.map(_.show), Some("Q3 2026"))
      assertEquals(best(sep), Vector(("D5", 1.0)))
      assertEquals(best(qq3), Vector(("D5", 1.0)))
      assertEquals(best(qsep), Vector(("D5", 1.0)))
      assertEquals(best(year), Vector.empty)
  }

  test("months under a merged year header are months; the year's own total column is the year") {
    val sheet = dates(
      Sheet("Monthly P&L")
        .t("A1", "Larkspur")
        .t("B3", "FY2025A")
        .merge(CellRange.parse("B3:E3").toOption.get),
      4,
      2,
      Vector(1, 2, 3).map(eom(2025, _)),
      "mmm-yy"
    ).t("E4", "FY2025A")
      .t("A5", "Revenue")
      .n("B5", 1)
      .n("C5", 2)
      .n("D5", 3)
      .n("E5", 6)
    search(sheet, "revenue FY2025").map { cs =>
      assertEquals(cs.filter(_.score >= Ranking.Min).map(_.ref.toA1), Vector("E5"))
      assertEquals(
        cs.find(_.ref.toA1 == "B5").flatMap(_.period).map(_.show),
        Some("Jan 2025 Actual")
      )
    }
  }

  test("year headers shown by a number format: FY2018B on a number, FY'19E on a date") {
    val sheet = styled(Sheet("Financials").t("A1", "Orchid"), "B3", 2018, "\"FY\"0\"B\"")
      .put(
        at("C3"),
        LocalDate.of(2019, 12, 31),
        CellStyle.default.withNumFmt(NumFmt.Custom("\"FY'\"yy\"E\""))
      )
      .t("A4", "Revenue")
      .n("B4", 100)
      .n("C4", 112)
    // twelve months shown as `yyyy` stay months
    val yearly =
      dates(Sheet("Monthly").t("A1", "Orchid"), 3, 2, (1 to 12).map(eom(2025, _)).toVector, "yyyy")
        .t("A4", "Revenue")
    val withValues =
      (2 to 13).foldLeft(yearly)((s, c) => s.put(ARef.from1(c, 4), CellValue.Number(BigDecimal(c))))
    for
      budget <- search(sheet, "revenue FY2018 budget")
      estimate <- search(sheet, "revenue FY2019 estimate")
      months <- search(withValues, "revenue 2025")
    yield
      assertEquals(scores(budget), Vector(("B4", 1.0)))
      assertEquals(scores(estimate), Vector(("C4", 1.0)))
      assert(months.forall(_.score < Ranking.Min), scores(months).toString)
  }

  test("a number in the question meets only an equal number in a label (`9x` = `9.0x`)") {
    val sheet = Sheet("Returns")
      .t("B1", "Redwood")
      .t("C4", "Net IRR")
      .t("B6", "8.0x Exit Multiple")
      .t("B7", "Fund IV")
      .n("C7", 0.12)
      .t("B9", "9.0x Exit Multiple")
      .t("B10", "Fund IV")
      .n("C10", 0.14)
    for
      nine <- search(sheet, "Fund IV net IRR at 9x exit multiple")
      eleven <- search(sheet, "Fund IV net IRR at 11x exit multiple")
      any <- search(sheet, "Fund IV net IRR")
    yield
      assertEquals(scores(nine), Vector(("C10", 0.95)))
      assertEquals(eleven, Vector.empty)
      assertEquals(any.map(_.ref.toA1).toSet, Set("C7", "C10"))
  }

  test("a cell inside a data table (TABLE()) is never a candidate") {
    val plain =
      Sheet("Sensitivity").t("A1", "Umber").t("B3", "Net IRR").t("A4", "Fund IV").n("B4", 0.2)
    val table = plain.put(
      at("B4"),
      CellValue.Formula(
        "TABLE(B1,)",
        Some(CellValue.Number(BigDecimal("0.2"))),
        com.tjclp.xl.cells.FormulaKind
          .DataTable(
            CellRange.parse("B4:B5").toOption.get,
            dt2D = false,
            dtr = true,
            Some(at("B1")),
            None
          )
      )
    )
    for
      before <- search(plain, "Fund IV net IRR")
      after <- search(table, "Fund IV net IRR")
    yield
      assertEquals(before.map(_.ref.toA1), Vector("B4"))
      assertEquals(after, Vector.empty)
  }

  /** The one cell an `ok` answer cites, `not_found`, or the status of anything else. */
  private def outcome(cs: Vector[Candidate]): String =
    val r = Ranking.rank(cs, 5, runnersUp = false)
    r.status match
      case QueryStatus.Ok => r.answer.map(_.candidate.ref.toA1).getOrElse("ok")
      case QueryStatus.NotFound => "not_found"
      case other => other.toString

  test("a quarter-end month repeated under another scenario stays its month, not the quarter") {
    val sheet = dates(
      Sheet("Flash")
        .t("B1", "Vesper Tools")
        .t("C4", "Actual")
        .t("D4", "Actual")
        .t("E4", "Actual")
        .t("F4", "Budget"),
      5,
      3,
      Vector(1, 2, 3, 3).map(eom(2025, _)),
      "mmm-yy"
    )
      .t("B6", "Revenue")
      .n("C6", 100)
      .n("D6", 110)
      .n("E6", 120)
      .n("F6", 125)
    for
      marBudget <- search(sheet, "revenue Mar 2025 budget")
      q1Budget <- search(sheet, "revenue Q1 2025 budget")
      q1 <- search(sheet, "revenue Q1 2025")
    yield
      assertEquals(outcome(marBudget), "F6")
      assertEquals(outcome(q1Budget), "not_found")
      assertEquals(outcome(q1), "not_found")
  }

  test("a section heading stops at the blank row after its block") {
    val sheet = Sheet("Segments")
      .t("A1", "Wren Holdings")
      .t("B4", "FY2024")
      .t("C4", "FY2025")
      .t("A5", "Construction")
      .t("A6", "Revenue")
      .n("B6", 100)
      .n("C6", 110)
      .t("A7", "EBITDA")
      .n("B7", 20)
      .n("C7", 22)
      .t("A8", "Industrial")
      .t("A9", "Revenue")
      .n("B9", 200)
      .n("C9", 210)
      .t("A10", "EBITDA")
      .n("B10", 50)
      .n("C10", 52)
      .t("A12", "Total Revenue")
      .n("B12", 300)
      .n("C12", 320)
      .t("A13", "Total EBITDA")
      .n("B13", 70)
      .n("C13", 74)
      .t("A14", "Net Debt")
      .n("B14", 400)
      .n("C14", 380)
      .t("A15", "Headcount")
      .n("B15", 900)
      .n("C15", 950)
    for
      heads <- search(sheet, "Industrial headcount FY2025")
      debt <- search(sheet, "Industrial net debt FY2025")
      ebitda <- search(sheet, "Industrial EBITDA FY2025")
      construction <- search(sheet, "Construction revenue FY2025")
    yield
      assertEquals(outcome(heads), "not_found")
      assertEquals(outcome(debt), "not_found")
      assertEquals(outcome(ebitda), "C10")
      assertEquals(outcome(construction), "C6")
  }

  test("`per` is a required word: `revenue per store` is the ratio row or nothing") {
    val withRatio = Sheet("Store KPIs")
      .t("A1", "Tansy Goods")
      .t("C4", "FY2025")
      .t("B5", "Revenue")
      .n("C5", 9900)
      .t("B6", "Stores")
      .n("C6", 96)
      .t("B7", "Revenue per store")
      .n("C7", 103.1)
    val noRatio = Sheet("Store KPIs")
      .t("A1", "Tansy Goods")
      .t("C4", "FY2025")
      .t("B5", "Revenue")
      .n("C5", 9900)
      .t("B6", "Stores")
      .n("C6", 96)
    for
      ratio <- search(withRatio, "revenue per store FY2025")
      by <- search(withRatio, "revenue by store FY2025")
      none <- search(noRatio, "revenue per store FY2025")
    yield
      assertEquals(outcome(ratio), "C7")
      assertEquals(outcome(by), "not_found")
      assertEquals(outcome(none), "not_found")
  }

  test("a scenario or span in the month label's own cell keeps a repeated month its month") {
    def sheet(fourth: String) = Sheet("Flash")
      .t("B1", "Alder Supply")
      .t("C5", "Jan-25")
      .t("D5", "Feb-25")
      .t("E5", "Mar-25")
      .t("F5", fourth)
      .t("B6", "Revenue")
      .n("C6", 100)
      .n("D6", 110)
      .n("E6", 120)
      .n("F6", 125)
      .t("B7", "EBITDA")
      .n("C7", 20)
      .n("D7", 22)
      .n("E7", 24)
      .n("F7", 26)
    val budget = sheet("Mar-25 Budget")
    val ltm = sheet("Mar-25 LTM")
    for
      q1 <- search(budget, "revenue Q1 2025")
      q1Budget <- search(budget, "EBITDA Q1 2025 budget")
      marBudget <- search(budget, "revenue Mar 2025 budget")
      ltmQ1 <- search(ltm, "revenue Q1 2025")
      ltmMar <- search(ltm, "LTM revenue Mar 2025")
    yield
      assertEquals(outcome(q1), "not_found")
      assertEquals(outcome(q1Budget), "not_found")
      assertEquals(outcome(marBudget), "F6")
      assertEquals(outcome(ltmQ1), "not_found")
      assertEquals(outcome(ltmMar), "F6")
  }

  test("`by month` needs a month label of the cell: the year column is not a breakdown") {
    val sheet = dates(
      Sheet("Monthly").t("A1", "Larch Foods"),
      4,
      2,
      (1 to 12).toVector.map(eom(2025, _)),
      "mmm-yy"
    ).t("N4", "FY2025")
      .t("A5", "Revenue")
    val filled = (2 to 13)
      .foldLeft(sheet)((s, c) => s.put(ARef.from1(c, 5), CellValue.Number(BigDecimal(10))))
      .n("N5", 120)
    for
      byMonth <- search(filled, "revenue by month 2025")
      byQuarter <- search(filled, "revenue by quarter 2025")
      year <- search(filled, "revenue FY2025")
    yield
      assertEquals(outcome(byMonth), "not_found")
      assertEquals(outcome(byQuarter), "not_found")
      assertEquals(outcome(year), "N5")
  }

  test("a repeated month is a quarter or year total only when the whole row has the pattern") {
    def row(name: String, months: Vector[Int], values: Vector[Double]) =
      val withDates =
        dates(Sheet("Monthly").t("A1", s"$name Ltd"), 4, 2, months.map(eom(2025, _)), "mmm-yy")
          .t("A5", "Revenue")
      values.zipWithIndex.foldLeft(withDates)((s, v) =>
        s.put(ARef.from1(2 + v._2, 5), CellValue.Number(BigDecimal(v._1)))
      )
    // twelve months, then December again holding the year
    val upton = row("Upton", (1 to 12).toVector :+ 12, Vector.fill(12)(100.0) :+ 1200.0)
    // six months, then June again holding the half year
    val dunlin = row("Dunlin", (1 to 6).toVector :+ 6, Vector.fill(6)(100.0) :+ 600.0)
    // nine months with three quarter subtotals, then September again: the year to date
    val nine = Vector(1, 2, 3, 3, 4, 5, 6, 6, 7, 8, 9, 9, 9)
    val egret = row(
      "Egret",
      nine,
      Vector(10.0, 10, 10, 30, 10, 10, 10, 30, 10, 10, 10, 30, 90)
    )
    // every quarter subtotalled, then the year
    val full = (1 to 4).toVector.flatMap(q => Vector(q * 3 - 2, q * 3 - 1, q * 3, q * 3)) :+ 12
    val whole = row(
      "Wigeon",
      full,
      (1 to 4).toVector.flatMap(_ => Vector(10.0, 10, 10, 30)) :+ 120.0
    )
    for
      uQ4 <- search(upton, "revenue Q4 2025")
      uDec <- search(upton, "revenue Dec 2025")
      dQ2 <- search(dunlin, "revenue Q2 2025")
      eFy <- search(egret, "revenue FY2025")
      eYear <- search(egret, "revenue 2025")
      eQ3 <- search(egret, "revenue Q3 2025")
      wQ3 <- search(whole, "revenue Q3 2025")
      wFy <- search(whole, "revenue FY2025")
    yield
      assertEquals(outcome(uQ4), "not_found")
      assertNotEquals(outcome(uDec), "M5")
      assertNotEquals(outcome(uDec), "N5")
      assertEquals(
        uDec.filter(_.score >= Ranking.Min).map(_.ref.toA1).toSet,
        Set("M5", "N5")
      )
      assertEquals(outcome(dQ2), "not_found")
      assertEquals(outcome(eFy), "not_found")
      assertEquals(outcome(eYear), "not_found")
      assertEquals(outcome(eQ3), "M5")
      assertEquals(outcome(wQ3), "M5")
      assertEquals(outcome(wFy), "R5")
  }

  test("a heading word named only to exclude it covers nothing unless the question excludes it") {
    val debt = Sheet("Debt")
      .t("B1", "Pike Rail")
      .t("C4", "FY2025")
      .t("D4", "FY2026")
      .t("B6", "Senior Debt, Net of Cash")
      .t("B7", "Less: Cash")
      .n("C7", 40)
      .n("D7", 45)
      .t("B8", "Ending")
      .n("C8", 260)
      .n("D8", 250)
    val segments = Sheet("Segments")
      .t("B1", "Saffron Mills")
      .t("C4", "FY2025")
      .t("B6", "Overall (ex Halberd)")
      .t("B7", "Revenue")
      .n("C7", 190)
    for
      cash <- search(debt, "ending cash FY2026")
      senior <- search(debt, "senior debt ending FY2026")
      halberd <- search(segments, "Halberd revenue FY2025")
      excluding <- search(segments, "revenue excluding Halberd FY2025")
    yield
      assertEquals(outcome(cash), "not_found")
      assertEquals(outcome(senior), "D8")
      assertEquals(outcome(halberd), "not_found")
      assertEquals(outcome(excluding), "C7")
  }
