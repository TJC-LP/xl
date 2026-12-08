package com.tjclp.xl.cli.query

import java.nio.file.{Files, Path, Paths}
import java.time.LocalDate

import cats.effect.{ExitCode, IO, IOApp}
import cats.syntax.all.*

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, CellRange, Column}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.sheets.ColumnProperties
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.numfmt.NumFmt

/**
 * The made-up workbooks the `xl query` eval runs against: ten companies, 30 books, generated in
 * process from closed forms (never checked in). Money is $ millions; inputs are integer tenths
 * divided by 10, so every value is exact. Formula cells carry the library's recalculated caches.
 */
object QueryFixtures:

  final case class Company(k: Int, slug: String, name: String, b: Int)

  val companies: Vector[Company] = Vector(
    Company(0, "acme", "Acme Robotics", 1000),
    Company(1, "borealis", "Borealis Foods", 1400),
    Company(2, "cobalt", "Cobalt Health", 800),
    Company(3, "dunmore", "Dunmore Logistics", 2000),
    Company(4, "everline", "Everline Software", 600),
    Company(5, "fjord", "Fjord Outdoor", 1200),
    Company(6, "granite", "Granite Insurance", 1600),
    Company(7, "harbor", "Harbor Media", 900),
    Company(8, "ironwood", "Ironwood Energy", 2400),
    Company(9, "juniper", "Juniper Retail", 500)
  )

  private def co(slug: String): Company =
    companies.find(_.slug == slug).getOrElse(sys.error(s"unknown company $slug"))

  /** Rows of the large sales detail book: enough worksheet XML to cross the streaming threshold. */
  val detailRows: Int = 60000

  // --- cell helpers -------------------------------------------------------------------------

  private def at(a1: String): ARef = ARef.parse(a1).fold(e => sys.error(e), identity)
  private def range(a1: String): CellRange = CellRange.parse(a1).fold(e => sys.error(e), identity)
  private def col(index1: Int): String = Column.from0(index1 - 1).toLetter
  private def tenths(t: Int): BigDecimal = BigDecimal(t) / 10
  private def f(expr: String): CellValue = CellValue.Formula(expr, None)

  private val monthYear = CellStyle.default.withNumFmt(NumFmt.Custom("mmm-yy"))

  extension (s: Sheet)
    private def text(a1: String, v: String): Sheet = s.put(at(a1), CellValue.Text(v))
    private def num(a1: String, v: BigDecimal): Sheet = s.put(at(a1), CellValue.Number(v))
    private def fx(a1: String, expr: String): Sheet = s.put(at(a1), f(expr))
    private def date(a1: String, d: LocalDate, style: Option[CellStyle] = None): Sheet =
      style.fold(s.put(at(a1), d))(st => s.put(at(a1), d, st))

  // --- quarterly drivers (tenths) -------------------------------------------------------------

  final case class Drivers(
    product: Int,
    service: Int,
    other: Int,
    materials: Int,
    labor: Int,
    freight: Int,
    sm: Int,
    rd: Int,
    ga: Int,
    da: Int,
    interest: Int,
    onetime: Int
  ):
    def revenue: Int = product + service + other
    def cogs: Int = materials + labor + freight
    def opex: Int = sm + rd + ga + da

  def drivers(c: Company, year: Int, q: Int): Drivers =
    val b = c.b
    val t = q + 4 * (year - 2025)
    Drivers(
      product = b + 40 * t,
      service = b / 5 + 10 * t,
      other = 15 + c.k,
      materials = 3 * b / 10 + 12 * t,
      labor = b / 10 + 5 * t,
      freight = 20 + t,
      sm = b / 5 + 8 * t,
      rd = b / 10 + 4 * t,
      ga = b / 20 + 28 + 2 * t,
      da = b / 25 + t,
      interest = 30 + 5 * c.k,
      onetime = 10 + c.k
    )

  // --- T-A: quarterly P&L, with Summary and Notes ---------------------------------------------

  private def quarterlyPnl(c: Company): Sheet =
    val qCols = Vector("C", "D", "E", "F")
    val inputs: Vector[(Int, String, Drivers => Int)] = Vector(
      (7, "  Product revenue", _.product),
      (8, "  Service revenue", _.service),
      (9, "  Other revenue", _.other),
      (13, "  Materials", _.materials),
      (14, "  Direct labor", _.labor),
      (15, "  Freight", _.freight),
      (22, "  Sales & Marketing", _.sm),
      (23, "  Research & Development", _.rd),
      (24, "  General & Administrative", _.ga),
      (25, "  Depreciation & Amortization", _.da),
      (29, "Interest expense", _.interest),
      (39, "Restructuring & one-time items", _.onetime)
    )
    // (row, label, formula with `#` for the column letter)
    val formulas: Vector[(Int, String, String)] = Vector(
      (10, "Total Revenue", "SUM(#7:#9)"),
      (16, "Total COGS", "SUM(#13:#15)"),
      (18, "Gross Profit", "#10-#16"),
      (19, "Gross Margin %", "#18/#10"),
      (26, "Total Operating Expenses", "SUM(#22:#25)"),
      (28, "Operating Income (EBIT)", "#18-#26"),
      (30, "Pre-tax income", "#28-#29"),
      (31, "Taxes", "#30*0.25"),
      (32, "Net Income", "#30-#31"),
      (35, "  Net Income", "#32"),
      (36, "  Interest expense", "#29"),
      (37, "  Taxes", "#31"),
      (38, "  Depreciation & Amortization", "#25"),
      (41, "Adjusted EBITDA (1)", "#42+#39"),
      (42, "EBITDA", "SUM(#35:#38)"),
      (43, "EBITDA Margin %", "#42/#10")
    )
    val ratios = Map(19 -> "G18/G10", 43 -> "G42/G10")
    val header = Sheet("P&L")
      .text("B1", c.name)
      .text("B2", "Income Statement ($ in millions)")
      .text("C3", "Fiscal Year 2025")
      .merge(range("C3:F3"))
      .text("C4", "Q1")
      .text("D4", "Q2")
      .text("E4", "Q3")
      .text("F4", "Q4")
      .text("G4", "FY2025")
      .text("B6", "Revenue")
      .text("B12", "Cost of Goods Sold")
      .text("B21", "Operating Expenses")
      .text("B34", "EBITDA Reconciliation")
      .text("B45", "(1) Adjusted EBITDA excludes restructuring and one-time items.")
    val withInputs = inputs.foldLeft(header) { case (s, (row, label, pick)) =>
      val values = qCols.zipWithIndex.foldLeft(s.text(s"B$row", label)) { case (acc, (cl, i)) =>
        acc.num(s"$cl$row", tenths(pick(drivers(c, 2025, i + 1))))
      }
      values.fx(s"G$row", s"SUM(C$row:F$row)")
    }
    formulas.foldLeft(withInputs) { case (s, (row, label, template)) =>
      val values = qCols.foldLeft(s.text(s"B$row", label)) { (acc, cl) =>
        acc.fx(s"$cl$row", template.replace("#", cl))
      }
      values.fx(s"G$row", ratios.getOrElse(row, s"SUM(C$row:F$row)"))
    }

  private def quarterlySummary(c: Company): Sheet =
    val links = Vector(
      6 -> ("Revenue", 10),
      8 -> ("Gross Profit", 18),
      10 -> ("Gross Margin %", 19),
      12 -> ("Operating Income", 28),
      14 -> ("Net Income", 32),
      16 -> ("Adj. EBITDA", 41),
      18 -> ("EBITDA", 42),
      20 -> ("EBITDA Margin %", 43)
    )
    val header = Sheet("Summary")
      .text("B2", s"${c.name} — Quarterly Summary")
      .text("C4", "Q1 FY25")
      .text("D4", "Q2 FY25")
      .text("E4", "Q3 FY25")
      .text("F4", "Q4 FY25")
      .text("G4", "FY25 Total")
    links.foldLeft(header) { case (s, (row, (label, source))) =>
      Vector("C", "D", "E", "F", "G").foldLeft(s.text(s"B$row", label)) { (acc, cl) =>
        acc.fx(s"$cl$row", s"'P&L'!$cl$source")
      }
    }

  private val notes: Sheet = Sheet("Notes").text("A1", "Prepared by FP&A. Figures are unaudited.")

  // --- T-B: compact P&L -----------------------------------------------------------------------

  private def compactPnl(c: Company): Sheet =
    val qCols = Vector("B", "C", "D", "E")
    val constants: Vector[(Int, String, Drivers => Int)] = Vector(
      (2, "Net Sales", _.revenue),
      (3, "COGS", _.cogs),
      (5, "SG&A", d => d.sm + d.ga),
      (6, "R&D", _.rd),
      (7, "D&A", _.da),
      (12, "One-time items", _.onetime)
    )
    val formulas: Vector[(Int, String, String)] = Vector(
      (4, "Gross Profit", "#2-#3"),
      (8, "Operating Income", "#4-#5-#6-#7"),
      (9, "Adj. EBITDA", "#10+#12"),
      (10, "EBITDA", "#8+#7"),
      (11, "EBITDA %", "#10/#2")
    )
    val header = Vector("1Q25", "2Q25", "3Q25", "4Q25")
      .zip(qCols)
      .foldLeft(Sheet("Income Statement").text("A1", "($ in millions)")) { case (s, (h, cl)) =>
        s.text(s"${cl}1", h)
      }
      .text("F1", "FY25")
    val withConstants = constants.foldLeft(header) { case (s, (row, label, pick)) =>
      qCols.zipWithIndex
        .foldLeft(s.text(s"A$row", label)) { case (acc, (cl, i)) =>
          acc.num(s"$cl$row", tenths(pick(drivers(c, 2025, i + 1))))
        }
        .fx(s"F$row", s"SUM(B$row:E$row)")
    }
    formulas.foldLeft(withConstants) { case (s, (row, label, template)) =>
      qCols
        .foldLeft(s.text(s"A$row", label)) { (acc, cl) =>
          acc.fx(s"$cl$row", template.replace("#", cl))
        }
        .fx(s"F$row", if row == 11 then "F10/F2" else s"SUM(B$row:E$row)")
    }

  // --- T-C: five-year annual ------------------------------------------------------------------

  private def annual(c: Company): Sheet =
    val b = c.b
    val years = Vector("C" -> 2021, "D" -> 2022, "E" -> 2023, "F" -> 2024, "H" -> 2025, "I" -> 2026)
    val header = years
      .take(4)
      .foldLeft(
        Sheet("Financials")
          .text("A1", c.name)
          .text("A2", "Summary Financials")
          .text("A3", "($ in millions; fiscal year ending December 31)")
          .text("B5", "Acct")
          .text("H5", "2025E")
          .text("I5", "2026E")
          .text("H6", "Estimate")
          .text("I6", "Estimate")
      ) { case (s, (cl, year)) => s.num(s"${cl}5", BigDecimal(year)).text(s"${cl}6", "Actual") }
      .text("A7", "Revenue¹")
      .text("A8", "  Cost of sales")
      .text("A9", "Gross Profit")
      .text("A10", "  Gross Margin %")
      .text("A11", "  Operating expenses")
      .text("A12", "EBITDA*")
      .text("A13", "  EBITDA Margin %")
      .text("A14", "  D&A")
      .text("A15", "EBIT")
      .text("A17", "¹ Net of rebates.")
      .text("A18", "* Non-GAAP; see reconciliation.")
      .text("B7", "R-4000")
      .text("B8", "C-5000")
      .text("B11", "X-6000")
      .text("B14", "D-7000")
      .setColumnProperties(Column.from0(1), ColumnProperties(hidden = true))
    years.foldLeft(header) { case (s, (cl, year)) =>
      val i = year - 2021
      s.num(s"${cl}7", tenths(4 * b + 200 * i))
        .num(s"${cl}8", tenths(2 * b + 80 * i))
        .fx(s"${cl}9", s"${cl}7-${cl}8")
        .fx(s"${cl}10", s"${cl}9/${cl}7")
        .num(s"${cl}11", tenths(b + 60 * i))
        .fx(s"${cl}12", s"${cl}9-${cl}11")
        .fx(s"${cl}13", s"${cl}12/${cl}7")
        .num(s"${cl}14", tenths(b / 5 + 10 * i))
        .fx(s"${cl}15", s"${cl}12-${cl}14")
    }

  // --- T-D: monthly, transposed ---------------------------------------------------------------

  private def monthly(c: Company): Sheet =
    val b = c.b
    val header = Vector("Month", "Revenue", "COGS", "Gross Profit", "Opex", "EBITDA").zipWithIndex
      .foldLeft(
        Sheet("Monthly")
          .text("A1", c.name)
          .text("A2", "Monthly P&L — 2025 ($ in millions)")
      ) { case (s, (h, i)) => s.text(s"${col(i + 1)}4", h) }
    val months = (1 to 12).foldLeft(header) { (s, m) =>
      val row = m + 4
      s.date(s"A$row", LocalDate.of(2025, m, 1), Some(monthYear))
        .num(s"B$row", tenths(b / 4 + 10 * m))
        .num(s"C$row", tenths(b / 8 + 4 * m))
        .fx(s"D$row", s"B$row-C$row")
        .num(s"E$row", tenths(b / 10 + 2 * m))
        .fx(s"F$row", s"D$row-E$row")
    }
    Vector("B", "C", "D", "E", "F").foldLeft(months.text("A17", "Total")) { (s, cl) =>
      s.fx(s"${cl}17", s"SUM(${cl}5:${cl}16)")
    }

  // --- T-L: LBO model -------------------------------------------------------------------------

  private def lbo(c: Company): Vector[Sheet] =
    val b = c.b
    val assumptions = Sheet("Assumptions")
      .text("B2", "Transaction Assumptions")
      .text("B4", "Transaction date")
      .date("C4", LocalDate.of(2025, 12, 31))
      .text("B5", "LTM EBITDA")
      .num("C5", BigDecimal(18 * b) / 100)
      .text("D5", "$mm")
      .text("B6", "Entry EV / EBITDA multiple")
      .num("C6", BigDecimal("9.5") + BigDecimal("0.5") * c.k)
      .text("D6", "x")
      .text("B7", "Purchase price (EV)")
      .fx("C7", "C5*C6")
      .text("B8", "Senior debt / EBITDA")
      .num("C8", BigDecimal("4.0"))
      .text("B9", "Sponsor equity %")
      .fx("C9", "'Sources & Uses'!C6/C7")
      .text("B10", "Exit EV / EBITDA multiple")
      .num("C10", BigDecimal("9.0") + BigDecimal("0.5") * c.k)
      .text("B11", "Exit year")
      .num("C11", BigDecimal(2030))
      .text("B12", "Tax rate")
      .num("C12", BigDecimal("0.25"))
    val sources = Sheet("Sources & Uses")
      .text("B2", "Sources & Uses ($ in millions)")
      .text("B4", "Sources")
      .text("C4", "$mm")
      .text("E4", "Uses")
      .text("F4", "$mm")
      .text("B5", "Senior debt")
      .fx("C5", "Assumptions!C8*Assumptions!C5")
      .text("E5", "Purchase price (EV)")
      .fx("F5", "Assumptions!C7")
      .text("B6", "Sponsor equity")
      .fx("C6", "F8-C5-C7")
      .text("E6", "Transaction fees")
      .fx("F6", "F5*0.02")
      .text("B7", "Management rollover")
      .num("C7", BigDecimal(50 + 10 * c.k))
      .text("B8", "Total sources")
      .fx("C8", "SUM(C5:C7)")
      .text("E8", "Total uses")
      .fx("F8", "SUM(F5:F6)")
    val yearCols = Vector("B", "C", "D", "E", "F", "G")
    val projHeader = yearCols.zipWithIndex.foldLeft(
      Sheet("Projections")
        .text("A1", "Projections ($ in millions)")
        .text("A4", "Revenue")
        .text("A5", "EBITDA")
        .text("A6", "Less: Capex")
        .text("A7", "Less: Taxes")
        .text("A8", "Less: Change in NWC")
        .text("A9", "Free cash flow")
        .text("A11", "Net debt")
    ) { case (s, (cl, i)) =>
      val label = if i == 0 then "2025A" else s"${2025 + i}E"
      s.text(s"${cl}3", label)
        .num(s"${cl}4", tenths(4 * b + 300 * i))
        .num(s"${cl}5", tenths(18 * b / 10 + 120 * i))
        .num(s"${cl}6", tenths(b / 2 + 10 * i))
        .num(s"${cl}7", tenths(b / 4 + 20 * i))
        .num(s"${cl}8", tenths(20 + 2 * i))
        .fx(s"${cl}9", s"${cl}5-${cl}6-${cl}7-${cl}8")
        .fx(
          s"${cl}11",
          if i == 0 then "'Sources & Uses'!C5-B9" else s"${yearCols(i - 1)}11-${cl}9"
        )
    }
    val returns = Sheet("Returns")
      .text("B2", "Returns Summary")
      .text("B4", "Exit EBITDA")
      .fx("C4", "Projections!G5")
      .text("B5", "Exit enterprise value")
      .fx("C5", "C4*Assumptions!C10")
      .text("B6", "Exit net debt")
      .fx("C6", "Projections!G11")
      .text("B7", "Exit equity value")
      .fx("C7", "C5-C6")
      .text("B8", "MOIC")
      .fx("C8", "C7/('Sources & Uses'!C6+'Sources & Uses'!C7)")
      .text("B9", "Holding period (years)")
      .num("C9", BigDecimal(5))
    Vector(assumptions, sources, projHeader, returns)

  // --- T-U: budget vs actual ------------------------------------------------------------------

  private def budget(c: Company): Sheet =
    val blocks = Vector(1 -> Vector("B", "C", "D"), 2 -> Vector("E", "F", "G"))
      ++ Vector(3 -> Vector("H", "I", "J"), 4 -> Vector("K", "L", "M"))
    val header = blocks.foldLeft(
      Sheet("Budget vs Actual")
        .text("A1", s"${c.name} — FY2026 Budget vs Actual ($$ in millions)")
        .text("A5", "Revenue")
        .text("A6", "COGS")
        .text("A7", "Gross Profit")
        .text("A8", "Operating Expenses")
        .text("A9", "Operating Income")
    ) { case (s, (q, cols)) =>
      val Vector(actual, bud, variance) = cols: @unchecked
      val d = drivers(c, 2026, q)
      val withHeader = s
        .text(s"${actual}3", s"Q$q 2026")
        .merge(range(s"${actual}3:${variance}3"))
        .text(s"${actual}4", "Actual")
        .text(s"${bud}4", "Budget")
        .text(s"${variance}4", "Var")
        .num(s"${bud}5", tenths(d.revenue))
        .num(s"${bud}6", tenths(d.cogs))
        .fx(s"${bud}7", s"${bud}5-${bud}6")
        .num(s"${bud}8", tenths(d.opex))
        .fx(s"${bud}9", s"${bud}7-${bud}8")
      if q == 4 then withHeader
      else
        val actuals = withHeader
          .num(s"${actual}5", tenths(d.revenue + 5 * q - 8))
          .num(s"${actual}6", tenths(d.cogs))
          .fx(s"${actual}7", s"${actual}5-${actual}6")
          .num(s"${actual}8", tenths(d.opex + 2))
          .fx(s"${actual}9", s"${actual}7-${actual}8")
        (5 to 9).foldLeft(actuals) { (acc, row) =>
          acc.fx(s"$variance$row", s"$actual$row-$bud$row")
        }
    }
    header

  // --- T-H: headcount plan --------------------------------------------------------------------

  private def headcount(c: Company): Sheet =
    val depts = Vector(("Engineering", 40, 3), ("Sales", 25, 2), ("Operations", 60, 1))
      :+ ("Finance", 10, 0)
    val header = (1 to 12).foldLeft(
      Sheet("Headcount")
        .text("A1", s"${c.name} — Headcount Plan 2026")
        .text("A3", "Department")
        .text("N3", "Avg")
    ) { (s, m) => s.date(s"${col(m + 1)}3", LocalDate.of(2026, m, 1), Some(monthYear)) }
    val rows = depts.zipWithIndex.foldLeft(header) { case (s, ((dept, base, step), i)) =>
      val row = i + 4
      (1 to 12)
        .foldLeft(s.text(s"A$row", dept)) { (acc, m) =>
          acc.num(s"${col(m + 1)}$row", BigDecimal(base + (m / 3) * step + c.k))
        }
        .fx(s"N$row", s"AVERAGE(B$row:M$row)")
    }
    (1 to 12)
      .foldLeft(rows.text("A8", "Total headcount")) { (s, m) =>
        val cl = col(m + 1)
        s.fx(s"${cl}8", s"SUM(${cl}4:${cl}7)")
      }
      .fx("N8", "AVERAGE(B8:M8)")

  // --- T-K: board KPIs ------------------------------------------------------------------------

  private def kpis(c: Company): Sheet =
    val quarters = Vector(("B", 2025, 3), ("C", 2025, 2), ("D", 2024, 3))
    val k = c.k
    val header = Sheet("KPIs")
      .text("A1", s"${c.name} — Board KPI Summary")
      .text("A2", "Quarter ended September 30, 2025")
      .text("A4", "KPI")
      .text("B4", "Q3 2025")
      .text("C4", "Q2 2025")
      .text("D4", "Q3 2024")
      .text("E4", "YoY %")
      .text("A5", "Revenue ($mm)")
      .text("A6", "EBITDA ($mm)")
      .text("A7", "EBITDA Margin %")
      .text("A8", "On-time delivery %")
      .text("A9", "Shipments (000s)")
      .text("A10", "Headcount")
      .text("A11", "Net Promoter Score")
    val onTime = Vector(950, 944, 931)
    val shipments = Vector(400, 390, 360)
    val heads = Vector(300, 295, 280)
    val nps = Vector(40, 39, 36)
    val values = quarters.zipWithIndex.foldLeft(header) { case (s, ((cl, year, q), i)) =>
      val d = drivers(c, year, q)
      s.num(s"${cl}5", tenths(d.revenue))
        .num(s"${cl}6", tenths(d.revenue - d.cogs - d.opex + d.da))
        .fx(s"${cl}7", s"${cl}6/${cl}5")
        .num(s"${cl}8", BigDecimal(onTime(i) - k) / 1000)
        .num(s"${cl}9", BigDecimal(shipments(i) + 10 * k))
        .num(s"${cl}10", BigDecimal(heads(i) + 20 * k))
        .num(s"${cl}11", BigDecimal(nps(i) + k))
    }
    val growth = Vector(5, 6, 9, 10).foldLeft(values)((s, row) => s.fx(s"E$row", s"B$row/D$row-1"))
    Vector(7, 8, 11).foldLeft(growth)((s, row) => s.fx(s"E$row", s"B$row-D$row"))

  // --- T-S: large sales detail ----------------------------------------------------------------

  private val regions = Vector("East", "West", "North", "South")

  private def salesDetail: Vector[Sheet] =
    val header = Vector("Order ID", "Date", "Region", "SKU", "Units", "Net Sales").zipWithIndex
      .foldLeft(Sheet("Detail")) { case (s, (h, i)) => s.text(s"${col(i + 1)}1", h) }
    val start = LocalDate.of(2025, 1, 1)
    val detail = (1 to detailRows).foldLeft(header) { (s, i) =>
      val row = i + 1
      val units = (i % 7) + 1
      s.put(ARef.from1(1, row), CellValue.Number(BigDecimal(100000 + i)))
        .put(ARef.from1(2, row), start.plusDays((i % 365).toLong))
        .put(ARef.from1(3, row), CellValue.Text(regions(i % 4)))
        .put(ARef.from1(4, row), CellValue.Text(f"SKU-${i % 50}%03d"))
        .put(ARef.from1(5, row), CellValue.Number(BigDecimal(units)))
        .put(ARef.from1(6, row), CellValue.Number(BigDecimal(units) * BigDecimal("12.5")))
    }
    val units = (1 to detailRows).foldLeft(Map.empty[String, Int]) { (acc, i) =>
      val region = regions(i % 4)
      acc.updated(region, acc.getOrElse(region, 0) + (i % 7) + 1)
    }
    val totals = regions.zipWithIndex
      .foldLeft(
        Sheet("Totals").text("A1", "Region").text("B1", "Units").text("C1", "Net Sales")
      ) { case (s, (region, i)) =>
        val row = i + 2
        val u = units.getOrElse(region, 0)
        s.text(s"A$row", region)
          .num(s"B$row", BigDecimal(u))
          .num(s"C$row", BigDecimal(u) * BigDecimal("12.5"))
      }
      .text("A6", "Total")
      .fx("B6", "SUM(B2:B5)")
      .fx("C6", "SUM(C2:C5)")
    Vector(detail, totals)

  // --- the 30 books ---------------------------------------------------------------------------

  private def book(sheets: Vector[Sheet]): Workbook = Workbook(sheets).recalculate().workbook

  /** `(file name, workbook)` for every fixture, in catalogue order. */
  def all: Vector[(String, () => Workbook)] =
    def pnl(slug: String) = () =>
      book(Vector(quarterlyPnl(co(slug)), quarterlySummary(co(slug)), notes))
    def compact(slug: String) = () => book(Vector(compactPnl(co(slug))))
    def fiveYear(slug: String) = () => book(Vector(annual(co(slug))))
    def months(slug: String) = () => book(Vector(monthly(co(slug))))
    def model(slug: String) = () => book(lbo(co(slug)))
    def plan(slug: String) = () => book(Vector(budget(co(slug))))
    def heads(slug: String) = () => book(Vector(headcount(co(slug))))
    def board(slug: String) = () => book(Vector(kpis(co(slug))))
    Vector(
      "acme_pnl_fy2025.xlsx" -> pnl("acme"),
      "acme_lbo_model.xlsx" -> model("acme"),
      "acme_headcount_plan_2026.xlsx" -> heads("acme"),
      "borealis_pnl_fy2025.xlsx" -> compact("borealis"),
      "borealis_lbo_model.xlsx" -> model("borealis"),
      "borealis_budget_2026.xlsx" -> plan("borealis"),
      "cobalt_financials_5yr.xlsx" -> fiveYear("cobalt"),
      "cobalt_lbo_model.xlsx" -> model("cobalt"),
      "cobalt_board_summary_q3_2025.xlsx" -> board("cobalt"),
      "dunmore_monthly_pnl_2025.xlsx" -> months("dunmore"),
      "dunmore_lbo_model.xlsx" -> model("dunmore"),
      "dunmore_board_summary_q3_2025.xlsx" -> board("dunmore"),
      "everline_pnl_fy2025.xlsb" -> (() => book(Vector(quarterlyPnl(co("everline"))))),
      "everline_budget_2026.xlsx" -> plan("everline"),
      "everline_headcount_plan_2026.xlsx" -> heads("everline"),
      "fjord_sales_detail_2025.xlsx" -> (() => book(salesDetail)),
      "fjord_lbo_model.xlsb" -> model("fjord"),
      "fjord_board_summary_q3_2025.xlsx" -> board("fjord"),
      "granite_pnl_fy2025.xlsx" -> pnl("granite"),
      "granite_lbo_model.xlsx" -> model("granite"),
      "granite_budget_2026.xlsx" -> plan("granite"),
      "harbor_pnl_fy2025.xlsx" -> compact("harbor"),
      "harbor_board_summary_q3_2025.xlsx" -> board("harbor"),
      "harbor_headcount_plan_2026.xlsx" -> heads("harbor"),
      "ironwood_financials_5yr.xlsx" -> fiveYear("ironwood"),
      "ironwood_lbo_model.xlsx" -> model("ironwood"),
      "ironwood_monthly_pnl_2025.xlsx" -> months("ironwood"),
      "juniper_pnl_fy2025.xlsx" -> pnl("juniper"),
      "juniper_budget_2026.xlsx" -> plan("juniper"),
      "juniper_board_summary_q3_2025.xlsx" -> board("juniper")
    )

  /** XLSB stores numbers as doubles: round every cached formula number to one before writing. */
  private def doubleCaches(wb: Workbook): Workbook =
    Workbook(wb.sheets.map { sheet =>
      sheet.cells.iterator.foldLeft(sheet) { (s, cell) =>
        cell.value match
          case CellValue.Formula(expr, Some(CellValue.Number(n)), kind) =>
            s.put(
              cell.copy(value =
                CellValue.Formula(expr, Some(CellValue.Number(BigDecimal(n.toDouble))), kind)
              )
            )
          case _ => s
      }
    })

  /**
   * Write every book into `dir` (created if missing), plus the two non-workbooks a real folder
   * holds: a `README.txt` and an empty Office lock file, which the locator must skip.
   */
  def writeAll(dir: Path, only: String => Boolean = _ => true): IO[Unit] =
    val excel = ExcelIO.instance[IO]
    def prepared(name: String, wb: Workbook): Workbook =
      if name.endsWith(".xlsb") then doubleCaches(wb) else wb
    IO.blocking(Files.createDirectories(dir)) *>
      all
        .filter((name, _) => only(name))
        .traverse_((name, build) =>
          IO(prepared(name, build())).flatMap(excel.write(_, dir.resolve(name)))
        ) *>
      IO.blocking {
        Files.writeString(dir.resolve("README.txt"), "Made-up workbooks for the xl query eval.\n")
        Files.write(dir.resolve("~$acme_pnl_fy2025.xlsx"), Array.emptyByteArray)
      }.void

  /** The layout fixtures of the second eval (`questions-layouts.json`): their own folder. */
  def layoutBooks: Vector[(String, () => Workbook)] = LayoutFixtures.all

  /** Write the layout fixtures into `dir`, apart from the 30 books. */
  def writeLayouts(dir: Path): IO[Unit] = LayoutFixtures.writeAll(dir)

/** `./mill xl-cli.test.runMain com.tjclp.xl.cli.query.QueryFixturesMain xl-query-fixtures`. */
object QueryFixturesMain extends IOApp:
  def run(args: List[String]): IO[ExitCode] =
    val dir = Paths.get(args.headOption.getOrElse("xl-query-fixtures")).toAbsolutePath
    QueryFixtures.writeAll(dir) *> IO
      .println(s"wrote ${QueryFixtures.all.size} workbooks to $dir")
      .as(ExitCode.Success)
