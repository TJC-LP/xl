package com.tjclp.xl.cli.query

import java.nio.file.{Files, Path}
import java.time.{LocalDate, YearMonth}

import cats.effect.IO
import cats.syntax.all.*

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.cells.{CellValue, FormulaKind}
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.sheets.RowProperties
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.numfmt.NumFmt

/**
 * The layout fixtures of the second `xl query` eval (`questions-layouts.json`): eight made-up
 * workbooks, each built around a layout that defeats a plain row-label x column-header match —
 * block headings over generic row labels, quarter subtotals labelled by their quarter-end month, a
 * year group header over months, year headers shown by a number format, a link chain, a sheet wider
 * than 200 columns, SUMIFS over names, TEXT() headers, hidden blocks and a data table. Every
 * formula carries its cache explicitly (closed forms), so nothing is recalculated.
 */
object LayoutFixtures:

  private def at(a1: String): ARef = ARef.parse(a1).fold(e => sys.error(e), identity)
  private def range(a1: String): CellRange = CellRange.parse(a1).fold(e => sys.error(e), identity)
  private def col(index1: Int): String = Column.from0(index1 - 1).toLetter
  private def num(v: Double): CellValue = CellValue.Number(BigDecimal(v))

  private def style(code: String): CellStyle = CellStyle.default.withNumFmt(NumFmt.Custom(code))
  private val monthYear = style("mmm-yy")
  private val pct = style("0.0%")
  private val times = style("0.0\"x\"")

  private def eom(y: Int, m: Int): LocalDate = YearMonth.of(y, m).atEndOfMonth

  extension (s: Sheet)
    private def text(a1: String, v: String): Sheet = s.put(at(a1), CellValue.Text(v))
    private def n(a1: String, v: Double, st: Option[CellStyle] = None): Sheet =
      st.fold(s.put(at(a1), num(v)))(x => s.put(at(a1), num(v), x))
    private def fx(a1: String, expr: String, cached: Double, st: Option[CellStyle] = None): Sheet =
      val v = CellValue.Formula(expr, Some(num(cached)))
      st.fold(s.put(at(a1), v))(x => s.put(at(a1), v, x))
    private def fxText(a1: String, expr: String, cached: String): Sheet =
      s.put(at(a1), CellValue.Formula(expr, Some(CellValue.Text(cached))))
    private def date(a1: String, d: LocalDate, st: CellStyle): Sheet = s.put(at(a1), d, st)
    private def hideRows(rows: Int*): Sheet =
      rows.foldLeft(s)((acc, r) => acc.setRowProperties(Row.from1(r), RowProperties(hidden = true)))

  // --- larkspur: months, quarter subtotals labelled by the quarter-end month, a year total under
  //     a merged year header; `% Margin` sub-rows; an LTM block under a heading ---------------------

  private def larkspur: Workbook =
    def rev(t: Int) = 400 + 10 * t
    def cogs(t: Int) = 240 + 5 * t
    def opex(t: Int) = 90 + 2 * t
    def gp(t: Int) = rev(t) - cogs(t)
    def ebitda(t: Int) = gp(t) - opex(t)
    def ratio(a: Int, b: Int): Double = a.toDouble / b.toDouble
    val sums: Vector[(Int, Int => Int)] =
      Vector(8 -> rev, 9 -> cogs, 10 -> gp, 12 -> opex, 13 -> ebitda)
    val base = Sheet("Monthly P&L")
      .text("B1", "Larkspur Supply")
      .text("B2", "Monthly P&L ($ in thousands)")
    val groups = Vector((2025, "FY2025A"), (2026, "FY2026B")).zipWithIndex.foldLeft(base) {
      case (s0, ((year, tag), gi)) =>
        val c0 = 3 + 17 * gi
        val head = s0
          .text(s"${col(c0)}4", tag)
          .merge(range(s"${col(c0)}4:${col(c0 + 16)}4"))
        val quarters = (0 until 4).foldLeft(head) { (s1, q) =>
          val mcols = (0 until 3).map(k => c0 + 4 * q + k)
          val months = (0 until 3).foldLeft(s1) { (s2, k) =>
            val m = 3 * q + k + 1
            val t = 12 * gi + m
            val c = col(c0 + 4 * q + k)
            s2.date(s"${c}5", eom(year, m), monthYear)
              .n(s"${c}8", rev(t))
              .n(s"${c}9", cogs(t))
              .n(s"${c}12", opex(t))
              .fx(s"${c}10", s"${c}8-${c}9", gp(t))
              .fx(s"${c}11", s"${c}10/${c}8", ratio(gp(t), rev(t)), Some(pct))
              .fx(s"${c}13", s"${c}10-${c}12", ebitda(t))
              .fx(s"${c}14", s"${c}13/${c}8", ratio(ebitda(t), rev(t)), Some(pct))
              .n(s"${c}17", 4140 + 120 * t)
              .n(s"${c}18", 642 + 36 * t)
          }
          val qc = col(c0 + 4 * q + 3)
          val ts = (0 until 3).map(k => 12 * gi + 3 * q + k + 1)
          val (a, b) = (col(mcols.head), col(mcols.last))
          val subtotal = sums.foldLeft(months.date(s"${qc}5", eom(year, 3 * q + 3), monthYear)) {
            case (s3, (r, fn)) => s3.fx(s"$qc$r", s"SUM($a$r:$b$r)", ts.map(fn).sum.toDouble)
          }
          subtotal
            .fx(s"${qc}11", s"${qc}10/${qc}8", ratio(ts.map(gp).sum, ts.map(rev).sum), Some(pct))
            .fx(
              s"${qc}14",
              s"${qc}13/${qc}8",
              ratio(ts.map(ebitda).sum, ts.map(rev).sum),
              Some(pct)
            )
        }
        val fc = col(c0 + 16)
        val qcols = (0 until 4).map(q => col(c0 + 4 * q + 3))
        val ts = (1 to 12).map(m => 12 * gi + m)
        val totals = sums.foldLeft(quarters.text(s"${fc}5", tag)) { case (s4, (r, fn)) =>
          s4.fx(s"$fc$r", qcols.map(q => s"$q$r").mkString("+"), ts.map(fn).sum.toDouble)
        }
        totals
          .fx(s"${fc}11", s"${fc}10/${fc}8", ratio(ts.map(gp).sum, ts.map(rev).sum), Some(pct))
          .fx(s"${fc}14", s"${fc}13/${fc}8", ratio(ts.map(ebitda).sum, ts.map(rev).sum), Some(pct))
    }
    val labelled = Vector(
      7 -> "I. Monthly Financials",
      8 -> "Revenue",
      9 -> "COGS",
      10 -> "Gross Profit",
      11 -> "% Margin",
      12 -> "Operating Expenses",
      13 -> "EBITDA",
      14 -> "% Margin",
      16 -> "II. Rolling LTM Financials",
      17 -> "Revenue",
      18 -> "EBITDA"
    ).foldLeft(groups) { case (s, (r, t)) => s.text(s"B$r", t) }
    Workbook(Vector(labelled))

  // --- marlow: quarterly columns labelled only by quarter-end dates -----------------------------

  private def marlow: Workbook =
    val sheet = (1 to 8).foldLeft(
      Sheet("Summary")
        .text("B1", "Marlow Freight")
        .text("B2", "Quarterly Summary ($ in millions)")
        .text("B5", "Revenue")
        .text("B6", "EBITDA")
        .text("B7", "Net Debt")
    ) { (s, q) =>
      val c = col(2 + q)
      val y = 2025 + (q - 1) / 4
      val m = 3 * ((q - 1) % 4) + 3
      s.date(s"${c}4", eom(y, m), monthYear)
        .n(s"${c}5", 50 + 2 * q)
        .n(s"${c}6", 10 + 0.5 * q)
        .n(s"${c}7", 120 - 3 * q)
    }
    Workbook(Vector(sheet))

  // --- orchid: year headers as numbers, a date and text, all shown as fiscal years; a one-cell
  //     label elsewhere with another value -------------------------------------------------------

  private def orchid: Workbook =
    val years = Vector(("B", 2016, "\"FY\"0\"A\""), ("C", 2017, "\"FY\"0\"A\""))
      :+ (("D", 2018, "\"FY\"0\"B\""))
    val withYears = years.foldLeft(
      Sheet("Financials").text("A1", "Orchid Analytics").text("A2", "Annual Plan ($ in millions)")
    ) { case (s, (c, y, fmt)) => s.n(s"${c}4", y, Some(style(fmt))) }
    val financials = Vector("B", "C", "D", "E", "F")
      .zip(Vector(80, 90, 100, 112, 125))
      .zip(Vector(16, 19, 22, 26, 30))
      .foldLeft(
        withYears
          .date("E4", LocalDate.of(2019, 12, 31), style("\"FY'\"yy\"E\""))
          .text("F4", "FY'20E")
          .text("A5", "Revenue")
          .text("A6", "EBITDA")
      ) { case (s, ((c, r), e)) => s.n(s"${c}5", r).n(s"${c}6", e) }
    val bridge = Sheet("Bridge")
      .text("A1", "Orchid Analytics")
      .text("A2", "EBITDA bridge ($ in millions)")
      .text("A4", "FY'18B EBITDA")
      .n("B4", 20.5)
      .text("A5", "Pricing")
      .n("B5", 1.0)
      .text("A6", "Volume")
      .n("B6", 0.5)
    Workbook(Vector(financials, bridge))

  // --- pembroke: debt blocks under headings (generic row labels), a link chain
  //     Dashboard -> Summary -> Debt -------------------------------------------------------------

  private def pembroke: Workbook =
    val cols = Vector("C", "D", "E")
    val heads = Vector("FY2025A", "FY2026E", "FY2027E")
    val labels = Vector(
      6 -> "Revolver",
      7 -> "Beginning",
      8 -> "Draws",
      9 -> "Ending",
      10 -> "Availability",
      12 -> "First Lien Debt",
      13 -> "Beginning",
      14 -> "Borrowings",
      15 -> "Repayments",
      16 -> "Ending",
      18 -> "First Lien Debt, Net of Cash",
      19 -> "Less: Cash",
      20 -> "Ending",
      22 -> "Second Lien Notes",
      23 -> "Beginning",
      24 -> "Ending"
    )
    val rb = Vector(25, 20, 15)
    val rd = Vector(-5, -5, -5)
    val fb = Vector(400, 380, 355)
    val rp = Vector(20, 25, 30)
    val cash = Vector(45, 52, 60)
    val debtBase = labels.foldLeft(
      cols
        .zip(heads)
        .foldLeft(
          Sheet("Debt").text("B1", "Pembroke Packaging").text("B2", "Debt Schedule ($ in millions)")
        ) { case (s, (c, h)) => s.text(s"${c}4", h) }
    ) { case (s, (r, t)) => s.text(s"B$r", t) }
    val debt = cols.zipWithIndex.foldLeft(debtBase) { case (s, (c, i)) =>
      s.n(s"${c}7", rb(i))
        .n(s"${c}8", rd(i))
        .fx(s"${c}9", s"${c}7+${c}8", rb(i) + rd(i))
        .fx(s"${c}10", s"75-${c}9", 75 - rb(i) - rd(i))
        .n(s"${c}13", fb(i))
        .n(s"${c}14", 0)
        .n(s"${c}15", rp(i))
        .fx(s"${c}16", s"${c}13+${c}14-${c}15", fb(i) - rp(i))
        .n(s"${c}19", cash(i))
        .fx(s"${c}20", s"${c}16-${c}19", fb(i) - rp(i) - cash(i))
        .n(s"${c}23", 150)
        .fx(s"${c}24", s"${c}23", 150)
    }
    val summary = cols.zipWithIndex.foldLeft(
      cols
        .zip(heads)
        .foldLeft(
          Sheet("Summary")
            .text("B1", "Pembroke Packaging")
            .text("B2", "Credit Summary ($ in millions)")
            .text("B5", "Revolver availability")
            .text("B6", "Total debt")
        ) { case (s, (c, h)) => s.text(s"${c}4", h) }
    ) { case (s, (c, i)) =>
      s.fx(s"${c}5", s"Debt!${c}10", 75 - rb(i) - rd(i))
        .fx(
          s"${c}6",
          s"Debt!${c}9+Debt!${c}16+Debt!${c}24",
          rb(i) + rd(i) + fb(i) - rp(i) + 150
        )
    }
    val dashboard = Sheet("Dashboard")
      .text("B2", "Lender Dashboard")
      .text("B4", "Liquidity headroom")
      .fx("C4", "Summary!D5", 60)
      .text("B5", "Covenant leverage")
      .n("C5", 4.2)
    Workbook(Vector(debt, summary, dashboard))

  // --- redwood: a numeric multiple in each block heading, the same row labels in every block ----

  private def redwood: Workbook =
    val head = Vector("C" -> "Gross IRR", "D" -> "Net IRR", "E" -> "MOIC").foldLeft(
      Sheet("Returns")
        .text("B1", "Redwood Capital Partners")
        .text("B2", "Fund Returns by Exit Multiple")
    ) { case (s, (c, h)) => s.text(s"${c}4", h) }
    val sheet = Vector("8.0x", "9.0x", "10.0x").zipWithIndex.foldLeft(head) {
      case (s, (mult, bi)) =>
        val r0 = 6 + 5 * bi
        Vector("Fund III", "Fund IV", "Co-Invest").zipWithIndex.foldLeft(
          s.text(s"B$r0", s"$mult Exit Multiple")
        ) { case (acc, (fund, fi)) =>
          val r = r0 + 1 + fi
          val g = BigDecimal(14 + 2 * bi + fi) / 100
          acc
            .text(s"B$r", fund)
            .put(at(s"C$r"), CellValue.Number(g), pct)
            .put(at(s"D$r"), CellValue.Number(g - BigDecimal("0.03")), pct)
            .put(at(s"E$r"), CellValue.Number(BigDecimal(18 + 2 * bi + fi) / 10), times)
        }
    }
    Workbook(Vector(sheet))

  // --- saffron: segment blocks under headings (`Revenue` five times in one column), a hidden
  //     block, headers built with TEXT() ----------------------------------------------------------

  private def saffron: Workbook =
    val labels = Vector(
      6 -> "Overall",
      7 -> "Revenue",
      8 -> "Material Margin",
      9 -> "% Margin",
      11 -> "Overall (ex Halberd)",
      12 -> "Revenue",
      13 -> "Material Margin",
      14 -> "% Margin",
      16 -> "Construction",
      17 -> "Revenue",
      18 -> "Material Margin",
      20 -> "Industrial",
      21 -> "Revenue",
      22 -> "Material Margin",
      24 -> "Discontinued",
      25 -> "Revenue",
      26 -> "Material Margin"
    )
    val seg: Vector[(Int, Vector[Double])] = Vector(
      17 -> Vector(120, 132, 145),
      18 -> Vector(36, 41, 46),
      21 -> Vector(80, 84, 90),
      22 -> Vector(20, 22, 25),
      25 -> Vector(10, 6, 0),
      26 -> Vector(1, 0.5, 0),
      12 -> Vector(180, 190, 201),
      13 -> Vector(50, 55.5, 62)
    )
    def v(r: Int, i: Int): Double = seg.collectFirst { case (`r`, vs) => vs(i) }.getOrElse(0.0)
    val base = labels.foldLeft(
      Sheet("Segments").text("A1", "Saffron Industries").text("A2", "Segment KPIs ($ in millions)")
    ) { case (s, (r, t)) => s.text(s"A$r", t) }
    val segments = Vector("B", "C", "D").zipWithIndex
      .foldLeft(base) { case (s0, (c, i)) =>
        val s1 = seg.foldLeft(
          s0.fxText(s"${c}4", s"\"FY\"&TEXT(Inputs!$$B$$2+$i,\"0\")", s"FY${2024 + i}")
        ) { case (acc, (r, vs)) => acc.n(s"$c$r", vs(i)) }
        val tr = v(17, i) + v(21, i) + v(25, i)
        val tm = v(18, i) + v(22, i) + v(26, i)
        s1.fx(s"${c}7", s"${c}17+${c}21+${c}25", tr)
          .fx(s"${c}8", s"${c}18+${c}22+${c}26", tm)
          .fx(s"${c}9", s"${c}8/${c}7", tm / tr, Some(pct))
          .fx(s"${c}14", s"${c}13/${c}12", v(13, i) / v(12, i), Some(pct))
      }
      .hideRows(24, 25, 26)
    val inputs = Sheet("Inputs").text("A2", "First year").n("B2", 2024)
    Workbook(Vector(segments, inputs))

  // --- tamarack: 240 monthly columns (wider than 200) -------------------------------------------

  private def tamarack: Workbook =
    val sheet = (1 to 240).foldLeft(
      Sheet("Monthly History")
        .text("A1", "Tamarack Outdoor")
        .text("A2", "Monthly history ($ in thousands)")
        .text("A5", "Units shipped")
        .text("A6", "Revenue")
    ) { (s, t) =>
      val y = 2010 + (t - 1) / 12
      val m = (t - 1) % 12 + 1
      val c = col(1 + t)
      s.date(s"${c}4", eom(y, m), monthYear).n(s"${c}5", 1000 + 5 * t).n(s"${c}6", 200 + 2 * t)
    }
    Workbook(Vector(sheet))

  // --- umber: SUMIFS over named ranges, TEXT() headers, a hidden superseded block, a TABLE() data
  //     table -------------------------------------------------------------------------------------

  private def umber: Workbook =
    val accounts = Vector("Rent", "Payroll", "Software")
    val ledgerRows = for
      (acct, ai) <- accounts.zipWithIndex
      y <- Vector(2025, 2026)
      half <- Vector(0, 1)
    yield (acct, y, 100 * (ai + 1) + 10 * (y - 2025) + 5 * half)
    val ledger = ledgerRows.zipWithIndex.foldLeft(
      Sheet("Ledger").text("A1", "Account").text("B1", "Year").text("C1", "Amount")
    ) { case (s, ((a, y, v), i)) =>
      s.text(s"A${i + 2}", a).n(s"B${i + 2}", y).n(s"C${i + 2}", v)
    }
    def amount(acct: String, y: Int): Double =
      ledgerRows.collect { case (`acct`, `y`, v) => v }.sum.toDouble
    val cols = Vector("B", "C")
    val head = cols.zipWithIndex.foldLeft(
      Sheet("Opex").text("A1", "Umber Hospitality").text("A2", "Operating costs ($ in thousands)")
    ) { case (s, (c, i)) =>
      s.fxText(s"${c}4", s"\"FY\"&TEXT(${2025 + i},\"0\")", s"FY${2025 + i}")
    }
    val lines = accounts.zipWithIndex.foldLeft(head) { case (s, (acct, ai)) =>
      val r = 5 + ai
      cols.zipWithIndex.foldLeft(s.text(s"A$r", acct)) { case (acc, (c, i)) =>
        acc.fx(
          s"$c$r",
          s"SUMIFS(led_amount,led_account,$$A$r,led_year,${2025 + i})",
          amount(acct, 2025 + i)
        )
      }
    }
    val totals = cols.zipWithIndex.foldLeft(lines.text("A8", "Total operating costs")) {
      case (s, (c, i)) => s.fx(s"${c}8", s"SUM(${c}5:${c}7)", accounts.map(amount(_, 2025 + i)).sum)
    }
    val opex = accounts.zipWithIndex
      .foldLeft(totals.text("A10", "Prior plan (superseded)")) { case (s, (acct, ai)) =>
        val r = 11 + ai
        s.text(s"A$r", acct).n(s"B$r", 90 * (ai + 1)).n(s"C$r", 95 * (ai + 1))
      }
      .hideRows(10, 11, 12, 13)
    def irr(i: Int, j: Int): BigDecimal =
      BigDecimal(21) / 100 + BigDecimal(3 * (i - 1) - 2 * (j - 1)) / 100
    val prices = Vector(450, 500, 550, 600)
    val axes = prices.zipWithIndex.foldLeft(
      Sheet("Sensitivity")
        .text("B2", "IRR sensitivity: exit multiple vs. entry price")
        .text("B4", "Exit multiple")
        .n("C4", 9.0, Some(times))
        .text("B5", "Entry price")
        .n("C5", 500)
        .text("B6", "IRR")
        .n("C6", 0.21, Some(pct))
        .fx("B9", "C6", 0.21)
    ) { case (s, (p, j)) => s.n(s"${col(3 + j)}9", p) }
    val table = Vector(8.0, 9.0, 10.0, 11.0).zipWithIndex.foldLeft(axes) { case (s, (m, i)) =>
      (0 until 4).foldLeft(s.n(s"B${10 + i}", m, Some(times))) { (acc, j) =>
        acc.put(at(s"${col(3 + j)}${10 + i}"), CellValue.Number(irr(i, j)), pct)
      }
    }
    val anchor = CellValue.Formula(
      "TABLE(C5,C4)",
      Some(CellValue.Number(irr(0, 0))),
      FormulaKind.DataTable(
        range("C10:F13"),
        dt2D = true,
        dtr = true,
        Some(at("C5")),
        Some(at("C4"))
      )
    )
    val sensitivity = table.put(at("C10"), anchor, pct)
    Vector("led_account" -> "A", "led_year" -> "B", "led_amount" -> "C").foldLeft(
      Workbook(Vector(opex, ledger, sensitivity))
    ) { case (wb, (name, c)) => wb.withDefinedName(name, s"Ledger!$$$c$$2:$$$c$$13") }

  /** `(file name, workbook)` for every layout fixture. */
  val all: Vector[(String, () => Workbook)] = Vector(
    "larkspur_monthly_model.xlsx" -> (() => larkspur),
    "marlow_quarterly_model.xlsx" -> (() => marlow),
    "orchid_annual_summary.xlsx" -> (() => orchid),
    "pembroke_debt_model.xlsx" -> (() => pembroke),
    "redwood_returns_summary.xlsx" -> (() => redwood),
    "saffron_segment_kpis.xlsx" -> (() => saffron),
    "tamarack_monthly_history.xlsx" -> (() => tamarack),
    "umber_lbo_scenarios.xlsx" -> (() => umber)
  )

  /** Write every layout fixture into `dir` (created if missing). */
  def writeAll(dir: Path): IO[Unit] =
    val excel = ExcelIO.instance[IO]
    IO.blocking(Files.createDirectories(dir)) *>
      all.traverse_((name, build) => IO(build()).flatMap(excel.write(_, dir.resolve(name))))
