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
 * The layout fixtures of the second `xl query` eval (`questions-layouts.json`): twenty-three
 * made-up workbooks, each built around a layout that defeats a plain row-label x column-header
 * match — block headings over generic row labels, quarter subtotals labelled by their quarter-end
 * month, a year group header over months, year headers shown by a number format, a link chain, a
 * sheet wider than 200 columns, SUMIFS over names, TEXT() headers, hidden blocks, a data table, and
 * tables side by side on the same rows (a schedule, a sensitivity grid, a pivot beside a report)
 * and `$`/`%` twins, an undated input beside a weaker row over years, and quarter totals filled
 * only in the quarter-end columns of a monthly header (and their traps: empty line items in a list,
 * roll-up rows after segment blocks, a quarter row named unlike its monthly row, a fiscal year off
 * the calendar). Every formula carries its cache explicitly (closed forms), so nothing is
 * recalculated.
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

  // --- quillon: a debt schedule and a returns block, each with another table on the same rows
  //     (a tax-loss schedule right of the debt blocks, a price x multiple grid right of the
  //     returns): block headings share their rows with the other table's numbers -----------------

  private def quillon: Workbook =
    val years = Vector("E", "F", "G", "H").zip(2024 to 2027)
    val fy = style("\"FY\"0\"P\"")
    val head = years.foldLeft(
      Sheet("Model")
        .text("B1", "Quillon Marine")
        .text("B2", "LBO Model ($ in millions)")
        .text("K4", "Tax Schedule")
    ) { case (s, (c, y)) => s.n(s"${c}5", y, Some(fy)) }
    val tax = Vector(
      7 -> "Losses Used",
      9 -> "Ending Losses",
      11 -> "Taxable Income",
      14 -> "Losses Created"
    ).zipWithIndex
      .foldLeft(head) { case (s, ((r, t), i)) =>
        Vector("M", "N", "O", "P").zipWithIndex.foldLeft(s.text(s"K$r", t)) { case (acc, (c, j)) =>
          acc.n(s"$c$r", 3.0 + i + j)
        }
      }
    val debt = Vector(
      7 -> "I. DEBT SCHEDULE",
      9 -> "Term Loan B",
      10 -> "Beginning",
      11 -> "less: Repayment",
      12 -> "Ending",
      14 -> "Senior Notes",
      15 -> "Beginning",
      16 -> "Ending"
    ).foldLeft(tax) { case (s, (r, t)) => s.text(s"C$r", t) }
    val model = years.zipWithIndex.foldLeft(debt) { case (s, ((c, _), i)) =>
      val b = 300.0 - 40 * i
      s.n(s"${c}10", b)
        .n(s"${c}11", -40)
        .fx(s"${c}12", s"${c}10+${c}11", b - 40)
        .n(s"${c}15", 150)
        .fx(s"${c}16", s"${c}15", 150)
    }
    val rYears = Vector("G", "H", "I", "J").zip(2024 to 2027)
    val rHead = rYears.foldLeft(
      Sheet("Returns")
        .text("B1", "Quillon Marine")
        .text("C4", "Returns:")
        .text("E5", "IRR")
        .text("F5", "MOIC")
        .text("L4", "Entry")
        .text("L5", "Price")
        .n("M5", 8)
        .n("N5", 9)
        .n("O5", 10)
    ) { case (s, (c, y)) => s.n(s"${c}5", y, Some(fy)) }
    val returns = Vector("8.0x", "9.0x", "10.0x").zipWithIndex.foldLeft(rHead) {
      case (s, (mult, bi)) =>
        val r0 = 7 + 4 * bi
        val grid = s
          .text(s"C$r0", s"$mult Exit Multiple")
          .n(s"L$r0", 7.5 + bi)
          .n(s"L${r0 + 1}", 400.0 + 25 * bi)
          .n(s"L${r0 + 2}", 8.0 + bi)
        Vector("Sponsor", "Management").zipWithIndex.foldLeft(grid) { case (acc, (who, wi)) =>
          val r = r0 + 1 + wi
          val irr = BigDecimal(16 + 3 * bi + 5 * wi) / 100
          val withGrid = Vector("M", "N", "O").zipWithIndex.foldLeft(acc) { case (g, (c, j)) =>
            g.put(at(s"$c$r"), CellValue.Number(BigDecimal(20 + j - 2 * bi - wi) / 100), pct)
          }
          rYears.zipWithIndex
            .foldLeft(
              withGrid
                .text(s"C$r", who)
                .put(at(s"E$r"), CellValue.Number(irr), pct)
                .put(at(s"F$r"), CellValue.Number(BigDecimal(20 + 3 * bi + wi) / 10), times)
            ) { case (g, ((c, _), k)) => g.n(s"$c$r", if k == 0 then -100.0 else 0.0) }
        }
    }
    Workbook(Vector(model, returns))

  // --- vantor: actual and plan year blocks split by an empty spacer column; one line item has
  //     plan numbers only (it is no heading: its numbers sit under the same year header row) -----

  private def vantor: Workbook =
    val actual = Vector("C", "D", "E").zip(Vector("FY2023A", "FY2024A", "FY2025A"))
    val plan = Vector("G", "H", "I").zip(Vector("FY2026B", "FY2027B", "FY2028B"))
    val head = (actual ++ plan).foldLeft(
      Sheet("Plan")
        .text("B1", "Vantor Foods")
        .text("B2", "Five-Year Plan ($ in millions)")
        .text("B6", "Revenue")
        .text("B7", "New Market Revenue")
        .text("B8", "EBITDA")
        .text("B9", "Capex")
    ) { case (s, (c, h)) => s.text(s"${c}4", h) }
    val cols = (actual ++ plan).map(_._1).zipWithIndex
    val filled = cols.foldLeft(head) { case (s, (c, i)) =>
      s.n(s"${c}6", 200.0 + 15 * i).n(s"${c}8", 30.0 + 3 * i).n(s"${c}9", 8.0 + i)
    }
    val sheet = plan.map(_._1).zipWithIndex.foldLeft(filled) { case (s, (c, i)) =>
      s.n(s"${c}7", 12.0 + 6 * i)
    }
    Workbook(Vector(sheet))

  // --- wexford: a pivot in A:D on every row, a segment report in F:H beside it; pivot subtotal
  //     rows hold no number, so a pivot segment name sits on rows of the report ----------------

  private def wexford: Workbook =
    val segs = Vector("Construction", "Industrial", "Marine")
    val pivotHead = Sheet("Report")
      .text("A1", "Wexford Polymers")
      .text("F1", "Segment Report ($ in thousands)")
      .text("A5", "Segment")
      .text("B5", "Line")
      .text("C5", "Year")
      .text("D5", "Volume (t)")
    // pivot rows 6..29: a subtotal label row (no number) every fourth row
    val pivot = (6 to 29).foldLeft(pivotHead) { (s, r) =>
      val seg = segs((r - 6) / 8)
      if (r - 6) % 4 == 0 then s.text(s"A$r", seg)
      else s.text(s"A$r", seg).text(s"B$r", "Volume (t)").text(s"C$r", "FY2025").n(s"D$r", 10.0 * r)
    }
    val report = Vector(
      6 -> "Overall",
      7 -> "Revenue",
      8 -> "Gross Margin",
      10 -> "Industrial",
      11 -> "Revenue",
      12 -> "Gross Margin",
      14 -> "Marine",
      15 -> "Revenue",
      16 -> "Gross Margin"
    ).foldLeft(pivot.text("G5", "FY2024").text("H5", "FY2025")) { case (s, (r, t)) =>
      s.text(s"F$r", t)
    }
    val values = Vector(
      7 -> (900, 960),
      8 -> (300, 330),
      11 -> (500, 520),
      12 -> (150, 160),
      15 -> (400, 440),
      16 -> (150, 170)
    )
    val sheet = values.foldLeft(report) { case (s, (r, (a, b))) => s.n(s"G$r", a).n(s"H$r", b) }
    Workbook(Vector(sheet))

  // --- yarrow: `$ Change` and `% Change` columns over the same `vs. PY` header, and a `$` and a
  //     `%` row of one metric: twins a question must name `$` or `%` to pick from -------------

  private def yarrow: Workbook =
    val rows = Vector(7 -> ("Revenue", 820.0, 902.0), 8 -> ("Gross Profit", 246.0, 280.0))
    val head = Sheet("Summary")
      .text("B1", "Yarrow Outfitters")
      .text("B2", "Annual Summary ($ in thousands)")
      .text("C5", "FY2024")
      .text("D5", "FY2025")
      .text("F4", "$ Change")
      .text("G4", "% Change")
      .text("F5", "vs. PY")
      .text("G5", "vs. PY")
      .text("B10", "Contribution $")
      .n("C10", 120)
      .n("D10", 131)
      .text("B11", "Contribution %")
      .n("C11", 0.146, Some(pct))
      .n("D11", 0.145, Some(pct))
    val sheet = rows.foldLeft(head) { case (s, (r, (label, a, b))) =>
      s.text(s"B$r", label)
        .n(s"C$r", a)
        .n(s"D$r", b)
        .fx(s"F$r", s"D$r-C$r", b - a)
        .fx(s"G$r", s"F$r/C$r", (b - a) / a, Some(pct))
    }
    Workbook(Vector(sheet))

  // --- zinnia: an undated purchase price input, and a weaker `Purchase Price Multiple` row over
  //     projection years on another sheet; `Revenue` both as an input and over the years -------

  private def zinnia: Workbook =
    val model = Sheet("Model")
      .text("B1", "Zinnia Health")
      .text("B2", "Transaction ($ in millions)")
      .text("B4", "Uses:")
      .text("B5", "Purchase Price")
      .n("C5", 480)
      .text("B6", "Fees")
      .n("C6", 12)
      .text("B8", "Revenue")
      .n("C8", 300)
    val years = Vector("D", "E", "F").zip(Vector("FY2025E", "FY2026E", "FY2027E")).zipWithIndex
    val projections = years.foldLeft(
      Sheet("Projections")
        .text("B1", "Zinnia Health")
        .text("B5", "Revenue")
        .text("B6", "EBITDA")
        .text("B7", "Purchase Price Multiple")
    ) { case (s, ((c, h), i)) =>
      s.text(s"${c}4", h)
        .n(s"${c}5", 320.0 + 20 * i)
        .n(s"${c}6", 48.0 + 4 * i)
        .n(s"${c}7", 10.0 - 0.5 * i, Some(times))
    }
    Workbook(Vector(model, projections))

  // --- birchwood: a monthly block and a quarterly block under one shared monthly header row;
  //     the quarterly rows fill only the quarter-end month columns. `% Margin` rows under `Total
  //     Gross Profit` and `Total EBITDA`; a row with one quarter-end value and a row with a stray
  //     mid-quarter value stay monthly ----------------------------------------------------------

  private def birchwood: Workbook =
    def rev(m: Int) = 100 + 5 * m
    def gp(m: Int) = 40 + 2 * m
    def ebitda(m: Int) = 12 + m
    val head = (1 to 12).foldLeft(
      Sheet("Summary P&L")
        .text("B1", "Birchwood Foods")
        .text("B2", "Summary P&L ($ in thousands)")
        .text("B8", "I. Monthly Summary")
        .text("B9", "Total Revenue")
        .text("B10", "Total Gross Profit")
        .text("B11", "% Margin")
        .text("B12", "Total EBITDA")
        .text("B14", "II. Quarterly Summary")
        .text("B15", "Total Revenue")
        .text("B16", "Total Gross Profit")
        .text("B17", "% Margin")
        .text("B19", "Total EBITDA")
        .text("B20", "% Margin")
        .text("B23", "Headcount")
        .text("B24", "Dividends")
        .text("B26", "Net Leverage")
    ) { (s, m) =>
      val c = col(2 + m)
      s.date(s"${c}6", eom(2026, m), monthYear)
        .n(s"${c}9", rev(m))
        .n(s"${c}10", gp(m))
        .fx(s"${c}11", s"${c}10/${c}9", gp(m).toDouble / rev(m), Some(pct))
        .n(s"${c}12", ebitda(m))
    }
    val quarters = (1 to 4).foldLeft(head) { (s, q) =>
      val ms = (3 * q - 2) to (3 * q)
      val c = col(2 + 3 * q)
      val (a, b) = (col(2 + 3 * q - 2), c)
      val (r, g, e) = (ms.map(rev).sum, ms.map(gp).sum, ms.map(ebitda).sum)
      s.fx(s"${c}15", s"SUM(${a}9:${b}9)", r)
        .fx(s"${c}16", s"SUM(${a}10:${b}10)", g)
        .fx(s"${c}17", s"${c}16/${c}15", g.toDouble / r, Some(pct))
        .n(s"${c}19", e)
        .fx(s"${c}20", s"${c}19/${c}15", e.toDouble / r, Some(pct))
        .n(s"${c}23", 200.0 + 10 * q)
        .n(s"${c}26", 4.5 - 0.25 * q, Some(times))
    }
    // a stray August headcount, and one dividend in September; net leverage only at quarter ends
    // with no monthly row it sums (it stays a month reading)
    val sheet = quarters.n("J23", 228).n("K24", 15)
    Workbook(Vector(sheet))

  // --- ashgrove: line items with no values inside lists of rows, beside a key-stats table or a
  //     header-less check column on the same rows (they head nothing); a discontinued segment
  //     name above the total rows ----------------------------------------------------------------

  private def ashgrove: Workbook =
    val years = Vector("C", "D", "E").zip(Vector("FY2024", "FY2025", "FY2026"))
    def heads(s: Sheet): Sheet = years.foldLeft(s) { case (acc, (c, h)) => acc.text(s"${c}4", h) }
    def row(s: Sheet, r: Int, label: String, base: Double, step: Double): Sheet =
      years.map(_._1).zipWithIndex.foldLeft(s.text(s"B$r", label)) { case (acc, (c, i)) =>
        acc.n(s"$c$r", base + step * i)
      }
    val regions = Vector(
      (6, "North America", 510.0, 30.0),
      (8, "Asia Pacific", 120.0, 30.0),
      (9, "Total revenue", 630.0, 60.0)
    ).foldLeft(
      heads(
        Sheet("Regions")
          .text("B2", "Ashgrove Instruments")
          .text("B3", "Regional plan ($ in thousands)")
          .text("H4", "Key stats")
          .text("B5", "Revenue by region")
          .text("H5", "Employees")
          .n("I5", 320)
          .text("B7", "Europe")
          .text("H7", "Plants")
          .n("I7", 4)
          .text("H8", "Customers")
          .n("I8", 95)
      )
    ) { case (s, (r, l, b, st)) => row(s, r, l, b, st) }
    val divisions = Vector(
      (6, "  Revenue", 210.0, 15.0),
      (7, "  EBITDA", 40.0, 4.0),
      (9, "  Revenue", 90.0, 10.0),
      (10, "  EBITDA", 12.0, 2.0),
      (12, "Total revenue", 300.0, 25.0),
      (13, "Total EBITDA", 52.0, 6.0)
    ).foldLeft(
      heads(
        Sheet("Divisions")
          .text("B2", "Ashgrove Instruments")
          .text("H4", "Key stats")
          .text("B5", "Coatings")
          .text("H5", "Sites")
          .n("I5", 3)
          .text("B8", "Sealants")
          .text("H8", "Lines")
          .n("I8", 7)
          .text("B11", "Pigments (sold)")
          .text("H11", "Patents")
          .n("I11", 12)
      )
    ) { case (s, (r, l, b, st)) => row(s, r, l, b, st) }
    val memo = Vector(
      (5, "Revenue", 100.0, 4.0),
      (8, "Store count", 40.0, 2.0),
      (10, "Openings", 2.0, 1.0),
      (11, "Capex", 6.0, 0.5)
    ).foldLeft(
      heads(
        Sheet("Memo")
          .text("B2", "Ashgrove Instruments")
          .text("B7", "Memo")
          .text("B9", "Closures")
          .n("H9", 0)
          .n("H10", 0)
          .n("H11", 0)
      )
    ) { case (s, (r, l, b, st)) => row(s, r, l, b, st) }
    Workbook(Vector(regions, divisions, memo))

  // --- elmstead: a fiscal year ending June 30, months Jul-25..Jun-26, a quarterly row filled
  //     only at the quarter-end months (fiscal quarters: no calendar quarter reading) ------------

  private def elmstead: Workbook =
    val months = (0 until 12).map(k => (k, if k < 6 then (2025, 7 + k) else (2026, k - 5)))
    def rev(k: Int) = 80 + 2 * k
    val monthly = months.foldLeft(
      Sheet("PL")
        .text("B2", "Elmstead Brewing")
        .text("B3", "Fiscal year ending June 30 ($ in thousands)")
        .text("B5", "Revenue")
        .text("B7", "Quarterly")
        .text("B8", "Revenue")
    ) { case (s, (k, (y, m))) =>
      s.date(s"${col(3 + k)}4", eom(y, m), monthYear).n(s"${col(3 + k)}5", rev(k))
    }
    val sheet = (0 until 4).foldLeft(monthly) { (s, q) =>
      val c = col(3 + 3 * q + 2)
      s.fx(s"${c}8", s"SUM(${col(3 + 3 * q)}5:${c}5)", (0 until 3).map(j => rev(3 * q + j)).sum)
    }
    Workbook(Vector(sheet))

  // --- fernhill: empty line items as the first item under a heading, two in a row, and after
  //     indented sub-rows; roll-up rows (`Net sales`, `Operating costs`, `Group revenue`) ---------

  private def fernhill: Workbook =
    val years = Vector("C", "D", "E").zip(Vector("FY2024", "FY2025", "FY2026"))
    val rows = Vector(
      (7, "Direct", 300.0),
      (8, "Web", 120.0),
      (9, "Net sales", 420.0),
      (12, "Production", 200.0),
      (15, "Marketing", 60.0),
      (16, "Operating costs", 260.0),
      (18, "Pacific", 500.0),
      (19, "  Japan", 400.0),
      (20, "  Korea", 100.0),
      (22, "Group revenue", 500.0)
    )
    val empty = Vector(5 -> "Sales by channel", 6 -> "Trade", 11 -> "Costs by function")
      ++ Vector(13 -> "Freight", 14 -> "Returns", 21 -> "Atlantic")
    val head = (years.foldLeft(
      Sheet("Plan").text("B2", "Fernhill Outdoor").text("B3", "($ in thousands)")
    ) { case (s, (c, h)) => s.text(s"${c}4", h) })
    val labelled = empty.foldLeft(head) { case (s, (r, t)) => s.text(s"B$r", t) }
    val sheet = rows.foldLeft(labelled) { case (s, (r, t, base)) =>
      years.map(_._1).zipWithIndex.foldLeft(s.text(s"B$r", t)) { case (acc, (c, i)) =>
        acc.n(s"$c$r", base * (1 + 0.07 * i))
      }
    }
    Workbook(Vector(sheet))

  // --- glenrock: segment blocks with indented children, then a segment name with no values above
  //     the consolidated rows (totals, headcount) ------------------------------------------------

  private def glenrock: Workbook =
    val years = Vector("C", "D", "E").zip(Vector("FY2024", "FY2025", "FY2026"))
    val rows = Vector(
      (6, "  Revenue", 200.0),
      (7, "  Gross profit", 70.0),
      (9, "  Revenue", 90.0),
      (10, "  Gross profit", 60.0),
      (12, "Total revenue", 290.0),
      (13, "Total gross profit", 130.0),
      (14, "Headcount", 410.0)
    )
    val head = years.foldLeft(
      Sheet("Segments")
        .text("B2", "Glenrock Systems")
        .text("B5", "Instruments")
        .text("B8", "Analytics")
        .text("B11", "Support")
    ) { case (s, (c, h)) => s.text(s"${c}4", h) }
    val sheet = rows.foldLeft(head) { case (s, (r, t, base)) =>
      years.map(_._1).zipWithIndex.foldLeft(s.text(s"B$r", t)) { case (acc, (c, i)) =>
        acc.n(s"$c$r", base + 10.0 * i)
      }
    }
    Workbook(Vector(sheet))

  // --- holloway: region blocks that each end at their total row --------------------------------

  private def holloway: Workbook =
    val years = Vector("C", "D", "E").zip(Vector("FY2024", "FY2025", "FY2026"))
    val rows = Vector(
      (6, "Product", 100.0),
      (7, "Service", 40.0),
      (8, "Total revenue", 140.0),
      (11, "Product", 60.0),
      (12, "Service", 25.0),
      (13, "Total revenue", 85.0)
    )
    val head = years.foldLeft(
      Sheet("Regions").text("B2", "Holloway Foods").text("B5", "North").text("B10", "South")
    ) { case (s, (c, h)) => s.text(s"${c}4", h) }
    val sheet = rows.foldLeft(head) { case (s, (r, t, base)) =>
      years.map(_._1).zipWithIndex.foldLeft(s.text(s"B$r", t)) { case (acc, (c, i)) =>
        acc.n(s"$c$r", base + 5.0 * i)
      }
    }
    Workbook(Vector(sheet))

  // --- inchmore: monthly `Net Revenue`, a quarterly `Revenue` row under its own label (it sums
  //     the monthly row), a quarter-end-only covenant row; kelsall: a June fiscal year shown in
  //     calendar months (`Year ended 30 June`) ---------------------------------------------------

  private def quarterly(name: String, title: String, note: String): Sheet =
    def rev(m: Int) = 80 + 2 * m
    def opex(m: Int) = 12 + m
    val monthly = (1 to 12).foldLeft(
      Sheet("Summary")
        .text("B2", title)
        .text("B3", note)
        .text("B5", name)
        .text("B6", "Opex")
        .text("B8", "Quarterly")
        .text("B9", "Revenue")
        .text("B10", "Opex")
        .text("B11", "Covenant leverage")
    ) { (s, m) =>
      val c = col(2 + m)
      s.date(s"${c}4", eom(2026, m), monthYear).n(s"${c}5", rev(m)).n(s"${c}6", opex(m))
    }
    (1 to 4).foldLeft(monthly) { (s, q) =>
      val ms = (3 * q - 2) to (3 * q)
      val c = col(2 + 3 * q)
      s.n(s"${c}9", ms.map(rev).sum).n(s"${c}10", ms.map(opex).sum).n(s"${c}11", 4.6 - 0.2 * q)
    }

  // inchmore also holds quarter-end-only rows that only coincidentally equal a sum of three months
  // of another row (`Site count` and `Total sites` = `Total new hires`, zero `Dividends declared` =
  // zero `Other income`): they stay months
  private def inchmore: Workbook =
    val hires = Vector(1, 1, 1, 2, 1, 1, 1, 2, 2, 1, 1, 1)
    val base = quarterly("Net Revenue", "Inchmore Dairy", "($ in thousands)")
      .text("B13", "Total new hires")
      .text("B14", "Site count")
      .text("B15", "Other income")
      .text("B16", "Dividends declared")
      .text("B17", "Total sites")
    val monthly = (1 to 12).foldLeft(base) { (s, m) =>
      s.n(s"${col(2 + m)}13", hires(m - 1)).n(s"${col(2 + m)}15", 0)
    }
    val sheet = (1 to 4).foldLeft(monthly) { (s, q) =>
      val c = col(2 + 3 * q)
      val sum = ((3 * q - 3) until 3 * q).map(hires).sum
      s.n(s"${c}14", sum).n(s"${c}16", 0).n(s"${c}17", sum)
    }
    Workbook(Vector(sheet))

  private def kelsall: Workbook =
    Workbook(Vector(quarterly("Revenue", "Kelsall Mills", "Year ended 30 June ($ in thousands)")))

  // --- marchbank: an empty `Europe` over an indented total row; market blocks ending at a total
  //     row; region blocks whose `Operating income` and `Net income` are ordinary line items -----

  private def marchbank: Workbook =
    val years = Vector("C", "D", "E").zip(Vector("FY2024", "FY2025", "FY2026"))
    def sheet(base: Sheet, labels: Vector[(Int, String)], rows: Vector[(Int, String, Double)]) =
      val head = (labels :+ (2 -> "Marchbank Cycles")).foldLeft(
        years.foldLeft(base) { case (s, (c, h)) => s.text(s"${c}4", h) }
      ) { case (s, (r, t)) => s.text(s"B$r", t) }
      rows.foldLeft(head) { case (s, (r, t, base)) =>
        years.map(_._1).zipWithIndex.foldLeft(s.text(s"B$r", t)) { case (acc, (c, i)) =>
          acc.n(s"$c$r", base + 10.0 * i)
        }
      }
    val sales = sheet(
      Sheet("Sales"),
      Vector(6 -> "Europe"),
      Vector((5, "North America", 510.0), (7, "  Total revenue", 510.0), (9, "EBITDA", 90.0))
    )
    val markets = sheet(
      Sheet("Markets"),
      Vector(5 -> "Construction", 8 -> "Automotive"),
      Vector(
        (6, "Volume", 4000.0),
        (7, "Revenue", 1600.0),
        (9, "Volume", 3500.0),
        (10, "Revenue", 1400.0),
        (11, "Total volume", 7500.0),
        (12, "Total revenue", 3000.0)
      )
    )
    val regions = sheet(
      Sheet("Regions"),
      Vector(5 -> "North", 10 -> "South"),
      Vector(
        (6, "  Revenue", 200.0),
        (7, "  Operating income", 40.0),
        (8, "  Net income", 25.0),
        (11, "  Revenue", 150.0),
        (12, "  Operating income", 24.0),
        (13, "  Net income", 14.0)
      )
    )
    Workbook(Vector(sales, markets, regions))

  // --- norbury: region blocks, then roll-ups named `… total` and a `Grand total` row --------

  private def norbury: Workbook =
    val years = Vector("C", "D", "E").zip(Vector("FY2024", "FY2025", "FY2026"))
    val rows = Vector(
      (6, "Product", 100.0),
      (7, "Service", 40.0),
      (9, "Product", 60.0),
      (10, "Service", 25.0),
      (11, "Product total", 160.0),
      (12, "Service total", 65.0),
      (13, "Revenue total", 225.0),
      (15, "Grand total revenue", 240.0)
    )
    val head = years.foldLeft(
      Sheet("Regions").text("B2", "Norbury Dairy").text("B5", "North").text("B8", "South")
    ) { case (s, (c, h)) => s.text(s"${c}4", h) }
    val sheet = rows.foldLeft(head) { case (s, (r, t, base)) =>
      years.map(_._1).zipWithIndex.foldLeft(s.text(s"B$r", t)) { case (acc, (c, i)) =>
        acc.n(s"$c$r", base + 5.0 * i)
      }
    }
    Workbook(Vector(sheet))

  /** `(file name, workbook)` for every layout fixture. */
  val all: Vector[(String, () => Workbook)] = Vector(
    "larkspur_monthly_model.xlsx" -> (() => larkspur),
    "marlow_quarterly_model.xlsx" -> (() => marlow),
    "orchid_annual_summary.xlsx" -> (() => orchid),
    "pembroke_debt_model.xlsx" -> (() => pembroke),
    "redwood_returns_summary.xlsx" -> (() => redwood),
    "saffron_segment_kpis.xlsx" -> (() => saffron),
    "tamarack_monthly_history.xlsx" -> (() => tamarack),
    "umber_lbo_scenarios.xlsx" -> (() => umber),
    "quillon_lbo_model.xlsx" -> (() => quillon),
    "vantor_plan_model.xlsx" -> (() => vantor),
    "wexford_segment_report.xlsx" -> (() => wexford),
    "yarrow_annual_summary.xlsx" -> (() => yarrow),
    "zinnia_lbo_model.xlsx" -> (() => zinnia),
    "birchwood_summary_pl.xlsx" -> (() => birchwood),
    "ashgrove_segments.xlsx" -> (() => ashgrove),
    "elmstead_fiscal_pl.xlsx" -> (() => elmstead),
    "fernhill_plan_model.xlsx" -> (() => fernhill),
    "glenrock_segments.xlsx" -> (() => glenrock),
    "holloway_regions.xlsx" -> (() => holloway),
    "inchmore_summary.xlsx" -> (() => inchmore),
    "kelsall_fy_summary.xlsx" -> (() => kelsall),
    "marchbank_sales_model.xlsx" -> (() => marchbank),
    "norbury_regions.xlsx" -> (() => norbury)
  )

  /** Write every layout fixture into `dir` (created if missing). */
  def writeAll(dir: Path): IO[Unit] =
    val excel = ExcelIO.instance[IO]
    IO.blocking(Files.createDirectories(dir)) *>
      all.traverse_((name, build) => IO(build()).flatMap(excel.write(_, dir.resolve(name))))
