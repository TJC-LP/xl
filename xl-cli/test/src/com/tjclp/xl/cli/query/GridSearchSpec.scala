package com.tjclp.xl.cli.query

import java.time.LocalDate

import cats.effect.IO
import munit.CatsEffectSuite

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.cli.read.SheetSource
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
    merges: Boolean = true
  ): IO[Vector[Candidate]] =
    val wb = Workbook(Vector(sheet))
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
