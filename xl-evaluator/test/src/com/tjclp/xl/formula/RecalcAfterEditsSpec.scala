package com.tjclp.xl.formula

import java.time.LocalDate

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.Column
import com.tjclp.xl.cells.FormulaKind
import com.tjclp.xl.formula.eval.Recalc
import com.tjclp.xl.formula.graph.DependencyGraph.QualifiedRef
import com.tjclp.xl.sheets.ColumnProperties
import com.tjclp.xl.workbooks.CalcPr

import munit.FunSuite

class RecalcAfterEditsSpec extends FunSuite:
  private val data = SheetName.unsafe("Data")
  private val clock = Clock.fixedDate(LocalDate.of(2024, 1, 1))

  private def formula(text: String, cached: Int): CellValue =
    CellValue.Formula(text, Some(CellValue.Number(cached)))

  test("name and width changes seed readers and dependents without any changed cell values") {
    val inputs = Sheet("Data")
    val report = Sheet("Report")
      .put(ref"A1", formula("Tax*100", 10))
      .put(ref"B1", formula("CELL(\"width\",Data!B2)", 8))
      .put(ref"C1", formula("A1+B1", 18))
      .put(ref"D1", formula("1+1", 999))
    val before = Workbook(inputs, report).withDefinedName("Tax", "0.1")
    val edited = before
      .put(inputs.setColumnProperties(Column.from0(1), ColumnProperties().withWidth(30)))
      .withDefinedName("Tax", "0.2")

    val result = Recalc.afterEdits(before, edited, clock)
    val saved = result.workbook.sheets(1)
    assertEquals(saved(ref"A1").effectiveValue, CellValue.Number(20))
    assertEquals(saved(ref"B1").effectiveValue, CellValue.Number(29))
    assertEquals(saved(ref"C1").effectiveValue, CellValue.Number(49))
    assertEquals(saved(ref"D1"), report(ref"D1"))
    assertEquals(result.summary, "Recalculated 3 formulas")
  }

  test("a removed input refreshes readers across sheets and leaves a preserved failure alone") {
    val inputs = Sheet("Data").put(ref"A1", CellValue.Number(10))
    val report = Sheet("Report")
      .put(ref"A1", formula("Data!A1+1", 11))
      .put(ref"B1", formula("B1+1", 88))
    val before = Workbook(inputs, report)
    val result = Recalc.afterEdits(before, before.put(inputs.remove(ref"A1")), clock)
    assertEquals(result.workbook.sheets(1)(ref"A1").effectiveValue, CellValue.Number(1))
    assertEquals(result.workbook.sheets(1)(ref"B1"), report(ref"B1"))
    assert(result.certified, result.summary)
  }

  test("an uncached failure remains reportable even with no dirty cells") {
    val book = Workbook(
      Sheet("Data")
        .put(ref"A1", CellValue.Formula("UnknownName*2"))
        .put(ref"B1", formula("B1+1", 9))
    )
    val result = Recalc.afterEdits(book, book, clock)
    assertEquals(result.errors.map(_.ref), Vector(ref"A1"))
    assertEquals(result.workbook, book)
    assert(!result.certified)
  }

  test("error reasons belong only to the error values actually written") {
    val sheet = Sheet("Data").put(ref"A1", formula("1/0", 99))
    val edited = sheet.put(ref"B1", CellValue.Formula("2/0"))
    val result = Recalc.afterEdits(Workbook(sheet), Workbook(edited), clock)
    assertEquals(result.errorReasons.keySet, Set(QualifiedRef(data, ref"B1")))
    assertEquals(result.workbook.sheets(0)(ref"A1"), sheet(ref"A1"))
    assert(result.certified, result.summary)
  }

  test("iteration and the supplied clock agree across write paths and skip unrelated cycles") {
    val sheet = Sheet("Data")
      .put(ref"A1", CellValue.Number(1))
      .put(ref"B1", formula("A1+YEAR(TODAY())", 1))
      .put(ref"C1", formula("C1+1", 55))
    val before = Workbook(sheet).withCalcPr(CalcPr(iterativeCalculation = true, Some(3)))
    val edited = before.put(sheet.put(ref"A1", CellValue.Number(2)))
    val batch = Recalc.afterEdits(before, edited, clock, pinWrites = true)
    val single = Recalc.afterWrite(edited, data, Set(ref"A1"), clock)
    assertEquals(single, batch)
    assertEquals(batch.workbook.sheets(0)(ref"B1").effectiveValue, CellValue.Number(2026))
    assertEquals(batch.workbook.sheets(0)(ref"C1"), sheet(ref"C1"))
    assertEquals(batch.iterationsUsed, 0)
    assertEquals(batch.cycles, Vector.empty)
    assert(batch.certified, batch.summary)
  }

  test("a content write pins a legacy array member while a structural refresh recomputes it") {
    val sheet = Sheet("Data")
      .put(ref"A1", CellValue.Number(10))
      .put(ref"A2", CellValue.Number(20))
      .put(
        ref"B1",
        CellValue.Formula(
          "A1:A2*2",
          Some(CellValue.Number(20)),
          FormulaKind.ArrayFormula(CellRange(ref"B1", ref"B2"))
        )
      )
      .put(ref"B2", CellValue.Number(40))
      .put(ref"C1", formula("B2+1", 41))
    val before = Workbook(sheet)
    val edited =
      Workbook(sheet.put(ref"A2", CellValue.Number(30)).put(ref"B2", CellValue.Number(99)))
    val content = Recalc.afterEdits(before, edited, clock, pinWrites = true)
    val moved = Recalc.afterEdits(before, edited, clock)
    assertEquals(content.workbook.sheets(0)(ref"C1").effectiveValue, CellValue.Number(100))
    assertEquals(moved.workbook.sheets(0)(ref"C1").effectiveValue, CellValue.Number(61))
  }
