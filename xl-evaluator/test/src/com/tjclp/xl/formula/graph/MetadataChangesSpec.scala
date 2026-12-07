package com.tjclp.xl.formula.graph

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.Column
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.formula.graph.DependencyGraph.QualifiedRef
import com.tjclp.xl.sheets.ColumnProperties
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.color.Color
import com.tjclp.xl.styles.fill.Fill
import com.tjclp.xl.styles.numfmt.NumFmt
import munit.FunSuite

/** #1001: which CELL formulas an edit of a style or column property changes the answer of. */
class MetadataChangesSpec extends FunSuite:

  private val data = SheetName.unsafe("Data")

  private def formula(text: String): CellValue = CellValue.Formula(text, None)

  private def book(formulas: (ARef, String)*): Workbook =
    val sheet = formulas.foldLeft(Sheet("Data").put(ref"B2", CellValue.Number(BigDecimal(5)))) {
      case (s, (at, text)) => s.put(at, formula(text))
    }
    Workbook(Vector(sheet))

  private def edit(wb: Workbook)(f: Sheet => Sheet): Workbook =
    wb.put(f(wb.sheets.head))

  private def wide(sheet: Sheet, letter: String): Sheet =
    sheet.setColumnProperties(
      Column.fromLetter(letter).fold(e => fail(e), identity),
      ColumnProperties(width = Some(30.0))
    )

  private def readers(before: Workbook, after: Workbook): Set[ARef] =
    MetadataChanges.readers(before, after).collect { case QualifiedRef(`data`, r) => r }

  test("a width change seeds the CELL(\"width\") readers of that column only") {
    val before = book(ref"A1" -> "CELL(\"width\",B2)", ref"A2" -> "CELL(\"width\",C2)")
    assertEquals(readers(before, edit(before)(wide(_, "B"))), Set(ref"A1"))
  }

  test("with no reference the formula's own column is read") {
    val before = book(ref"B5" -> "CELL(\"width\")", ref"C5" -> "CELL(\"width\")")
    assertEquals(readers(before, edit(before)(wide(_, "B"))), Set(ref"B5"))
  }

  test("a number-format change seeds format, color and parentheses readers of that cell") {
    val before = book(
      ref"A1" -> "CELL(\"format\",B2)",
      ref"A2" -> "CELL(\"color\",B2)",
      ref"A3" -> "CELL(\"parentheses\",B2)",
      ref"A4" -> "CELL(\"format\",C2)"
    )
    val after = edit(before)(_.withCellStyle(ref"B2", CellStyle.default.withNumFmt(NumFmt.Percent)))
    assertEquals(readers(before, after), Set(ref"A1"))
    val red = edit(before)(
      _.withCellStyle(ref"B2", CellStyle.default.withNumFmt(NumFmt.Custom("0.00;[Red]-0.00")))
    )
    assertEquals(readers(before, red), Set(ref"A1", ref"A2"))
  }

  test("a change CELL cannot see seeds nothing: a fill, and the arms that read no metadata") {
    val before = book(
      ref"A1" -> "CELL(\"format\",B2)",
      ref"A2" -> "CELL(\"row\",B2)",
      ref"A3" -> "CELL(\"address\",B2)",
      ref"A4" -> "CELL(\"contents\",B2)"
    )
    val filled = edit(before)(
      _.withCellStyle(ref"B2", CellStyle.default.withFill(Fill.Solid(Color.fromRgb(255, 255, 0))))
    )
    assertEquals(readers(before, filled), Set.empty[ARef])
    assertEquals(readers(before, edit(before)(wide(_, "B"))), Set.empty[ARef])
  }

  test("a CELL nested in a larger formula is found; one without a reference reads nothing") {
    val before =
      book(ref"A1" -> "IF(B2>0,CELL(\"width\",B2)+1,0)", ref"A2" -> "CELL(\"width\",1+1)")
    assertEquals(readers(before, edit(before)(wide(_, "B"))), Set(ref"A1"))
  }

  test("a CELL inside a computed range argument is found") {
    val before = book(ref"A1" -> "SUM(OFFSET(B2,0,CELL(\"width\",B2)-8))")
    assertEquals(readers(before, edit(before)(wide(_, "B"))), Set(ref"A1"))
  }

  test("an info_type known only at run time is a reader of any edit") {
    val before = book(ref"A1" -> "CELL(INDEX({\"width\"},1),B2)", ref"A2" -> "SUM(B2,1)")
    assertEquals(readers(before, edit(before)(wide(_, "C"))), Set(ref"A1"))
  }

  test("a run-time info_type is a reader only when some metadata changed") {
    val before = book(ref"A1" -> "CELL(INDEX({\"width\"},1),B2)", ref"A2" -> "CELL(")
    assertEquals(readers(before, before), Set.empty[ARef])
    assertEquals(
      readers(before, edit(before)(_.put(ref"C3", CellValue.Number(BigDecimal(1))))),
      Set.empty[ARef]
    )
  }

  test("nothing changed, nothing seeded") {
    val before = book(ref"A1" -> "CELL(\"width\",B2)", ref"A2" -> "CELL(\"format\",B2)")
    assertEquals(readers(before, before), Set.empty[ARef])
  }
