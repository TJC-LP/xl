package com.tjclp.xl.formula

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.{CellValue, FormulaKind}
import com.tjclp.xl.formula.eval.WorkbookAudit
import com.tjclp.xl.formula.graph.DependencyGraph.QualifiedRef
import com.tjclp.xl.protection.{CellProtection, SheetProtection}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.workbooks.Workbook
import munit.FunSuite

/**
 * #865: `xl audit` notes four of Excel's background error-checking rules — inconsistent formula,
 * formula omits adjacent cells, number stored as text, unlocked formula. The book stays clean.
 */
class AuditErrorChecksSpec extends FunSuite:

  private def num(n: BigDecimal): CellValue = CellValue.Number(n)
  private def f(expr: String, cached: BigDecimal = 0): CellValue =
    CellValue.Formula(expr, Some(num(cached)))
  private def a1(s: String): ARef = ARef.parse(s).fold(err => fail(err), identity)
  private def q(ref: String): QualifiedRef = QualifiedRef(SheetName.unsafe("S"), a1(ref))

  private def audit(cells: (String, CellValue)*): WorkbookAudit =
    val sheet = cells.foldLeft(Sheet(SheetName.unsafe("S"))) { case (s, (ref, value)) =>
      s.put(a1(ref), value)
    }
    WorkbookAudit.of(Workbook(Vector(sheet)))

  private val unlocked = CellStyle.default.withProtection(CellProtection(locked = false))

  test("#865: a formula needs both active sheet protection and an unlocked effective style") {
    val plain = Sheet("S").put(ref"A1", f("1+1", 2)).withCellStyle(ref"A1", unlocked)
    val disabled = plain.withProtection(SheetProtection(enabled = false))
    assert(WorkbookAudit.of(Workbook(plain)).unlockedFormulas.isEmpty)
    assert(WorkbookAudit.of(Workbook(disabled)).unlockedFormulas.isEmpty)
    val locked = Sheet("S").put(ref"A1", f("1+1", 2)).withProtection(SheetProtection())
    assert(WorkbookAudit.of(Workbook(locked)).unlockedFormulas.isEmpty)
    val active = plain.withProtection(SheetProtection())
    val result = WorkbookAudit.of(Workbook(active))
    assertEquals(result.unlockedFormulas.map(_._1), Vector(q("A1")))
    assert(result.isClean)
  }

  test("#865: respect cell, row and column precedence and keep notes scoped and in reading order") {
    val locked = CellStyle.default.withProtection(CellProtection(locked = true))
    val model = Sheet("S")
      .withColumnStyle(ref"A1".col, unlocked)
      .withRowStyle(ref"A1".row, locked)
      .withRowStyle(ref"A2".row, unlocked)
      .put(ref"A1", f("1+1", 2))
      .put(ref"B1", f("2+2", 4))
      .put(ref"A2", f("1+2", 3))
      .put(ref"B2", f("2+3", 5))
      .put(ref"A3", num(19))
      .withCellStyle(ref"B1", unlocked)
      .withCellStyle(ref"B2", locked)
      .withProtection(SheetProtection())
    val result = WorkbookAudit.of(Workbook(model, Sheet("Other")))
    assertEquals(result.unlockedFormulas.map(_._1), Vector(q("B1"), q("A2")))
    assertEquals(result.restrictTo(SheetName.unsafe("Other")).unlockedFormulas.size, 0)
    assertEquals(result.restrictTo(SheetName.unsafe("S")).unlockedFormulas, result.unlockedFormulas)
    assert(result.isClean)
  }

  test("#865: only new formulas inherit unlocked row or column styles") {
    val model = Sheet("S")
      .put(ref"C2", f("1+2", 3))
      .put(ref"D3", f("2+2", 4))
      .withColumnStyle(ref"C1".col, unlocked)
      .withRowStyle(ref"A3".row, unlocked)
      .put(ref"C4", f("3+2", 5))
      .put(ref"E3", f("4+2", 6))
      .put(ref"C5", num(42))
      .withProtection(SheetProtection())
    assertEquals(model.effectiveStyleId(ref"C2"), None)
    assertEquals(model.effectiveStyleId(ref"D3"), None)
    val notes = WorkbookAudit.of(Workbook(model)).unlockedFormulas
    assertEquals(notes.map(_._1), Vector(q("E3"), q("C4")))
  }

  test("#865: a stored formula without a style uses the workbook's actual style zero") {
    import com.tjclp.xl.styles.StyleRegistry
    import com.tjclp.xl.styles.units.StyleId
    val registry = StyleRegistry(Vector(unlocked), Map(unlocked.canonicalKey -> StyleId(0)))
    val model = Sheet("S")
      .copy(styleRegistry = registry)
      .put(ref"A1", f("1+1", 2))
      .withRowStyle(ref"A1".row, CellStyle.default)
      .withProtection(SheetProtection())
    assertEquals(WorkbookAudit.of(Workbook(model)).unlockedFormulas.map(_._1), Vector(q("A1")))
  }

  // ---------------------------------------------------------------------------------------------
  // Formula omits adjacent cells
  // ---------------------------------------------------------------------------------------------

  test("#865 repro: a total that stops one cell short of a number is noted, and still clean") {
    val a = audit(
      "B2" -> num(-1000000),
      "B3" -> num(250000),
      "B4" -> num(350000),
      "B5" -> num(900000),
      "B8" -> f("SUM(B3:B5)", 1500000)
    )
    assertEquals(a.formulasOmittingCells, Vector(q("B8") -> "range B3:B5 omits B2"))
    assert(a.isClean, s"a note is not a finding: $a")
    assertEquals(a.inconsistentFormulas, Vector.empty)
    assertEquals(a.numbersAsText, Vector.empty)
  }

  test("#865: a text header above the range, or nothing past it, is no omission") {
    val header = audit(
      "B1" -> CellValue.Text("Revenue"),
      "B2" -> num(1),
      "B3" -> num(2),
      "B4" -> f("SUM(B2:B3)", 3)
    )
    assertEquals(header.formulasOmittingCells, Vector.empty)
  }

  test("#865: a numeric header (a year) right above the range is an omission, as in Excel") {
    val year = audit("B1" -> num(2025), "B2" -> num(1), "B3" -> num(2), "B4" -> f("SUM(B2:B3)", 3))
    assertEquals(year.formulasOmittingCells, Vector(q("B4") -> "range B2:B3 omits B1"))
  }

  test("#865: a number just past the range's far end counts; a formula there does not") {
    val below = audit("B1" -> num(1), "B2" -> num(2), "B3" -> num(3), "B5" -> f("SUM(B1:B2)", 3))
    assertEquals(below.formulasOmittingCells, Vector(q("B5") -> "range B1:B2 omits B3"))
    // stacked subtotals: the block total B10 sits under the first block's subtotal B6
    val subtotals = audit(
      "B2" -> num(1),
      "B3" -> num(2),
      "B6" -> f("SUM(B2:B3)", 3),
      "B7" -> num(4),
      "B8" -> num(5),
      "B10" -> f("SUM(B7:B8)", 9)
    )
    assertEquals(subtotals.formulasOmittingCells, Vector.empty)
  }

  test("#865: a row works like a column; the formula cell itself is never 'omitted'") {
    val row = audit("A1" -> num(9), "B1" -> num(1), "C1" -> num(2), "D1" -> f("SUM(B1:C1)", 3))
    assertEquals(row.formulasOmittingCells, Vector(q("D1") -> "range B1:C1 omits A1"))
    val selfAdjacent = audit("B1" -> num(1), "B2" -> num(2), "B3" -> f("SUM(B1:B2)", 3))
    assertEquals(selfAdjacent.formulasOmittingCells, Vector.empty)
  }

  test("#865: a range outside the formula's line, or on another sheet, is not checked") {
    val elsewhere = audit("B2" -> num(1), "B3" -> num(2), "B4" -> num(3), "D9" -> f("SUM(B3:B4)"))
    assertEquals(elsewhere.formulasOmittingCells, Vector.empty)
    val qualified = audit("B2" -> num(1), "B3" -> num(2), "B4" -> num(3), "B9" -> f("SUM(T!B3:B4)"))
    assertEquals(qualified.formulasOmittingCells, Vector.empty)
  }

  test("#865: a range qualified with the formula's own sheet is checked like an unqualified one") {
    val own = audit("B2" -> num(1), "B3" -> num(2), "B4" -> num(3), "B9" -> f("SUM(s!B3:B4)"))
    assertEquals(own.formulasOmittingCells, Vector(q("B9") -> "range B3:B4 omits B2"))
  }

  // ---------------------------------------------------------------------------------------------
  // Formula inconsistent with other formulas in the region
  // ---------------------------------------------------------------------------------------------

  private val column: Seq[(String, CellValue)] =
    (2 to 6).flatMap(r => Seq(s"B$r" -> num(r), s"C$r" -> num(10)))

  test("#865: a formula breaking its column's pattern is noted, its neighbours are not") {
    val a = audit(
      column ++ Seq(
        "D2" -> f("B2*C2"),
        "D3" -> f("B3*C3"),
        "D4" -> f("B4+C4"),
        "D5" -> f("B5*C5"),
        "D6" -> f("B6*C6")
      )*
    )
    assertEquals(a.inconsistentFormulas, Vector(q("D4") -> "differs from D3 and D5"))
    assert(a.isClean)
  }

  test("#865: a row of formulas is compared left and right; anchored references keep the pattern") {
    val a = audit(
      "A1" -> num(1),
      "B1" -> f("A1*$A$1"),
      "C1" -> f("B1*$A$1"),
      "D1" -> f("C1*$A$2"),
      "E1" -> f("D1*$A$1")
    )
    assertEquals(a.inconsistentFormulas, Vector(q("D1") -> "differs from C1 and E1"))
  }

  test(
    "#865: the end of a run and a total under a column are not inconsistent (both sides agree)"
  ) {
    val a = audit(
      column ++ Seq(
        "D2" -> f("B2*C2"),
        "D3" -> f("B3*C3"),
        "D4" -> f("B4*C4"),
        "D5" -> f("B5*C5"),
        "D6" -> f("B6+C6"),
        "D7" -> f("SUM(D2:D6)")
      )*
    )
    assertEquals(a.inconsistentFormulas, Vector.empty)
  }

  test("#865: function-name case is not a difference (Excel stores names upper-cased)") {
    val a = audit(
      column ++ Seq(
        "D2" -> f("SUM(B2:C2)"),
        "D3" -> f("sum(B3:C3)"),
        "D4" -> f("SUM(B4:C4)")
      )*
    )
    assertEquals(a.inconsistentFormulas, Vector.empty)
  }

  test("#865: rows with gaps are not neighbours; columns are compared across stored rows") {
    val a = audit(
      "D2" -> f("B2*2"),
      "D3" -> f("B3+2"),
      "D5" -> f("B5*2"),
      "F1" -> f("E1*2"),
      "F2" -> f("E2+2"),
      "F3" -> f("E3*2")
    )
    assertEquals(a.inconsistentFormulas, Vector(q("F2") -> "differs from F1 and F3"))
  }

  test("#865: neighbours that disagree with each other give no pattern to break") {
    val a = audit("A1" -> f("1+1"), "A2" -> f("2*3"), "A3" -> f("A1-A2"))
    assertEquals(a.inconsistentFormulas, Vector.empty)
  }

  test("#865: data-table records take no part in the inconsistent-formula rule") {
    val kind = FormulaKind.DataTable(
      CellRange(a1("D2"), a1("D2")),
      dt2D = false,
      dtr = false,
      r1 = Some(a1("A1")),
      r2 = None
    )
    val table = CellValue.Formula("TABLE(,A1)", Some(num(1)), kind)
    val a = audit("D1" -> f("B1*2"), "D2" -> table, "D3" -> f("B3*2"))
    assertEquals(a.inconsistentFormulas, Vector.empty)
  }

  // ---------------------------------------------------------------------------------------------
  // Number stored as text
  // ---------------------------------------------------------------------------------------------

  test("#865: text that reads as a plain number is noted; words and number-like codes are not") {
    val a = audit(
      "A1" -> CellValue.Text("123"),
      "A2" -> CellValue.Text("00123"),
      "A3" -> CellValue.Text("-1,234.50"),
      "A4" -> CellValue.Text("1E3"),
      "A5" -> CellValue.Text(".5"),
      "B1" -> CellValue.Text("abc"),
      "B2" -> CellValue.Text("12a"),
      "B3" -> CellValue.Text("1,23"),
      "B4" -> CellValue.Text(""),
      "B5" -> CellValue.Text("A-12"),
      "C1" -> num(5),
      "C2" -> CellValue.RichText("00".bold + "7")
    )
    assertEquals(
      a.numbersAsText,
      Vector(
        q("A1") -> "\"123\"",
        q("A2") -> "\"00123\"",
        q("C2") -> "\"007\"",
        q("A3") -> "\"-1,234.50\"",
        q("A4") -> "\"1E3\"",
        q("A5") -> "\".5\""
      )
    )
    assert(a.isClean)
  }

  // ---------------------------------------------------------------------------------------------
  // PR #992 review: formula results, other references, raw formula text
  // ---------------------------------------------------------------------------------------------

  private def array(range: String, expr: String): CellValue =
    CellValue.Formula(
      expr,
      Some(CellValue.Text("001")),
      FormulaKind.ArrayFormula(CellRange.parse(range).fold(err => fail(err), identity))
    )

  test("#865 review: an array's results are not numbers stored as text, nor omitted constants") {
    // A1:A3 spill =TEXT(...) results; the members below the anchor hold plain text and numbers
    val a = audit(
      "A1" -> array("A1:A3", "TEXT(ROW(1:3),\"000\")"),
      "A2" -> CellValue.Text("002"),
      "A3" -> CellValue.Text("003"),
      // C1:C3 spills numbers; C4:C5 is data summed in C7, and C3 (a result) sits just above it
      "C1" -> CellValue.Formula(
        "SEQUENCE(3)",
        Some(num(1)),
        FormulaKind.ArrayFormula(
          CellRange.parse("C1:C3").fold(err => fail(err), identity)
        )
      ),
      "C2" -> num(2),
      "C3" -> num(3),
      "C4" -> num(4),
      "C5" -> num(5),
      "C7" -> f("SUM(C4:C5)", 9),
      // a typed numeral outside any array is still noted
      "E1" -> CellValue.Text("004")
    )
    assertEquals(a.numbersAsText, Vector(q("E1") -> "\"004\""))
    assertEquals(a.formulasOmittingCells, Vector.empty)
  }

  test("#865 review: a data table's interior results are not constants next to a range") {
    val kind = FormulaKind.DataTable(
      CellRange(a1("B2"), a1("B4")),
      dt2D = false,
      dtr = false,
      r1 = Some(a1("A1")),
      r2 = None
    )
    val a = audit(
      "B2" -> CellValue.Formula("TABLE(,A1)", Some(num(1)), kind),
      "B3" -> num(2),
      "B4" -> num(3),
      "B5" -> num(4),
      "B6" -> num(5),
      "B8" -> f("SUM(B5:B6)", 9)
    )
    assertEquals(a.formulasOmittingCells, Vector.empty)
  }

  test("#865 review: a neighbour the formula reads through another reference is not omitted") {
    val a = audit(
      "B2" -> num(-1000),
      "B3" -> num(250),
      "B4" -> num(350),
      "B5" -> num(900),
      "B8" -> f("B2-SUM(B3:B5)", -2500),
      "C2" -> num(1),
      "C3" -> num(2),
      "C4" -> num(3),
      "C5" -> num(4),
      "C6" -> num(5),
      "C8" -> f("SUM(C2:C3,C4:C6)", 15),
      // still noted when nothing else reads the neighbour
      "D2" -> num(1),
      "D3" -> num(2),
      "D4" -> num(3),
      "D8" -> f("D9-SUM(D3:D4)", 5)
    )
    assertEquals(a.formulasOmittingCells, Vector(q("D8") -> "range D3:D4 omits D2"))
  }

  test("#865 review: a raw '=' or spaces in stored formula text is not an inconsistency") {
    val a = audit(
      column ++ Seq(
        "D2" -> f("B2*C2"),
        "D3" -> f(" =B3*C3 "),
        "D4" -> f("B4*C4")
      )*
    )
    assertEquals(a.inconsistentFormulas, Vector.empty)
  }

  test("#865: the notes restrict to one sheet, in workbook order") {
    val s1 = Sheet(SheetName.unsafe("S")).put(a1("A1"), CellValue.Text("1"))
    val s2 = Sheet(SheetName.unsafe("T")).put(a1("A1"), CellValue.Text("2"))
    val a = WorkbookAudit.of(Workbook(Vector(s2, s1)))
    assertEquals(
      a.numbersAsText.map(_._1),
      Vector(
        QualifiedRef(SheetName.unsafe("T"), a1("A1")),
        QualifiedRef(SheetName.unsafe("S"), a1("A1"))
      )
    )
    assertEquals(a.restrictTo(SheetName.unsafe("S")).numbersAsText.map(_._1), Vector(q("A1")))
  }
