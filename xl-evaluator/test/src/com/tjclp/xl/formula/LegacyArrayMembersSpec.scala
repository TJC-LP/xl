package com.tjclp.xl.formula

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.{ArrayMode, CellError, CellValue, FormulaKind}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook
import munit.FunSuite

/**
 * #949: a legacy (CSE) array formula over several cells is stored as an anchor holding the formula
 * and constants holding the other elements, as Excel saves it. Recalculation rewrites every
 * element, a reader of a non-anchor element orders after the anchor, and a book without such arrays
 * is unchanged.
 */
class LegacyArrayMembersSpec extends FunSuite:

  private def num(n: Double): CellValue = CellValue.Number(BigDecimal(n))
  private val S = SheetName.unsafe("S")

  private def cse(text: String, range: CellRange, cached: Double): CellValue =
    CellValue.Formula(text, Some(num(cached)), FormulaKind.ArrayFormula(range))

  /** A1=10, A2=20; {=A1:A2*2} over B2:B3 as Excel saves it (B3 a constant); C1 reads B3. */
  private def book(a2: Double = 20): Workbook =
    Workbook(
      Vector(
        Sheet(S)
          .put(ref"A1", num(10))
          .put(ref"A2", num(a2))
          .put(ref"B2", cse("A1:A2*2", CellRange(ref"B2", ref"B3"), 20))
          .put(ref"B3", num(40))
          .put(ref"C1", CellValue.Formula("B3+1", Some(num(41))))
          .put(ref"C2", CellValue.Formula("SUM(B3:B4)", Some(num(40))))
      )
    )

  private def value(wb: Workbook, at: ARef): Option[CellValue] =
    wb.sheets.headOption.flatMap(_.cells.get(at)).map(_.value).map {
      case CellValue.Formula(_, Some(cached), _) => cached
      case other => other
    }

  test("a full recalculation rewrites the array's other cells") {
    val result = book(a2 = 30).recalculate()
    assertEquals(value(result.workbook, ref"B2"), Some(num(20)))
    assertEquals(value(result.workbook, ref"B3"), Some(num(60)))
  }

  test("a blank array cell (an xl-built book) gets its element") {
    val wb = Workbook(
      Vector(
        Sheet(S)
          .put(ref"A1", num(10))
          .put(ref"A2", num(20))
          .put(ref"B2", cse("A1:A2*2", CellRange(ref"B2", ref"B3"), 20))
      )
    )
    assertEquals(value(wb.recalculate().workbook, ref"B3"), Some(num(40)))
  }

  test("a reader of a non-anchor element orders after the anchor (point and range reads)") {
    val result = book(a2 = 30).recalculate()
    assertEquals(value(result.workbook, ref"C1"), Some(num(61)))
    assertEquals(value(result.workbook, ref"C2"), Some(num(60)))
  }

  test("an edit upstream of the anchor reaches the elements and their readers") {
    // A2 already holds the edit; the targeted pass recalculates only its cone
    val result = book(a2 = 30).recalculateAfterEdit(S, Set(ref"A2"), RecalcOptions())
    assertEquals(value(result.workbook, ref"B3"), Some(num(60)))
    assertEquals(value(result.workbook, ref"C1"), Some(num(61)))
    assertEquals(value(result.workbook, ref"C2"), Some(num(60)))
  }

  test("the fill rule: one row repeats down, one column across, past the result is #N/A") {
    val range = CellRange(ref"E1", ref"G2")
    val wb = Workbook(
      Vector(
        Sheet(S)
          .put(ref"A1", num(1))
          .put(ref"A2", num(2))
          .put(ref"E1", cse("A1:A2*10", range, 0))
          .put(ref"H1", cse("{1,2}", CellRange(ref"H1", ref"J2"), 0))
          .put(ref"K1", cse("{1,2;3,4}", CellRange(ref"K1", ref"M3"), 0))
          .put(ref"N1", cse("A1*5", CellRange(ref"N1", ref"O2"), 0))
      )
    )
    val out = wb.recalculate().workbook
    // one column: repeats across
    List(ref"E1" -> 10, ref"F1" -> 10, ref"G1" -> 10, ref"E2" -> 20, ref"F2" -> 20, ref"G2" -> 20)
      .foreach((at, n) => assertEquals(value(out, at), Some(num(n)), at.toA1))
    // one row: repeats down; past its two columns, #N/A
    List(ref"H1" -> 1, ref"I1" -> 2, ref"H2" -> 1, ref"I2" -> 2)
      .foreach((at, n) => assertEquals(value(out, at), Some(num(n)), at.toA1))
    List(ref"J1", ref"J2").foreach(at =>
      assertEquals(value(out, at), Some(CellValue.Error(CellError.NA)), at.toA1)
    )
    // 2x2 in 3x3: the third row and column are #N/A
    assertEquals(value(out, ref"L2"), Some(num(4)))
    List(ref"M1", ref"K3", ref"M3").foreach(at =>
      assertEquals(value(out, at), Some(CellValue.Error(CellError.NA)), at.toA1)
    )
    // a single value fills every cell
    List(ref"N1", ref"O1", ref"N2", ref"O2")
      .foreach(at => assertEquals(value(out, at), Some(num(5)), at.toA1))
  }

  test("an error result fills every cell of the array") {
    val wb = Workbook(
      Vector(
        Sheet(S)
          .put(ref"A1", num(1))
          .put(ref"B1", cse("A1:A2/0", CellRange(ref"B1", ref"B2"), 0))
          .put(ref"B2", num(0))
      )
    )
    val out = wb.recalculate().workbook
    assertEquals(value(out, ref"B2"), Some(CellValue.Error(CellError.Div0)))
  }

  test("a dynamic-array anchor leaves its spill cells to #737") {
    val wb = Workbook(
      Vector(
        Sheet(S)
          .put(ref"A1", num(1))
          .put(ref"A2", num(5))
          .put(
            ref"B1",
            CellValue.Formula(
              "A1:A2*2",
              Some(num(2)),
              FormulaKind.ArrayFormula(CellRange(ref"B1", ref"B2"), mode = ArrayMode.Dynamic())
            )
          )
          .put(ref"B2", num(4))
      )
    )
    assertEquals(value(wb.recalculate().workbook, ref"B2"), Some(num(4)))
  }

  test("a plain-cell book recalculates exactly as before") {
    val plain = Workbook(
      Vector(
        Sheet(S)
          .put(ref"A1", num(10))
          .put(ref"A2", num(30))
          .put(ref"B2", CellValue.Formula("A1*2", Some(num(0))))
          .put(ref"B3", num(40))
          .put(ref"C1", CellValue.Formula("B3+1", Some(num(0))))
      )
    )
    val result = plain.recalculate()
    assertEquals(value(result.workbook, ref"B3"), Some(num(40)))
    assertEquals(value(result.workbook, ref"C1"), Some(num(41)))
    assertEquals(result.evaluated.getOrElse(S, Map.empty).keySet, Set(ref"B2", ref"C1"))
  }

  test("audit notes a stale or blank array cell and is silent on a current one") {
    val stale = book(a2 = 30).audit.staleArrayMembers
    assertEquals(stale.map(_._1), Vector(QualifiedRef(S, ref"B3")))
    assert(stale.forall(_._2.contains("cached 40, the array at B2 computes 60")), stale.toString)
    assertEquals(book().audit.staleArrayMembers, Vector.empty)
    val blank = Workbook(
      Vector(
        Sheet(S)
          .put(ref"A1", num(10))
          .put(ref"A2", num(20))
          .put(ref"B2", cse("A1:A2*2", CellRange(ref"B2", ref"B3"), 20))
      )
    )
    assertEquals(
      blank.audit.staleArrayMembers.map(_._2),
      Vector("cached blank, the array at B2 computes 40 — run xl recalc")
    )
    // the recalculated book is current again
    assertEquals(book(a2 = 30).recalculate().workbook.audit.staleArrayMembers, Vector.empty)
  }
