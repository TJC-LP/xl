package com.tjclp.xl.formula

import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.formula.eval.{RecalcOptions, SheetEvaluator, WorkbookEvaluator}
import com.tjclp.xl.formula.graph.DependencyGraph.QualifiedRef
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook
import munit.FunSuite

/**
 * #962: a formula calling a worksheet function from an add-in (`_xll.` namespace) that xl cannot
 * resolve keeps its saved cached value, as Excel does when the add-in is not loaded, and the cells
 * that read it recalculate from that value instead of being blocked.
 */
class AddinCacheSpec extends FunSuite:

  import WorkbookEvaluator.*

  private def num(i: Int): CellValue = CellValue.Number(BigDecimal(i))
  private val s = SheetName.unsafe("S")
  private val a1 = ARef.from0(0, 0)
  private val a2 = ARef.from0(0, 1)
  private val a3 = ARef.from0(0, 2)
  private val b1 = ARef.from0(1, 0)
  private val b2 = ARef.from0(1, 1)

  private def cached(wb: Workbook, ref: ARef): Option[CellValue] =
    wb.sheets.headOption
      .flatMap(_.cells.get(ref))
      .map(_.value)
      .collect { case CellValue.Formula(_, Some(v), _) => v }

  private def addinBook: Workbook =
    Workbook(
      Sheet(s)
        .put(a1, CellValue.Formula("""=_xll.SomeAddin.FETCH("x",1)""", Some(num(40))))
        .put(a2, num(2))
        .put(a3, CellValue.Formula("=SUM(A1:A2)", Some(num(0))))
    )

  test("recalculate: a cached _xll. call keeps its value and a SUM reads it"):
    val result = addinBook.recalculate()
    assert(result.isClean, s"expected clean recalc, got ${result.errors.map(_.render)}")
    assertEquals(cached(result.workbook, a1), Some(num(40)), "add-in cache must survive verbatim")
    assertEquals(cached(result.workbook, a3), Some(num(42)))

  test("recalculate: the namespace matches in any case and inside a larger formula"):
    val wb = Workbook(
      Sheet(s)
        .put(a1, CellValue.Formula("""=1+_XLL.Vendor.Price("y")*2""", Some(num(7))))
        .put(b1, CellValue.Formula("=A1*10", None))
    )
    val result = wb.recalculate()
    assert(result.isClean, s"expected clean recalc, got ${result.errors.map(_.render)}")
    assertEquals(cached(result.workbook, a1), Some(num(7)))
    assertEquals(cached(result.workbook, b1), Some(num(70)))

  test("recalculate: an UNCACHED _xll. call still fails and blocks its dependents"):
    val wb = Workbook(
      Sheet(s)
        .put(a1, CellValue.Formula("""=_xll.SomeAddin.FETCH("x",1)""", None))
        .put(b1, CellValue.Formula("=A1+1", None))
    )
    val result = wb.recalculate()
    assertEquals(result.errors.map(_.ref).toSet, Set(a1, b1))

  // #1125: a function xl lacks or an add-in call by its bare name keeps its saved value too
  test("recalculate: a cached call to a function the registry lacks keeps its value (#1125)"):
    val wb = Workbook(
      Sheet(s)
        .put(a1, CellValue.Formula("=FORMULATEXT(B1)", Some(CellValue.Text("=1+1"))))
        .put(a2, CellValue.Formula("=SIN(B2)", Some(CellValue.Number(BigDecimal("0.479")))))
        .put(a3, CellValue.Formula("""=MYADDIN(B1,"x")""", Some(CellValue.Text("abc"))))
        .put(b1, CellValue.Formula("=1+1", None))
        .put(b2, num(0))
        .put(ARef.from0(2, 0), CellValue.Formula("=A2+1", None))
    )
    val result = wb.recalculate()
    assert(result.isClean, s"expected clean recalc, got ${result.errors.map(_.render)}")
    assertEquals(cached(result.workbook, a1), Some(CellValue.Text("=1+1")))
    assertEquals(cached(result.workbook, a2), Some(CellValue.Number(BigDecimal("0.479"))))
    assertEquals(cached(result.workbook, a3), Some(CellValue.Text("abc")))
    // a reader recalculates from the saved value, as it reads any cached precedent
    assertEquals(
      cached(result.workbook, ARef.from0(2, 0)),
      Some(CellValue.Number(BigDecimal("1.479")))
    )

  // #1125 review: Excel recalculates its own functions, so an edit must not leave a stale value
  test("an edit to a precedent drops the pin of a function xl lacks; an add-in keeps it"):
    val wb = Workbook(
      Sheet(s)
        .put(a1, CellValue.Formula("=SIN(B2)", Some(CellValue.Number(BigDecimal("0.479")))))
        .put(a2, CellValue.Formula("""=_xll.SomeAddin.FETCH(B2)""", Some(num(40))))
        .put(a3, CellValue.Formula("=SIN(B3)", Some(num(7))))
        .put(b1, CellValue.Formula("=A1+1", Some(num(0))))
        .put(b2, num(1))
        .put(ARef.from0(1, 2), num(5))
    )
    val result = wb.recalculateAfterEdit(s, Set(b2), RecalcOptions())
    // A1 reads the edited B2: its saved value may be stale, so it is the error it was before
    assertEquals(result.errors.map(_.ref).toSet, Set(a1, b1))
    assertEquals(cached(result.workbook, a1), None)
    // an add-in call stays pinned through the edit, and a cell the edit cannot reach keeps its pin
    assertEquals(cached(result.workbook, a2), Some(num(40)))
    assertEquals(cached(result.workbook, a3), Some(num(7)))

  test("mayReadAny: reads by cell, range, column or row; names and dynamic calls read anything"):
    val edited = Set(b2)
    assert(SheetEvaluator.mayReadAny("=SIN(B2)", edited))
    assert(SheetEvaluator.mayReadAny("=SIN($B$2)+1", edited))
    assert(SheetEvaluator.mayReadAny("=FOO(A1:B3)", edited))
    assert(SheetEvaluator.mayReadAny("=FOO(B:B)", edited))
    assert(SheetEvaluator.mayReadAny("=FOO(2:2)", edited))
    assert(!SheetEvaluator.mayReadAny("=SIN(B3)", edited))
    assert(!SheetEvaluator.mayReadAny("""=FOO(A1,"B2",LOG10(2))""", edited))
    assert(SheetEvaluator.mayReadAny("=FOO(Rate)", edited), "a defined name may read anything")
    assert(SheetEvaluator.mayReadAny("=FOO(Other!C9)", edited), "another sheet is not placed")
    assert(SheetEvaluator.mayReadAny("""=FOO(INDIRECT("C9"))""", edited))

  test("recalculate: an UNCACHED call to an unknown function still fails and blocks readers"):
    val wb = Workbook(
      Sheet(s)
        .put(a1, CellValue.Formula("=SUMM(1,2)", None))
        .put(b1, CellValue.Formula("=A1+1", None))
    )
    assertEquals(wb.recalculate().errors.map(_.ref).toSet, Set(a1, b1))

  test("recalculate: a cached formula that fails to parse for another reason is still an error"):
    val wb = Workbook(Sheet(s).put(a1, CellValue.Formula("=SUM(1,", Some(num(3)))))
    assertEquals(wb.recalculate().errors.map(_.ref).toSet, Set(a1))

  test("recalculate: a cached formula whose functions are all known is recomputed, not pinned"):
    val wb = Workbook(Sheet(s).put(a1, CellValue.Formula("=SUM(1,2)", Some(num(99)))))
    assertEquals(cached(wb.recalculate().workbook, a1), Some(num(3)))

  test("recalculate: an unknown name inside a string or a quoted sheet name is no call"):
    val wb = Workbook(
      Sheet(s)
        .put(a1, CellValue.Formula("""=LEN("FOO(1)")""", Some(num(0))))
        .put(a2, CellValue.Formula("=LEN(\"x\")+'My (odd) sheet'!A1", None))
    )
    assertEquals(cached(wb.recalculate().workbook, a1), Some(num(6)))

  test("mayCallUnknownFunction: names the registry lacks, not strings, sheets or known calls"):
    assert(SheetEvaluator.mayCallUnknownFunction("=SIN(1)"))
    assert(SheetEvaluator.mayCallUnknownFunction("=1+MyAddin(A1)"))
    assert(!SheetEvaluator.mayCallUnknownFunction("=SUM(A1:B2)*(1+2)"))
    assert(!SheetEvaluator.mayCallUnknownFunction("""=LEN("SIN(1)")"""))
    assert(!SheetEvaluator.mayCallUnknownFunction("='SIN(x) sheet'!A1+[1]Book!A1"))

  test("recalculate: `_xll.` text inside a string of a formula that parses is evaluated normally"):
    val wb = Workbook(Sheet(s).put(b2, CellValue.Formula("""=LEN("_xll.x")""", Some(num(0)))))
    val result = wb.recalculate()
    assertEquals(cached(result.workbook, b2), Some(num(6)))

  test("addinCachedCells names each pinned add-in cell, sorted, and nothing else"):
    val wb = Workbook(
      Sheet(s)
        .put(b1, CellValue.Formula("""=_xll.A.F()""", Some(num(1))))
        .put(a1, CellValue.Formula("""=_xll.A.F()""", Some(num(1))))
        .put(a2, CellValue.Formula("""=_xll.A.F()""", None))
        .put(a3, CellValue.Formula("=SUM(A1:A2)", Some(num(0))))
    )
    assertEquals(
      SheetEvaluator.addinCachedCells(wb),
      Vector(QualifiedRef(s, a1), QualifiedRef(s, b1))
    )
