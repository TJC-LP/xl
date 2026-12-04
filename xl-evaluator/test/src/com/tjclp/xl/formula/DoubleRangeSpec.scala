package com.tjclp.xl.formula

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.cells.{CellError, CellValue}
import com.tjclp.xl.formula.eval.ArrayArithmetic
import com.tjclp.xl.sheets.Sheet
import munit.FunSuite

/**
 * #997: formula results follow Excel's double. A magnitude above the largest double is `#NUM!`, a
 * nonzero one below the smallest normal double (2.2251E-308) underflows to `0`, so no cached value
 * can stop Excel opening the book (it refuses a `<v>` below about 1E-511).
 */
class DoubleRangeSpec extends FunSuite:

  private val sheet = new Sheet(name = SheetName.unsafe("S"))
    .put(ref"A1", CellValue.Number(BigDecimal("1E-300")))
    .put(ref"A2", CellValue.Number(BigDecimal("3E-300")))
    .put(ref"A3", CellValue.Number(BigDecimal("1E+200")))
    .put(ref"A4", CellValue.Number(BigDecimal("1E+308")))

  private def eval(formula: String): XLResult[CellValue] = sheet.evaluateFormula(formula)

  private def assertNum(formula: String): Unit =
    assertEquals(eval(formula), Right(CellValue.Error(CellError.Num)), formula)

  private def assertZero(formula: String): Unit =
    eval(formula) match
      case Right(CellValue.Number(n)) => assertEquals(n.signum, 0, s"$formula gave $n")
      case other => fail(s"$formula: expected 0, got $other")

  test("a product below the smallest double underflows to 0, as in Excel") {
    assertZero("=A1*A2")
    assertZero("=-A1*A2")
    assertZero("=A1/A3/A3")
    assertZero("=A1^2")
  }

  test("a result above the largest double is #NUM!, as in Excel") {
    assertNum("=A3*A3")
    assertNum("=-A3*A3")
    assertNum("=A4+A4")
    assertNum("=A4-(-A4)")
    assertNum("=A4/A1")
    assertNum("=A3^2")
    assertNum("=10^400")
    assertNum("=SUM(A4,A4)")
    assertNum("=SUMPRODUCT(A3:A3,A3:A3)")
  }

  test("an intermediate underflow is 0 before the next operation, as Excel computes it") {
    // Excel: A1*A2 is 0, so multiplying it back up stays 0
    assertZero("=A1*A2*1E+300")
  }

  test("results inside the double range keep their exact digits") {
    assertEquals(eval("=A1*1"), Right(CellValue.Number(BigDecimal("1E-300"))))
    assertEquals(eval("=0.1+0.2"), Right(CellValue.Number(BigDecimal("0.3"))))
    assertEquals(eval("=A4*1"), Right(CellValue.Number(BigDecimal("1E+308"))))
    assertEquals(eval("=1-1"), Right(CellValue.Number(BigDecimal(0))))
  }

  test("inDoubleRange: the edges of Excel's double") {
    val max = BigDecimal(java.lang.Double.MAX_VALUE)
    val minNormal = BigDecimal(java.lang.Double.MIN_NORMAL)
    assertEquals(ArrayArithmetic.inDoubleRange(max), Right(max))
    assert(ArrayArithmetic.inDoubleRange(max * 2).isLeft)
    assertEquals(ArrayArithmetic.inDoubleRange(minNormal), Right(minNormal))
    assertEquals(ArrayArithmetic.inDoubleRange(-minNormal), Right(-minNormal))
    assertEquals(ArrayArithmetic.inDoubleRange(minNormal / 2), Right(BigDecimal(0)))
    assertEquals(ArrayArithmetic.inDoubleRange(BigDecimal("1E-999999999")), Right(BigDecimal(0)))
    assert(ArrayArithmetic.inDoubleRange(BigDecimal("-1E+999999999")).isLeft)
  }
