package com.tjclp.xl.formula

import munit.FunSuite

import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.formula.eval.{ArrayResult, ArrayArithmetic}
import com.tjclp.xl.formula.eval.SheetEvaluator.*
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.syntax.*

// Test code uses .get/.head for brevity in assertions
@SuppressWarnings(Array("org.wartremover.warts.OptionPartial", "org.wartremover.warts.IterableOps"))
class ArrayArithmeticSpec extends FunSuite:

  // ========== Broadcasting Unit Tests ==========

  test("scalar * scalar = scalar (fast path)") {
    val result = ArrayArithmetic.broadcast(
      ArrayArithmetic.ArrayOperand.Scalar(BigDecimal(2)),
      ArrayArithmetic.ArrayOperand.Scalar(BigDecimal(3)),
      ArrayArithmetic.mul
    )
    assert(result.isRight, s"Expected Right, got $result")
    result match
      case Right(ArrayArithmetic.ArrayOperand.Scalar(v)) =>
        assertEquals(v, BigDecimal(6))
      case other => fail(s"Expected Scalar, got $other")
  }

  test("scalar + array = array (broadcast scalar)") {
    val arr = ArrayResult(
      Vector(
        Vector(CellValue.Number(1), CellValue.Number(2), CellValue.Number(3))
      )
    )
    val result = ArrayArithmetic.broadcast(
      ArrayArithmetic.ArrayOperand.Scalar(BigDecimal(10)),
      ArrayArithmetic.ArrayOperand.Array(arr),
      ArrayArithmetic.add
    )
    assert(result.isRight, s"Expected Right, got $result")
    result match
      case Right(ArrayArithmetic.ArrayOperand.Array(out)) =>
        assertEquals(out.rows, 1)
        assertEquals(out.cols, 3)
        assertEquals(out(0, 0), CellValue.Number(11))
        assertEquals(out(0, 1), CellValue.Number(12))
        assertEquals(out(0, 2), CellValue.Number(13))
      case other => fail(s"Expected Array, got $other")
  }

  test("MxN * 1xN = MxN (row broadcasts across rows)") {
    // 3x2 matrix * 1x2 row = 3x2 result
    val matrix = ArrayResult(
      Vector(
        Vector(CellValue.Number(1), CellValue.Number(2)),
        Vector(CellValue.Number(3), CellValue.Number(4)),
        Vector(CellValue.Number(5), CellValue.Number(6))
      )
    )
    val row = ArrayResult(
      Vector(
        Vector(CellValue.Number(10), CellValue.Number(100))
      )
    )

    val result = ArrayArithmetic.broadcast(
      ArrayArithmetic.ArrayOperand.Array(matrix),
      ArrayArithmetic.ArrayOperand.Array(row),
      ArrayArithmetic.mul
    )

    assert(result.isRight, s"Expected Right, got $result")
    result match
      case Right(ArrayArithmetic.ArrayOperand.Array(out)) =>
        assertEquals(out.rows, 3)
        assertEquals(out.cols, 2)
        assertEquals(out(0, 0), CellValue.Number(10)) // 1 * 10
        assertEquals(out(0, 1), CellValue.Number(200)) // 2 * 100
        assertEquals(out(1, 0), CellValue.Number(30)) // 3 * 10
        assertEquals(out(1, 1), CellValue.Number(400)) // 4 * 100
        assertEquals(out(2, 0), CellValue.Number(50)) // 5 * 10
        assertEquals(out(2, 1), CellValue.Number(600)) // 6 * 100
      case other => fail(s"Expected Array, got $other")
  }

  test("MxN * Mx1 = MxN (column broadcasts across columns)") {
    // 2x3 matrix * 2x1 column = 2x3 result
    val matrix = ArrayResult(
      Vector(
        Vector(CellValue.Number(1), CellValue.Number(2), CellValue.Number(3)),
        Vector(CellValue.Number(4), CellValue.Number(5), CellValue.Number(6))
      )
    )
    val col = ArrayResult(
      Vector(
        Vector(CellValue.Number(10)),
        Vector(CellValue.Number(100))
      )
    )

    val result = ArrayArithmetic.broadcast(
      ArrayArithmetic.ArrayOperand.Array(matrix),
      ArrayArithmetic.ArrayOperand.Array(col),
      ArrayArithmetic.mul
    )

    assert(result.isRight, s"Expected Right, got $result")
    result match
      case Right(ArrayArithmetic.ArrayOperand.Array(out)) =>
        assertEquals(out.rows, 2)
        assertEquals(out.cols, 3)
        assertEquals(out(0, 0), CellValue.Number(10)) // 1 * 10
        assertEquals(out(0, 1), CellValue.Number(20)) // 2 * 10
        assertEquals(out(0, 2), CellValue.Number(30)) // 3 * 10
        assertEquals(out(1, 0), CellValue.Number(400)) // 4 * 100
        assertEquals(out(1, 1), CellValue.Number(500)) // 5 * 100
        assertEquals(out(1, 2), CellValue.Number(600)) // 6 * 100
      case other => fail(s"Expected Array, got $other")
  }

  test("incompatible dimensions pad with #N/A (GH-344 4b: Excel array-mismatch semantics)") {
    // 2x3 * 2x2 -> the output extends to 2x3 and positions beyond b's extent read #N/A
    val a = ArrayResult(
      Vector(
        Vector(CellValue.Number(1), CellValue.Number(2), CellValue.Number(3)),
        Vector(CellValue.Number(4), CellValue.Number(5), CellValue.Number(6))
      )
    )
    val b = ArrayResult(
      Vector(
        Vector(CellValue.Number(1), CellValue.Number(2)),
        Vector(CellValue.Number(3), CellValue.Number(4))
      )
    )

    val result = ArrayArithmetic.broadcast(
      ArrayArithmetic.ArrayOperand.Array(a),
      ArrayArithmetic.ArrayOperand.Array(b),
      ArrayArithmetic.mul
    )

    result match
      case Right(ArrayArithmetic.ArrayOperand.Array(out)) =>
        assertEquals(out.rows, 2)
        assertEquals(out.cols, 3)
        assertEquals(out(0, 0), CellValue.Number(1))
        assertEquals(out(0, 1), CellValue.Number(4))
        assertEquals(out(0, 2), CellValue.Error(com.tjclp.xl.cells.CellError.NA))
        assertEquals(out(1, 0), CellValue.Number(12))
        assertEquals(out(1, 1), CellValue.Number(20))
        assertEquals(out(1, 2), CellValue.Error(com.tjclp.xl.cells.CellError.NA))
      case other => fail(s"Expected Array, got $other")
  }

  test("division by zero in array yields an elementwise #DIV/0! (GH-337)") {
    // Pre-GH-337 this was a whole-broadcast Left; Excel carries the error per element.
    val arr = ArrayResult(
      Vector(
        Vector(CellValue.Number(1), CellValue.Number(0), CellValue.Number(3))
      )
    )
    val scalar = ArrayArithmetic.ArrayOperand.Scalar(BigDecimal(10))

    val result = ArrayArithmetic.broadcast(
      scalar,
      ArrayArithmetic.ArrayOperand.Array(arr),
      ArrayArithmetic.div
    )

    result match
      case Right(ArrayArithmetic.ArrayOperand.Array(out)) =>
        assertEquals(out(0, 0), CellValue.Number(10))
        assertEquals(out(0, 1), CellValue.Error(com.tjclp.xl.cells.CellError.Div0))
        assertEquals(out(0, 2), CellValue.Number(BigDecimal(10) / BigDecimal(3)))
      case other => fail(s"Expected Array with elementwise #DIV/0!, got $other")
  }

  // ========== Integration Tests with evaluateArrayFormula ==========

  test("range * scalar via evaluateArrayFormula") {
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Number(1))
      .put(ref"B1", CellValue.Number(2))
      .put(ref"C1", CellValue.Number(3))

    val result = sheet.evaluateArrayFormula("=A1:C1*10", ref"E1")

    assert(result.isRight, s"Expected Right, got $result")
    val (updatedSheet, spillRange) = result.toOption.get

    assertEquals(spillRange.width, 3)
    assertEquals(spillRange.height, 1)
    assertEquals(updatedSheet(ref"E1").value, CellValue.Number(10))
    assertEquals(updatedSheet(ref"F1").value, CellValue.Number(20))
    assertEquals(updatedSheet(ref"G1").value, CellValue.Number(30))
  }

  test("GH-355: postfix percent broadcasts over a range (=A1:C1%)") {
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Number(10))
      .put(ref"B1", CellValue.Number(20))
      .put(ref"C1", CellValue.Number(30))

    val result = sheet.evaluateArrayFormula("=A1:C1%", ref"E1")

    assert(result.isRight, s"Expected Right, got $result")
    val (updatedSheet, spillRange) = result.toOption.get

    assertEquals(spillRange.width, 3)
    assertEquals(spillRange.height, 1)
    assertEquals(updatedSheet(ref"E1").value, CellValue.Number(BigDecimal("0.1")))
    assertEquals(updatedSheet(ref"F1").value, CellValue.Number(BigDecimal("0.2")))
    assertEquals(updatedSheet(ref"G1").value, CellValue.Number(BigDecimal("0.3")))
  }

  test("GH-355: range * percent literal broadcasts (=A1:C1*10%)") {
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Number(10))
      .put(ref"B1", CellValue.Number(20))
      .put(ref"C1", CellValue.Number(30))

    val result = sheet.evaluateArrayFormula("=A1:C1*10%", ref"E1")

    assert(result.isRight, s"Expected Right, got $result")
    val (updatedSheet, _) = result.toOption.get
    assertEquals(updatedSheet(ref"E1").value, CellValue.Number(BigDecimal(1)))
    assertEquals(updatedSheet(ref"F1").value, CellValue.Number(BigDecimal(2)))
    assertEquals(updatedSheet(ref"G1").value, CellValue.Number(BigDecimal(3)))
  }

  test("range * TRANSPOSE(range) via evaluateArrayFormula") {
    // This is the key SpreadsheetBench 52292 pattern!
    // 1x3 row * TRANSPOSE(3x1 col) = 1x3 * 1x3 = 1x3 element-wise
    val sheet = Sheet("Test")
      // Row of rates
      .put(ref"A1", CellValue.Number(10))
      .put(ref"B1", CellValue.Number(20))
      .put(ref"C1", CellValue.Number(30))
      // Column of hours
      .put(ref"A3", CellValue.Number(2))
      .put(ref"A4", CellValue.Number(3))
      .put(ref"A5", CellValue.Number(4))

    // A1:C1 = [10, 20, 30] (1x3 row)
    // TRANSPOSE(A3:A5) = [2, 3, 4] (1x3 row after transpose from 3x1 col)
    // Result = [20, 60, 120] (element-wise)
    val result = sheet.evaluateArrayFormula("=A1:C1*TRANSPOSE(A3:A5)", ref"E1")

    assert(result.isRight, s"Expected Right, got $result")
    val (updatedSheet, spillRange) = result.toOption.get

    assertEquals(spillRange.width, 3)
    assertEquals(spillRange.height, 1)
    assertEquals(updatedSheet(ref"E1").value, CellValue.Number(20)) // 10 * 2
    assertEquals(updatedSheet(ref"F1").value, CellValue.Number(60)) // 20 * 3
    assertEquals(updatedSheet(ref"G1").value, CellValue.Number(120)) // 30 * 4
  }

  test("matrix * transposed row (broadcasting pattern from 52292)") {
    // The SpreadsheetBench 52292 pattern: 6x6 rates * transposed 6x1 hours
    // Simplified to 2x2 for testing
    val sheet = Sheet("Test")
      // 2x2 rates matrix
      .put(ref"A1", CellValue.Number(10))
      .put(ref"B1", CellValue.Number(20))
      .put(ref"A2", CellValue.Number(30))
      .put(ref"B2", CellValue.Number(40))
      // 2x1 hours column
      .put(ref"D1", CellValue.Number(2))
      .put(ref"D2", CellValue.Number(3))

    // A1:B2 = [[10, 20], [30, 40]] (2x2 matrix)
    // TRANSPOSE(D1:D2) = [2, 3] (1x2 row after transpose)
    // Result = 2x2 with row broadcast:
    //   [[10*2, 20*3], [30*2, 40*3]] = [[20, 60], [60, 120]]
    val result = sheet.evaluateArrayFormula("=A1:B2*TRANSPOSE(D1:D2)", ref"F1")

    assert(result.isRight, s"Expected Right, got $result")
    val (updatedSheet, spillRange) = result.toOption.get

    assertEquals(spillRange.width, 2)
    assertEquals(spillRange.height, 2)
    assertEquals(updatedSheet(ref"F1").value, CellValue.Number(20)) // 10 * 2
    assertEquals(updatedSheet(ref"G1").value, CellValue.Number(60)) // 20 * 3
    assertEquals(updatedSheet(ref"F2").value, CellValue.Number(60)) // 30 * 2
    assertEquals(updatedSheet(ref"G2").value, CellValue.Number(120)) // 40 * 3
  }

  test("scalar arithmetic still works (regression test)") {
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Number(10))
      .put(ref"B1", CellValue.Number(5))

    // Simple scalar formula should still work
    val result = sheet.evaluateFormula("=A1+B1*2")
    assert(result.isRight, s"Expected Right, got $result")
    assertEquals(result.toOption.get, CellValue.Number(20)) // 10 + 5*2
  }

  test("scalar division still works (regression test)") {
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Number(100))
      .put(ref"B1", CellValue.Number(4))

    val result = sheet.evaluateFormula("=A1/B1")
    assert(result.isRight, s"Expected Right, got $result")
    assertEquals(result.toOption.get, CellValue.Number(25))
  }

  test("division by zero still returns error (regression test)") {
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Number(100))
      .put(ref"B1", CellValue.Number(0))

    // GH-344: division by zero is Excel's #DIV/0! error VALUE at the boundary (was a loud Left)
    val result = sheet.evaluateFormula("=A1/B1")
    assertEquals(result, Right(CellValue.Error(com.tjclp.xl.cells.CellError.Div0)))
  }

  test("range subtraction") {
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Number(100))
      .put(ref"B1", CellValue.Number(200))
      .put(ref"A2", CellValue.Number(50))
      .put(ref"B2", CellValue.Number(25))

    val result = sheet.evaluateArrayFormula("=A1:B1-A2:B2", ref"D1")

    assert(result.isRight, s"Expected Right, got $result")
    val (updatedSheet, spillRange) = result.toOption.get

    assertEquals(spillRange.width, 2)
    assertEquals(spillRange.height, 1)
    assertEquals(updatedSheet(ref"D1").value, CellValue.Number(50)) // 100 - 50
    assertEquals(updatedSheet(ref"E1").value, CellValue.Number(175)) // 200 - 25
  }

  test("range addition with scalar") {
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Number(1))
      .put(ref"A2", CellValue.Number(2))
      .put(ref"A3", CellValue.Number(3))

    val result = sheet.evaluateArrayFormula("=A1:A3+100", ref"C1")

    assert(result.isRight, s"Expected Right, got $result")
    val (updatedSheet, spillRange) = result.toOption.get

    assertEquals(spillRange.width, 1)
    assertEquals(spillRange.height, 3)
    assertEquals(updatedSheet(ref"C1").value, CellValue.Number(101))
    assertEquals(updatedSheet(ref"C2").value, CellValue.Number(102))
    assertEquals(updatedSheet(ref"C3").value, CellValue.Number(103))
  }

  // ========== Dependency Evaluation Tests ==========

  test("array formula uses cached values from formula cells") {
    // When formula cells have cached values, array evaluation should use them
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Formula("=10*2", Some(CellValue.Number(20))))
      .put(ref"A2", CellValue.Formula("=15*2", Some(CellValue.Number(30))))

    val result = sheet.evaluateArrayFormula("=A1:A2*3", ref"C1")

    assert(result.isRight, s"Expected Right, got $result")
    val (updatedSheet, spillRange) = result.toOption.get

    assertEquals(spillRange.height, 2)
    assertEquals(updatedSheet(ref"C1").value, CellValue.Number(60)) // 20 * 3
    assertEquals(updatedSheet(ref"C2").value, CellValue.Number(90)) // 30 * 3
  }

  test("array formula with formula dependencies (dependency chain)") {
    // B1 depends on A1, array formula depends on B1
    // This tests that formula dependencies are resolved
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Number(5))
      .put(ref"A2", CellValue.Number(10))
      .put(ref"B1", CellValue.Formula("=A1*2", Some(CellValue.Number(10))))
      .put(ref"B2", CellValue.Formula("=A2*2", Some(CellValue.Number(20))))

    val result = sheet.evaluateArrayFormula("=B1:B2+100", ref"D1")

    assert(result.isRight, s"Expected Right, got $result")
    val (updatedSheet, spillRange) = result.toOption.get

    assertEquals(spillRange.height, 2)
    assertEquals(updatedSheet(ref"D1").value, CellValue.Number(110)) // 10 + 100
    assertEquals(updatedSheet(ref"D2").value, CellValue.Number(120)) // 20 + 100
  }

  // ========== Array Mode Distinction Tests ==========

  test("regular evaluateFormula collapses range arithmetic to top-left (GH-302)") {
    // GH-302 follow-up: scalar-mode OPERATOR positions collapse array results to
    // their top-left value (implicit intersection), consistent with scalar argument
    // positions and the standalone-range collapse convention. Previously this was
    // pinned as a TypeMismatch error; spilling still requires evaluateArrayFormula.
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Number(1))
      .put(ref"A2", CellValue.Number(2))
      .put(ref"B1", CellValue.Number(10))
      .put(ref"B2", CellValue.Number(20))

    // top-left of {1*10; 2*20} is 1*10
    assertEquals(sheet.evaluateFormula("=A1:A2*B1:B2"), Right(CellValue.Number(10)))
    // range * scalar collapses the same way
    assertEquals(sheet.evaluateFormula("=A1:A2*10"), Right(CellValue.Number(10)))
  }

  test("evaluateArrayFormula allows range arithmetic") {
    // Array evaluation SHOULD allow array results
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Number(1))
      .put(ref"A2", CellValue.Number(2))
      .put(ref"B1", CellValue.Number(10))
      .put(ref"B2", CellValue.Number(20))

    val result = sheet.evaluateArrayFormula("=A1:A2*B1:B2", ref"D1")

    assert(result.isRight, s"Expected Right, got $result")
    val (updatedSheet, spillRange) = result.toOption.get

    assertEquals(spillRange.height, 2)
    assertEquals(updatedSheet(ref"D1").value, CellValue.Number(10)) // 1 * 10
    assertEquals(updatedSheet(ref"D2").value, CellValue.Number(40)) // 2 * 20
  }

  test("regular evaluateFormula still allows scalar ops on ranges via SUM/etc") {
    // Regular evaluation should still work with aggregate functions on ranges
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Number(1))
      .put(ref"A2", CellValue.Number(2))
      .put(ref"A3", CellValue.Number(3))

    val result = sheet.evaluateFormula("=SUM(A1:A3)*10")

    assert(result.isRight, s"Expected Right, got $result")
    assertEquals(result.toOption.get, CellValue.Number(60)) // (1+2+3) * 10
  }

  // ========== Exponentiation Tests ==========

  test("range ^ scalar via evaluateArrayFormula") {
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Number(2))
      .put(ref"A2", CellValue.Number(3))
      .put(ref"A3", CellValue.Number(4))

    val result = sheet.evaluateArrayFormula("=A1:A3^2", ref"C1")

    assert(result.isRight, s"Expected Right, got $result")
    val (updatedSheet, spillRange) = result.toOption.get
    assertEquals(updatedSheet(ref"C1").value, CellValue.Number(4)) // 2^2
    assertEquals(updatedSheet(ref"C2").value, CellValue.Number(9)) // 3^2
    assertEquals(updatedSheet(ref"C3").value, CellValue.Number(16)) // 4^2
  }

  // ========== GH-333: IF over array conditions (CSE semantics) ==========
  //
  // MIN(IF(cond_array, values, fallback)) is the classic pre-MINIFS idiom. IF must broadcast
  // the condition elementwise (Excel CSE) so aggregators receive the resulting array — never
  // an uncaught exception escaping the total-function boundary.

  test("GH-333: MIN(IF(...)) on an empty sheet evaluates to the fallback") {
    // The exact issue shape: even an empty sheet crashed with an uncaught exception.
    val sheet = Sheet("Test")
    val result = sheet.evaluateArrayFormula("=MIN(IF(A1:A2>0,A1:A2,99))", ref"D1")
    assert(result.isRight, s"Expected Right, got $result")
    val (updatedSheet, _) = result.toOption.get
    assertEquals(updatedSheet(ref"D1").value, CellValue.Number(99))
  }

  test("GH-333: MIN(IF(...)) selects elementwise over data") {
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Number(5))
      .put(ref"A2", CellValue.Number(-3))

    // cond [TRUE, FALSE] -> [5, 99] -> MIN = 5
    val result = sheet.evaluateArrayFormula("=MIN(IF(A1:A2>0,A1:A2,99))", ref"D1")
    assert(result.isRight, s"Expected Right, got $result")
    val (updatedSheet, _) = result.toOption.get
    assertEquals(updatedSheet(ref"D1").value, CellValue.Number(5))
  }

  test("GH-333: MAX(IF(...)) and SUM(IF(...)) aggregate the broadcast array") {
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Number(5))
      .put(ref"A2", CellValue.Number(-3))
      .put(ref"A3", CellValue.Number(7))

    val maxResult = sheet.evaluateArrayFormula("=MAX(IF(A1:A3>0,A1:A3,0))", ref"D1")
    assert(maxResult.isRight, s"Expected Right, got $maxResult")
    assertEquals(maxResult.toOption.get._1(ref"D1").value, CellValue.Number(7))

    val sumResult = sheet.evaluateArrayFormula("=SUM(IF(A1:A3>0,A1:A3,0))", ref"E1")
    assert(sumResult.isRight, s"Expected Right, got $sumResult")
    assertEquals(sumResult.toOption.get._1(ref"E1").value, CellValue.Number(12))
  }

  test("GH-333: MIN(IF(...)) via scalar evaluateFormula also evaluates") {
    // The aggregate evaluates its argument array-aware even under scalar entry.
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Number(5))
      .put(ref"A2", CellValue.Number(-3))

    val result = sheet.evaluateFormula("=MIN(IF(A1:A2>0,A1:A2,99))")
    assert(result.isRight, s"Expected Right, got $result")
    assertEquals(result.toOption.get, CellValue.Number(5))
  }

  test("GH-333: standalone IF over array condition spills") {
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Number(5))
      .put(ref"A2", CellValue.Number(-3))

    val result = sheet.evaluateArrayFormula("=IF(A1:A2>0,A1:A2,99)", ref"C1")
    assert(result.isRight, s"Expected Right, got $result")
    val (updatedSheet, spillRange) = result.toOption.get
    assertEquals(spillRange.height, 2)
    assertEquals(updatedSheet(ref"C1").value, CellValue.Number(5))
    assertEquals(updatedSheet(ref"C2").value, CellValue.Number(99))
  }

  test("GH-333: IF broadcasts scalar branches over the condition array") {
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Number(5))
      .put(ref"A2", CellValue.Number(-3))

    // cond [TRUE, FALSE] -> [1, 0] -> MIN = 0
    val result = sheet.evaluateArrayFormula("=MIN(IF(A1:A2>0,1,0))", ref"D1")
    assert(result.isRight, s"Expected Right, got $result")
    assertEquals(result.toOption.get._1(ref"D1").value, CellValue.Number(0))
  }

  test("GH-333: scalar IF is unchanged (lazy branch selection)") {
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Number(5))
      .put(ref"B1", CellValue.Number(0))

    // The untaken branch would divide by zero; scalar IF must not evaluate it.
    val result = sheet.evaluateFormula("=IF(A1>0,42,A1/B1)")
    assert(result.isRight, s"Expected Right, got $result")
    assertEquals(result.toOption.get, CellValue.Number(42))
  }

  // Japanese-locale shared strings carry <phoneticPr>, which reads as RichText. Ruby is display
  // data: Excel coerces the cell's text exactly as it would a plain string.
  private val phoneticSheet =
    import com.tjclp.xl.richtext.{PhoneticStyle, PhoneticText, RichText}
    val ruby =
      RichText.plain("100").withPhonetics(PhoneticText("", Vector.empty, Some(PhoneticStyle(1))))
    Sheet("Test")
      .put(ref"A1", CellValue.RichText(ruby))
      .put(ref"A2", CellValue.Number(5))

  test("phonetic numeric text coerces in array arithmetic like plain text") {
    val result = phoneticSheet.evaluateArrayFormula("=SUM(A1:A2*2)", ref"D1")
    assert(result.isRight, s"Expected Right, got $result")
    assertEquals(result.toOption.get._1(ref"D1").value, CellValue.Number(210))
  }

  test("phonetic numeric text coerces in scalar and LET-bound arithmetic") {
    assertEquals(phoneticSheet.evaluateFormula("=A1*2"), Right(CellValue.Number(200)))
    assertEquals(phoneticSheet.evaluateFormula("=LET(x,A1,x*2)"), Right(CellValue.Number(200)))
    assertEquals(phoneticSheet.evaluateFormula("=LET(x,A1,x&\"!\")"), Right(CellValue.Text("100!")))
  }
