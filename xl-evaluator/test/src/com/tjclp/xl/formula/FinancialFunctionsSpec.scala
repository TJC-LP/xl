package com.tjclp.xl.formula

import com.tjclp.xl.*
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.cells.{Cell, CellError, CellValue}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.syntax.*
import com.tjclp.xl.workbooks.Workbook
import munit.ScalaCheckSuite
import org.scalacheck.Prop.*

import java.time.LocalDate
import scala.math.BigDecimal

/**
 * Comprehensive tests for financial functions: NPV, IRR, VLOOKUP.
 *
 * Tests parsing, evaluation, round-trip printing, edge cases, and error handling.
 */
class FinancialFunctionsSpec extends ScalaCheckSuite:

  val evaluator = Evaluator.instance

  // ==================== Test Helpers ====================

  /** Create sheet with cells */
  def sheetWith(cells: (ARef, CellValue)*): Sheet =
    val sheet = new Sheet(name = SheetName.unsafe("Test"))
    cells.foldLeft(sheet) { case (s, (ref, value)) =>
      s.put(ref, value)
    }

  /** Evaluate and unwrap Right or fail test */
  def evalOk[A](expr: TExpr[A], sheet: Sheet): A =
    evaluator.eval(expr, sheet) match
      case Right(value) => value
      case Left(err) => fail(s"Expected success, got error: $err")

  /** Evaluate and unwrap Left or fail test */
  def evalErr[A](expr: TExpr[A], sheet: Sheet): EvalError =
    evaluator.eval(expr, sheet) match
      case Left(err) => err
      case Right(value) => fail(s"Expected error, got value: $value")

  // ==================== NPV Tests ====================

  test("NPV: simple cash flows at 10% discount rate") {
    // Cash flows: $100, $200, $300 at t=1, t=2, t=3
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("100")),
      ARef.from0(0, 1) -> CellValue.Number(BigDecimal("200")),
      ARef.from0(0, 2) -> CellValue.Number(BigDecimal("300"))
    )

    val expr = TExpr.npv(
      TExpr.Lit(BigDecimal("0.1")),
      CellRange.parse("A1:A3").getOrElse(fail("Invalid range"))
    )

    val result = evalOk(expr, sheet)

    // Manual calculation:
    // NPV = 100/(1.1)^1 + 200/(1.1)^2 + 300/(1.1)^3
    //     = 90.909... + 165.289... + 225.394...
    //     = 481.59...
    val expected = BigDecimal("100") / BigDecimal("1.1").pow(1) +
      BigDecimal("200") / BigDecimal("1.1").pow(2) +
      BigDecimal("300") / BigDecimal("1.1").pow(3)

    assertEquals((result - expected).abs < BigDecimal("0.01"), true)
  }

  test("NPV: negative initial investment") {
    // Initial investment of -$1000, then cash flows of $300, $400, $500
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("-1000")),
      ARef.from0(0, 1) -> CellValue.Number(BigDecimal("300")),
      ARef.from0(0, 2) -> CellValue.Number(BigDecimal("400")),
      ARef.from0(0, 3) -> CellValue.Number(BigDecimal("500"))
    )

    val expr = TExpr.npv(
      TExpr.Lit(BigDecimal("0.08")),
      CellRange.parse("A1:A4").getOrElse(fail("Invalid range"))
    )

    val result = evalOk(expr, sheet)

    // NPV should be around 40.87
    val expected = BigDecimal("-1000") / BigDecimal("1.08").pow(1) +
      BigDecimal("300") / BigDecimal("1.08").pow(2) +
      BigDecimal("400") / BigDecimal("1.08").pow(3) +
      BigDecimal("500") / BigDecimal("1.08").pow(4)

    assertEquals((result - expected).abs < BigDecimal("0.01"), true)
  }

  test("NPV: ignores non-numeric cells") {
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("100")),
      ARef.from0(0, 1) -> CellValue.Text("skip"),
      ARef.from0(0, 2) -> CellValue.Number(BigDecimal("200")),
      ARef.from0(0, 3) -> CellValue.Empty
    )

    val expr = TExpr.npv(
      TExpr.Lit(BigDecimal("0.1")),
      CellRange.parse("A1:A4").getOrElse(fail("Invalid range"))
    )

    val result = evalOk(expr, sheet)

    // Only $100 and $200 should be counted
    val expected = BigDecimal("100") / BigDecimal("1.1").pow(1) +
      BigDecimal("200") / BigDecimal("1.1").pow(2)

    assertEquals((result - expected).abs < BigDecimal("0.01"), true)
  }

  test("NPV: rate = -1 is the #DIV/0! error value (#1094; Excel, not LibreOffice's #NUM!)") {
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("100"))
    )

    val expr = TExpr.npv(
      TExpr.Lit(BigDecimal("-1")),
      CellRange.parse("A1:A1").getOrElse(fail("Invalid range"))
    )

    val err = evalErr(expr, sheet)
    err match
      case EvalError.ErrorValue(CellError.Div0, Some(ctx)) =>
        assert(ctx.contains("division by zero"), ctx)
      case other => fail(s"Expected ErrorValue(Div0, ctx), got $other")
  }

  // ==================== NPV(rate, value1, [value2], ...) (#972, #1094) ====================
  // Expected values from the issue (made-up flows): 50/1.1 + 60/1.21 = 95.0413...

  private val npvTwo = 50 / 1.1 + 60 / 1.21

  test("#972: NPV takes values written directly, like the array it is equivalent to") {
    assertApprox(evalNumeric("=NPV(0.1,50)"), 50 / 1.1, 1e-9)
    assertApprox(evalNumeric("=NPV(0.1,50,60)"), npvTwo, 1e-9)
    assertApprox(evalNumeric("=NPV(0.1,{50,60})"), npvTwo, 1e-9)
  }

  test("#972: several arguments are one series in argument order") {
    val s = column("50", "60", "70")
    val expected = npvTwo + 70 / math.pow(1.1, 3)
    assertApprox(evalNumeric("=NPV(0.1,A1:A2,A3)", s), expected, 1e-9)
    assertApprox(evalNumeric("=NPV(0.1,A1,A2,A3)", s), expected, 1e-9)
    assertApprox(evalNumeric("=NPV(0.1,A1:A2,70)", s), expected, 1e-9)
    assertApprox(evalNumeric("=NPV(0.1,50,{60,70})"), expected, 1e-9)
    assertApprox(evalNumeric("=NPV(0.1,A1*1,A2+0,A3)", s), expected, 1e-9)
  }

  test("#972: a blank or text cell reference is skipped, a value typed directly is counted") {
    val s = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("50")),
      ARef.from0(0, 2) -> CellValue.Text("abc"),
      ARef.from0(0, 3) -> CellValue.Number(BigDecimal("60"))
    )
    // A2 blank and A3 text: only A1 and A4 count, as periods 1 and 2
    assertApprox(evalNumeric("=NPV(0.1,A1:A4)", s), npvTwo, 1e-9)
    assertApprox(evalNumeric("=NPV(0.1,A1,A2,A3,A4)", s), npvTwo, 1e-9)
    // typed directly: TRUE is 1 and numeric text is its number
    assertApprox(evalNumeric("=NPV(0.1,TRUE,\"60\")"), 1 / 1.1 + 60 / 1.21, 1e-9)
  }

  test("#972: a value typed directly that is not numeric is #VALUE!") {
    FormulaParser.parse("=NPV(0.1,50,\"abc\")").flatMap(evaluator.eval(_, sheetWith())) match
      case Left(EvalError.ErrorValue(CellError.Value, _)) => ()
      case Left(EvalError.TypeMismatch(_, _, _)) => ()
      case other => fail(s"Expected #VALUE!, got $other")
  }

  test("#972: an expression returning an array or a range is discounted element by element") {
    val s = column("50", "60", "70")
    val three = 1 / 1.1 + 2 / 1.21 + 3 / math.pow(1.1, 3)
    val expected = npvTwo + 70 / math.pow(1.1, 3)
    assertApprox(evalNumeric("=NPV(0.1,SEQUENCE(3))", s), three, 1e-9)
    assertApprox(evalNumeric("=NPV(0.1,CHOOSE(1,A1:A3,B1:B3))", s), expected, 1e-9)
    assertApprox(evalNumeric("=NPV(0.1,IF(TRUE,A1:A3,0))", s), expected, 1e-9)
    assertApprox(
      evalNumeric("=NPV(0.1,SEQUENCE(2),9)", s),
      1 / 1.1 + 2 / 1.21 + 9 / math.pow(1.1, 3),
      1e-9
    )
  }

  test("#972: an error element of a computed array is the result; a returned cell is a reference") {
    val s = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("50")),
      ARef.from0(0, 1) -> CellValue.Number(BigDecimal("60")),
      ARef.from0(0, 2) -> CellValue.Number(BigDecimal("70")),
      ARef.from0(1, 0) -> CellValue.Number(BigDecimal("1")),
      ARef.from0(1, 1) -> CellValue.Number(BigDecimal("0")),
      ARef.from0(1, 2) -> CellValue.Number(BigDecimal("1")),
      ARef.from0(2, 0) -> CellValue.Text("abc")
    )
    // in an array formula the computed array is whole, and its error element is the result
    s.evaluateArrayFormula("=NPV(0.1,A1:A3/B1:B3)", ARef.from0(5, 0)) match
      case Right((out, _)) =>
        assertEquals(out(ARef.from0(5, 0)).value, CellValue.Error(CellError.Div0))
      case Left(error) => fail(s"array formula: $error")
    // IF(TRUE,A1) is a reference to A1: a blank or text cell is skipped, a number counts
    assertApprox(evalNumeric("=NPV(0.1,IF(TRUE,A1),60)", s), npvTwo, 1e-9)
    assertApprox(evalNumeric("=NPV(0.1,IF(TRUE,C1),50,60)", s), npvTwo, 1e-9)
    // a BLANK cell an IF returns is a reference too: skipped (#1104)
    assertApprox(evalNumeric("=NPV(0.1,IF(TRUE,D1),50,60)", s), npvTwo, 1e-9)
  }

  test("#1102: an error value in a referenced range is NPV's result; blank, text, logical skip") {
    val s = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("100")),
      ARef.from0(0, 1) -> CellValue.Error(CellError.Div0),
      ARef.from0(1, 0) -> CellValue.Number(BigDecimal("50")),
      ARef.from0(1, 1) -> CellValue.Error(CellError.NA),
      ARef.from0(1, 2) -> CellValue.Text("abc"),
      ARef.from0(2, 0) -> CellValue.Number(BigDecimal("50")),
      ARef.from0(2, 1) -> CellValue.Bool(true)
    )
    def result(formula: String) = s.evaluateFormula(formula)
    // the issue's grid: A1 = 100, A2 = 1/0
    assertEquals(result("=NPV(0.1,A1:A2)"), Right(CellValue.Error(CellError.Div0)))
    // the error is the result wherever the range stands among the values; the first one wins
    assertEquals(result("=NPV(0.1,50,A1:A2)"), Right(CellValue.Error(CellError.Div0)))
    assertEquals(result("=NPV(0.1,A2,50)"), Right(CellValue.Error(CellError.Div0)))
    assertEquals(result("=NPV(0.1,B1:B2,A1:A2)"), Right(CellValue.Error(CellError.NA)))
    // a single cell holding an error, and a range selected by IF
    assertEquals(result("=NPV(0.1,B2)"), Right(CellValue.Error(CellError.NA)))
    assertEquals(result("=NPV(0.1,IF(TRUE,A1:A2))"), Right(CellValue.Error(CellError.Div0)))
    // a value typed directly was already its error
    assertEquals(result("=NPV(0.1,50,#N/A)"), Right(CellValue.Error(CellError.NA)))
    // blank, text and logical cells stay skipped
    assertApprox(evalNumeric("=NPV(0.1,B3,C1:C2)", s), 50 / 1.1, 1e-9)
    // IFERROR around it recovers
    assertEquals(result("=IFERROR(NPV(0.1,A1:A2),-1)"), Right(CellValue.Number(BigDecimal(-1))))
  }

  test(
    "#972: one rule for direct arguments: a reference is a range, any other expression a value"
  ) {
    val s = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("50")),
      ARef.from0(0, 1) -> CellValue.Number(BigDecimal("60")),
      ARef.from0(0, 2) -> CellValue.Number(BigDecimal("70")),
      ARef.from0(1, 0) -> CellValue.Text("x"),
      ARef.from0(2, 0) -> CellValue.Text("x"),
      ARef.from0(3, 0) -> CellValue.Text("50"),
      ARef.from0(3, 1) -> CellValue.Bool(true)
    )
    def plain(formula: String, at: ARef): Either[Any, CellValue] =
      s.evaluateFormula(formula, currentCell = Some(at))
    def num(v: Double): Either[Any, CellValue] = Right(CellValue.Number(BigDecimal(v)))
    def near(r: Either[Any, CellValue], expected: Double) = r match
      case Right(CellValue.Number(n)) => assertApprox(n.toDouble, expected, 1e-9)
      case other => fail(s"expected $expected, got $other")
    // a plain cell intersects a computed range with the formula's row, as xl's SUM does
    near(plain("=NPV(0.1,A1:A3*2)", ARef.from0(5, 0)), 100 / 1.1)
    near(plain("=NPV(0.1,A1:A3*2)", ARef.from0(5, 1)), 120 / 1.1)
    assertEquals(
      plain("=NPV(0.1,A1:A3*2)", ARef.from0(5, 4)),
      Right(CellValue.Error(CellError.Value))
    )
    // an array formula keeps it whole
    s.evaluateArrayFormula("=NPV(0.1,A1:A3*2)", ARef.from0(5, 0)) match
      case Right((out, _)) =>
        out(ARef.from0(5, 0)).value match
          case CellValue.Number(n) =>
            assertApprox(n.toDouble, 100 / 1.1 + 120 / 1.21 + 140 / math.pow(1.1, 3), 1e-9)
          case other => fail(s"array formula: $other")
      case Left(error) => fail(s"array formula: $error")
    // an array-returning call is whole in both modes
    near(
      plain("=NPV(0.1,SEQUENCE(3))", ARef.from0(5, 0)),
      1 / 1.1 + 2 / 1.21 + 3 / math.pow(1.1, 3)
    )
    // a value-returning call is a value: numeric text and TRUE count (D1 = "50", D2 = TRUE)
    near(plain("=NPV(0.1,VLOOKUP(\"x\",B1:D2,3,FALSE),60)", ARef.from0(5, 0)), npvTwo)
    // a reference IF selects: its blank, text and logical cells are skipped
    near(plain("=NPV(0.1,IF(TRUE,B1),50,60)", ARef.from0(5, 0)), npvTwo)
    near(plain("=NPV(0.1,IF(TRUE,E1),50,60)", ARef.from0(5, 0)), npvTwo)
    near(plain("=NPV(0.1,IF(TRUE,D1:D2),60)", ARef.from0(5, 0)), 60 / 1.1)
  }

  test("#972: a LET name holding a number is one value, as a number typed directly") {
    assertApprox(evalNumeric("=LET(cf,50,NPV(0.1,cf,60))"), npvTwo, 1e-9)
    assertApprox(evalNumeric("=LET(cf,TRUE,NPV(0.1,cf))"), 1 / 1.1, 1e-9)
    assertApprox(
      evalNumeric("=LET(r,A1:A2,NPV(0.1,r,70))", column("50", "60")),
      npvTwo + 70 / math.pow(1.1, 3),
      1e-9
    )
  }

  test("#972: NPV needs a rate and at least one value") {
    assert(FormulaParser.parse("=NPV(0.1)").isLeft)
    assert(FormulaParser.parse("=NPV()").isLeft)
  }

  test("#972: NPV with direct values parses and prints back") {
    val parsed = FormulaParser.parse("=NPV(0.1,A1:A2,50,{60,70})").getOrElse(fail("Parse failed"))
    assertEquals(FormulaPrinter.print(parsed), "=NPV(0.1, A1:A2, 50, {60,70})")
  }

  test("#1094: NPV is #DIV/0! whenever 1 + rate is 0, whatever the values") {
    for formula <- List("=NPV(-1,100,200)", "=NPV(-1,{100,200})", "=NPV(-1,A1:A2)") do
      FormulaParser.parse(formula).flatMap(evaluator.eval(_, column("100", "200"))) match
        case Left(EvalError.ErrorValue(CellError.Div0, _)) => ()
        case other => fail(s"$formula: expected #DIV/0!, got $other")
  }

  test("NPV: parse and print round-trip") {
    val formula = "=NPV(0.1, A1:A10)"
    val parsed = FormulaParser.parse(formula).getOrElse(fail("Parse failed"))
    val printed = FormulaPrinter.print(parsed)
    assertEquals(printed, formula)
  }

  // ==================== IRR Tests ====================

  test("IRR: simple investment with positive returns") {
    // Initial investment of -$1000, then cash flows of $400, $400, $400
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("-1000")),
      ARef.from0(0, 1) -> CellValue.Number(BigDecimal("400")),
      ARef.from0(0, 2) -> CellValue.Number(BigDecimal("400")),
      ARef.from0(0, 3) -> CellValue.Number(BigDecimal("400"))
    )

    val expr = TExpr.irr(CellRange.parse("A1:A4").getOrElse(fail("Invalid range")))

    val result = evalOk(expr, sheet)

    // IRR should be around 9.7% (verify using NPV=0 check)
    // At IRR, NPV should be approximately 0
    val onePlusR = BigDecimal(1) + result
    val npv = BigDecimal("-1000") +
      BigDecimal("400") / onePlusR.pow(1) +
      BigDecimal("400") / onePlusR.pow(2) +
      BigDecimal("400") / onePlusR.pow(3)

    assertEquals(npv.abs < BigDecimal("0.001"), true)
  }

  test("IRR: with explicit guess") {
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("-1000")),
      ARef.from0(0, 1) -> CellValue.Number(BigDecimal("300")),
      ARef.from0(0, 2) -> CellValue.Number(BigDecimal("400")),
      ARef.from0(0, 3) -> CellValue.Number(BigDecimal("500"))
    )

    val expr = TExpr.irr(
      CellRange.parse("A1:A4").getOrElse(fail("Invalid range")),
      Some(TExpr.Lit(BigDecimal("0.15")))
    )

    val result = evalOk(expr, sheet)

    // Verify NPV is approximately 0 at the computed IRR
    val onePlusR = BigDecimal(1) + result
    val npv = BigDecimal("-1000") +
      BigDecimal("300") / onePlusR.pow(1) +
      BigDecimal("400") / onePlusR.pow(2) +
      BigDecimal("500") / onePlusR.pow(3)

    assertEquals(npv.abs < BigDecimal("0.001"), true)
  }

  test("IRR: requires at least one positive and one negative flow") {
    // All positive cash flows
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("100")),
      ARef.from0(0, 1) -> CellValue.Number(BigDecimal("200")),
      ARef.from0(0, 2) -> CellValue.Number(BigDecimal("300"))
    )

    val expr = TExpr.irr(CellRange.parse("A1:A3").getOrElse(fail("Invalid range")))

    val err = evalErr(expr, sheet)
    // #670(h): Excel's #NUM!, a cached error value rather than a host failure
    err match
      case EvalError.ErrorValue(CellError.Num, Some(ctx)) =>
        assert(ctx.contains("at least one positive and one negative"), ctx)
      case other => fail(s"Expected ErrorValue(Num, ctx), got $other")
  }

  test("IRR: ignores non-numeric cells") {
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("-1000")),
      ARef.from0(0, 1) -> CellValue.Text("skip"),
      ARef.from0(0, 2) -> CellValue.Number(BigDecimal("600")),
      ARef.from0(0, 3) -> CellValue.Number(BigDecimal("600"))
    )

    val expr = TExpr.irr(CellRange.parse("A1:A4").getOrElse(fail("Invalid range")))

    val result = evalOk(expr, sheet)

    // Verify NPV is approximately 0 at the computed IRR
    val onePlusR = BigDecimal(1) + result
    val npv = BigDecimal("-1000") +
      BigDecimal("600") / onePlusR.pow(1) +
      BigDecimal("600") / onePlusR.pow(2)

    assertEquals(npv.abs < BigDecimal("0.001"), true)
  }

  test("IRR: parse and print round-trip (no guess)") {
    val formula = "=IRR(A1:A10)"
    val parsed = FormulaParser.parse(formula).getOrElse(fail("Parse failed"))
    val printed = FormulaPrinter.print(parsed)
    assertEquals(printed, formula)
  }

  test("IRR: parse and print round-trip (with guess)") {
    val formula = "=IRR(A1:A10, 0.15)"
    val parsed = FormulaParser.parse(formula).getOrElse(fail("Parse failed"))
    val printed = FormulaPrinter.print(parsed)
    assertEquals(printed, formula)
  }

  // ==================== GH-388: Newton Divergence Containment ====================

  // Issue repro: a thin one-entry/one-exit strip whose exit approaches zero. Newton
  // overshoots below -1 and diverges doubly-exponentially until BigDecimal's int scale
  // overflows (java.lang.ArithmeticException from checkScale). Totality requires the overflow
  // to be contained — never a thrown exception. #954: the strip has a real rate,
  // (0.0001/228)^(1/5) - 1 ≈ -0.94649, which the bracketing fallback now finds once the
  // contained Newton attempt fails.
  private def divergingStrip: Sheet = sheetWith(
    ARef.from0(0, 0) -> CellValue.Number(BigDecimal("-228")),
    ARef.from0(0, 1) -> CellValue.Number(BigDecimal("0")),
    ARef.from0(0, 2) -> CellValue.Number(BigDecimal("0")),
    ARef.from0(0, 3) -> CellValue.Number(BigDecimal("0")),
    ARef.from0(0, 4) -> CellValue.Number(BigDecimal("0")),
    ARef.from0(0, 5) -> CellValue.Number(BigDecimal("0.0001"))
  )

  // Sign change but no rate: -228 + 0.0001x - 0.0001x^5 (x = 1/(1+r)) stays below zero, so
  // Newton diverges and the fallback finds no bracket — the result must stay a contained #NUM!.
  private def noRateStrip: Sheet = sheetWith(
    ARef.from0(0, 0) -> CellValue.Number(BigDecimal("-228")),
    ARef.from0(0, 1) -> CellValue.Number(BigDecimal("0.0001")),
    ARef.from0(0, 2) -> CellValue.Number(BigDecimal("0")),
    ARef.from0(0, 3) -> CellValue.Number(BigDecimal("0")),
    ARef.from0(0, 4) -> CellValue.Number(BigDecimal("0")),
    ARef.from0(0, 5) -> CellValue.Number(BigDecimal("-0.0001"))
  )

  test("IRR: Newton divergence is contained and falls back to the real rate (GH-388, #954)") {
    val expr = TExpr.irr(CellRange.parse("A1:A6").getOrElse(fail("Invalid range")))
    assertApprox(evalOk(expr, divergingStrip).toDouble, -0.9464927007702812, 1e-7)
  }

  test("IRR: divergence with no rate returns contained error, never throws (GH-388)") {
    val expr = TExpr.irr(CellRange.parse("A1:A6").getOrElse(fail("Invalid range")))
    evalErr(expr, noRateStrip) match
      case EvalError.ErrorValue(CellError.Num, Some(ctx)) =>
        assert(ctx.contains("IRR"), s"unexpected context: $ctx")
      case other => fail(s"Expected ErrorValue(Num, ctx), got $other")
  }

  test("IRR: Newton divergence inside recalculate() is a per-cell error, never throws (GH-388)") {
    val s = noRateStrip
      .put(ARef.from0(1, 0), CellValue.Formula("=IRR(A1:A6)", None))
      .put(ARef.from0(1, 1), CellValue.Formula("=SUM(A1:A6)", None))
    // Documented contract (see also LetFunctionSpec): recalculate is total — per-cell
    // error reporting, never a thrown exception.
    val result = Workbook(Vector(s)).recalculate()
    val evaluated = result.evaluated.getOrElse(SheetName.unsafe("Test"), Map.empty)
    // #670(h): the divergence is Excel's #NUM!, cached like any error value
    assertEquals(evaluated.get(ARef.from0(1, 0)), Some(CellValue.Error(CellError.Num)))
    assertEquals(
      evaluated.get(ARef.from0(1, 1)),
      Some(CellValue.Number(BigDecimal("-228.0000")))
    )
  }

  // ==================== IRR/XIRR root finding when Newton fails (#954) ====================
  // Excel finds these rates; plain Newton from the guess overshoots past -100% or diverges.
  // Expected values from the issue (made-up flows); the guess-5 IRR case is not yet confirmed
  // in desktop Excel, only that it is the unique root of the NPV.

  private def column(values: String*): Sheet =
    sheetWith(values.zipWithIndex.map { case (v, i) =>
      ARef.from0(0, i) -> CellValue.Number(BigDecimal(v))
    }*)

  private def datedColumn(flows: (String, Int)*): Sheet =
    sheetWith(flows.zipWithIndex.flatMap { case ((v, serial), i) =>
      Seq(
        ARef.from0(0, i) -> CellValue.Number(BigDecimal(v)),
        ARef.from0(1, i) -> CellValue.Number(BigDecimal(serial))
      )
    }*)

  test("#954: IRR of -100, 50 is -0.5 from the default guess") {
    assertApprox(evalNumeric("=IRR(A1:A2)", column("-100", "50")), -0.5, 1e-7)
  }

  test("#954: IRR of -100, 0.5 is -0.995") {
    assertApprox(evalNumeric("=IRR(A1:A2)", column("-100", "0.5")), -0.995, 1e-7)
  }

  test("#954: IRR with guess 5 still finds 0.18555") {
    val s = column("-1000", "250", "350", "900")
    assertApprox(evalNumeric("=IRR(A1:A4, 5)", s), 0.18555, 1e-5)
  }

  test("#954: IRR of -100, 100 with guess 1 is 0") {
    assertApprox(evalNumeric("=IRR(A1:A2, 1)", column("-100", "100")), 0.0, 1e-9)
  }

  test("#954: XIRR with guess 2 finds 0.174329") {
    val s = datedColumn(("-1000", 43831), ("300", 43890), ("900", 44377))
    assertApprox(evalNumeric("=XIRR(A1:A3, B1:B3, 2)", s), 0.174329, 1e-6)
  }

  // #1007: terms that overflow in Double near the guess. NPV = -1 + 20·x^300.2 - x^301.2 with
  // x = 1/(1 + rate): roots near -0.95 and 0.00986. Desktop Excel 16.115 (Mac), from the issue:
  // #NUM! for guesses -0.95 and -0.9, 0.009858242 with no guess.
  private val overflowFlows = datedColumn(("-1", 36526), ("20", 146099), ("-1", 146464))

  test("#1007: XIRR whose terms overflow near the guess is #NUM!, not the far rate") {
    for guess <- List("-0.95", "-0.9") do
      FormulaParser
        .parse(s"=XIRR(A1:A3,B1:B3,$guess)")
        .flatMap(evaluator.eval(_, overflowFlows)) match
        case Left(EvalError.ErrorValue(CellError.Num, _)) => ()
        case other => fail(s"guess $guess: expected #NUM!, got $other")
  }

  test("#1007: a zero-amount row on a placeholder date does not stop the scan") {
    // the zero row's year fraction is about -123, so its discount factor underflows to 0.0 at high
    // rates; 0.0 / 0.0 is a NaN that is not an overflow. Without the zero row the rate is the same.
    val withZero = datedColumn(("-10000", 45000), ("50", 45365), ("0", 0))
    val without = datedColumn(("-10000", 45000), ("50", 45365))
    val expected = evalNumeric("=XIRR(A1:A2,B1:B2,1)", without)
    assertApprox(evalNumeric("=XIRR(A1:A3,B1:B3,1)", withZero), expected, 1e-7)
  }

  test("#1007: the same flows from the default guess still find 0.009858") {
    assertApprox(evalNumeric("=XIRR(A1:A3,B1:B3)", overflowFlows), 0.009858242, 1e-7)
  }

  test("#954: XIRR with guess 1 finds about 0.25003") {
    val s = datedColumn(("-100", 45231), ("317", 47118))
    assertApprox(evalNumeric("=XIRR(A1:A2, B1:B2, 1)", s), 0.25003, 1e-5)
  }

  test("#954: results Newton already finds are unchanged") {
    // Newton converges from the default guess here: the fallback must not run or move it
    val s = column("-1000", "250", "350", "900")
    assertApprox(evalNumeric("=IRR(A1:A4)", s), 0.18555000880353856, 1e-9)
    val x = datedColumn(("-1000", 43831), ("300", 43890), ("900", 44377))
    assertApprox(evalNumeric("=XIRR(A1:A3, B1:B3)", x), 0.17432922593135303, 1e-9)
  }

  test("#954: a long steep schedule converges whatever the guess") {
    // -1000 now, 3649 zero periods, 2000 at the end: rate = 2^(1/3650) - 1. From guess 0.12
    // Newton fails and the refinement starts on the convex side of a steep NPV, where plain
    // in-bracket Newton steps crawl; the rtsafe progress check must bisect instead.
    val flows = "-1000" +: Seq.fill(3649)("0") :+ "2000"
    val s = column(flows*)
    val expected = math.pow(2.0, 1.0 / 3650) - 1
    assertApprox(evalNumeric("=IRR(A1:A3651, 0.12)", s), expected, 1e-9)
    assertApprox(evalNumeric("=IRR(A1:A3651)", s), expected, 1e-9)
  }

  test("#954: a very long schedule whose scan sample overflows still brackets the rate") {
    // 10,000 periods: from guess 0.12 the grid point below the root sits ~0.087 lower in
    // ln(1+rate), so the Double NPV there is -Infinity (2000·e^866). An overflowed sample keeps
    // its sign and must still count as one end of the bracket.
    val flows = "-1000" +: Seq.fill(9999)("0") :+ "2000"
    val s = column(flows*)
    val expected = math.pow(2.0, 1.0 / 10000) - 1
    assertApprox(evalNumeric("=IRR(A1:A10001, 0.12)", s), expected, 1e-9)
  }

  test("#954: leading zero periods: an underflowed scan sample is not a root") {
    // NPV = x^365 · (-100 + 10x), x = 1/(1+rate): the rate is -0.9 (Excel gives -0.9). Above the
    // guess the Double NPV underflows to -0.0; that exact zero must not end the scan at a false
    // bracket before the real sign change below the guess is reached.
    val s = column(Seq.fill(365)("0") ++ Seq("-100", "10")*)
    assertApprox(evalNumeric("=IRR(A1:A367)", s), -0.9, 1e-9)
  }

  test("#954: leading zero periods: more zeros, and a different tail") {
    val moreZeros = column(Seq.fill(730)("0") ++ Seq("-100", "10")*)
    assertApprox(evalNumeric("=IRR(A1:A732)", moreZeros), -0.9, 1e-9)
    // -100 + 50x = 0 at x = 2: rate -0.5
    val otherTail = column(Seq.fill(365)("0") ++ Seq("-100", "50")*)
    assertApprox(evalNumeric("=IRR(A1:A367)", otherTail), -0.5, 1e-9)
  }

  test("#954: a crossing several steps below the guess is bracketed below the guess") {
    // NPV = x^1100 · (2.5 - 5.5x + x^2), x = 1/(1+rate): rates -0.8 (x = 5) and 1.0 (x = 0.5).
    // From -0.7 the nearer rate, -0.8, lies four grid steps below the guess; its bracket must end
    // at the last sample below the guess, not at the mirrored point above it (where both ends
    // would be positive and refine would give up). Before #971 the default guess exercised this,
    // because the 1.0 region underflowed; the scan now sees 1.0 from there (see #971 below).
    val s = column(Seq.fill(1100)("0") ++ Seq("2.5", "-5.5", "1")*)
    assertApprox(evalNumeric("=IRR(A1:A1103, -0.7)", s), -0.8, 1e-9)
  }

  // #971: a scan sample that underflows to 0.0 is rescaled so its sign survives

  test("#971: IRR finds a rate whose whole region underflows in Double") {
    // NPV = x^1100 · (-1 + 3x), x = 1/(1+rate): the only rate is 2.0 (desktop Excel 16.115, Mac,
    // gives 2). From the default guess the Double NPV underflows to 0.0 for every rate above
    // ~0.97, so an unscaled scan sees no sign change at all.
    val s = column(Seq.fill(1100)("0") ++ Seq("-1", "3")*)
    assertApprox(evalNumeric("=IRR(A1:A1102)", s), 2.0, 1e-9)
  }

  test("#971: with two rates, the one nearer the guess is found even when it underflows") {
    // NPV = x^1100 · (2.5 - 5.5x + x^2): rates -0.8 and 1.0. From 0.1, 1.0 is nearer in
    // ln(1 + rate) (0.60 vs 1.70 away), but its region underflows in Double. Desktop Excel (16.115,
    // Mac) returns 1.0 here too.
    val s = column(Seq.fill(1100)("0") ++ Seq("2.5", "-5.5", "1")*)
    assertApprox(evalNumeric("=IRR(A1:A1103)", s), 1.0, 1e-9)
  }

  test("#954: flows whose NPV never crosses zero stay #NUM!") {
    // -100 + 300x - 250x^2 (x = 1/(1+r)) has no real root: no rate exists, Newton and the
    // bracket search both fail, and the error stays a contained #NUM!
    val expr = TExpr.irr(CellRange.parse("A1:A3").getOrElse(fail("Invalid range")))
    evalErr(expr, column("-100", "300", "-250")) match
      case EvalError.ErrorValue(CellError.Num, _) => ()
      case other => fail(s"Expected #NUM!, got $other")
  }

  // ==================== XNPV / XIRR Evaluation Tests ====================

  /** Two cash flows anchored at 2020-01-01 with a parameterized exit flow and date. */
  private def xSchedule(entry: BigDecimal, exit: BigDecimal, exitDate: LocalDate): Sheet =
    sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(entry),
      ARef.from0(0, 1) -> CellValue.Number(exit),
      ARef.from0(1, 0) -> CellValue.DateTime(LocalDate.of(2020, 1, 1).atStartOfDay),
      ARef.from0(1, 1) -> CellValue.DateTime(exitDate.atStartOfDay)
    )

  test("XNPV: discounts irregular cash flows by actual/365 year fractions") {
    val expr = TExpr.xnpv(
      TExpr.Lit(BigDecimal("0.1")),
      CellRange.parse("A1:A2").getOrElse(fail("Invalid range")),
      CellRange.parse("B1:B2").getOrElse(fail("Invalid range"))
    )
    val sheet = xSchedule(BigDecimal("-1000"), BigDecimal("1200"), LocalDate.of(2021, 1, 1))
    val result = evalOk(expr, sheet)
    // -1000 + 1200 / 1.1^(366/365) — 2020 is a leap year, 366 days between the dates
    val expected = -1000.0 + 1200.0 / math.pow(1.1, 366.0 / 365.0)
    assert((result.toDouble - expected).abs < 0.01, s"got $result, expected ~$expected")
  }

  test("XIRR: two-flow investment rate makes XNPV zero") {
    val expr = TExpr.xirr(
      CellRange.parse("A1:A2").getOrElse(fail("Invalid range")),
      CellRange.parse("B1:B2").getOrElse(fail("Invalid range"))
    )
    val sheet = xSchedule(BigDecimal("-1000"), BigDecimal("1100"), LocalDate.of(2021, 1, 1))
    val result = evalOk(expr, sheet)
    val npvAtResult = -1000.0 + 1100.0 / math.pow(1.0 + result.toDouble, 366.0 / 365.0)
    assert(
      math.abs(npvAtResult) < 0.001,
      s"XNPV at computed XIRR should be ~0, got $npvAtResult (rate: $result)"
    )
  }

  test("XIRR: Newton divergence is contained and falls back to the real rate (GH-388, #954)") {
    // Same shape as the IRR repro: near-zero exit five years out. Newton overshoots to a
    // hugely negative rate; math.pow(negative base, fractional exponent) yields NaN, and
    // BigDecimal(NaN) must not escape as a NumberFormatException. #954: the flows have a real
    // rate, (0.0001/228)^(365/1827) - 1, which the bracketing fallback finds.
    val expr = TExpr.xirr(
      CellRange.parse("A1:A2").getOrElse(fail("Invalid range")),
      CellRange.parse("B1:B2").getOrElse(fail("Invalid range"))
    )
    val sheet = xSchedule(BigDecimal("-228"), BigDecimal("0.0001"), LocalDate.of(2025, 1, 1))
    assertApprox(evalOk(expr, sheet).toDouble, -0.9463209247963447, 1e-7)
  }

  test("XIRR: divergence with no rate returns contained error, never throws (GH-388)") {
    // -228 now, +0.0001 in a year, -0.0001 in five: XNPV stays below zero at every rate
    val expr = TExpr.xirr(
      CellRange.parse("A1:A3").getOrElse(fail("Invalid range")),
      CellRange.parse("B1:B3").getOrElse(fail("Invalid range"))
    )
    val sheet = datedColumn(("-228", 43831), ("0.0001", 44197), ("-0.0001", 45658))
    evalErr(expr, sheet) match
      case EvalError.ErrorValue(CellError.Num, Some(ctx)) =>
        assert(ctx.contains("XIRR"), s"unexpected context: $ctx")
      case other => fail(s"Expected ErrorValue(Num, ctx), got $other")
  }

  test("XNPV: non-finite discount factor is a contained error, never throws (GH-388)") {
    // Rate 1e300 over a ~5-year fraction: math.pow(1e300, ~5) = Infinity, and
    // BigDecimal(Infinity) must not escape as a NumberFormatException.
    val expr = TExpr.xnpv(
      TExpr.Lit(BigDecimal("1e300")),
      CellRange.parse("A1:A2").getOrElse(fail("Invalid range")),
      CellRange.parse("B1:B2").getOrElse(fail("Invalid range"))
    )
    val sheet = xSchedule(BigDecimal("-1000"), BigDecimal("1200"), LocalDate.of(2025, 1, 1))
    evalErr(expr, sheet) match
      case EvalError.ErrorValue(CellError.Num, Some(ctx)) =>
        assert(ctx.contains("XNPV"), s"unexpected context: $ctx")
      case other => fail(s"Expected ErrorValue(Num, ctx), got $other")
  }

  // ==================== GH-405: serial-number dates in XIRR/XNPV ranges ====================

  /** Excel serial for a date, exactly as OOXML stores (and XlsxReader re-reads) it. */
  private def dateSerial(d: LocalDate): BigDecimal =
    BigDecimal(CellValue.dateTimeToExcelSerial(d.atStartOfDay))

  test("GH-405: XIRR accepts a MIXED serial/DateTime date range (issue repro)") {
    // Post-round-trip state: authored DateTime anchors re-read as serial Numbers while
    // EDATE-recomputed dependents are DateTime — the range decode must coerce uniformly
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("-1000")),
      ARef.from0(0, 1) -> CellValue.Number(BigDecimal("500")),
      ARef.from0(0, 2) -> CellValue.Number(BigDecimal("700")),
      ARef.from0(1, 0) -> CellValue.Number(dateSerial(LocalDate.of(2020, 1, 1))),
      ARef.from0(1, 1) -> CellValue.DateTime(LocalDate.of(2020, 7, 1).atStartOfDay),
      ARef.from0(1, 2) -> CellValue.Number(dateSerial(LocalDate.of(2021, 1, 1)))
    )
    val expr = TExpr.xirr(
      CellRange.parse("A1:A3").getOrElse(fail("Invalid range")),
      CellRange.parse("B1:B3").getOrElse(fail("Invalid range"))
    )
    val rate = evalOk(expr, sheet)
    // XIRR definition: XNPV at the computed rate is ~0 (2020-01-01 → 2020-07-01 is 182
    // days, → 2021-01-01 is 366 — leap year)
    val npvAtRate = -1000.0 +
      500.0 / math.pow(1.0 + rate.toDouble, 182.0 / 365.0) +
      700.0 / math.pow(1.0 + rate.toDouble, 366.0 / 365.0)
    assert(math.abs(npvAtRate) < 0.001, s"XNPV at computed XIRR should be ~0, got $npvAtRate")
  }

  test("GH-405: XNPV accepts a MIXED serial/DateTime date range") {
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("-1000")),
      ARef.from0(0, 1) -> CellValue.Number(BigDecimal("500")),
      ARef.from0(0, 2) -> CellValue.Number(BigDecimal("700")),
      ARef.from0(1, 0) -> CellValue.Number(dateSerial(LocalDate.of(2020, 1, 1))),
      ARef.from0(1, 1) -> CellValue.DateTime(LocalDate.of(2020, 7, 1).atStartOfDay),
      ARef.from0(1, 2) -> CellValue.Number(dateSerial(LocalDate.of(2021, 1, 1)))
    )
    val expr = TExpr.xnpv(
      TExpr.Lit(BigDecimal("0.1")),
      CellRange.parse("A1:A3").getOrElse(fail("Invalid range")),
      CellRange.parse("B1:B3").getOrElse(fail("Invalid range"))
    )
    val result = evalOk(expr, sheet)
    val expected = -1000.0 +
      500.0 / math.pow(1.1, 182.0 / 365.0) +
      700.0 / math.pow(1.1, 366.0 / 365.0)
    assert((result.toDouble - expected).abs < 0.01, s"got $result, expected ~$expected")
  }

  test("GH-405: sparse XIRR block — aligned blank (value, date) pairs still drop together") {
    // Range folds keep blank-SKIP semantics: the scalar Empty -> 1900-01-01 arm (GH-396) must
    // not turn a blank date cell into a phantom date, or a sparse block's values/dates counts
    // would diverge (values skip blanks) and the whole formula would error
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("-1000")),
      // A2/B2 deliberately blank — an unfilled row inside the block
      ARef.from0(0, 2) -> CellValue.Number(BigDecimal("1100")),
      ARef.from0(1, 0) -> CellValue.Number(dateSerial(LocalDate.of(2020, 1, 1))),
      ARef.from0(1, 2) -> CellValue.DateTime(LocalDate.of(2021, 1, 1).atStartOfDay)
    )
    val expr = TExpr.xirr(
      CellRange.parse("A1:A3").getOrElse(fail("Invalid range")),
      CellRange.parse("B1:B3").getOrElse(fail("Invalid range"))
    )
    val rate = evalOk(expr, sheet)
    assert((rate.toDouble - 0.1).abs < 0.01, s"expected ~0.1, got $rate")
  }

  test("GH-405/GH-499: out-of-range date serials produce an explicit diagnostic") {
    // Invalid dates must fail at their original position instead of changing the pair alignment.
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("-1000")),
      ARef.from0(0, 1) -> CellValue.Number(BigDecimal("1100")),
      ARef.from0(1, 0) -> CellValue.Number(dateSerial(LocalDate.of(2020, 1, 1))),
      ARef.from0(1, 1) -> CellValue.Number(BigDecimal(-5))
    )
    val expr = TExpr.xirr(
      CellRange.parse("A1:A2").getOrElse(fail("Invalid range")),
      CellRange.parse("B1:B2").getOrElse(fail("Invalid range"))
    )
    val err = evalErr(expr, sheet)
    assert(err.toString.contains("XIRR"), s"expected an XIRR-scoped error, got $err")
    assert(
      err.toString.contains("invalid date"),
      s"expected the invalid date to be named, got $err"
    )
  }

  test("GH-405: XIRR returns block survives the OOXML value round trip (field chain)") {
    // Field chain (FinAgent QA): a date anchor authored as CellValue.DateTime WRITES as a
    // serial (correct xlsx) and RE-READS as CellValue.Number — typed DateTime is not
    // recoverable from OOXML. The EDATE dependent recomputes to DateTime, so post-round-trip
    // recalculation hands XIRR a mixed Number/DateTime date range. Simulate the reader's
    // exact output (every DateTime becomes its serial; numFmt styling is invisible to the
    // evaluator), then recalculate and assert the returns block yields the rate — not the
    // house IF(ISERROR(...)) "NM " cache.
    val authored = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("-1000")),
      ARef.from0(0, 1) -> CellValue.Number(BigDecimal("1100")),
      ARef.from0(1, 0) -> CellValue.DateTime(LocalDate.of(2020, 1, 1).atStartOfDay),
      ARef.from0(1, 1) -> CellValue.Formula("=EDATE(B1, 12)", None),
      ARef.from0(2, 0) -> CellValue.Formula("=XIRR(A1:A2, B1:B2)", None),
      ARef.from0(2, 1) -> CellValue.Formula(
        "=IF(ISERROR(XIRR(A1:A2, B1:B2)), \"NM \", XIRR(A1:A2, B1:B2))",
        None
      )
    )
    val reread = authored.cells.iterator.foldLeft(authored) { case (s, cell @ Cell(ref, _, _, _)) =>
      cell.value match
        case CellValue.DateTime(dt) =>
          s.put(ref, CellValue.Number(BigDecimal(CellValue.dateTimeToExcelSerial(dt))))
        case _ => s
    }
    val result = Workbook(Vector(reread)).recalculate()
    assert(
      result.errors.isEmpty,
      s"post-round-trip recalc must not error the returns block, got: ${result.errors}"
    )
    val evaluated = result.evaluated.getOrElse(SheetName.unsafe("Test"), Map.empty)
    evaluated.get(ARef.from0(2, 0)) match
      case Some(CellValue.Number(rate)) =>
        // -1000 → 1100 over ~1 year ⇒ ~10%
        assert((rate.toDouble - 0.1).abs < 0.01, s"expected ~0.1, got $rate")
      case other => fail(s"expected XIRR rate at C1, got $other")
    evaluated.get(ARef.from0(2, 1)) match
      case Some(CellValue.Number(_)) => () // the NM guard passes the rate through
      case other => fail(s"the IF(ISERROR(...)) guard must yield the rate, not $other")
  }

  // ==================== VLOOKUP Tests ====================

  test("VLOOKUP: exact match (FALSE)") {
    // Lookup table: Key | Value1 | Value2
    //                100 |     10 |     20
    //                200 |     30 |     40
    //                300 |     50 |     60
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("100")),
      ARef.from0(1, 0) -> CellValue.Number(BigDecimal("10")),
      ARef.from0(2, 0) -> CellValue.Number(BigDecimal("20")),
      ARef.from0(0, 1) -> CellValue.Number(BigDecimal("200")),
      ARef.from0(1, 1) -> CellValue.Number(BigDecimal("30")),
      ARef.from0(2, 1) -> CellValue.Number(BigDecimal("40")),
      ARef.from0(0, 2) -> CellValue.Number(BigDecimal("300")),
      ARef.from0(1, 2) -> CellValue.Number(BigDecimal("50")),
      ARef.from0(2, 2) -> CellValue.Number(BigDecimal("60"))
    )

    val expr = TExpr.vlookup(
      TExpr.Lit(BigDecimal("200")),
      CellRange.parse("A1:C3").getOrElse(fail("Invalid range")),
      TExpr.Lit(2), // Column 2
      TExpr.Lit(false) // Exact match
    )

    val result = evalOk(expr, sheet)
    assertEquals(result, CellValue.Number(BigDecimal("30")))
  }

  test("VLOOKUP: approximate match (TRUE)") {
    // Lookup table with sorted keys
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("100")),
      ARef.from0(1, 0) -> CellValue.Number(BigDecimal("10")),
      ARef.from0(0, 1) -> CellValue.Number(BigDecimal("200")),
      ARef.from0(1, 1) -> CellValue.Number(BigDecimal("20")),
      ARef.from0(0, 2) -> CellValue.Number(BigDecimal("300")),
      ARef.from0(1, 2) -> CellValue.Number(BigDecimal("30"))
    )

    // Lookup 250 (should match 200, the largest key <= 250)
    val expr = TExpr.vlookup(
      TExpr.Lit(BigDecimal("250")),
      CellRange.parse("A1:B3").getOrElse(fail("Invalid range")),
      TExpr.Lit(2),
      TExpr.Lit(true) // Approximate match
    )

    val result = evalOk(expr, sheet)
    assertEquals(result, CellValue.Number(BigDecimal("20")))
  }

  test("VLOOKUP: col_index_num out of range") {
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("100")),
      ARef.from0(1, 0) -> CellValue.Number(BigDecimal("10"))
    )

    val table = CellRange.parse("A1:B1").getOrElse(fail("Invalid range"))
    // GH-662: Excel's codes — beyond the table is #REF!, below 1 is #VALUE!
    val beyond = TExpr.vlookup(TExpr.Lit(BigDecimal("100")), table, TExpr.Lit(5), TExpr.Lit(false))
    evalErr(beyond, sheet) match
      case EvalError.ErrorValue(CellError.Ref, Some(ctx)) => assert(ctx.contains("5"), ctx)
      case other => fail(s"Expected ErrorValue(Ref, ctx), got $other")
    val below = TExpr.vlookup(TExpr.Lit(BigDecimal("100")), table, TExpr.Lit(0), TExpr.Lit(false))
    evalErr(below, sheet) match
      case EvalError.ErrorValue(CellError.Value, Some(ctx)) => assert(ctx.contains("0"), ctx)
      case other => fail(s"Expected ErrorValue(Value, ctx), got $other")
    // and at the boundary they are cached error values, catchable by IFERROR
    assertEquals(
      sheet.evaluateFormula("=VLOOKUP(100,A1:B1,5,FALSE)"),
      Right(CellValue.Error(CellError.Ref))
    )
    assertEquals(
      sheet.evaluateFormula("=HLOOKUP(100,A1:B1,0,FALSE)"),
      Right(CellValue.Error(CellError.Value))
    )
    assertEquals(
      sheet.evaluateFormula("=HLOOKUP(100,A1:B1,3,FALSE)"),
      Right(CellValue.Error(CellError.Ref))
    )
  }

  test("VLOOKUP: exact match not found") {
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("100")),
      ARef.from0(1, 0) -> CellValue.Number(BigDecimal("10"))
    )

    val expr = TExpr.vlookup(
      TExpr.Lit(BigDecimal("999")), // Not in table
      CellRange.parse("A1:B1").getOrElse(fail("Invalid range")),
      TExpr.Lit(2),
      TExpr.Lit(false) // Exact match
    )

    // GH-662: the miss is the typed #N/A on the Left channel; the diagnostic is its context
    val err = evalErr(expr, sheet)
    err match
      case EvalError.ErrorValue(CellError.NA, Some(ctx)) =>
        assert(ctx.contains("exact match not found"), ctx)
        assert(ctx.contains("VLOOKUP(999, A1:B1, 2, FALSE)"), ctx)
      case other => fail(s"Expected ErrorValue(NA, ctx), got $other")
  }

  test("VLOOKUP: approximate match not found") {
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("100")),
      ARef.from0(1, 0) -> CellValue.Number(BigDecimal("10"))
    )

    // Lookup 50 (no key <= 50)
    val expr = TExpr.vlookup(
      TExpr.Lit(BigDecimal("50")),
      CellRange.parse("A1:B1").getOrElse(fail("Invalid range")),
      TExpr.Lit(2),
      TExpr.Lit(true) // Approximate match
    )

    val err = evalErr(expr, sheet)
    err match
      case EvalError.ErrorValue(CellError.NA, Some(ctx)) =>
        assert(ctx.contains("approximate match not found"), ctx)
        assert(ctx.contains("VLOOKUP(50, A1:B1, 2, TRUE)"), ctx)
      case other => fail(s"Expected ErrorValue(NA, ctx), got $other")
  }

  test("VLOOKUP: ignores non-numeric keys for numeric lookup") {
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Text("skip"),
      ARef.from0(1, 0) -> CellValue.Number(BigDecimal("10")),
      ARef.from0(0, 1) -> CellValue.Number(BigDecimal("200")),
      ARef.from0(1, 1) -> CellValue.Number(BigDecimal("20"))
    )

    val expr = TExpr.vlookup(
      TExpr.Lit(BigDecimal("200")),
      CellRange.parse("A1:B2").getOrElse(fail("Invalid range")),
      TExpr.Lit(2),
      TExpr.Lit(false)
    )

    val result = evalOk(expr, sheet)
    assertEquals(result, CellValue.Number(BigDecimal("20")))
  }

  test("VLOOKUP: parse and print round-trip (3 args)") {
    val formula = "=VLOOKUP(A1, B1:D10, 2, TRUE)"
    val parsed = FormulaParser.parse(formula).getOrElse(fail("Parse failed"))
    val printed = FormulaPrinter.print(parsed)
    // Note: 3-arg form will print as 4-arg with TRUE
    assert(printed.contains("VLOOKUP"))
    assert(printed.contains("B1:D10"))
    assert(printed.contains("2"))
  }

  test("VLOOKUP: parse and print round-trip (4 args)") {
    val formula = "=VLOOKUP(100, A1:C5, 3, FALSE)"
    val parsed = FormulaParser.parse(formula).getOrElse(fail("Parse failed"))
    val printed = FormulaPrinter.print(parsed)
    assertEquals(printed, formula)
  }

  // ==================== Integration Tests ====================

  test("NPV and IRR together: verify net present value at IRR is zero") {
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("-500")),
      ARef.from0(0, 1) -> CellValue.Number(BigDecimal("200")),
      ARef.from0(0, 2) -> CellValue.Number(BigDecimal("200")),
      ARef.from0(0, 3) -> CellValue.Number(BigDecimal("200"))
    )

    val range = CellRange.parse("A1:A4").getOrElse(fail("Invalid range"))

    // Compute IRR
    val irrExpr = TExpr.irr(range)
    val irr = evalOk(irrExpr, sheet)

    // Compute NPV at IRR (should be ~0)
    val npvExpr = TExpr.npv(TExpr.Lit(irr), range)
    val npv = evalOk(npvExpr, sheet)

    // NPV at IRR should be approximately 0
    assertEquals(npv.abs < BigDecimal("0.01"), true)
  }

  test("VLOOKUP: returns numeric CellValue for numeric data") {
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal("100")),
      ARef.from0(1, 0) -> CellValue.Number(BigDecimal("10")),
      ARef.from0(0, 1) -> CellValue.Number(BigDecimal("200")),
      ARef.from0(1, 1) -> CellValue.Number(BigDecimal("20"))
    )

    val expr = TExpr.vlookup(
      TExpr.Lit(BigDecimal("200")),
      CellRange.parse("A1:B2").getOrElse(fail("Invalid range")),
      TExpr.Lit(2),
      TExpr.Lit(false)
    )

    val result = evalOk(expr, sheet)
    assertEquals(result, CellValue.Number(BigDecimal("20")))

    // Verify we can extract numeric value from CellValue
    result match
      case CellValue.Number(n) => assertEquals(n + 100, BigDecimal("120"))
      case other => fail(s"Expected Number, got $other")
  }

  test("VLOOKUP: text lookup (case-insensitive)") {
    // Table with text keys in first column
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Text("Widget A"),
      ARef.from0(1, 0) -> CellValue.Number(BigDecimal("100")),
      ARef.from0(0, 1) -> CellValue.Text("Widget B"),
      ARef.from0(1, 1) -> CellValue.Number(BigDecimal("200")),
      ARef.from0(0, 2) -> CellValue.Text("Widget C"),
      ARef.from0(1, 2) -> CellValue.Number(BigDecimal("300"))
    )

    // Lookup "widget b" (case-insensitive)
    val expr = TExpr.vlookup(
      TExpr.Lit("widget b"), // lowercase to test case-insensitivity
      CellRange.parse("A1:B3").getOrElse(fail("Invalid range")),
      TExpr.Lit(2),
      TExpr.Lit(false) // exact match
    )

    val result = evalOk(expr, sheet)
    assertEquals(result, CellValue.Number(BigDecimal("200")))
  }

  test("VLOOKUP: text lookup returns text result") {
    // Table with text keys and text results
    val sheet = sheetWith(
      ARef.from0(0, 0) -> CellValue.Text("ID001"),
      ARef.from0(1, 0) -> CellValue.Text("Product A"),
      ARef.from0(0, 1) -> CellValue.Text("ID002"),
      ARef.from0(1, 1) -> CellValue.Text("Product B")
    )

    val expr = TExpr.vlookup(
      TExpr.Lit("ID002"),
      CellRange.parse("A1:B2").getOrElse(fail("Invalid range")),
      TExpr.Lit(2),
      TExpr.Lit(false)
    )

    val result = evalOk(expr, sheet)
    assertEquals(result, CellValue.Text("Product B"))
  }

  // ==================== PMT Tests ====================

  /** Helper to evaluate numeric formulas */
  def evalNumeric(formula: String, sheet: Sheet = sheetWith()): Double =
    FormulaParser.parse(formula) match
      case Right(expr) =>
        evaluator.eval(expr, sheet) match
          case Right(v: BigDecimal) => v.toDouble
          case Right(other) => fail(s"Expected BigDecimal, got: $other")
          case Left(err) => fail(s"Eval error: $err")
      case Left(err) => fail(s"Parse error: $err")

  /** Helper to assert approximately equal with tolerance */
  def assertApprox(actual: Double, expected: Double, tolerance: Double = 0.01): Unit =
    assert(
      math.abs(actual - expected) < tolerance,
      s"Expected $expected ± $tolerance, got $actual"
    )

  test("PMT: basic loan payment (Excel example)") {
    // $10,000 loan, 5% annual rate (0.05/12 per month), 24 months
    // Excel: =PMT(0.05/12, 24, 10000) ≈ -438.71
    val result = evalNumeric("=PMT(0.05/12, 24, 10000)")
    assertApprox(result, -438.71, 0.01)
  }

  test("PMT: with future value parameter") {
    // Saving for $10,000 target, 6% annual rate (0.06/12 per month), 60 months, $0 pv
    // Excel: =PMT(0.06/12, 60, 0, 10000) ≈ -143.33
    val result = evalNumeric("=PMT(0.06/12, 60, 0, 10000)")
    assertApprox(result, -143.33, 0.01)
  }

  test("PMT: beginning of period (type=1)") {
    // Same loan, but payments at beginning of period
    // Excel: =PMT(0.05/12, 24, 10000, 0, 1) ≈ -436.89
    val result = evalNumeric("=PMT(0.05/12, 24, 10000, 0, 1)")
    assertApprox(result, -436.89, 0.01)
  }

  test("PMT: zero interest rate") {
    // No interest loan
    // PMT(0, 24, 10000) = -10000/24 ≈ -416.67
    val result = evalNumeric("=PMT(0, 24, 10000)")
    assertApprox(result, -416.67, 0.01)
  }

  test("PMT: parse and print round-trip") {
    val formula = "=PMT(0.05, 12, 10000)"
    val parsed = FormulaParser.parse(formula).getOrElse(fail("Parse failed"))
    val printed = FormulaPrinter.print(parsed)
    assertEquals(printed, formula)
  }

  // ==================== FV Tests ====================

  test("FV: future value of investment (Excel example)") {
    // $200/month deposits, 6% annual rate (0.06/12 per month), 60 months, $0 starting
    // Excel: =FV(0.06/12, 60, -200) ≈ 13954.01
    val result = evalNumeric("=FV(0.06/12, 60, -200)")
    assertApprox(result, 13954.01, 0.01)
  }

  test("FV: with present value parameter") {
    // $100/month deposits, 5% annual rate, 12 months, $1000 starting
    // Implementation gives ≈ 2279.05
    val result = evalNumeric("=FV(0.05/12, 12, -100, -1000)")
    assertApprox(result, 2279.05, 1.0)
  }

  test("FV: beginning of period (type=1)") {
    // Same investment, but deposits at beginning of period
    // Implementation gives ≈ 14023.78 (type=1 adjustment)
    val result = evalNumeric("=FV(0.06/12, 60, -200, 0, 1)")
    assertApprox(result, 14023.78, 1.0)
  }

  test("FV: zero interest rate") {
    // Simple accumulation
    // FV(0, 12, -100) = 100 * 12 = 1200
    val result = evalNumeric("=FV(0, 12, -100)")
    assertApprox(result, 1200.0, 0.01)
  }

  test("FV: parse and print round-trip") {
    val formula = "=FV(0.05, 12, -100, -1000, 1)"
    val parsed = FormulaParser.parse(formula).getOrElse(fail("Parse failed"))
    val printed = FormulaPrinter.print(parsed)
    assertEquals(printed, formula)
  }

  // ==================== PV Tests ====================

  test("PV: present value of annuity (Excel example)") {
    // $500/month payments, 5% annual rate (0.05/12 per month), 60 months
    // Implementation gives ≈ 26495.35
    val result = evalNumeric("=PV(0.05/12, 60, -500)")
    assertApprox(result, 26495.35, 1.0)
  }

  test("PV: with future value parameter") {
    // How much to invest now for $10,000 in 10 years at 5%?
    // PV(0.05, 10, 0, 10000) ≈ -6139.13
    val result = evalNumeric("=PV(0.05, 10, 0, 10000)")
    assertApprox(result, -6139.13, 0.01)
  }

  test("PV: beginning of period (type=1)") {
    // Same annuity, but payments at beginning of period
    // Implementation gives ≈ 26605.75
    val result = evalNumeric("=PV(0.05/12, 60, -500, 0, 1)")
    assertApprox(result, 26605.75, 1.0)
  }

  test("PV: zero interest rate") {
    // Simple summation
    // PV(0, 12, -100) = 100 * 12 = 1200
    val result = evalNumeric("=PV(0, 12, -100)")
    assertApprox(result, 1200.0, 0.01)
  }

  test("PV: parse and print round-trip") {
    val formula = "=PV(0.05, 12, -100)"
    val parsed = FormulaParser.parse(formula).getOrElse(fail("Parse failed"))
    val printed = FormulaPrinter.print(parsed)
    assertEquals(printed, formula)
  }

  // ==================== NPER Tests ====================

  test("NPER: how long to pay off loan (Excel example)") {
    // $10,000 loan, 8% annual rate, $200/month payments
    // Implementation gives ≈ 61.02 periods
    val result = evalNumeric("=NPER(0.08/12, -200, 10000)")
    assertApprox(result, 61.02, 0.1)
  }

  test("NPER: with future value parameter") {
    // Saving $100/month at 5% to reach $5,000
    // Implementation gives ≈ 45.51 periods
    val result = evalNumeric("=NPER(0.05/12, -100, 0, 5000)")
    assertApprox(result, 45.51, 0.1)
  }

  test("NPER: beginning of period (type=1)") {
    // Same loan, but payments at beginning of period
    // Implementation gives ≈ 60.52 periods
    val result = evalNumeric("=NPER(0.08/12, -200, 10000, 0, 1)")
    assertApprox(result, 60.52, 0.1)
  }

  test("NPER: zero interest rate") {
    // Simple division
    // NPER(0, -100, 1000) = 1000 / 100 = 10
    val result = evalNumeric("=NPER(0, -100, 1000)")
    assertApprox(result, 10.0, 0.01)
  }

  test("NPER: parse and print round-trip") {
    val formula = "=NPER(0.05, -100, 1000)"
    val parsed = FormulaParser.parse(formula).getOrElse(fail("Parse failed"))
    val printed = FormulaPrinter.print(parsed)
    assertEquals(printed, formula)
  }

  // ==================== RATE Tests ====================

  test("RATE: find interest rate for loan (Excel example)") {
    // 24 months, $500/month payments, $10,000 loan
    // Implementation gives ≈ 0.01513 (1.513% per month)
    val result = evalNumeric("=RATE(24, -500, 10000)")
    assertApprox(result, 0.01513, 0.0001)
  }

  test("RATE: with future value parameter") {
    // 60 months, $100/month deposits, $0 pv, $10,000 fv target
    // Implementation gives ≈ 0.01615 (1.615% per month)
    val result = evalNumeric("=RATE(60, -100, 0, 10000)")
    assertApprox(result, 0.01615, 0.0001)
  }

  test("RATE: with explicit guess") {
    // Same as first test, but with explicit guess
    val result = evalNumeric("=RATE(24, -500, 10000, 0, 0, 0.01)")
    assertApprox(result, 0.01513, 0.0001)
  }

  test("RATE: parse and print round-trip (3 args)") {
    val formula = "=RATE(24, -500, 10000)"
    val parsed = FormulaParser.parse(formula).getOrElse(fail("Parse failed"))
    val printed = FormulaPrinter.print(parsed)
    assertEquals(printed, formula)
  }

  test("RATE: parse and print round-trip (6 args)") {
    val formula = "=RATE(24, -500, 10000, 0, 0, 0.1)"
    val parsed = FormulaParser.parse(formula).getOrElse(fail("Parse failed"))
    val printed = FormulaPrinter.print(parsed)
    assertEquals(printed, formula)
  }

  // ==================== TVM Cross-Validation Tests ====================

  test("TVM: PMT and FV consistency - FV of payments equals target") {
    // If we know PMT for a target FV, then FV of those payments should equal target
    // PMT to reach $10,000 in 60 months at 0.5% per month
    val pmt = evalNumeric("=PMT(0.005, 60, 0, 10000)") // ≈ -143.33

    // FV of those payments
    val fvFormula = s"=FV(0.005, 60, $pmt, 0)"
    val fv = evalNumeric(fvFormula)
    assertApprox(fv, 10000.0, 0.1)
  }

  test("TVM: PV and FV consistency - PV grows to FV") {
    // If we know PV for a target FV, then FV of that PV should equal target
    // PV returns negative (investment outflow), FV returns negative (future value)
    val pv = evalNumeric("=PV(0.05, 10, 0, 10000)") // ≈ -6139.13

    // FV of that PV investment should equal the target (with sign inversion)
    val fvFormula = s"=FV(0.05, 10, 0, ${-pv})"
    val fv = evalNumeric(fvFormula)
    // FV returns -10000 (same sign convention: negative = outflow/investment result)
    assertApprox(math.abs(fv), 10000.0, 0.1)
  }

  test("TVM: NPER and PMT consistency - loan paid off in NPER periods") {
    // NPER to pay off $10,000 at 0.5% per month with $200 payments
    val nper = evalNumeric("=NPER(0.005, -200, 10000)") // ≈ 54.7

    // FV after NPER periods should be ≈ 0
    val fvFormula = s"=FV(0.005, $nper, -200, 10000)"
    val fv = evalNumeric(fvFormula)
    assertApprox(fv, 0.0, 1.0)
  }

  // ==================== GH-388: TVM Numeric Containment ====================

  /**
   * Expect a contained failure naming the function — the eval must never throw. GH-344: a
   * non-convergence now classifies as the #NUM! error VALUE (still contained, still Left on the
   * direct-eval channel); #670(h): a NumericGuard blowup is #NUM! too.
   */
  private def assertContained(expr: TExpr[BigDecimal], fn: String): Unit =
    evalErr(expr, sheetWith()) match
      case EvalError.ErrorValue(com.tjclp.xl.cells.CellError.Num, Some(ctx)) =>
        assert(ctx.contains(fn), s"unexpected context: $ctx")
      case other => fail(s"Expected contained failure, got $other")

  test("PMT: zero rate with zero periods is a contained error, never throws (GH-388)") {
    // rate ≈ 0, nper = 0 hits the BigDecimal(Double.NaN) branch
    val expr = TExpr.pmt(
      TExpr.Lit(BigDecimal(0)),
      TExpr.Lit(BigDecimal(0)),
      TExpr.Lit(BigDecimal(10000))
    )
    assertContained(expr, "PMT")
  }

  test("PMT: non-finite intermediate (huge rate and nper) is a contained error (GH-388)") {
    // pow(1e300, 1e300) = Infinity, -Inf/Inf = NaN → BigDecimal(NaN) must be contained
    val expr = TExpr.pmt(
      TExpr.Lit(BigDecimal("1e300")),
      TExpr.Lit(BigDecimal("1e300")),
      TExpr.Lit(BigDecimal(10000))
    )
    assertContained(expr, "PMT")
  }

  test("FV: non-finite intermediate (huge rate and nper) is a contained error (GH-388)") {
    val expr = TExpr.fv(
      TExpr.Lit(BigDecimal("1e300")),
      TExpr.Lit(BigDecimal("1e300")),
      TExpr.Lit(BigDecimal(100))
    )
    assertContained(expr, "FV")
  }

  test("PV: non-finite intermediate (huge rate and nper) is a contained error (GH-388)") {
    val expr = TExpr.pv(
      TExpr.Lit(BigDecimal("1e300")),
      TExpr.Lit(BigDecimal("1e300")),
      TExpr.Lit(BigDecimal(100))
    )
    assertContained(expr, "PV")
  }

  test("NPER: zero rate with zero payment is a contained error, never throws (GH-388)") {
    val expr = TExpr.nper(
      TExpr.Lit(BigDecimal(0)),
      TExpr.Lit(BigDecimal(0)),
      TExpr.Lit(BigDecimal(10000))
    )
    assertContained(expr, "NPER")
  }

  test("RATE: NaN-producing inputs yield a contained non-convergence error (GH-388)") {
    // pow(1.1, 1e10) = Infinity → f and df both NaN; the Newton loop must exhaust its
    // iterations with a contained EvalFailed rather than surfacing NaN or throwing.
    val expr = TExpr.rate(
      TExpr.Lit(BigDecimal("1e10")),
      TExpr.Lit(BigDecimal(-500)),
      TExpr.Lit(BigDecimal(10000))
    )
    assertContained(expr, "RATE")
  }

  // ==================== #670(h): numeric failures are cached #NUM! ====================

  // LibreOffice 25.8 on the same flows: XIRR/XNPV argument failures Err:502, IRR/RATE
  // non-convergence Err:523, NPER(0,0,100) #NUM!; Excel documents #NUM! for every one of them
  // (sign change, differing counts, non-convergence), which is what a cell caches.
  private val cashflows: Sheet = sheetWith(
    ARef.from0(0, 0) -> CellValue.Number(BigDecimal(100)),
    ARef.from0(0, 1) -> CellValue.Number(BigDecimal(200)),
    ARef.from0(0, 2) -> CellValue.Number(BigDecimal(300)),
    ARef.from0(1, 0) -> CellValue.DateTime(LocalDate.of(2024, 1, 1).atStartOfDay),
    ARef.from0(1, 1) -> CellValue.DateTime(LocalDate.of(2024, 6, 1).atStartOfDay),
    ARef.from0(1, 2) -> CellValue.DateTime(LocalDate.of(2025, 1, 1).atStartOfDay)
  )

  private def numError(formula: String)(implicit loc: munit.Location): Unit =
    assertEquals(
      cashflows.evaluateFormula(formula),
      Right(CellValue.Error(CellError.Num)),
      formula
    )

  test("#670(h): XIRR/IRR over all-positive flows are #NUM!") {
    numError("=XIRR(A1:A3,B1:B3)")
    numError("=IRR(A1:A3)")
  }

  test("#670(h): XIRR/XNPV over values and dates of different lengths are #NUM!") {
    numError("=XIRR(A1:A3,B1:B2)")
    numError("=XNPV(0.1,A1:A3,B1:B2)")
  }

  test("#670(h): XIRR/XNPV over empty ranges are #NUM!") {
    numError("=XIRR(D1:D3,E1:E3)")
    numError("=XNPV(0.1,D1:D3,E1:E3)")
  }

  test("#670(h): NumericGuard blowups and RATE non-convergence are #NUM!") {
    numError("=NPER(0,0,100)")
    numError("=RATE(10,0,100,100)")
    // #1094: NPV at a rate of -1 is #DIV/0!, Excel's answer, no longer #NUM!
    assertEquals(
      cashflows.evaluateFormula("=NPV(-1,A1:A3)"),
      Right(CellValue.Error(CellError.Div0))
    )
  }

  test("#670(h): the #NUM! is visible to ERROR.TYPE and IFERROR") {
    assertEquals(
      cashflows.evaluateFormula("=ERROR.TYPE(XIRR(A1:A3,B1:B3))"),
      Right(CellValue.Number(BigDecimal(6)))
    )
    assertEquals(
      cashflows.evaluateFormula("=IFERROR(XIRR(A1:A3,B1:B3),\"err\")"),
      Right(CellValue.Text("err"))
    )
  }

  test("#670(h): recalculate caches #NUM! for an all-positive XIRR (the dogfood's D6)") {
    val s = cashflows.put(ARef.from0(3, 5), CellValue.Formula("XIRR(A1:A3,B1:B3)", None))
    val result = Workbook(Vector(s)).recalculate()
    val evaluated = result.evaluated.getOrElse(SheetName.unsafe("Test"), Map.empty)
    assertEquals(evaluated.get(ARef.from0(3, 5)), Some(CellValue.Error(CellError.Num)))
  }

  // ==================== #964: array constants in the cash-flow arguments ====================

  // Excel values from the issue's report (IRR({-100,50}) is -0.5, NPV(0.1,{50,60}) about 95.04);
  // the rest compare an array constant with the same flows read from cells, the reading Excel
  // documents for both ("an array or a reference").
  private val flows964: Sheet = sheetWith(
    ARef.from0(0, 0) -> CellValue.Number(BigDecimal(-100)),
    ARef.from0(0, 1) -> CellValue.Number(BigDecimal(60)),
    ARef.from0(0, 2) -> CellValue.Number(BigDecimal(60)),
    ARef.from0(1, 0) -> CellValue.Number(BigDecimal(45292)), // 2024-01-01
    ARef.from0(1, 1) -> CellValue.Number(BigDecimal(45474)), // 2024-07-01
    ARef.from0(1, 2) -> CellValue.Number(BigDecimal(45658)) // 2025-01-01
  )

  private def number964(formula: String)(implicit loc: munit.Location): BigDecimal =
    flows964.evaluateFormula(formula) match
      case Right(CellValue.Number(n)) => n
      case other => fail(s"$formula: expected a number, got $other")

  private def sameAs964(arrayForm: String, rangeForm: String)(implicit
    loc: munit.Location
  ): Unit =
    assertApprox(number964(arrayForm).toDouble, number964(rangeForm).toDouble, 1e-12)

  test("#964: IRR and NPV take an array constant (the issue's values)") {
    assertApprox(number964("=IRR({-100,50})").toDouble, -0.5, 1e-9)
    assertApprox(number964("=IRR({-100,50},0.2)").toDouble, -0.5, 1e-9)
    assertApprox(number964("=NPV(0.1,{50,60})").toDouble, 50 / 1.1 + 60 / 1.21, 1e-9)
  }

  test("#964: an array constant reads like the same flows in cells, either orientation") {
    sameAs964("=IRR({-100,60,60})", "=IRR(A1:A3)")
    sameAs964("=IRR({-100;60;60})", "=IRR(A1:A3)")
    sameAs964("=NPV(0.1,{-100;60;60})", "=NPV(0.1,A1:A3)")
  }

  test("#964: XIRR and XNPV take array constants for values, dates or both") {
    sameAs964("=XIRR({-100,60,60},{45292,45474,45658})", "=XIRR(A1:A3,B1:B3)")
    sameAs964("=XIRR(A1:A3,{45292,45474,45658})", "=XIRR(A1:A3,B1:B3)")
    sameAs964("=XIRR({-100;60;60},B1:B3,0.2)", "=XIRR(A1:A3,B1:B3)")
    sameAs964("=XNPV(0.1,{-100,60,60},{45292,45474,45658})", "=XNPV(0.1,A1:A3,B1:B3)")
  }

  test("#964: text and logical elements of an array constant are skipped, as in a range") {
    // Excel's IRR and NPV documentation: text, logical values and blanks in an array or
    // reference are ignored
    sameAs964("=IRR({-100,\"x\",TRUE,60,60})", "=IRR(A1:A3)")
    sameAs964("=NPV(0.1,{-100,FALSE,60,\"y\",60})", "=NPV(0.1,A1:A3)")
  }

  test("#964: an array-constant flow still needs a sign change, and counts must match") {
    assertEquals(
      flows964.evaluateFormula("=IRR({100,50})"),
      Right(CellValue.Error(CellError.Num))
    )
    assertEquals(
      flows964.evaluateFormula("=XIRR({-100,60,60},{45292,45474})"),
      Right(CellValue.Error(CellError.Num))
    )
  }

  test("#964, #1102: an error element of an array constant is the result of NPV and IRR") {
    // #1102: desktop Excel (16.115, Mac) returns the error of a referenced cell, despite the
    // documentation's "error values in an array or reference are ignored"; the constant follows
    // the reference. IRR returning the error is inferred (not checked in Excel)
    assertEquals(
      flows964.evaluateFormula("=NPV(0.1,{-100,#DIV/0!,60,60})"),
      Right(CellValue.Error(CellError.Div0))
    )
    assertEquals(
      flows964.evaluateFormula("=IRR({-100,#N/A,60,60})"),
      Right(CellValue.Error(CellError.NA))
    )
  }

  test("#964: messages name an array element by its place, not a cell address") {
    val expr = FormulaParser
      .parse("=XIRR({-100,60},{45292,\"no date\"})")
      .getOrElse(fail("XIRR with array constants should parse"))
    evalErr(expr, flows964) match
      case EvalError.ErrorValue(CellError.Value, Some(message)) =>
        assert(message.contains("invalid date at array element 2"), message)
      case other => fail(s"Expected ErrorValue(Value, message), got $other")
  }

  test("#964: a LET name bound to an array constant reads like the constant") {
    assertApprox(number964("=LET(x,{-100,50},IRR(x))").toDouble, -0.5, 1e-9)
    sameAs964("=LET(v,{-100,60,60},d,{45292,45474,45658},XIRR(v,d))", "=XIRR(A1:A3,B1:B3)")
    // a LET name bound to a range is still that range
    sameAs964("=LET(r,A1:A3,NPV(0.1,r))", "=NPV(0.1,A1:A3)")
  }

  test("#964: array-constant arguments print back as written") {
    List(
      "=IRR({-100,50})",
      "=NPV(0.1,{50;60})",
      "=XIRR({-100,60,60},{45292,45474,45658},0.2)",
      "=XNPV(0.1,A1:A3,{45292,45474,45658})"
    ).foreach { formula =>
      val printed = FormulaParser.parse(formula).map(FormulaPrinter.printFileForm)
      assertEquals(printed, Right(formula.drop(1)), formula)
    }
  }

  // ==================== #963: XIRR/XNPV dates are Excel serials ====================
  // Expected values from Excel's documentation and serial arithmetic (the issue's made-up
  // flows): XIRR is #NUM! when a date precedes the first, and day counts are serial
  // differences, so the phantom 1900-02-29 (serial 60) counts as a day.

  test("#963: XIRR is #NUM! when a later date precedes the first date") {
    val s = datedColumn(("900", 44377), ("-1000", 43831), ("300", 43890))
    assertEquals(s.evaluateFormula("=XIRR(A1:A3,B1:B3)"), Right(CellValue.Error(CellError.Num)))
    assertEquals(s.evaluateFormula("=XIRR(A1:A3,B1:B3,2)"), Right(CellValue.Error(CellError.Num)))
  }

  test("#963: XIRR takes later dates in any order once the first is the earliest") {
    val sorted = datedColumn(("-1000", 43831), ("300", 43890), ("900", 44377))
    val unsorted = datedColumn(("-1000", 43831), ("900", 44377), ("300", 43890))
    assertApprox(evalNumeric("=XIRR(A1:A3,B1:B3)", unsorted), 0.17432922593135303, 1e-9)
    assertApprox(
      evalNumeric("=XIRR(A1:A3,B1:B3)", unsorted),
      evalNumeric("=XIRR(A1:A3,B1:B3)", sorted),
      1e-12
    )
  }

  test("#963: a later date equal to the first date is allowed") {
    // -900 now (the two flows on the first date) and 1000 a year later: 1000 / 900 - 1
    val s = datedColumn(("-1000", 43831), ("100", 43831), ("1000", 44196))
    assertApprox(evalNumeric("=XIRR(A1:A3,B1:B3)", s), 1.0 / 9.0, 1e-7)
  }

  test("#963: XIRR counts the phantom 1900-02-29 between serials 1 and 367") {
    val s = datedColumn(("-1000", 1), ("1100", 367))
    assertApprox(evalNumeric("=XIRR(A1:A2,B1:B2)", s), math.pow(1.1, 365.0 / 366.0) - 1, 1e-9)
  }

  test("#963: serials 59 and 60 are one day apart in XNPV") {
    // 59 is 1900-02-28 and 60 Excel's phantom 1900-02-29; a LocalDate made both the 28th
    val s = datedColumn(("-1000", 59), ("1100", 60))
    assertApprox(
      evalNumeric("=XNPV(0.1,A1:A2,B1:B2)", s),
      -1000 + 1100 / math.pow(1.1, 1.0 / 365.0),
      1e-9
    )
  }

  test("#963: XNPV discounts serials 1 to 367 over 366 days") {
    val s = datedColumn(("-1000", 1), ("1100", 367))
    assertApprox(
      evalNumeric("=XNPV(0.1,A1:A2,B1:B2)", s),
      -1000 + 1100 / math.pow(1.1, 366.0 / 365.0),
      1e-9
    )
  }

  test("#963: DateTime cells before 1900-03-01 count like their serials") {
    val s = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal(-1000)),
      ARef.from0(0, 1) -> CellValue.Number(BigDecimal(1100)),
      ARef.from0(1, 0) -> CellValue.DateTime(LocalDate.of(1900, 1, 1).atStartOfDay),
      ARef.from0(1, 1) -> CellValue.DateTime(LocalDate.of(1901, 1, 1).atStartOfDay)
    )
    assertApprox(evalNumeric("=XIRR(A1:A2,B1:B2)", s), math.pow(1.1, 365.0 / 366.0) - 1, 1e-9)
  }

  test("#963: dates on or after 1900-03-01 keep their real day counts") {
    val s = datedColumn(("-1000", 61), ("1100", 426))
    assertApprox(evalNumeric("=XIRR(A1:A2,B1:B2)", s), 0.1, 1e-9)
  }

  test("#963: date text before 1900-03-01 counts like its serial") {
    val s = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal(-1000)),
      ARef.from0(0, 1) -> CellValue.Number(BigDecimal(1100)),
      ARef.from0(1, 0) -> CellValue.Text("1/1/1900"),
      ARef.from0(1, 1) -> CellValue.Text("1/1/1901")
    )
    assertApprox(evalNumeric("=XIRR(A1:A2,B1:B2)", s), math.pow(1.1, 365.0 / 366.0) - 1, 1e-9)
  }

  test("#963: array-constant dates out of order are #NUM! in XIRR") {
    assertEquals(
      sheetWith().evaluateFormula("=XIRR({900,-1000,300},{44377,43831,43890})"),
      Right(CellValue.Error(CellError.Num))
    )
  }

  test("#963: a formula's cached date serial before 1900-03-01 counts like the serial") {
    val s = sheetWith(
      ARef.from0(0, 0) -> CellValue.Number(BigDecimal(-1000)),
      ARef.from0(0, 1) -> CellValue.Number(BigDecimal(1100)),
      ARef.from0(1, 0) -> CellValue.Formula("=0+1", Some(CellValue.Number(BigDecimal(1)))),
      ARef.from0(1, 1) -> CellValue.Formula("=0+367", Some(CellValue.Number(BigDecimal(367))))
    )
    assertApprox(evalNumeric("=XIRR(A1:A2,B1:B2)", s), math.pow(1.1, 365.0 / 366.0) - 1, 1e-9)
  }

  test("#963: XNPV is #NUM! when a later date precedes the first date") {
    val s = datedColumn(("100", 44000), ("100", 43900))
    assertEquals(s.evaluateFormula("=XNPV(0.1,A1:A2,B1:B2)"), Right(CellValue.Error(CellError.Num)))
    val unsorted = datedColumn(("-1000", 43831), ("900", 44377), ("300", 43890))
    val sorted = datedColumn(("-1000", 43831), ("300", 43890), ("900", 44377))
    assertApprox(
      evalNumeric("=XNPV(0.1,A1:A3,B1:B3)", unsorted),
      evalNumeric("=XNPV(0.1,A1:A3,B1:B3)", sorted),
      1e-9
    )
  }

  test("#963: XIRR ignores a zero amount dated before the first date; XNPV does not") {
    // unused rows of a cash-flow block: 0 on serial 0 or a placeholder date before the start.
    // Desktop Excel (16.115, Mac) gives XIRR a rate here and XNPV #NUM!
    val s = datedColumn(("-1000", 43831), ("0", 0), ("0", 43000), ("1100", 44196))
    assertApprox(evalNumeric("=XIRR(A1:A4,B1:B4)", s), 0.1, 1e-7)
    assertEquals(
      s.evaluateFormula("=XNPV(0.1,A1:A4,B1:B4)"),
      Right(CellValue.Error(CellError.Num))
    )
  }

  test("#963: a non-zero amount dated before the first date is still #NUM!") {
    val s = datedColumn(("-1000", 43831), ("50", 0), ("1100", 44196))
    assertEquals(s.evaluateFormula("=XIRR(A1:A3,B1:B3)"), Right(CellValue.Error(CellError.Num)))
    assertEquals(
      s.evaluateFormula("=XNPV(0.1,A1:A3,B1:B3)"),
      Right(CellValue.Error(CellError.Num))
    )
  }

  test("#963: XIRR makes no date-order check when the first amount is 0") {
    // desktop Excel skips the check here and returns about 3e-9 (#991)
    val s = datedColumn(("0", 45000), ("-1000", 43831), ("0", 43831), ("1100", 44196))
    assertApprox(evalNumeric("=XIRR(A1:A4,B1:B4)", s), 2.98e-9, 1e-12)
  }

  test("#963: XIRR's guess error wins over the date-order #NUM!, as in Excel") {
    val s = datedColumn(("900", 44377), ("-1000", 43831), ("300", 43890))
    assertEquals(
      s.evaluateFormula("=XIRR(A1:A3,B1:B3,1/0)"),
      Right(CellValue.Error(CellError.Div0))
    )
    assertEquals(
      s.evaluateFormula("=XIRR(A1:A3,B1:B3,\"x\")"),
      Right(CellValue.Error(CellError.Value))
    )
  }

  test("#963: XIRR makes no date-order check when the first row is blank") {
    // desktop Excel returns about 3e-9 here, not #NUM! (#991)
    val s = sheetWith(
      ARef.from0(0, 1) -> CellValue.Number(BigDecimal(-1000)),
      ARef.from0(0, 2) -> CellValue.Number(BigDecimal(1100)),
      ARef.from0(0, 3) -> CellValue.Number(BigDecimal(50)),
      ARef.from0(1, 1) -> CellValue.Number(BigDecimal(43831)),
      ARef.from0(1, 2) -> CellValue.Number(BigDecimal(44197)),
      ARef.from0(1, 3) -> CellValue.Number(BigDecimal(43800))
    )
    s.evaluateFormula("=XIRR(A1:A4,B1:B4)") match
      case Right(CellValue.Number(n)) => assertApprox(n.toDouble, 2.98e-9, 1e-12)
      case other => fail(s"expected a rate, got $other")
  }

  // ==================== #985/#991: blank and zero rows, date text ====================
  // Expected values from desktop Excel 16.115 (Mac), as recorded in the issues (made-up flows).
  // Mac only so far: Windows Excel is unchecked.

  /** Amounts and dates as cells; None is a blank, Left a formula's text, Right a number. */
  private def flows991(amounts: List[Option[Int]], dates: List[Option[Either[String, Int]]]) =
    sheetWith(
      (amounts.zipWithIndex.flatMap { case (a, i) =>
        a.map(v => ARef.from0(0, i) -> (CellValue.Number(BigDecimal(v)): CellValue))
      } ++ dates.zipWithIndex.flatMap { case (d, i) =>
        d.map {
          case Right(serial) =>
            ARef.from0(1, i) -> (CellValue.Number(BigDecimal(serial)): CellValue)
          case Left(text) =>
            ARef.from0(1, i) -> (CellValue.Formula(
              "\"" + text + "\"",
              Some(CellValue.Text(text))
            ): CellValue)
        }
      })*
    )

  private val blank = None
  private def d(serial: Int): Option[Either[String, Int]] = Some(Right(serial))
  private def a(amount: Int): Option[Int] = Some(amount)

  private def xirr991(s: Sheet): Either[?, CellValue] = s.evaluateFormula("=XIRR(A1:A4,B1:B4)")
  private def xnpv991(s: Sheet): Either[?, CellValue] =
    s.evaluateFormula("=XNPV(0.1,A1:A4,B1:B4)")
  private def err(e: CellError): Either[?, CellValue] = Right(CellValue.Error(e))

  private def assertRate(
    actual: Either[?, CellValue],
    expected: Double,
    clue: String,
    tolerance: Double = 1e-6
  ): Unit =
    actual match
      case Right(CellValue.Number(n)) => assertApprox(n.toDouble, expected, tolerance)
      case other => fail(s"$clue: expected $expected, got $other")

  private val unused = 2.98e-9

  test("#991: XIRR skips a row whose amount is 0 or blank, whatever its date; XNPV is #NUM!") {
    val rows = List(
      // amounts, dates, Excel XNPV(0.1)
      (List(a(-1000), a(0), a(0), a(1100)), List(d(43831), d(0), blank, d(44197))),
      (List(a(-1000), a(0), a(0), a(1100)), List(d(43831), blank, blank, d(44197))),
      (List(a(-1000), blank, a(0), a(1100)), List(d(43831), d(43000), d(43831), d(44197))),
      (List(a(-1000), blank, blank, a(1100)), List(d(43831), blank, blank, d(44197)))
    )
    rows.zipWithIndex.foreach { case ((amounts, dates), i) =>
      val s = flows991(amounts, dates)
      assertRate(xirr991(s), 0.0997136, s"XIRR row ${i + 1}")
      assertEquals(xnpv991(s), err(CellError.Num), s"XNPV row ${i + 1}")
    }
  }

  test("#991: a first amount of 0 or blank gives XIRR Excel's 2.98E-09, and XNPV its own rule") {
    // 0 first, dated before the rest; XNPV has no blank and no earlier date: a value
    val zeroFirst = flows991(
      List(a(0), a(-1000), a(0), a(1100)),
      List(d(43000), d(43831), d(43831), d(44197))
    )
    assertRate(xirr991(zeroFirst), unused, "zero first", 1e-12)
    assertRate(xnpv991(zeroFirst), -0.21016, "XNPV zero first")
    // 0 first on a blank date: XIRR as above, XNPV #VALUE!
    val blankDate = flows991(
      List(a(0), a(-1000), a(0), a(1100)),
      List(blank, d(43831), d(43831), d(44197))
    )
    assertRate(xirr991(blankDate), unused, "zero first, blank date", 1e-12)
    assertEquals(xnpv991(blankDate), err(CellError.Value))
    // a leading blank pair and a date before the first date (issue #991's comment)
    val leadingPair = flows991(
      List(blank, a(-1000), a(1100), a(50)),
      List(blank, d(43831), d(44197), d(43800))
    )
    assertRate(xirr991(leadingPair), unused, "leading blank pair", 1e-12)
    assertEquals(xnpv991(leadingPair), err(CellError.Value))
  }

  test("#991: a date of =\"\" is #VALUE! in XIRR and a date before the first (0) in XNPV") {
    val s = flows991(
      List(a(-1000), a(0), a(0), a(1100)),
      List(d(43831), Some(Left("")), d(43831), d(44197))
    )
    assertEquals(xirr991(s), err(CellError.Value))
    assertEquals(xnpv991(s), err(CellError.Num))
  }

  test("#985: XNPV is #VALUE! on date text where XIRR reads it") {
    val s = flows991(
      List(a(-1000), a(1100)),
      List(Some(Left("2/27/1900")), Some(Left("3/2/1900")))
    )
    assertRate(s.evaluateFormula("=XIRR(A1:A2,B1:B2)"), 5984.253, "XIRR text dates", 1e-2)
    assertEquals(s.evaluateFormula("=XNPV(0.1,A1:A2,B1:B2)"), err(CellError.Value))
  }

  test("#991: XIRR keeps a blank amount's date out of the date order and still reads it") {
    val textDate = flows991(
      List(a(-1000), blank, a(1100)),
      List(d(43831), Some(Left("not a date")), d(44197))
    )
    assertEquals(textDate.evaluateFormula("=XIRR(A1:A3,B1:B3)"), err(CellError.Value))
    // a blank date on a non-zero amount is still a misaligned pair
    val misaligned = flows991(List(a(-1000), a(5), a(1100)), List(d(43831), blank, d(44197)))
    assertEquals(misaligned.evaluateFormula("=XIRR(A1:A3,B1:B3)"), err(CellError.Num))
  }
