package com.tjclp.xl.formula

import com.tjclp.xl.{*, given}
import com.tjclp.xl.cells.{CellError, CellValue}
import com.tjclp.xl.formula.ast.TExpr
import com.tjclp.xl.formula.eval.{EvalError, Evaluator}
import com.tjclp.xl.formula.parser.FormulaParser
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook
import munit.FunSuite

/**
 * #863: the typed [[TExpr.Aggregate]] node over a computed reference
 * ([[TExpr.RangeLocation.Computed]]) resolves the reference as a function's range slot does, so
 * `Aggregate(id, Computed(e)) ≡ Call(spec, e)` holds for SUM, COUNT, COUNTA, AVERAGE, MIN and MAX:
 * for a reference, a reference over an error cell, a computed `#REF!`, and an array-valued input to
 * the reference function, in a plain cell and in an array formula.
 */
class ComputedAggregateLawSpec extends FunSuite:
  private val sheet = Sheet("Data")
    .put(ref"A1" -> 1, ref"A2" -> 3, ref"A3" -> 5, ref"B1" -> "x")
    .put(ref"A4", CellValue.Error(CellError.Div0))
  private val workbook = Some(Workbook(sheet))
  private val at = Some(ref"H9")

  private def parse(text: String): TExpr[?] =
    FormulaParser.parse(text).fold(e => fail(s"parse failed: $e"), identity)

  /** The two results compared as a cell would show them: a number or an error value. */
  private def shown(result: Either[EvalError, Any]): Either[String, Any] = result match
    case Right(n: BigDecimal) => Right(CellValue.Number(n))
    case Right(n: Int) => Right(CellValue.Number(BigDecimal(n)))
    case Right(other) => Right(other)
    case Left(EvalError.ErrorValue(error, _)) => Right(CellValue.Error(error))
    case Left(other) => Left(other.getClass.getSimpleName)

  private val aggregates = List("SUM", "COUNT", "COUNTA", "AVERAGE", "MIN", "MAX")
  private val computed = List(
    "OFFSET(A1,0,0,3,1)",
    "OFFSET(A1,0,0,4,1)", // reaches the #DIV/0! in A4
    "OFFSET(A1,-1,0)", // off the grid: #REF!
    "INDEX(A1:A3,0)",
    "INDIRECT(\"A1:A3\")",
    "IF(TRUE,A1:A3,B1)",
    "OFFSET(A1,{0;1},0)" // an array-valued input names no single reference
  )
  private val modes = List("plain" -> Evaluator.instance, "array" -> Evaluator.arrayInstance)

  for (mode, evaluator) <- modes; id <- aggregates; expr <- computed do
    test(s"#863: Aggregate($id, Computed($expr)) ≡ $id($expr) ($mode)") {
      val node = TExpr.Aggregate(id, TExpr.RangeLocation.Computed(parse(expr)))
      val call = parse(s"$id($expr)")
      assertEquals(
        shown(evaluator.eval(node, sheet, Clock.system, workbook, at)),
        shown(evaluator.eval(call, sheet, Clock.system, workbook, at))
      )
    }

  test("#863: the issue's three nodes resolve the reference instead of #VALUE!") {
    val offset = TExpr.RangeLocation.Computed(parse("OFFSET(A1,0,0,3,1)"))
    def node(id: String) =
      shown(Evaluator.instance.eval(TExpr.Aggregate(id, offset), sheet, Clock.system, workbook))
    assertEquals(node("SUM"), Right(CellValue.Number(BigDecimal(9))))
    assertEquals(node("COUNT"), Right(CellValue.Number(BigDecimal(3))))
    assertEquals(node("COUNTA"), Right(CellValue.Number(BigDecimal(3))))
  }

  test("#863: without a workbook a table-free computed reference still resolves") {
    val node = TExpr.Aggregate("SUM", TExpr.RangeLocation.Computed(parse("OFFSET(A1,0,0,2,1)")))
    assertEquals(
      shown(Evaluator.instance.eval(node, sheet, Clock.system, None)),
      Right(CellValue.Number(BigDecimal(4)))
    )
  }
