package com.tjclp.xl.formula

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.{CellError, CellValue, FormulaKind}
import com.tjclp.xl.formula.eval.Evaluator
import com.tjclp.xl.formula.parser.FormulaParser
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook
import munit.FunSuite

/**
 * OFFSET over an array of offsets or sizes. N and T in an array context dereference each reference
 * OFFSET returns (#1116); at the root of an array formula the `#VALUE!` spill takes the broadcast
 * shape of every array input, and a formula reading the anchor on demand sees the anchor's own
 * result (#1118). The root case's first shape is pinned in `RowColumnArraySpec` (#732).
 */
class OffsetArrayInputsSpec extends FunSuite:
  private def number(n: Int): CellValue = CellValue.Number(BigDecimal(n))
  private val value = CellValue.Error(CellError.Value)

  // A1:A3 = 1, 2, 3; B1:B3 = 10, 20, 30; C1:C3 = "ab", "cde", 4
  private val sheet = (1 to 3)
    .foldLeft(Sheet(SheetName.unsafe("Data"))) { (s, i) =>
      s.put(ARef.from0(0, i - 1), number(i)).put(ARef.from0(1, i - 1), number(i * 10))
    }
    .put(ref"C1", CellValue.Text("ab"))
    .put(ref"C2", CellValue.Text("cde"))
    .put(ref"C3", number(4))

  private def plain(formula: String, on: Sheet = sheet): XLResult[CellValue] =
    val placed = on.put(ref"H9", CellValue.Formula(formula, None))
    placed.evaluateCell(ref"H9", Clock.system, Some(Workbook(placed)))

  /** A legacy array formula (CSE) of one cell at H9. */
  private def cse(formula: String): XLResult[CellValue] =
    val placed =
      sheet.put(ref"H9", CellValue.Formula(formula, None, FormulaKind.ArrayFormula(ref"H9:H9")))
    placed.evaluateCell(ref"H9", Clock.system, Some(Workbook(placed)))

  private def spill(formula: String): XLResult[Vector[CellValue]] =
    sheet.evaluateArrayFormula(formula, ref"H1", Clock.system, Some(Workbook(sheet))).map {
      (spilled, range) => range.cells.map(at => spilled(at).value).toVector
    }

  // ===== #1116: N and T dereference each reference =====

  test("#1116: SUMPRODUCT(N(OFFSET(…))) sums every offset; SUM in a plain cell reads the first") {
    assertEquals(plain("=SUMPRODUCT(N(OFFSET(A1,ROW(A1:A3)-1,0)))"), Right(number(6)))
    assertEquals(plain("=SUMPRODUCT(N(OFFSET(A1,{0;1;2},0)))"), Right(number(6)))
    // a plain cell's SUM does not evaluate its argument as an array: the first offset, as before
    assertEquals(plain("=SUM(N(OFFSET(A1,ROW(A1:A3)-1,0)))"), Right(number(1)))
    // an array formula evaluates N as an array
    assertEquals(cse("=SUM(N(OFFSET(A1,ROW(A1:A3)-1,0)))"), Right(number(6)))
  }

  test("#1116: every array input broadcasts, and a size array reads each block's first cell") {
    // rows {0;1} by columns {0,1}: A1, B1, A2, B2
    assertEquals(plain("=SUMPRODUCT(N(OFFSET(A1,{0;1},{0,1})))"), Right(number(33)))
    // a height of 2 or 3 is still one reference per element: N reads its first cell
    assertEquals(plain("=SUMPRODUCT(N(OFFSET(A1,{0;1},0,{2;3})))"), Right(number(3)))
    // the inputs from cells
    val withOffsets = sheet.put(ref"E1", number(2)).put(ref"E2", number(0))
    assertEquals(plain("=SUMPRODUCT(N(OFFSET(B1,E1:E2,0)))", withOffsets), Right(number(40)))
  }

  test("#1116: T keeps each referenced text and a number reads as empty text") {
    assertEquals(plain("=SUMPRODUCT(LEN(T(OFFSET(C1,{0;1;2},0))))"), Right(number(5)))
  }

  test("#1116: an element off the grid is #REF!, and SUMPRODUCT returns it") {
    assertEquals(
      plain("=SUMPRODUCT(N(OFFSET(A1,{0;-1},0)))"),
      Right(CellValue.Error(CellError.Ref))
    )
  }

  test("#1116: scalar inputs and other consumers are unchanged") {
    assertEquals(plain("=SUMPRODUCT(N(OFFSET(A1,2,0)))"), Right(number(3)))
    assertEquals(plain("=N(OFFSET(A1,ROW(A2:A3),0))"), Right(number(3)))
    assertEquals(plain("=SUMPRODUCT(OFFSET(A1,0,0,3))"), Right(number(6)))
    // an omitted height stays omitted (the base's own) on both paths
    assertEquals(plain("=SUMPRODUCT(N(OFFSET(A1,{0;1},1,,2)))"), Right(number(30)))
    assertEquals(spill("=OFFSET(A1,0,0,,2)"), Right(Vector(number(1), number(10))))
  }

  // RANDBETWEEN(1,1) draws once per evaluation, so the draws count evaluations
  private final class Counting extends Rng:
    var draws = 0
    def nextDouble(): Double =
      draws += 1
      0.5

  private def drawsFor(formula: String, array: Boolean, on: Sheet = sheet): (Any, Int) =
    val rng = Counting()
    val expr = FormulaParser.parse(formula).fold(e => fail(s"parse failed: $e"), identity)
    val evaluator = if array then Evaluator.arrayInstance(rng) else Evaluator.instance(rng)
    val result = evaluator.eval(expr, on, Clock.system, Some(Workbook(on)), None)
    (result.fold(e => fail(s"eval failed: $e"), identity), rng.draws)

  test("#1116: a computed base is evaluated once, not once per element") {
    val (sum, sumDraws) =
      drawsFor("=SUMPRODUCT(N(OFFSET(INDEX(A1:A3,RANDBETWEEN(1,1)),{0;1;2},0)))", array = false)
    assertEquals(sum, BigDecimal(6))
    assertEquals(sumDraws, 1)
    // the root's #VALUE! elements too
    assertEquals(drawsFor("=OFFSET(INDEX(A1:A3,RANDBETWEEN(1,1)),{0;1;2},0)", array = true)._2, 1)
  }

  test("#1116: with scalar inputs a computed base is evaluated once, as on main") {
    val (value, draws) =
      drawsFor("=SUMPRODUCT(N(OFFSET(INDEX(A1:A3,RANDBETWEEN(1,1)),1,0)))", array = false)
    assertEquals(value, BigDecimal(2))
    assertEquals(draws, 1)
    assertEquals(drawsFor("=OFFSET(INDEX(A1:A3,RANDBETWEEN(1,1)),0,0,2,1)", array = true)._2, 1)
  }

  test("#1116: N reads only the first cell of each block, not the whole block") {
    // C1:C3 are uncached formulas that draw when read; the blocks are A_k:C_k, whose first cell
    // is a number
    val drawing = (1 to 3).foldLeft(sheet) { (s, i) =>
      s.put(ARef.from0(2, i - 1), CellValue.Formula("RANDBETWEEN(1,1)", None))
    }
    val (sum, draws) =
      drawsFor("=SUMPRODUCT(N(OFFSET(A1:C1,{0;1;2},0)))", array = false, on = drawing)
    assertEquals(sum, BigDecimal(6))
    assertEquals(draws, 0)
  }

  // ===== #1118: the root's #VALUE! spill and on-demand readers =====

  test("#1118: the #VALUE! spill covers the broadcast shape of every array input") {
    assertEquals(spill("=OFFSET(A1,{1;2},{1,2,3})"), Right(Vector.fill(6)(value)))
    assertEquals(spill("=OFFSET(A1,0,{0,1},{1;2})"), Right(Vector.fill(4)(value)))
    // an error input keeps its own code at its element
    assertEquals(
      spill("=OFFSET(A1,{0;-1},0)"),
      Right(Vector(value, CellValue.Error(CellError.Ref)))
    )
  }

  test("#1118: a formula reading the anchor on demand sees the anchor's #VALUE!") {
    val anchored = sheet.put(
      ref"H1",
      CellValue.Formula(
        "OFFSET(A1,ROW(A1:A3),0)",
        None,
        FormulaKind.ArrayFormula(CellRange(ref"H1", ref"H3"))
      )
    )
    val reader = Sheet(SheetName.unsafe("Read"))
      .put(ref"A1", CellValue.Formula("Data!H1", None))
      .put(ref"A2", CellValue.Formula("ROWS(Data!H1#)", None))
    val book = Workbook(anchored, reader)
    assertEquals(anchored.evaluateCell(ref"H1", Clock.system, Some(book)), Right(value))
    assertEquals(reader.evaluateCell(ref"A1", Clock.system, Some(book)), Right(value))
    assertEquals(reader.evaluateCell(ref"A2", Clock.system, Some(book)), Right(number(3)))
  }
