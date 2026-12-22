package com.tjclp.xl.formula

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row, SheetName}
import com.tjclp.xl.cells.{CellError, CellValue}
import com.tjclp.xl.formula.ast.TExpr
import com.tjclp.xl.formula.functions.{ArgSpec, SumProductTail}
import com.tjclp.xl.formula.parser.FormulaParser
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook
import munit.FunSuite

/**
 * GH-711 / GH-192: SUMPRODUCT, COUNTIF and COUNTIFS read a whole column within the sheet's used
 * extent, and add back the rows trimmed past it, every one blank, as Excel counts them. Each
 * expected value is LibreOffice 24.2's, except where a comment says otherwise.
 */
class WholeColumnBlankTailSpec extends FunSuite:

  private def num(n: Double): CellValue = CellValue.Number(BigDecimal(n))

  /** The review's book: A1=4, A2=5, B1=1; every other cell blank. */
  private val sheet: Sheet =
    Sheet(SheetName.unsafe("T"))
      .put(ref"A1", num(4))
      .put(ref"A2", num(5))
      .put(ref"B1", num(1))

  private def eval(formula: String, on: Sheet = sheet): XLResult[CellValue] =
    on.evaluateFormula(formula, Clock.system, Some(Workbook(Vector(on))), None)

  private def evalIn(wb: Workbook, on: Sheet)(formula: String): XLResult[CellValue] =
    on.evaluateFormula(formula, Clock.system, Some(wb), None)

  test("a selector's whole-column condition counts the blank rows past the used range") {
    // 1048576 rows, two filled: the trimmed condition must not lose the 1048574 blank ones
    assertEquals(eval("=SUMPRODUCT(IF(A:A=\"\",1,0))"), Right(num(1048574)))
    assertEquals(eval("=SUMPRODUCT(IF(ISBLANK(A:A),1,0))"), Right(num(1048574)))
    assertEquals(eval("=SUMPRODUCT(CHOOSE(1,--(A:A=\"\")))"), Right(num(1048574)))
    // the trimmed branches still line up with the condition (GH-711)
    assertEquals(eval("=SUMPRODUCT(IF(A:A>4,B:B,A:A))"), Right(num(4)))
    assertEquals(eval("=SUMPRODUCT(IF(A:A>4,B:B,A:A),A:A)"), Right(num(16)))
  }

  test("SUMPRODUCT counts every blank row of a whole column, as Excel does (GH-192)") {
    assertEquals(eval("=SUMPRODUCT(--(A:A=\"\"))"), Right(num(1048574)))
    assertEquals(eval("=SUMPRODUCT(--ISBLANK(A:A))"), Right(num(1048574)))
    assertEquals(eval("=SUMPRODUCT((A:A=\"\")*(B:B=\"\"))"), Right(num(1048574)))
    assertEquals(eval("=SUMPRODUCT(--(A:A=\"\"),--(B:B=\"\"))"), Right(num(1048574)))
    assertEquals(eval("=SUMPRODUCT((A:A=\"\")*2)"), Right(num(2097148)))
    // two columns: 2 * 1048576 cells, three filled
    assertEquals(eval("=SUMPRODUCT(--(A:B=\"\"))"), Right(num(2097149)))
    // a whole row: 16384 cells, two filled
    assertEquals(eval("=SUMPRODUCT(--(1:1=\"\"))"), Right(num(16382)))
  }

  test("a blank row that contributes nothing leaves the trimmed sum as it was") {
    assertEquals(eval("=SUMPRODUCT(--(A:A>0))"), Right(num(2)))
    assertEquals(eval("=SUMPRODUCT(A:A,B:B)"), Right(num(4)))
    assertEquals(eval("=SUMPRODUCT(A:A*2)"), Right(num(18)))
    assertEquals(eval("=SUMPRODUCT(IF(TRUE,B:B,A:A))"), Right(num(1)))
  }

  test("the rows above a used range that starts below row 1 count too") {
    val lower = Sheet(SheetName.unsafe("U"))
      .put(ref"A5", num(1))
      .put(ref"A6", num(2))
      .put(ref"A7", num(3))
    assertEquals(eval("=SUMPRODUCT(--(A:A=\"\"))", lower), Right(num(1048573)))
    assertEquals(eval("=SUMPRODUCT(A:A)", lower), Right(num(6)))
    assertEquals(eval("=COUNTIF(A:A,\"\")", lower), Right(num(1048573)))
  }

  test("an empty sheet is blank throughout") {
    val empty = Sheet(SheetName.unsafe("E"))
    assertEquals(eval("=SUMPRODUCT(--(A:A=\"\"))", empty), Right(num(1048576)))
    assertEquals(eval("=SUMPRODUCT(A:A)", empty), Right(num(0)))
    assertEquals(eval("=COUNTIF(A:A,\"\")", empty), Right(num(1048576)))
  }

  test("an error at a blank row is the result, as over the whole column in Excel") {
    // 1/blank is #DIV/0! in every trimmed row
    assertEquals(eval("=SUMPRODUCT(1/A:A)"), Right(CellValue.Error(CellError.Div0)))
    // ...and stays one when no row is trimmed off
    val bounded = eval("=SUMPRODUCT(1/A1:A3)")
    assertEquals(bounded, Right(CellValue.Error(CellError.Div0)))
  }

  test("the distinct-count idiom over whole columns stays exact: blanks match the criterion") {
    // A1:A3 = x, y, x. Each blank row adds 0/COUNTIF(A:A,"") = 0, COUNTIF counting every blank
    val texts = Sheet(SheetName.unsafe("W"))
      .put(ref"A1", CellValue.Text("x"))
      .put(ref"A2", CellValue.Text("y"))
      .put(ref"A3", CellValue.Text("x"))
    assertEquals(eval("=SUMPRODUCT((A:A<>\"\")/COUNTIF(A:A,A:A&\"\"))", texts), Right(num(2)))
    // Excel's whole-column 1/COUNTIF(A:A,A:A) divides by COUNTIF(A:A,<blank>) at every blank
    // row: no zeros, so #DIV/0! (the bounded range is the distinct count)
    assertEquals(
      eval("=SUMPRODUCT(1/COUNTIF(A:A,A:A))", texts),
      Right(CellValue.Error(CellError.Div0))
    )
    assertEquals(eval("=SUMPRODUCT(1/COUNTIF(A1:A3,A1:A3))", texts), Right(num(2)))
  }

  test("COUNTIF and COUNTIFS count the blank cells past the used range for a blank criterion") {
    assertEquals(eval("=COUNTIF(A:A,\"\")"), Right(num(1048574)))
    assertEquals(eval("=COUNTIF(A:A,\"=\")"), Right(num(1048574)))
    assertEquals(eval("=COUNTIF(A:A,\"<>\")"), Right(num(2)))
    assertEquals(eval("=COUNTIF(A:A,0)"), Right(num(0)))
    assertEquals(eval("=COUNTIF(A:A,\"<5\")"), Right(num(1)))
    assertEquals(eval("=COUNTIF(A:B,\"\")"), Right(num(2097149)))
    assertEquals(eval("=COUNTIFS(A:A,\"\",B:B,\"\")"), Right(num(1048574)))
    assertEquals(eval("=COUNTIFS(A:A,\"\",B:B,\"<>\")"), Right(num(0)))
    // a whole row (Excel's rule; LibreOffice 24.2 answers 0 here, its whole-row COUNTIF reads no
    // blank cell, while it counts the whole-column ones above)
    assertEquals(eval("=COUNTIF(1:1,\"\")"), Right(num(16382)))
  }

  test("the trimmed blank rows are blank on every sheet the arguments read") {
    val other = Sheet(SheetName.unsafe("O"))
      .put(ref"A1", num(1))
      .put(ref"A2", num(2))
      .put(ref"A3", num(3))
      .put(ref"A4", num(4))
    val wb = Workbook(Vector(sheet, other))
    val e = evalIn(wb, sheet)
    // shared extent rows 1-4: A3, A4 here are blank inside it, rows 5 on are blank in both
    assertEquals(e("=SUMPRODUCT(--(A:A=\"\"),--(O!A:A>0))"), Right(num(2)))
    assertEquals(e("=SUMPRODUCT(--(A:A=\"\"),--(O!A:A=\"\"))"), Right(num(1048572)))
  }

  test("a zero or blank-cell criterion adds no trimmed cell; a not-equal-to-value one adds all") {
    // "<>x": a blank is not x, so every blank cell counts (LibreOffice: 1048576). The trimmed
    // cells follow the matcher's verdict on a blank, the same as a blank inside the used range
    assertEquals(eval("=COUNTIF(A:A,\"<>x\")"), Right(num(1048576)))
    assertEquals(eval("=COUNTIF(A1:A3,\"<>x\")"), Right(num(3)))
    // a blank criterion cell counts zeros, never blanks (LibreOffice: 0 and 0)
    assertEquals(eval("=COUNTIF(A:A,C99)"), Right(num(0)))
    assertEquals(eval("=COUNTIF(A:A,0)"), Right(num(0)))
    val zero = sheet.put(ref"A3", num(0))
    assertEquals(eval("=COUNTIF(A:A,C99)", zero), Right(num(1)))
    assertEquals(eval("=COUNTIF(A:A,0)", zero), Right(num(1)))
  }

  test("COUNTIFS takes the trimmed count from a first range on another sheet") {
    // O!A1:A4 filled, T!A1:A2 filled: the shared bound is rows 1-4 (LibreOffice: 1048572 both ways)
    val other = (1 to 4).foldLeft(Sheet(SheetName.unsafe("O"))) { (s, i) =>
      s.put(com.tjclp.xl.addressing.ARef.from0(0, i - 1), num(i.toDouble))
    }
    val e = evalIn(Workbook(Vector(sheet, other)), sheet)
    assertEquals(e("=COUNTIFS(O!A:A,\"\",A:A,\"\")"), Right(num(1048572)))
    assertEquals(e("=COUNTIFS(A:A,\"\",O!A:A,\"\")"), Right(num(1048572)))
  }

  test("#758: an empty sheet contributes every cell once, using a Long count") {
    val empty = Sheet(SheetName.unsafe("E"))
    // #758 reports this Excel result. Other whole-sheet counts below follow from the grid size.
    assertEquals(eval("=SUMPRODUCT((A:XFD=\"\")*1)", empty), Right(num(17179869184d)))
    assertEquals(
      eval("=SUMPRODUCT(--(A:XFD=\"\"),--(A:XFD=\"\"))", empty),
      Right(num(17179869184d))
    )
    assertEquals(eval("=SUMPRODUCT((A:A=\"\")*1)", empty), Right(num(1048576)))
    assertEquals(eval("=SUMPRODUCT((1:1=\"\")*1)", empty), Right(num(16384)))
  }

  test("#758: whole-sheet products include the holes in the used box and every cell outside") {
    assertEquals(eval("=SUMPRODUCT(--(A:XFD=\"\"))"), Right(num(17179869181d)))
    assertEquals(eval("=SUMPRODUCT(--(A:XFD=\"\"),(A:XFD=\"\")*2)"), Right(num(34359738362d)))
    assertEquals(eval("=SUMPRODUCT(A:XFD,--(A:XFD<>\"\"))"), Right(num(10)))
    val lower = Sheet(SheetName.unsafe("U")).put(ref"C5", num(3)).put(ref"E7", num(4))
    assertEquals(eval("=SUMPRODUCT((A:XFD=\"\")*1)", lower), Right(num(17179869182d)))
    val other = evalIn(Workbook(Vector(sheet, lower)), sheet)
    assertEquals(other("=SUMPRODUCT(--(A:XFD=\"\"),--(U!A:XFD=\"\"))"), Right(num(17179869179d)))
  }

  test("#758: the counted cells exclude the shared box even when one axis spans the grid") {
    val grid = CellRange(ref"A1", ref"XFD1048576")
    def tail(box: CellRange) =
      SumProductTail.of(
        List(grid),
        (Some((box.rowStart, box.rowEnd)), Some((box.colStart, box.colEnd)))
      )
    List(
      CellRange(ref"C1", ref"XFD1048576"),
      CellRange(ref"A2", ref"XFD1048576"),
      CellRange(ref"A1", ref"XFC1048576")
    ).foreach { box =>
      val outside = tail(box).getOrElse(fail("cells outside the shared box"))
      val sample = outside.line(grid)
      assertEquals(outside.count, grid.cellCount - box.cellCount)
      assertEquals(sample.cellCount, 1L)
      assert(!box.contains(sample.start))
    }
    assertEquals(tail(grid), None)
  }

  test("#758: an unused sheet reference cannot turn a scalar into a sheet of values") {
    val one = Sheet(SheetName.unsafe("U")).put(ref"A1", num(4))
    List(
      "IF(TRUE,7,A:XFD)",
      "IF(TRUE,{7},A:XFD)",
      "CHOOSE(1,7,A:XFD)",
      "LET(t,A:XFD,7)"
    ).foreach { arg =>
      assertEquals(eval(s"=SUMPRODUCT($arg)", one), Right(num(7)), arg)
    }
  }

  test("#758: a one-cell used area still counts genuine whole-sheet masks and errors") {
    List(ref"A1", ref"B2", ref"XFD1048576").foreach { at =>
      val one = Sheet(SheetName.unsafe("U")).put(at, num(4))
      assertEquals(eval("=SUMPRODUCT((A:XFD=\"\")*1)", one), Right(num(17179869183d)))
      assertEquals(eval("=SUMPRODUCT(IF(TRUE,--(A:XFD=\"\"),7))", one), Right(num(17179869183d)))
      assertEquals(eval("=SUMPRODUCT(IF(A:XFD=\"\",7,4))", one), Right(num(120259084285d)))
      assertEquals(eval("=SUMPRODUCT(1/A:XFD)", one), Right(CellValue.Error(CellError.Div0)))
    }
  }

  test("#758: a computed sheet binding keeps its original denominator and condition") {
    val one = Sheet(SheetName.unsafe("U")).put(ref"A1", num(4))
    List(
      "1/SUM(t)" -> 0.25,
      "(t=0)*(SUM(t)=0)" -> 0.0,
      "t/SUM(t)" -> 1.0
    ).foreach { (body, expected) =>
      assertEquals(eval(s"=SUMPRODUCT(LET(t,A:XFD*1,$body))", one), Right(num(expected)), body)
    }
  }

  test("#758: a selector cannot scale an independent array the size of its blank sample") {
    val one = Sheet(SheetName.unsafe("U")).put(ref"A1", num(4))
    List("{1,2;3,4}", "SEQUENCE(2,2)").foreach { array =>
      val formula = s"""=SUMPRODUCT(CHOOSE(1+--(A:XFD=""),7,$array))"""
      assertEquals(eval(formula, one), Right(num(7)), formula)
    }
    assertEquals(
      eval("""=LET(x,{1,2;3,4},SUMPRODUCT(CHOOSE(1+--(A:XFD=""),7,x)))""", one),
      Right(num(7))
    )
    assertEquals(
      eval("""=SUMPRODUCT(CHOOSE(1+--(A:XFD=""),7,4))""", one),
      Right(num(68719476739d))
    )
    assertEquals(
      eval("""=LET(factor,2,SUMPRODUCT((A:XFD="")*factor))""", one),
      Right(num(34359738366d))
    )
    assertEquals(
      eval("""=SUMPRODUCT(LET(t,A:XFD,--(t="")))""", one),
      Right(num(17179869183d))
    )
  }

  test("#758: an error on the blank part of a whole sheet is still an error") {
    val one = Sheet(SheetName.unsafe("U")).put(ref"A1", num(4))
    assertEquals(eval("=SUMPRODUCT(1/A:XFD)", one), Right(CellValue.Error(CellError.Div0)))
    val bad = one.put(ref"A1", CellValue.Error(CellError.NA))
    assertEquals(eval("=SUMPRODUCT((A:XFD=\"\")*1)", bad), Right(CellValue.Error(CellError.NA)))
    assertEquals(
      eval("=SUMPRODUCT(--(A:XFD=\"\"),--(A:A=\"\"))"),
      Right(CellValue.Error(CellError.Value))
    )
    assertEquals(eval("=SUMPRODUCT((A:XFD=\"\")*(RAND()>=0))"), Right(num(1)))
  }

  test("shapes the tail does not apply to keep their value") {
    // a whole column only under an aggregate is no element source: SUM(A:A) once, not per row
    // (LibreOffice: 9)
    assertEquals(eval("=SUMPRODUCT(SUM(A:A))"), Right(num(9)))
    // ...while beside one that is, SUM's range slot is one fixed reference and the line repeats
    // it on every blank row: 1048574 * SUM(B:B) (LibreOffice: 1048574)
    assertEquals(eval("=SUMPRODUCT((A:A=\"\")*SUM(B:B))"), Right(num(1048574)))
    // ROW(A:A) is a position reader, so it has no tail: inside SUMPRODUCT its array spans the
    // kept rows only (rows 1-2, neither above 5; Excel and LibreOffice fold every row: 1048571)
    assertEquals(eval("=SUMPRODUCT(--(ROW(A:A)>5))"), Right(num(0)))
    // the same column under ROW stays whole, so no tail: the trimmed sum, A1 and A2 not blank.
    // Excel and LibreOffice sum the blank rows' numbers (549756338173); ROW reads a position, so
    // the plan rejects the shape whatever ROW returns, and the kept rows hold no blank in A
    assertEquals(eval("=SUMPRODUCT((A:A=\"\")*ROW(A:A))"), Right(num(0)))
    assertEquals(eval("=SUMPRODUCT((A:A=\"\")*ROW(B:B))"), Right(num(0)))
  }

  test("a volatile argument is read once: no tail, so RAND draws once") {
    // RAND()>=0 is TRUE for every row, so Excel counts the 1048574 blank rows; the tail would read
    // the argument a second time, so it is not read and the trimmed sum stands
    assertEquals(eval("=SUMPRODUCT((A:A=\"\")*(RAND()>=0))"), Right(num(0)))
    assertEquals(eval("=SUMPRODUCT((A:A=\"\")*(RAND()>=0),--(B:B=\"\"))"), Right(num(0)))
  }

  test("COUNTIFS counts the trimmed cells only when every range trimmed the same count") {
    // every range is one shape under one bound, so the counts agree and the blanks count
    assertEquals(eval("=COUNTIFS(A:A,\"\",B:B,\"\",C:C,\"\")"), Right(num(1048574)))
    assertEquals(eval("=COUNTIFS(A:B,\"\",B:C,\"\")"), Right(num(2097149)))
  }

  test("the tail's plan rebuilds no argument that already read every row (structural)") {
    @SuppressWarnings(Array("org.wartremover.warts.AsInstanceOf"))
    def args(inner: String): List[ArgSpec.SumProductArg] =
      FormulaParser.parse(s"=SUMPRODUCT($inner)") match
        case Right(call: TExpr.Call[?]) => call.args.asInstanceOf[List[ArgSpec.SumProductArg]]
        case other => fail(s"not a SUMPRODUCT call: $other")
    val column = CellRange.parse("A:A").fold(e => fail(e), identity)
    val tail = SumProductTail
      .of(List(column), (Some((Row.from0(0), Row.from0(1))), None))
      .getOrElse(fail("rows 1-2 kept, so a tail"))
    assertEquals((tail.count, tail.kept), (1048574L, 2L))
    def plan(inner: String, extent: Int) = SumProductTail.plan(tail, args(inner), extent, _ => true)
    // a position reader is never read over the blank row: the line's one row stands for no
    // trimmed row's number (ROW(A:A) on the line is that row), so at any extent the plan is empty
    assertEquals(plan("--(ROW(A:A)>5)", 1), None)
    assertEquals(plan("--(ROW(A:A)>5)", 2), None)
    // an argument that came back at another extent than the kept rows (a whole column a
    // shape-sensitive call read whole) is never read again either
    assertEquals(plan("--(A:A=\"\")", 1048576), None)
    // every whole column read as a value must move onto the line: one left whole rules the tail
    // out on its own, whatever its call returns (ROW(A:A) spreads over every row once ROW
    // returns an array). A range slot (SUM's, COUNTIF's range) is one reference and may stay
    assertEquals(plan("(A:A=\"\")*ROW(A:A)", 2), None)
    assertEquals(plan("(A:A=\"\")*ROW(B:B)", 2), None)
    assert(plan("(A:A=\"\")*SUM(B:B)", 2).isDefined)
    assert(plan("1/COUNTIF(A:A,A:A)", 2).isDefined)
    assertEquals(plan("SUM(A:A)", 1), None)
    // a volatile call anywhere in an argument rules it out: the line would draw again
    assertEquals(plan("(A:A=\"\")*(RAND()>=0)", 2), None)
    assertEquals(plan("--(A:A=\"\"),(B:B=\"\")*RANDBETWEEN(1,1)", 2), None)
    assert(plan("--(A:A=\"\")", 2).isDefined)
    assert(plan("(A:A=\"\")*(B:B<5),C:C", 2).isDefined)
    // the planned line reads row 3, the first one past the kept rows
    assertEquals(
      plan("--(A:A=\"\")", 2).map(_.map(_.fold(_ => Nil, TExpr.collectRanges(_).map(_._2.toA1)))),
      Some(List(List("A3:A3")))
    )
  }

  test("only a random draw rules the tail out: TODAY and NOW read one clock") {
    // 2026-10-12 is serial 46307: 4, 5 and every blank (0) are before it, as with a literal
    val clock = Clock.fixedDate(java.time.LocalDate.of(2026, 10, 12))
    def at(formula: String) =
      sheet.evaluateFormula(formula, clock, Some(Workbook(Vector(sheet))), None)
    assertEquals(at("=SUMPRODUCT(--(A:A<TODAY()))"), Right(num(1048576)))
    assertEquals(at("=SUMPRODUCT(--(A:A<46307))"), Right(num(1048576)))
    assertEquals(at("=SUMPRODUCT(--(A:A<NOW()))"), Right(num(1048576)))
    // RAND draws once, so no tail (Excel: 1048574)
    assertEquals(at("=SUMPRODUCT((A:A=\"\")*(RAND()>=0))"), Right(num(0)))
  }

  test("drift: every volatile spec is classified as a draw or a clock read") {
    val volatile = com.tjclp.xl.formula.functions.FunctionRegistry.volatileFunctionNames.toSet
    assert(SumProductTail.ClockReads.subsetOf(volatile), volatile)
    // a new volatile spec lands here, a draw until it is classified
    assertEquals(volatile -- SumProductTail.ClockReads, Set("RAND", "RANDBETWEEN"))
  }

  test("a defined name that draws rules the tail out; one that does not keeps it") {
    val wb = Workbook(Vector(sheet))
      .withDefinedName("draw", "RAND()")
      .withDefinedName("drawtwice", "draw*2")
      .withDefinedName("five", "5")
      .withDefinedName("asof", "TODAY()")
    val clock = Clock.fixedDate(java.time.LocalDate.of(2026, 10, 12))
    def e(formula: String) = sheet.evaluateFormula(formula, clock, Some(wb), None)
    // a draw through a name, and through a name's name: the trimmed sum (Excel: 1048574)
    assertEquals(e("=SUMPRODUCT((A:A=\"\")*(draw>=0))"), Right(num(0)))
    assertEquals(e("=SUMPRODUCT((A:A=\"\")*(drawtwice>=0))"), Right(num(0)))
    // a constant and a clock read through a name keep the tail
    assertEquals(e("=SUMPRODUCT(--(A:A<five))"), Right(num(1048575)))
    assertEquals(e("=SUMPRODUCT(--(A:A<asof))"), Right(num(1048576)))
  }

  test("a generation builds the name verdicts once and rebuilds for another name table") {
    val memo = new com.tjclp.xl.formula.eval.Evaluator.AggregateMemo
    var builds = 0
    val absent: (SheetName, Option[SheetName], String) => com.tjclp.xl.formula.eval.NameWalk.Reach =
      (_, _, _) => com.tjclp.xl.formula.eval.NameWalk.Reach.Absent
    def build(wb: Workbook) =
      builds += 1
      absent
    val wb = Workbook(Vector(sheet)).withDefinedName("draw", "RAND()")
    memo.namesReachingDraw(wb, build)
    // the same names and sheets with other cells: the same generation's table
    memo.namesReachingDraw(wb.put(sheet.put(ref"Z9", num(1))), build)
    assertEquals(builds, 1)
    memo.namesReachingDraw(wb.withDefinedName("five", "5"), build)
    assertEquals(builds, 2)
    // a recalculation reads the cached verdicts: a name that draws still rules the tail out
    val book = Workbook(
      Vector(
        sheet,
        Sheet(SheetName.unsafe("Out"))
          .put(ref"A1", CellValue.Formula("SUMPRODUCT((T!A:A=\"\")*(draw>=0))", None))
          .put(ref"A2", CellValue.Formula("SUMPRODUCT(--(T!A:A<five))", None))
          .put(ref"A3", CellValue.Formula("SUMPRODUCT((T!A:A=\"\")*(draw>=0))", None))
      )
    ).withDefinedName("draw", "RAND()").withDefinedName("five", "5")
    val result = book.recalculate()
    assert(result.isClean, result.errors.map(_.render).mkString("; "))
    val out = SheetName.unsafe("Out")
    assertEquals(result.evaluated(out)(ref"A1"), num(0))
    assertEquals(result.evaluated(out)(ref"A2"), num(1048575))
    assertEquals(result.evaluated(out)(ref"A3"), num(0))
  }

  test("whole rows: the blank line can sit before the used columns") {
    // C1:D1 filled, row 2 empty: the bound keeps columns C:D, so the blank line is column A
    val right = Sheet(SheetName.unsafe("R")).put(ref"C1", num(1)).put(ref"D1", num(2))
    assertEquals(eval("=SUMPRODUCT(--(1:1=\"\"))", right), Right(num(16382)))
    assertEquals(eval("=SUMPRODUCT(1:1)", right), Right(num(3)))
    val row = CellRange.parse("1:1").fold(e => fail(e), identity)
    val tail = SumProductTail
      .of(List(row), (None, Some((Column.from0(2), Column.from0(3)))))
      .getOrElse(fail("columns C:D kept, so a tail"))
    assertEquals((tail.count, tail.kept, tail.alongRows), (16382L, 2L, false))
    assertEquals(tail.line(row), CellRange(ARef.from0(0, 0), ARef.from0(0, 0)))
    // COUNTIFS over two whole rows: one shape, one bound, so the trimmed counts agree (Excel's
    // rule; LibreOffice 24.2's whole-row COUNTIF reads no blank cell)
    assertEquals(eval("=COUNTIFS(1:1,\"\",2:2,\"\")", right), Right(num(16382)))
  }

  test("a selector that may pick a bounded range beside a whole column has no tail") {
    // A1 = 0, B1:B5 = 1..5, C1:C5 = 10..50: the used rows are 1-5, the bounded branch is 5 rows,
    // so the extent alone would let the tail through; the plan declines it on its own
    val base = (1 to 5).foldLeft(Sheet(SheetName.unsafe("S")).put(ref"A1", num(0))) { (s, i) =>
      s.put(ARef.from0(1, i - 1), num(i.toDouble)).put(ARef.from0(2, i - 1), num(10.0 * i))
    }
    assertEquals(eval("=SUMPRODUCT(IF(A1>0,B:B,C1:C5))", base), Right(num(150)))
    assertEquals(
      eval("=SUMPRODUCT(IF(A1>0,B:B,C1:C5))", base.put(ref"A1", num(1))),
      Right(num(15))
    )
    @SuppressWarnings(Array("org.wartremover.warts.AsInstanceOf"))
    val args = FormulaParser.parse("=SUMPRODUCT(IF(A1>0,B:B,C1:C5))") match
      case Right(call: TExpr.Call[?]) => call.args.asInstanceOf[List[ArgSpec.SumProductArg]]
      case other => fail(s"not a SUMPRODUCT call: $other")
    val column = CellRange.parse("B:B").fold(e => fail(e), identity)
    val tail = SumProductTail
      .of(List(column), (Some((Row.from0(0), Row.from0(4))), None))
      .getOrElse(fail("rows 1-5 kept, so a tail"))
    assertEquals(SumProductTail.plan(tail, args, 5, _ => true), None)
  }

  test("#750: a whole-axis array outside SUMPRODUCT keeps every blank cell, as Excel does") {
    // A1 = 4, A2 = 5, B1 = 1: an array formula over whole columns has their declared shape, and
    // every blank cell takes part (a blank is "" and 0)
    assertEquals(eval("=SUM((A:B=\"\")*1)"), Right(num(2097149)))
    assertEquals(eval("=SUM((A:XFD=\"\")*1)"), Right(num(17179869181d)))
    assertEquals(eval("=ROWS(A:A*1)"), Right(num(1048576)))
    assertEquals(eval("=COLUMNS(1:1*1)"), Right(num(16384)))
    assertEquals(eval("=SUMPRODUCT((A:A>0)*1)"), Right(num(2)))
    assertEquals(eval("=COUNT(A:A*1)"), Right(num(1048576)))
    assertEquals(eval("=SUM(IF(A:A=\"\",1,0))"), Right(num(1048574)))
    assertEquals(eval("=MAX(A:A-10)"), Right(num(-5)))
    assertEquals(eval("=MIN(A:A-10)"), Right(num(-10)))
    assertEquals(eval("=AND(A:A>=0)"), Right(CellValue.Bool(true)))
    assertEquals(eval("=OR(A:B>4)"), Right(CellValue.Bool(true)))
    // a positionless whole-axis array collapses to its top-left value, as `=A1:B3` does
    assertEquals(eval("=A:XFD"), Right(num(4)))
    assertEquals(eval("=R:KHI"), Right(num(0)))
  }

  test("#750: a whole axis times a vector keeps a fill by column (or row), exactly, as Excel") {
    // A:A*{1,2,3} is 1,048,576 × 3 and varies by column outside the populated rows: its box (the
    // two filled rows) and one fill value per column, never 3,145,728 cells. Every value is
    // LibreOffice 24.2's (array-entered)
    assertEquals(eval("=SUM(A:A*{1,2,3})"), Right(num(54)))
    assertEquals(eval("=SUM((A:A=\"\")*{1,2,3})"), Right(num(6291444)))
    assertEquals(eval("=SUM((A:A=\"\")*{10,20})"), Right(num(31457220)))
    assertEquals(eval("=SUM(A:A+{1,2,3})"), Right(num(6291483)))
    assertEquals(eval("=ROWS(A:A*{1,2,3})"), Right(num(1048576)))
    assertEquals(eval("=COLUMNS(A:A*{1,2,3})"), Right(num(3)))
    assertEquals(eval("=SUMPRODUCT((A:A=\"\")*{1,2,3})"), Right(num(6291444)))
    assertEquals(eval("=SUMPRODUCT(A:A*{1,2,3})"), Right(num(54)))
    assertEquals(eval("=SUM({1;2;3}*(1:1))"), Right(num(30)))
    assertEquals(eval("=AND(A:A*{1,2,3}>=0)"), Right(CellValue.Bool(true)))
    assertEquals(eval("=OR(A:A*{1,2,3}>14)"), Right(CellValue.Bool(true)))
    assertEquals(eval("=COUNT(A:A*{1,2,3})"), Right(num(3145728)))
    // COUNTBLANK takes a reference, not an array (#731)
    assertEquals(eval("=COUNTBLANK(A:A*{1,2,3})"), Right(CellValue.Error(CellError.Value)))
    assertEquals(eval("=MAX(A:A*{1,2,3})"), Right(num(15)))
    assertEquals(eval("=MIN(A:A*{1,2,3})"), Right(num(0)))
    assertEquals(eval("=MAX((A:A=\"\")*{10,20})"), Right(num(20)))
    assertEquals(eval("=AVERAGE(A:A*{1,2,3})"), Right(num(0.0000171661376953125)))
    assertEquals(eval("=LET(x,A:A*{1,2,3},INDEX(x,2,3))"), Right(num(15)))
    assertEquals(eval("=LET(x,A:A*{1,2,3},INDEX(x,1048576,3))"), Right(num(0)))
    assertEquals(eval("=LET(x,A:A*{1,2,3},SUM(INDEX(x,0,3)))"), Right(num(27)))
    // a positionless whole-axis array collapses to its top-left value
    assertEquals(eval("=A:A*{1,2,3}"), Right(num(4)))
    // the first error in row-major order wins, whichever part of the array holds it
    assertEquals(eval("=SUM(A:A/{1,0,2})"), Right(CellValue.Error(CellError.Div0)))
  }

  test("#750: a whole row times a whole column is exact while its populated band fits") {
    // (1:1="")*(A:A="") is 1,048,576 × 16,384: one value per column outside A's two filled rows,
    // and those two rows (32,768 cells) cell by cell. 16,382 blank columns × 1,048,574 blank rows;
    // LibreOffice 24.2 refuses the 17-billion-cell matrix (Err:538), Excel runs out of resources
    assertEquals(eval("=SUM((1:1=\"\")*(A:A=\"\"))"), Right(num(17177739268d)))
    // a band of 100 rows × 100 columns: A's 100 rows across every column (1,638,400 cells) are
    // computed, one value per column below them; 16,284 blank columns × 1,048,476 blank rows
    val wide = (0 until 100).foldLeft(sheet)((s, r) => s.put(ARef.from0(0, r), num(1)))
    val square = (0 until 100).foldLeft(wide)((s, c) => s.put(ARef.from0(c, 0), num(1)))
    assertEquals(eval("=SUM((1:1=\"\")*(A:A=\"\"))", square), Right(num(17073383184d)))
    // past the box bound along both axes (1,100 rows × 16,384 columns, 20 columns × 1,048,576
    // rows, both over 16,777,216 cells) it is refused, never built
    val tall = (0 until 1100).foldLeft(sheet)((s, r) => s.put(ARef.from0(0, r), num(1)))
    val wider = (0 until 20).foldLeft(tall)((s, c) => s.put(ARef.from0(c, 0), num(1)))
    eval("=SUM((1:1=\"\")*(A:A=\"\"))", wider) match
      case Left(err) =>
        assert(err.message.contains("16,777,216-cell bound on its computed box"), err.message)
      case Right(v) => fail(s"expected the loud bound, got $v")
  }

  test("#750: a lifted call that draws per element draws for every cell, never one fill") {
    // IFERROR's fallback is evaluated per element: one shared draw would make every blank row's
    // RAND() equal; a million independent draws sum to about half a million
    eval("=SUM(IFERROR(A:A/0,RAND()))") match
      case Right(CellValue.Number(n)) => assert(n > 1000 && n < 1048576, n.toString)
      case other => fail(s"expected a sum, got $other")
    // per cell past the limit is refused, never built
    assert(eval("=SUM(IFERROR(A:B/0,RAND()))").isLeft)
  }

  // ===== #755: a whole column computed by INDEX or `:` =====

  /**
   * #755's book: data stops at row 3 and A2 is blank (A1=1, A3=3; B1:B3 = 10, 20, 30). The Excel
   * values are from #755's report (arcaputo3); 1048574 is A2 plus the 1048573 rows below row 3.
   */
  private val computed: Sheet =
    Sheet(SheetName.unsafe("T"))
      .put(ref"A1", num(1))
      .put(ref"A3", num(3))
      .put(ref"B1", num(10))
      .put(ref"B2", num(20))
      .put(ref"B3", num(30))

  test("#755: a whole column INDEX selects counts its blank rows past the used range") {
    assertEquals(eval("=SUMPRODUCT(--(A:A=\"\"))", computed), Right(num(1048574)))
    assertEquals(eval("=SUMPRODUCT(--(INDEX(A:A,0)=\"\"))", computed), Right(num(1048574)))
    assertEquals(eval("=SUMPRODUCT(--(INDEX(A:A,0,1)=\"\"))", computed), Right(num(1048574)))
    assertEquals(eval("=SUMPRODUCT(--ISBLANK(INDEX(A:A,0)))", computed), Right(num(1048574)))
  }

  test("#755: a range from a cell to INDEX of the column's last row counts them too") {
    assertEquals(
      eval("=SUMPRODUCT(--(A1:INDEX(A:A,1048576)=\"\"))", computed),
      Right(num(1048574))
    )
  }

  test("#755: a computed whole column times a value column stays the trimmed sum") {
    // the blank rows contribute 0 (Excel: 20)
    assertEquals(eval("=SUMPRODUCT((A:A=\"\")*INDEX(B:B,0))", computed), Right(num(20)))
    assertEquals(eval("=SUMPRODUCT((INDEX(A:A,0)=\"\")*B:B)", computed), Right(num(20)))
    assertEquals(eval("=SUMPRODUCT(INDEX(A:A,0),INDEX(B:B,0))", computed), Right(num(100)))
  }

  test("#755: INDEX's column, another sheet's column and a range of two INDEXes count too") {
    // not checked in Excel: each is the same count as its written range, every row below 3 blank
    val other = Sheet(SheetName.unsafe("O")).put(ref"A1", num(1)).put(ref"A3", num(3))
    val run = evalIn(Workbook(Vector(computed, other)), computed)
    // B1:B3 are filled: the 1048573 rows below
    assertEquals(run("=SUMPRODUCT(--(INDEX(A:B,0,2)=\"\"))"), Right(num(1048573)))
    assertEquals(run("=SUMPRODUCT(--(INDEX(O!A:A,0)=\"\"))"), Right(num(1048574)))
    assertEquals(
      run("=SUMPRODUCT(--(INDEX(A:A,1):INDEX(A:A,1048576)=\"\"))"),
      Right(num(1048574))
    )
    assertEquals(run("=SUMPRODUCT(--(INDEX(1:1,0)=\"\"))"), Right(num(16382)))
    assertEquals(run("=SUMPRODUCT(--(INDEX(A:A,0)=\"\"),--(B:B=\"\"))"), Right(num(1048573)))
  }

  test("#755: a computed range from below row 1 counts as its written edge range (#746)") {
    // A2:A1048576 is 1048575 rows with only A3 filled: 1048574, as the written range gives
    assertEquals(eval("=SUMPRODUCT(--(A2:A1048576=\"\"))", computed), Right(num(1048574)))
    assertEquals(
      eval("=SUMPRODUCT(--(A2:INDEX(A:A,1048576)=\"\"))", computed),
      Right(num(1048574))
    )
    assertEquals(
      eval("=SUMPRODUCT(--(INDEX(A2:A1048576,0)=\"\"))", computed),
      Right(num(1048574))
    )
    // beside a written edge range of the same rows, the value column's blank rows add 0
    assertEquals(
      eval("=SUMPRODUCT((A2:A1048576=\"\")*INDEX(B2:B1048576,0))", computed),
      Right(num(20))
    )
  }

  test("#755: on a one-row used range, INDEX over an edge range reads blank on the tail") {
    // only A2 and B2 filled: every blank row of A pairs with a blank B, so the product is 0
    // (#746's LIMITATIONS note; not checked in Excel). Before #755 the tail read INDEX at B2's
    // value and counted 7 for each of the 1048574 blank rows
    val one = Sheet(SheetName.unsafe("S")).put(ref"A2", num(1)).put(ref"B2", num(7))
    assertEquals(
      eval("=SUMPRODUCT(--(A2:A1048576=\"\")*INDEX(B2:B1048576,0))", one),
      Right(num(0))
    )
    assertEquals(
      eval("=SUMPRODUCT(--(A2:A1048576=\"\")*(B2:INDEX(B:B,1048576)))", one),
      Right(num(0))
    )
  }

  test("#755 limit: a computed whole column only evaluation can place keeps the trimmed sum") {
    // Excel counts every blank row (1048574); xl counts the used rows' blank, A2 (LIMITATIONS)
    assertEquals(eval("=SUMPRODUCT(--(OFFSET(A:A,0,0)=\"\"))", computed), Right(num(1)))
    assertEquals(eval("=SUMPRODUCT(--(INDIRECT(\"A:A\")=\"\"))", computed), Right(num(1)))
    // an INDEX position the formula's own cell gives is placed only at evaluation (review of
    // #881): in C5, A5:A1048576 is every row blank in Excel (1048572); xl reads the used rows,
    // here A5 alone, as origin/main does
    val placedRow = computed.put(
      ref"C5",
      CellValue.Formula("SUMPRODUCT(--(INDEX(A:A,ROW()):A1048576=\"\"))", None)
    )
    assertEquals(
      placedRow.evaluateCell(ref"C5", Clock.system, Some(Workbook(Vector(placedRow)))),
      Right(num(1))
    )
    // a LET-bound computed column stays computed: the trimmed sum, A2 (origin/main's answer)
    assertEquals(
      eval("=SUMPRODUCT(LET(t,INDEX(A:A,0),--(t=\"\")))", computed),
      Right(num(1))
    )
    // ROW beside it reads positions, as beside a written whole column: no tail
    assertEquals(eval("=SUMPRODUCT((INDEX(A:A,0)=\"\")*ROW(A:A))", computed), Right(num(2)))
  }

  test("#755: a LET binding read in a range slot stays the reference it computes") {
    // review of #881 (A1=4, A2=5, B1=10): MAX(t) is MAX(B:B), 10, so every row of A, blank
    // included, is below it: 1048576, as origin/main gives. Rewriting the binding to B:B moved it
    // onto the blank line, where MAX read one blank cell
    assertEquals(
      eval("=SUMPRODUCT(LET(t,INDEX(B:B,0),--(A:A<MAX(t))))", sheet.put(ref"B1", num(10))),
      Right(num(1048576))
    )
  }

  test("#755: a placed formula counts the same") {
    val placed = computed.put(ref"G9", CellValue.Formula("SUMPRODUCT(--(INDEX(A:A,0)=\"\"))", None))
    assertEquals(
      placed.evaluateCell(ref"G9", Clock.system, Some(Workbook(Vector(placed)))),
      Right(num(1048574))
    )
  }

  test("#755: a computed reference in a range slot beside a whole column keeps the tail") {
    // review book (A1=4, A2=5, B1=1): the slot reads one fixed reference, as SUM(B:B) does, so
    // every blank row of A adds SUM(B:B) (Excel's rule, as for the written range: 1048574 rows)
    assertEquals(eval("=SUMPRODUCT((A:A=\"\")*SUM(B:B))"), Right(num(1048574)))
    assertEquals(eval("=SUMPRODUCT((A:A=\"\")*SUM(INDEX(B:B,0)))"), Right(num(1048574)))
    assertEquals(eval("=SUMPRODUCT((A:A=\"\")*MAX(INDEX(B:B,0)))"), Right(num(1048574)))
    assertEquals(eval("=SUMPRODUCT((A:A=\"\")*COUNTA(INDEX(B:B,0)))"), Right(num(1048574)))
    assertEquals(eval("=SUMPRODUCT((A:A=\"\")*COUNTIF(INDEX(B:B,0),1))"), Right(num(1048574)))
  }

  test("#755: the plan reads a computed reference with a known range as that range") {
    // an argument as SUMPRODUCT holds it, rewritten and printed back
    def written(argument: String): String =
      FormulaParser.parse(s"=$argument") match
        case Right(expr) =>
          com.tjclp.xl.formula.printer.FormulaPrinter.printFileForm(
            SumProductTail.writtenReferences(expr)
          )
        case Left(err) => fail(s"$argument: $err")
    // the range written in its cell form: A:A is A1:A1048576
    assertEquals(written("--(INDEX(A:A,0)=\"\")"), "--(A1:A1048576=\"\")")
    assertEquals(written("--(A1:INDEX(A:A,1048576)=\"\")"), "--(A1:A1048576=\"\")")
    // inside a range slot the call stays: SUM reads it as one fixed reference
    assertEquals(written("(A:A=\"\")*SUM(INDEX(B:B,0))"), "(A:A=\"\")*SUM(INDEX(B:B,0))")
    // a position read from a cell, or OFFSET, stays computed
    assertEquals(written("--(INDEX(A:A,B1)=\"\")"), "--(INDEX(A:A,B1)=\"\")")
    assertEquals(written("--(OFFSET(A:A,0,0)=\"\")"), "--(OFFSET(A:A,0,0)=\"\")")
    // review of #881: ROW() and COLUMN() read the formula's own cell, which the fold does not know
    assertEquals(
      written("--(INDEX(A:A,ROW()):A1048576=\"\")"),
      "--(INDEX(A:A,ROW()):A1048576=\"\")"
    )
    assertEquals(written("--(INDEX(A:B,0,COLUMN())=\"\")"), "--(INDEX(A:B,0,COLUMN())=\"\")")
    // review of #881: a LET binding stays computed, since the body may read it in a range slot
    assertEquals(
      written("LET(t,INDEX(B:B,0),--(A:A<MAX(t)))"),
      "LET(t,INDEX(B:B,0),--(A:A<MAX(t)))"
    )
  }
