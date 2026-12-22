package com.tjclp.xl.formula

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.{CellError, CellValue}
import com.tjclp.xl.formula.ast.TExpr
import com.tjclp.xl.formula.eval.{ArrayResult, EvalError, Evaluator}
import com.tjclp.xl.formula.functions.{EvalContext, FunctionRegistry}
import com.tjclp.xl.formula.parser.FormulaParser
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook
import munit.FunSuite

/**
 * GH-712: ROW and COLUMN over a reference a function computes. SUMPRODUCT's whole-axis trimming
 * (GH-192) reaches the reference INDEX, a name or another sheet returns, so ROW's array lines up
 * with the operands beside it; the trimming shapes arrays only, never a scalar ROW or COLUMN; and a
 * LET binding read by ROW, COLUMN, ROWS or COLUMNS keeps its reference. The spill and plain-cell
 * cases over literal ranges live in `ArrayLiftingSpec`, the LibreOffice table in
 * `PlainCellIntersectionSpec`.
 */
class RowColumnArraySpec extends FunSuite:
  private def number(n: Int): CellValue = CellValue.Number(BigDecimal(n))
  private def text(s: String): CellValue = CellValue.Text(s)
  private def column(values: CellValue*): ArrayResult = ArrayResult(values.toVector.map(Vector(_)))
  private val sheet = (1 to 3).foldLeft(Sheet(SheetName.unsafe("Data"))) { (s, i) =>
    s.put(ARef.from0(0, i - 1), number(i))
      .put(ARef.from0(1, i - 1), number(i * 10))
  }

  private def array(formula: String): XLResult[CellValue] =
    sheet.evaluateFormula(formula, Clock.system, Some(Workbook(sheet)), None)

  private def plain(formula: String): XLResult[CellValue] =
    val placed = sheet.put(ref"H9", CellValue.Formula(formula, None))
    placed.evaluateCell(ref"H9", Clock.system, Some(Workbook(placed)))

  private def parse(formula: String): TExpr[?] =
    FormulaParser.parse(formula).fold(e => fail(s"parse failed: $e"), identity)

  /** `evala`'s raw value: the formula as an array, unspilled. */
  private def evala(formula: String): Either[EvalError, Any] =
    Evaluator.arrayInstance.eval(parse(formula), sheet, Clock.system, Some(Workbook(sheet)), None)

  /** `evala`'s spill: the cells the result occupies when anchored at H1. */
  private def spill(formula: String): XLResult[Vector[CellValue]] =
    sheet.evaluateArrayFormula(formula, ref"H1", Clock.system, Some(Workbook(sheet))).map {
      (spilled, range) => range.cells.map(at => spilled(at).value).toVector
    }

  // ===== SUMPRODUCT bounds computed references (GH-712, GH-192) =====

  test("SUMPRODUCT bounds ROW of a computed whole-column reference consistently") {
    assertEquals(array("=SUMPRODUCT(A:A,ROW(INDEX(A:A,0)))"), Right(number(14)))
  }

  test("SUMPRODUCT bounds COLUMN of a computed whole-row reference consistently") {
    assertEquals(array("=SUMPRODUCT(1:1,COLUMN(INDEX(1:1,0)))"), Right(number(21)))
  }

  test("computed positions preserve leading blanks, empty extents, and the INDEX origin") {
    val offset = Sheet(SheetName.unsafe("Offset"))
      .put(ref"A2", number(2))
      .put(ref"A3", number(3))
    assertEquals(
      offset.evaluateFormula("=SUMPRODUCT(A:A,ROW(INDEX(A:A,0)))"),
      Right(number(13))
    )
    assertEquals(
      offset.evaluateFormula("=SUMPRODUCT(ROW(INDEX(A:A,2)))"),
      Right(number(2))
    )
    assertEquals(
      Sheet(SheetName.unsafe("Empty")).evaluateFormula("=SUMPRODUCT(A:A,ROW(INDEX(A:A,0)))"),
      Right(number(0))
    )
  }

  test("a computed reference spanning the whole axis is bounded like the literal one") {
    // OFFSET and INDIRECT computing A1:A1048576 or A1:XFD1 are whole axes by geometry, so they take
    // the shared extent as A:A does, and SUMPRODUCT sums 1*1 + 2*2 + 3*3, as Excel does
    assertEquals(array("=SUMPRODUCT(A:A,ROW(OFFSET(A1,0,0,1048576,1)))"), Right(number(14)))
    assertEquals(array("=SUMPRODUCT(A:A,ROW(INDIRECT(\"A1:A1048576\")))"), Right(number(14)))
    assertEquals(array("=SUMPRODUCT(1:1,COLUMN(OFFSET(A1,0,0,1,16384)))"), Right(number(21)))
    // one row short of the edge is a different shape, in Excel too (#VALUE!)
    assertEquals(
      array("=SUMPRODUCT(A:A,ROW(OFFSET(A1,0,0,1048575,1)))"),
      Right(CellValue.Error(CellError.Value))
    )
  }

  test("computed positions use SUMPRODUCT's shared cross-sheet extent") {
    val other = Sheet(SheetName.unsafe("Other")).put(ref"A5", number(5))
    val wb = Workbook(sheet, other)
    assertEquals(
      sheet.evaluateFormula("=SUMPRODUCT(A:A,ROW(INDEX(Other!A:A,0)))", Clock.system, Some(wb)),
      Right(number(14))
    )
  }

  test(
    "only ROW and COLUMN take SUMPRODUCT's bounds on their reference; ROWS and COLUMNS keep it"
  ) {
    val flagged = FunctionRegistry.all.filter(_.flags.boundsReferenceAxis).map(_.name).toSet
    assertEquals(flagged, Set("ROW", "COLUMN"))
    // one rule for the static trimming and the evaluator: lifted calls and the axis readers
    val entering = FunctionRegistry.all.filter(_.flags.entersArrayRangeBounds).map(_.name).toSet
    assert(Set("ROW", "COLUMN", "ABS", "MATCH").subsetOf(entering), entering)
    assert(Set("ROWS", "COLUMNS", "MAX", "COUNT", "IF").intersect(entering).isEmpty, entering)
    val trim = (_: Option[SheetName], range: CellRange) =>
      if range.isFullColumn then CellRange(ref"A5", ref"A7") else range
    assertEquals(TExpr.transformRanges(parse("=ROW(A:A)"), trim), parse("=ROW(A5:A7)"))
    assertEquals(TExpr.transformRanges(parse("=COLUMN(A:A)"), trim), parse("=COLUMN(A5:A7)"))
    assertEquals(TExpr.transformRanges(parse("=ROWS(A:A)"), trim), parse("=ROWS(A:A)"))
    assertEquals(TExpr.transformRanges(parse("=COLUMNS(A:A)"), trim), parse("=COLUMNS(A:A)"))
  }

  // ===== The trimming shapes arrays only: a scalar ROW or COLUMN is the reference's own =====

  /** Data from A5:A7 and C1:E1, so the used range starts at neither row 1 nor column A. */
  private val offsetGrid = List[(ARef, CellValue)](
    ref"A5" -> number(1),
    ref"A6" -> number(2),
    ref"A7" -> number(3),
    ref"C1" -> number(1),
    ref"D1" -> number(2),
    ref"E1" -> number(3)
  ).foldLeft(Sheet(SheetName.unsafe("Grid"))) { case (s, (at, v)) => s.put(at, v) }

  private def gridCell(formula: String, at: ARef): XLResult[CellValue] =
    val placed = offsetGrid.put(at, CellValue.Formula(formula, None))
    placed.evaluateCell(at, Clock.system, Some(Workbook(placed)))

  test("a plain cell's ROW(A:A) and COLUMN(1:1) are 1 wherever the used range starts") {
    assertEquals(gridCell("=ROW(A:A)", ref"H9"), Right(number(1)))
    assertEquals(gridCell("=COLUMN(1:1)", ref"H9"), Right(number(1)))
    assertEquals(gridCell("=ROW(A:A)+0", ref"H9"), Right(number(1)))
    assertEquals(gridCell("=COLUMN(1:1)*1", ref"H9"), Right(number(1)))
  }

  /** Column A filled from row 5 only: the used extent is rows 5..7. */
  private val rowsFrom5 = (5 to 7).foldLeft(Sheet(SheetName.unsafe("Rows"))) { (s, r) =>
    s.put(ARef.from0(0, r - 1), number(r - 4))
  }

  private def rowsCell(sheet: Sheet, formula: String, at: ARef): XLResult[CellValue] =
    val placed = sheet.put(at, CellValue.Formula(formula, None))
    placed.evaluateCell(at, Clock.system, Some(Workbook(placed)))

  test("a precedent's plain ROW(A:A) read inside SUMPRODUCT is 1, not the first used row") {
    // B6 evaluates as its own plain formula while SUMPRODUCT trims A:A to rows 5..7
    val withPrecedent = rowsFrom5.put(ref"B6", CellValue.Formula("=ROW(A:A)", None))
    assertEquals(rowsCell(withPrecedent, "=SUMPRODUCT((A:A>0)*B6)", ref"B7"), Right(number(3)))
    assertEquals(rowsCell(rowsFrom5, "=SUMPRODUCT((A:A>0)*ROW(A:A))", ref"B6"), Right(number(18)))
  }

  test("GH-732: a lone position array counts the whole axis, including unused cells") {
    val fullRows = CellValue.Number(BigDecimal(549756338176L))
    val fullColumns = number(134225920)
    for grid <- List(rowsFrom5, Sheet(SheetName.unsafe("Blank"))) do
      def sp(formula: String) = rowsCell(grid, formula, ref"H9")
      assertEquals(sp("=SUMPRODUCT(ROW(A:A))"), Right(fullRows))
      assertEquals(sp("=SUMPRODUCT(ROW(INDEX(A:A,0)))"), Right(fullRows))
      assertEquals(sp("=SUMPRODUCT(COLUMN(1:1))"), Right(fullColumns))
      assertEquals(sp("=SUMPRODUCT(ROW(A5:A7))"), Right(number(18)))
      assertEquals(sp("=SUMPRODUCT(COLUMN(C1:E1))"), Right(number(12)))
      assertEquals(sp("=SUMPRODUCT(ROW())"), Right(number(9)))
  }

  test("GH-732: resolve the sheet before summing positions, even on an empty sheet") {
    val other = Sheet(SheetName.unsafe("Other"))
    def sp(formula: String) =
      rowsFrom5.evaluateFormula(formula, Clock.system, Some(Workbook(rowsFrom5, other)), None)
    assertEquals(sp("=SUMPRODUCT(COLUMN(Other!1:1))"), Right(number(134225920)))
    assert(sp("=SUMPRODUCT(ROW(Missing!A:A))").isLeft)
  }

  test("GH-732: an error endpoint is not a full position array") {
    for (arg, error) <- List(
        "#REF!:INDEX(A:A,0)" -> CellError.Ref,
        "(A:A,#REF!)" -> CellError.Value,
        "INDEX((A:A,#REF!),0)" -> CellError.Ref
      )
    do
      val out = rowsCell(rowsFrom5, s"=SUMPRODUCT(ROW($arg))", ref"B6")
      assertEquals(out, Right(CellValue.Error(error)), arg)
  }

  test("a scalar ROW or COLUMN ignores SUMPRODUCT's shared bounds") {
    // No formula reaches this today: every evaluator that carries the bounds is in array mode.
    // The invariant is pinned on the context directly so a future scalar sub-evaluation inside
    // SUMPRODUCT cannot pick up the used extent.
    val trimmed = Some((_: CellRange) => CellRange(ref"C5", ref"E7"))
    val scalar = EvalContext(
      offsetGrid,
      Clock.system,
      None,
      [A] => (_: TExpr[A]) => Left(EvalError.EvalFailed("unused", None)),
      _ => Left(EvalError.EvalFailed("unused", None)),
      operands = EvalContext.Operands(
        arrayMode = false,
        referenceArg = None,
        selectsReference = false,
        arrayRangeBounds = trimmed
      )
    )
    def scalarCall(formula: String): Either[EvalError, Any] = parse(formula) match
      case call: TExpr.Call[?] => call.spec.eval(call.args, scalar)
      case other => fail(s"expected a call, got $other")
    assertEquals(scalarCall("=ROW(A:A)"), Right(BigDecimal(1)))
    assertEquals(scalarCall("=COLUMN(1:1)"), Right(BigDecimal(1)))
    // the same bounds in array mode do trim: rows 5..7 and columns C..E
    val arrayMode = scalar.copy(operands = scalar.operands.copy(arrayMode = true))
    def arrayCall(formula: String): Either[EvalError, Any] = parse(formula) match
      case call: TExpr.Call[?] => call.spec.eval(call.args, arrayMode)
      case other => fail(s"expected a call, got $other")
    assertEquals(arrayCall("=ROW(A:A)"), Right(column(number(5), number(6), number(7))))
    assertEquals(
      arrayCall("=COLUMN(1:1)"),
      Right(ArrayResult(Vector(Vector(number(3), number(4), number(5)))))
    )
  }

  // ===== The runtime trimming follows the static path: nested shape readers see every row =====

  test("MAX, MIN and COUNT of ROW(A:A) nested in SUMPRODUCT see the whole column, as in Excel") {
    // (A:A>0) has three TRUEs (rows 5..7); MAX(ROW(A:A)) and COUNT(ROW(A:A)) are 1,048,576 and
    // MIN(ROW(A:A)) is 1 in Excel and LibreOffice, not the used extent's 7, 3 and 5
    val wholeColumn = 3 * 1048576
    def sp(formula: String) = rowsCell(rowsFrom5, formula, ref"B6")
    assertEquals(sp("=SUMPRODUCT((A:A>0)*MAX(ROW(A:A)))"), Right(number(wholeColumn)))
    assertEquals(sp("=SUMPRODUCT((A:A>0)*COUNT(ROW(A:A)))"), Right(number(wholeColumn)))
    assertEquals(sp("=SUMPRODUCT((A:A>0)*MIN(ROW(A:A)))"), Right(number(3)))
    assertEquals(sp("=SUMPRODUCT((A:A>0)*MAX(ROW(INDEX(A:A,0))))"), Right(number(wholeColumn)))
    assertEquals(sp("=SUMPRODUCT(MAX(ROW(A:A)))"), Right(number(1048576)))
    // COLUMN over a whole row: (1:1>0) has three TRUEs (C1:E1), MAX(COLUMN(1:1)) is 16,384
    assertEquals(
      gridCell("=SUMPRODUCT((1:1>0)*MAX(COLUMN(1:1)))", ref"H9"),
      Right(number(3 * 16384))
    )
    // ROW's array as SUMPRODUCT's own element source still lines up: 5 + 6 + 7
    assertEquals(sp("=SUMPRODUCT((A:A>0)*ROW(A:A))"), Right(number(18)))
    assertEquals(sp("=SUMPRODUCT((A:A>0)*ROW(INDEX(A:A,0)))"), Right(number(18)))
  }

  test("a named formula read inside SUMPRODUCT evaluates whole, outside the trimming") {
    def at(formula: String) =
      val placed = rowsFrom5.put(ref"B6", CellValue.Formula(formula, None))
      val named = Workbook(placed)
        .withDefinedName("nmMax", "MAX(ROW(Rows!$A:$A))")
        .withDefinedName("nmCount", "COUNT(ROW(Rows!$A:$A))")
      placed.evaluateCell(ref"B6", Clock.system, Some(named))
    assertEquals(at("=SUMPRODUCT((A:A>0)*nmMax)"), Right(number(3 * 1048576)))
    assertEquals(at("=SUMPRODUCT((A:A>0)*nmCount)"), Right(number(3 * 1048576)))
  }

  // ===== A union is no single reference =====

  test("ROW and COLUMN of a union are #VALUE!, as in Excel") {
    val value = CellValue.Error(CellError.Value)
    assertEquals(plain("=ROW((A1,A3))"), Right(value))
    assertEquals(plain("=COLUMN((A1,B1))"), Right(value))
    assertEquals(plain("=IFERROR(ROW((A1,A3)),\"err\")"), Right(text("err")))
    assertEquals(plain("=ERROR.TYPE(COLUMN((A1,B1)))"), Right(number(3)))
    assertEquals(array("=SUMPRODUCT(ROW((A1,A3)))"), Right(value))
    evala("=ROW((A1:A2,A3))") match
      case Left(EvalError.ErrorValue(CellError.Value, _)) => ()
      case other => fail(s"expected #VALUE!, got $other")
    // an intersection that leaves one area is an ordinary reference
    assertEquals(plain("=ROW(A1:B3 B2:C3)"), Right(number(2)))
  }

  // ===== LET keeps the reference ROW, COLUMN, ROWS and COLUMNS read =====

  test("ROW keeps the reference of an INDEX result bound by LET in array mode") {
    assertEquals(array("=LET(chosen,INDEX(B1:B3,2),ROW(chosen))"), Right(number(2)))
  }

  test("LET keeps references for both coordinates and shape inspection") {
    assertEquals(array("=LET(chosen,INDEX(A1:B3,2,0),COLUMN(chosen))"), Right(number(1)))
    assertEquals(array("=LET(chosen,INDEX(B:B,0),ROWS(chosen))"), Right(number(1048576)))
    assertEquals(array("=LET(chosen,INDEX(1:1,0),COLUMNS(chosen))"), Right(number(16384)))
  }

  test("one LET binding read as a value and as a shape: r*2 + ROWS(r) is {5;7;9}") {
    // Excel: r is A1:A3, r*2 is {2;4;6}, ROWS(r) is 3
    assertEquals(
      evala("=LET(r,OFFSET(A1,0,0,3),r*2+ROWS(r))"),
      Right(column(number(5), number(7), number(9)))
    )
    assertEquals(
      evala("=LET(r,OFFSET(A1,0,0,3),SUM(r)+ROWS(r)+COLUMNS(r))"),
      Right(BigDecimal(10))
    )
    assertEquals(
      evala("=LET(r,INDEX(A1:B3,0,2),r+ROW(r))"),
      Right(column(number(11), number(22), number(33)))
    )
  }

  test("a ROWS term beside an operand binding leaves the operand's values unchanged") {
    // A1:A3 = 1,2,3 and B1:B3 = 10,20,30: SUM(s*2) is 120 with or without ROWS(r) (3)
    assertEquals(evala("=LET(r,A1:A3,s,B1:B3,SUM(s*2))"), Right(BigDecimal(120)))
    assertEquals(evala("=LET(r,A1:A3,s,B1:B3,ROWS(r)+SUM(s*2))"), Right(BigDecimal(123)))
    assertEquals(
      evala("=LET(r,OFFSET(A1,0,0,3),s,OFFSET(B1,0,0,3),SUM(s*2))"),
      Right(BigDecimal(120))
    )
    assertEquals(
      evala("=LET(r,OFFSET(A1,0,0,3),s,OFFSET(B1,0,0,3),ROWS(r)+SUM(s*2))"),
      Right(BigDecimal(123))
    )
    assertEquals(
      evala("=LET(r,OFFSET(A1,0,0,3),s,OFFSET(B1,0,0,3),s*2+ROWS(r))"),
      Right(column(number(23), number(43), number(63)))
    )
  }

  test("a reference consumer under unary minus, plus, percent or a nested LET keeps the binding") {
    assertEquals(evala("=LET(r,INDEX(A1:A3,2),-ROW(r))"), Right(BigDecimal(-2)))
    assertEquals(
      evala("=LET(r,INDEX(A1:B3,0,1),-ROW(r))"),
      Right(column(number(-1), number(-2), number(-3)))
    )
    assertEquals(evala("=LET(r,INDEX(A1:A3,3),+ROW(r))"), Right(BigDecimal(3)))
    assertEquals(evala("=LET(r,INDEX(A1:A3,3),ROW(r)%)"), Right(BigDecimal("0.03")))
    assertEquals(evala("=LET(r,INDEX(A1:A3,2),n,-COLUMN(r),n)"), Right(BigDecimal(-1)))
    assertEquals(evala("=LET(r,INDEX(A1:A3,2),LET(s,1,ROW(r)+s))"), Right(BigDecimal(3)))
    assertEquals(plain("=LET(r,INDEX(A1:A3,2),-ROW(r))"), Right(number(-2)))
  }

  // ===== Consumers that lift over ROW's array (#732) =====

  test("#732: ADDRESS and CHOOSE's index lift over ROW's array under evala") {
    // Excel 365 (the issue's table): {"$A$1";"$A$2";"$A$3"} and {"a";"b";"c"}
    assertEquals(
      spill("=ADDRESS(ROW(A1:A3),1)"),
      Right(Vector(text("$A$1"), text("$A$2"), text("$A$3")))
    )
    assertEquals(
      spill("=CHOOSE(ROW(A1:A3),\"a\",\"b\",\"c\")"),
      Right(Vector(text("a"), text("b"), text("c")))
    )
    assertEquals(
      spill("=CHOOSE(COLUMN(A1:C1),\"a\",\"b\",\"c\")"),
      Right(Vector(text("a"), text("b"), text("c")))
    )
    assertEquals(
      spill("=ADDRESS(1,COLUMN(A1:C1))"),
      Right(Vector(text("$A$1"), text("$B$1"), text("$C$1")))
    )
  }

  test("#732: CHOOSE over an array index picks element by element, broadcasting its values") {
    // {1,2} against two columns is the two columns side by side (3x2)
    assertEquals(
      spill("=CHOOSE({1,2},A1:A3,B1:B3)"),
      Right(Vector(1, 10, 2, 20, 3, 30).map(number))
    )
    assertEquals(array("=SUM(CHOOSE({1,2},A1:A3,B1:B3))"), Right(number(66)))
    // a scalar value repeats; an index past the values, or below 1, is #VALUE! at its position
    assertEquals(
      spill("=CHOOSE({1;2;3},\"x\",A1:A3)"),
      Right(Vector(text("x"), number(2), CellValue.Error(CellError.Value)))
    )
    assertEquals(
      spill("=CHOOSE({0;1.9},\"a\",\"b\")"),
      Right(Vector(CellValue.Error(CellError.Value), text("a")))
    )
    // an error index is that error; a 1x1 index selects lazily as before
    assertEquals(
      spill("=CHOOSE({1;#N/A},\"a\",\"b\")"),
      Right(Vector(text("a"), CellValue.Error(CellError.NA)))
    )
    assertEquals(spill("=CHOOSE({2},\"a\",\"b\")"), Right(Vector(text("b"))))
    // a plain cell keeps one value (the formula's legacy reading)
    assertEquals(plain("=CHOOSE(ROW(A1:A3),\"a\",\"b\",\"c\")"), Right(text("a")))
  }

  test("#732: an array formula's scalar CHOOSE index is evaluated once") {
    final class CountingRng extends Rng:
      @SuppressWarnings(Array("org.wartremover.warts.Var"))
      var draws: Int = 0
      def nextDouble(): Double =
        draws += 1
        0.5
    val rng = CountingRng()
    val result: Either[EvalError, Any] = Evaluator
      .arrayInstance(rng)
      .eval(parse("=CHOOSE(INT(RAND()*2)+1,\"a\",\"b\")"), sheet, Clock.system, None, None)
    assertEquals(result, Right("b"))
    assertEquals(rng.draws, 1)
    // a fractional index truncates and an error index is that error, as in the scalar path
    assertEquals(evala("=CHOOSE(1.9,\"a\",\"b\")"), Right("a"))
    assertEquals(
      spill("=CHOOSE(NA(),\"a\",\"b\")"),
      Right(Vector(CellValue.Error(CellError.NA)))
    )
  }

  test("#732: OFFSET over an array of offsets is #VALUE! under evala, as in Excel 365") {
    // Excel spills #VALUE! over the inputs' shape (Excel for Mac 16.115: three cells)
    val value = CellValue.Error(CellError.Value)
    assertEquals(spill("=OFFSET(A1,ROW(A1:A3),0)"), Right(Vector(value, value, value)))
    assertEquals(spill("=OFFSET(A1,0,0,{1;2})"), Right(Vector(value, value)))
    // an error input keeps its own code
    assertEquals(spill("=OFFSET(A1,NA(),0)"), Right(Vector(CellValue.Error(CellError.NA))))
    // scalar inputs are unchanged, and a plain cell reads one value as before
    assertEquals(spill("=OFFSET(A1,ROW(A2),0)"), Right(Vector(number(3))))
    assertEquals(plain("=OFFSET(A1,ROW(A1:A3),0)"), Right(number(2)))
  }

  test("#732: only a root OFFSET spills #VALUE!; under N each offset is read (#1116)") {
    // A plain cell evaluates SUMPRODUCT's arguments in array mode, where N reads each offset
    // (A1+A2+A3, #1116); a plain cell's SUM does not, and reads the first. Excel for Mac 16.115
    // gives 6 and 1. More cases in `OffsetArrayInputsSpec`.
    assertEquals(plain("=SUMPRODUCT(N(OFFSET(A1,ROW(A1:A3)-1,0)))"), Right(number(6)))
    assertEquals(plain("=SUM(N(OFFSET(A1,ROW(A1:A3)-1,0)))"), Right(number(1)))
    assertEquals(array("=SUMPRODUCT(N(OFFSET(A1,ROW(A1:A3)-1,0)))"), Right(number(6)))
    // the root case is unchanged
    assertEquals(
      spill("=OFFSET(A1,ROW(A1:A3),0)"),
      Right(Vector.fill(3)(CellValue.Error(CellError.Value)))
    )
  }

  test("typed integer slots over ROW's array under evala: LEFT lifts, SEQUENCE keeps the first") {
    // LEFT lifts its count (a ToInt slot), so each row number is its own count, as in Excel 365
    assertEquals(evala("=LEFT(\"abc\",ROW(A1:A2))"), Right(column(text("a"), text("ab"))))
    // SEQUENCE does not lift: its rows argument collapses to the array's first number (2)
    assertEquals(spill("=SEQUENCE(ROW(A2:A3))"), Right(Vector(number(1), number(2))))
  }

  // ===== An array-mode LET binds references for the whole LET once any term inspects one =====

  test("an unrelated ROWS term does not change what SUM, COUNT and COUNTA read from a binding") {
    // A1:A3 holds TRUE, the text '5 and 7: a reference's SUM skips the logical and the text
    // (7), COUNT counts the number (1), COUNTA every value (3) — the same whether the binding is
    // bound as the reference (the ROWS term present) or as its values (absent)
    val mixed = Sheet(SheetName.unsafe("Mixed"))
      .put(ref"A1", CellValue.Bool(true))
      .put(ref"A2", text("5"))
      .put(ref"A3", number(7))
    def evalaMixed(formula: String): Either[EvalError, Any] =
      Evaluator.arrayInstance.eval(parse(formula), mixed, Clock.system, Some(Workbook(mixed)), None)
    for (fn, expected) <- List("SUM" -> 7, "COUNT" -> 1, "COUNTA" -> 3) do
      val asValues = evalaMixed(s"=LET(r,OFFSET(A1,0,0,3),$fn(r))")
      val asReference = evalaMixed(s"=LET(r,OFFSET(A1,0,0,3),$fn(r)+0*ROWS(Z1))")
      assertEquals(asValues, Right(BigDecimal(expected)), fn)
      assertEquals(asReference, Right(BigDecimal(expected)), fn)
  }

  test("#735: whole-column positions have no retained numeric box") {
    evala("=ROW(A:A)") match
      case Right(ar: ArrayResult) =>
        assertEquals(ar.retainedBoxCells, 0L)
        assertEquals(ar.boxArea, 1048576L)
        assert(ar.isDense)
        assert(ar.hasLazyDenseBox)
        assertEquals((ar.rows, ar.cols), (1048576, 1))
        assertEquals(ar(1048575, 0), number(1048576))
      case other => fail(s"expected array: $other")
  }

  test("#735: position comparisons and arithmetic retain no numeric box") {
    List("=ROW(A:A)>1000000", "=ROW(A:A)*2", "=COLUMN(1:1)=100").foreach { formula =>
      evala(formula) match
        case Right(ar: ArrayResult) =>
          assertEquals(ar.retainedBoxCells, 0L)
          assert(ar.isDense)
          assert(ar.hasLazyDenseBox)
        case other => fail(s"expected array: $other")
    }
    assertEquals(evala("=SUM(ROW(A:A))"), Right(BigDecimal("549756338176")))
  }

  test("#735: LET reusing derived ROW arrays stays bounded and preserves its sum") {
    val levels = 30
    val bindings = (1 to levels)
      .map { i =>
        s"stage_$i,stage_${i - 1}+stage_${i - 1}"
      }
      .mkString(",")
    val formula = s"LET(stage_0,ROW(A1:A16),$bindings,SUM(stage_$levels))"
    assertEquals(evala(formula), Right(BigDecimal(136) * BigDecimal(2).pow(levels)))
  }

  test(
    "#1111: IF and CHOOSE over an array constant lift in a plain cell, as Excel's legacy rule does"
  ) {
    // Excel for Mac 16.115.3, plain cells, A1:A3 = 1,2,3 and B1:B3 = 10,20,30
    val cases = List(
      "=SUM(CHOOSE({1,2},A1:A3,B1:B3))" -> 66,
      "=SUM(CHOOSE({2,1},A1:A3,B1:B3))" -> 66,
      "=SUM(CHOOSE({1,2,1},A1:A3,B1:B3))" -> 72,
      "=SUM(CHOOSE({1,2},A1,B1))" -> 11,
      "=SUM(CHOOSE({1,2},5,7))" -> 12,
      "=MAX(CHOOSE({1,2},A1:A3,B1:B3))" -> 30,
      "=COUNT(CHOOSE({1,2},A1:A3,B1:B3))" -> 6,
      "=SUM(IF({1,0,1},10,20))" -> 40,
      "=SUM(IF({TRUE,FALSE},A1:A2,B1:B2))" -> 33,
      "=SUM(IF({1,0,1},A1:A3,B1:B3))" -> 72,
      "=SUMPRODUCT(IF({1,0,1},A1:A3,B1:B3))" -> 72,
      "=SUM(IFS({TRUE,FALSE},1,{FALSE,TRUE},2))" -> 3,
      "=SUM(IFS({1,0},A1:A3,{0,1},B1:B3))" -> 66,
      "=SUM(IF({1,0},\"a\",1))" -> 1,
      "=SUM(CHOOSE({1,2},CHOOSE({1,2},A1:A3,B1:B3),7))" -> 27
    )
    cases.foreach { (formula, expected) =>
      assertEquals(plain(formula), Right(number(expected)), formula)
    }
    // the same formulas as array formulas, and the neighbours that stay as they were
    assertEquals(array("=SUM(CHOOSE({1,2},A1:A3,B1:B3))"), Right(number(66)))
    assertEquals(plain("=CHOOSE({1,2},A1,B1)"), Right(number(1)))
    assertEquals(plain("=SUM(CHOOSE(2,A1:A3,B1:B3))"), Right(number(60)))
    assertEquals(plain("=SUM(CHOOSE(1+1,A1:A3,B1:B3))"), Right(number(60)))
    // under an operator the call is a value and its range intersects (H9 is outside A1:A3), and
    // an error element or an index past the values is #VALUE!, as Excel
    assertEquals(
      plain("=SUM(CHOOSE({1,2},A1:A3,B1:B3)*2)"),
      Right(CellValue.Error(CellError.Value))
    )
    assertEquals(plain("=SUM(IF({1,0,1},10,20)+1)"), Right(number(11)))
    assertEquals(plain("=SUM(CHOOSE({3,1},A1:A3,B1:B3))"), Right(CellValue.Error(CellError.Value)))
    assertEquals(plain("=SUM(IF({\"a\",1},1,2))"), Right(CellValue.Error(CellError.Value)))
  }

  private def plainAt(at: ARef, formula: String): XLResult[CellValue] =
    val placed = sheet.put(at, CellValue.Formula(formula, None))
    placed.evaluateCell(at, Clock.system, Some(Workbook(placed)))

  test("#1111: only the selector lifts, the branches evaluate as a plain cell evaluates them") {
    // Excel for Mac 16.115.3: a branch that is not a reference intersects (ABS(A1:A3) in row 2
    // reads A2), a reference branch is read whole; outside A1:A3 the intersection is #VALUE!
    assertEquals(plainAt(ref"D2", "=SUM(IF({1,0},ABS(A1:A3),0))"), Right(number(2)))
    assertEquals(plainAt(ref"D2", "=SUM(IF({1,0},ABS(A1:A3),ABS(B1:B3)))"), Right(number(22)))
    assertEquals(plainAt(ref"D3", "=SUM(CHOOSE({1,2},ABS(A1:A3),B1:B3))"), Right(number(69)))
    assertEquals(plain("=SUM(IF({1,0},ABS(A1:A3),0))"), Right(CellValue.Error(CellError.Value)))
    assertEquals(
      plain("=SUM(IFS({1,0},ABS(A1:A3),{0,1},B1:B3))"),
      Right(CellValue.Error(CellError.Value))
    )
    assertEquals(plain("=SUM(IF({1,0},A1:A3*2,B1:B3))"), Right(CellValue.Error(CellError.Value)))
  }

  test("#1111: positions that need the reference keep it (@, LET, ROW, OFFSET, the : operator)") {
    // unchanged from before #1111; xl's own values, not all Excel's (see #1154)
    val unchanged = List(
      "=@CHOOSE({1,2},A1:A3,B1:B3)" -> CellValue.Error(CellError.Value),
      "=@IF({1,0},A1:A3,B1:B3)" -> CellValue.Error(CellError.Value),
      "=SUM(@CHOOSE({1,2},A1:A3,B1:B3))" -> CellValue.Error(CellError.Value),
      "=LET(r,CHOOSE({1,2},A1:A3,B1:B3),SUM(r))" -> number(6),
      "=LET(r,IF({1,0},A1:A3,B1:B3),SUM(r))" -> number(6),
      "=ROW(CHOOSE({1,2},A3:A5,B3:B5))" -> number(3),
      "=SUM(OFFSET(CHOOSE({1,2},A1:A3,B1:B3),0,1))" -> number(60),
      "=SUM(A1:CHOOSE({1,2},A3,B3))" -> number(6)
    )
    unchanged.foreach { (formula, expected) =>
      assertEquals(plain(formula), Right(expected), formula)
    }
  }

  test(
    "#1154: INDEX, VLOOKUP, HLOOKUP and XLOOKUP keep the first element of an array constant"
  ) {
    // Excel for Mac 16.115.3, plain cells over A1:A3 = 1,2,3 and B1:B3 = 10,20,30
    val first = List(
      "=SUM(INDEX(B1:B3,{1,3}))" -> number(10),
      "=SUM(INDEX(B1:B3,{1;3}))" -> number(10),
      "=SUM(INDEX(B1:B3,{3,1}))" -> number(30),
      "=SUM(INDEX(B1:B3,{2,2,2}))" -> number(20),
      "=SUM(INDEX(A1:B3,{1,2},{1,2}))" -> number(1),
      "=SUM(INDEX(A1:B3,0,{1,2}))" -> number(6),
      "=SUM(INDEX(A1:B3,2,{1,2}))" -> number(2),
      "=SUM(INDEX(A1:B3,{1,3},2))" -> number(10),
      "=SUM(INDEX({10,20,30},{1,3}))" -> number(10),
      "=SUM(VLOOKUP({1,2},A1:B3,2,0))" -> number(10),
      "=SUM(VLOOKUP(1,A1:B3,{1,2},0))" -> number(1),
      "=SUM(VLOOKUP(1,A1:B3,2,{0,0}))" -> number(10),
      "=SUM(HLOOKUP({1,2},A1:B3,2,0))" -> number(2),
      "=SUM(XLOOKUP({1,2},A1:A3,B1:B3))" -> number(10)
    )
    first.foreach { (formula, expected) =>
      assertEquals(plain(formula), Right(expected), formula)
    }
  }

  test("#1154: neighbours that lift in a plain cell, and the array formula, are unchanged") {
    val unchanged = List(
      "=SUM(MATCH({1,2},A1:A3,0))" -> number(3),
      "=SUM(XMATCH({1,2},A1:A3))" -> number(3),
      "=SUM(SWITCH(1,1,{5,6},2,0))" -> number(11),
      "=SUM(IF({1,0},A1:A3,B1:B3))" -> number(66)
    )
    unchanged.foreach { (formula, expected) =>
      assertEquals(plain(formula), Right(expected), formula)
    }
    // as array formulas INDEX and VLOOKUP lift over the constant, in Excel and in xl
    assertEquals(evala("=SUM(INDEX(B1:B3,{1,3}))"), Right(BigDecimal(40)))
    assertEquals(evala("=SUM(VLOOKUP({1,2},A1:B3,2,0))"), Right(BigDecimal(30)))
    assertEquals(evala("=SUM(INDEX(A1:B3,{1,2},{1,2}))"), Right(BigDecimal(21)))
  }

  test("#1161: SWITCH over an array constant lifts in a plain cell under an aggregate") {
    // Excel for Mac 16.115.3, plain cells
    val lifted = List(
      "=SUM(SWITCH({1,2},1,5,2,6))" -> number(11),
      "=SUM(SWITCH({1,2},1,\"x\",2,\"y\"))" -> number(0),
      "=SUM(SWITCH(2,{1,2},5,2,6))" -> number(11),
      "=SUM(SWITCH({1;2;3},1,10,2,20,3,30))" -> number(60),
      "=SUM(SWITCH({1,2,9},1,5,2,6,0))" -> number(11)
    )
    lifted.foreach { (formula, expected) =>
      assertEquals(plain(formula), Right(expected), formula)
    }
    // as an array formula it spills the elements, in Excel and in xl
    val na = CellValue.Error(CellError.NA)
    assertEquals(spill("=SWITCH({1,2},1,5,2,6)"), Right(Vector(number(5), number(6))))
    assertEquals(
      spill("=SWITCH({1,2,9},1,5,2,6,0)"),
      Right(Vector(number(5), number(6), number(0)))
    )
    assertEquals(spill("=SWITCH({1,2,9},1,5,2,6)"), Right(Vector(number(5), number(6), na)))
    assertEquals(spill("=SWITCH(2,{1,2},5,2,6)"), Right(Vector(number(6), number(5))))
    assertEquals(spill("=SWITCH(A1:A3,1,5,2,6,0)"), Right(Vector(number(5), number(6), number(0))))
    // an error element is that error at its position; a scalar target keeps the lazy walk
    assertEquals(
      plain("=SUM(SWITCH({1,#N/A},1,5,0))"),
      Right(CellValue.Error(CellError.NA))
    )
    assertEquals(plain("=SWITCH(2,1,5,2,6)"), Right(number(6)))
    assertEquals(plain("=SWITCH(3,1,5,2,6,0)"), Right(number(0)))
  }

  test("#1166: a defined name holding an array constant keeps its first element, as inline") {
    def named(formula: String) =
      val placed = sheet.put(ref"H9", CellValue.Formula(formula, None))
      val wb = Workbook(placed)
        .withDefinedName("Ks", "{1,3}")
        .withDefinedName("Kt", "Ks")
        .withDefinedName("Kc", "{1;3}")
        .withDefinedName("Kr", "Data!$A$1:$A$3")
      placed.evaluateCell(ref"H9", Clock.system, Some(wb))
    // Excel for Mac 16.115.3, plain cells, A1:A3 = 1,2,3 and B1:B3 = 10,20,30
    val first = List(
      "=SUM(INDEX(B1:B3,Ks))" -> number(10),
      "=SUM(INDEX(B1:B3,Kt))" -> number(10),
      "=SUM(INDEX(B1:B3,Kc))" -> number(10),
      "=SUM(XLOOKUP(Ks,A1:A3,B1:B3))" -> number(10),
      "=SUM(VLOOKUP(Ks,A1:B3,2,0))" -> number(10),
      "=SUM(HLOOKUP(Ks,A1:B3,2,0))" -> number(2),
      "=SUM(INDEX(A1:B3,Ks,Ks))" -> number(1)
    )
    first.foreach { (formula, expected) =>
      assertEquals(named(formula), Right(expected), formula)
    }
    // a name holding a range is no array constant: it intersects, as before
    assertEquals(named("=INDEX(B1:B3,Kr)"), Right(CellValue.Error(CellError.Value)))
  }
