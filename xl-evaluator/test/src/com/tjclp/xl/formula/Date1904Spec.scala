package com.tjclp.xl.formula

import java.time.LocalDate

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.cells.{CellValue, DateSystem}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.styles.numfmt.NumFmt
import com.tjclp.xl.workbooks.{Workbook, WorkbookMetadata}
import munit.FunSuite

/**
 * #970: in a 1904-system workbook (`<workbookPr date1904="1"/>`) every serial is a 1904 serial, as
 * in Excel: the file's stored serials, the ones xl computes, and the serial of a date cell, a date
 * xl returns or date text. 2028-01-01 is 1904 serial 45291 and 1900 serial 46753.
 */
class Date1904Spec extends FunSuite:

  private val name = SheetName.unsafe("S")
  private val jan1Serial1904 = BigDecimal(45291)

  private def date(y: Int, m: Int, d: Int): CellValue =
    CellValue.DateTime(LocalDate.of(y, m, d).atStartOfDay())

  // the issue's book: A the flows, B1 the file's 1904 serial for 2028-01-01, B2 a date cell
  private val sheet = Sheet(name)
    .put(ref"A1", CellValue.Number(BigDecimal(-1000)))
    .put(ref"A2", CellValue.Number(BigDecimal(1100)))
    .put(ref"B1", CellValue.Number(jan1Serial1904))
    .put(ref"B2", date(2028, 12, 31))

  private def book(s: Sheet, date1904: Boolean): Workbook =
    Workbook(s).copy(metadata = WorkbookMetadata(date1904 = date1904))

  private def eval1904(formula: String, s: Sheet = sheet): XLResult[CellValue] =
    s.evaluateFormula(formula, workbook = Some(book(s, date1904 = true)))

  private def assertNumber(result: XLResult[CellValue], expected: Double, clue: String): Unit =
    result match
      case Right(CellValue.Number(n)) => assertEqualsDouble(n.toDouble, expected, 1e-9, clue)
      case other => fail(s"$clue: expected $expected, got $other")

  test("the issue: a stored 1904 serial and a date cell are 365 days apart") {
    assertNumber(eval1904("=B2-B1"), 365, "=B2-B1")
    assertNumber(eval1904("=XIRR(A1:A2,B1:B2)"), 0.1, "XIRR")
    assertNumber(eval1904("=XNPV(0.1,A1:A2,B1:B2)"), 0.0, "XNPV")
    assertNumber(eval1904("=DATEDIF(B1,B2,\"D\")"), 365, "DATEDIF")
  }

  test("a stored serial reads as its 1904 date in a date slot") {
    assertNumber(eval1904("=YEAR(B1)"), 2028, "YEAR")
    assertNumber(eval1904("=MONTH(B1)"), 1, "MONTH")
    assertNumber(eval1904("=DAY(B1)"), 1, "DAY")
    assertNumber(eval1904("=YEAR(0)"), 1904, "serial 0 is 1904-01-01")
  }

  test("dates xl computes are 1904 serials") {
    assertNumber(eval1904("=DATE(2028,1,1)+0"), 45291, "DATE")
    assertNumber(eval1904("=DATE(2028,1,1)-B1"), 0, "DATE minus the stored serial")
    assertNumber(eval1904("=B2+0"), 45656, "a date cell's serial")
    assertNumber(eval1904("=EDATE(B1,12)-B1"), 366, "EDATE over a stored serial")
  }

  test("date text is the 1904 serial it spells") {
    assertNumber(eval1904("=DATEVALUE(\"1/1/2028\")"), 45291, "DATEVALUE")
    assertNumber(eval1904("=VALUE(\"1/1/2028\")"), 45291, "VALUE")
    assertNumber(eval1904("=\"1/1/2028\"+0"), 45291, "text in arithmetic")
    assertNumber(eval1904("=DATEVALUE(\"1/1/1904\")"), 0, "the 1904 epoch")
  }

  test("criteria compare a date cell by its 1904 serial") {
    assertNumber(eval1904("=COUNTIF(B1:B2,\">=\"&B1)"), 2, "COUNTIF over mixed dates")
    assertNumber(eval1904("=COUNTIF(B1:B2,45656)"), 1, "COUNTIF on the date cell's serial")
  }

  private def assertError(result: XLResult[CellValue], clue: String): Unit =
    result match
      case Right(CellValue.Error(_)) | Left(_) => ()
      case other => fail(s"$clue: expected #NUM!, got $other")

  test("TEXT prints a 1904 serial as its 1904 date") {
    val epoch = sheet.put(ref"C1", date(1904, 1, 1))
    assertEquals(eval1904("=TEXT(\"12/31/2028\",\"yyyy\")"), Right(CellValue.Text("2028")))
    assertEquals(
      eval1904("=TEXT(DATE(2028,1,1)+0,\"m/d/yyyy\")"),
      Right(CellValue.Text("1/1/2028"))
    )
    assertEquals(eval1904("=TEXT(B1,\"yyyy-mm-dd\")"), Right(CellValue.Text("2028-01-01")))
    assertEquals(eval1904("=TEXT(B2,\"0\")"), Right(CellValue.Text("45656")))
    assertEquals(eval1904("=TEXT(B1,\"0.0\")"), Right(CellValue.Text("45291.0")))
    assertEquals(eval1904("=TEXT(C1,\"0\")", epoch), Right(CellValue.Text("0")))
    val timed = sheet
      .put(ref"C2", CellValue.DateTime(LocalDate.of(2028, 12, 31).atTime(14, 24)))
      .put(ref"C3", CellValue.DateTime(LocalDate.of(2028, 12, 31).atTime(10, 1)))
    assertEquals(eval1904("=TEXT(C2,\"h:mm\")", timed), Right(CellValue.Text("14:24")))
    assertEquals(eval1904("=TEXT(C3,\"h:mm\")", timed), Right(CellValue.Text("10:01")))
    assertEquals(eval1904("=TEXT(C2,\"0.0\")", timed), Right(CellValue.Text("45656.6")))
  }

  test("TEXT General prints a date cell's 1904 serial") {
    assertEquals(eval1904("=TEXT(B2,\"General\")"), Right(CellValue.Text("45656")))
    assertEquals(eval1904("=TEXT(B1,\"General\")"), Right(CellValue.Text("45291")))
  }

  test("the workbook display strategy shows serials in the book's system") {
    val fmt = NumFmt.Custom("yyyy-mm-dd")
    val cached = Some(CellValue.Number(BigDecimal(45657)))
    val in1904 = EvaluatingFormulaDisplay.forWorkbook(book(sheet, date1904 = true))
    assertEquals(in1904.formatCached("=B1+366", cached, fmt, sheet), "2029-01-01")
    assertEquals(in1904.format("=DATE(2028,1,1)+0", sheet), "45291")
    val sheetOnly = EvaluatingFormulaDisplay.withClock(Clock.system)
    assertEquals(sheetOnly.formatCached("=B1+366", cached, fmt, sheet), "2024-12-31")
  }

  test("dates outside the 1904 system are #NUM!") {
    assertError(eval1904("=DATE(1903,12,31)+0"), "DATE before 1904-01-01")
    assertNumber(eval1904("=DATE(1904,1,1)+0"), 0, "DATE on the epoch")
    assertError(eval1904("=YEAR(2958000)"), "a serial past 9999-12-31 in 1904")
    assertNumber(eval1904("=YEAR(2957003)"), 9999, "the last 1904 serial")
  }

  test("a date cell on the 1904 epoch is FALSE as a condition") {
    val epoch = sheet.put(ref"C1", date(1904, 1, 1))
    assertEquals(eval1904("=IF(C1,\"y\",\"n\")", epoch), Right(CellValue.Text("n")))
    assertEquals(eval1904("=OR(C1)", epoch), Right(CellValue.Bool(false)))
    assertEquals(eval1904("=OR(C1:C1)", epoch), Right(CellValue.Bool(false)))
    assertEquals(eval1904("=NOT(C1)", epoch), Right(CellValue.Bool(true)))
  }

  test("a TExpr built in code with the public decoders reads in the book's system") {
    import com.tjclp.xl.formula.ast.TExpr
    import com.tjclp.xl.formula.eval.Evaluator
    val wb = Some(book(sheet, date1904 = true))
    assertEquals(
      Evaluator.eval(TExpr.ref(ref"B2", TExpr.decodeNumeric), sheet, workbook = wb),
      Right(BigDecimal(45656))
    )
    assertEquals(
      Evaluator.eval(TExpr.ref(ref"B1", TExpr.decodeAsDate), sheet, workbook = wb),
      Right(LocalDate.of(2028, 1, 1))
    )
    // without a workbook the decoders keep the 1900 system
    assertEquals(
      Evaluator.eval(TExpr.ref(ref"B2", TExpr.decodeNumeric), sheet),
      Right(BigDecimal(46753 + 365))
    )
  }

  test("a 1900 workbook, or none, keeps the 1900 system") {
    val in1900 = sheet.put(ref"B1", CellValue.Number(BigDecimal(46753)))
    assertNumber(
      in1900.evaluateFormula("=B2-B1", workbook = Some(book(in1900, date1904 = false))),
      365,
      "1900 book"
    )
    assertNumber(in1900.evaluateFormula("=DATE(2028,1,1)+0"), 46753, "no workbook")
  }

  test("recalculation caches 1904 serials") {
    val withFormula = sheet.put(ref"C1", CellValue.Formula("=B1+365", None))
    val result = book(withFormula, date1904 = true).recalculate()
    assert(result.isClean, result.errors.map(_.render).mkString("; "))
    assertEquals(result.evaluated(name)(ref"C1"), CellValue.Number(BigDecimal(45656)))
  }

  test("DateSystem converts both ways in each system") {
    val dt = LocalDate.of(2028, 1, 1).atStartOfDay()
    assertEquals(DateSystem.Excel1904.serial(dt), 45291.0)
    assertEquals(DateSystem.Excel1900.serial(dt), 46753.0)
    assertEquals(DateSystem.Excel1904.dateTime(45291.0), dt)
    assertEquals(DateSystem.Excel1900.dateTime(46753.0), dt)
    assertEquals(DateSystem.of(date1904 = true), DateSystem.Excel1904)
  }
