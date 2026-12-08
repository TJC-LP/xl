package com.tjclp.xl.formula

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.{CellError, CellValue}
import com.tjclp.xl.formula.eval.{ArrayResult, EvalError, Evaluator}
import com.tjclp.xl.formula.graph.QualifiedGraph
import com.tjclp.xl.formula.graph.DependencyGraph.QualifiedRef
import com.tjclp.xl.formula.parser.FormulaParser
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.{DefinedName, Workbook}
import munit.FunSuite

/**
 * #942: a defined name whose definition is a union of references (`nmU` =
 * `Sheet1!$B$1,Sheet1!$D$1`, stored without parentheses as Excel writes it) reads as the areas it
 * names wherever several areas are accepted — the variadic aggregates, AREAS, INDEX's area_num — in
 * a plain cell and in an array formula alike. In a value position it is `#VALUE!`, as a written
 * union is.
 */
class UnionDefinedNameSpec extends FunSuite:

  private def num(i: Int): CellValue = CellValue.Number(BigDecimal(i))
  private def formula(expr: String): CellValue = CellValue.Formula(expr, None)
  private val value = CellValue.Error(CellError.Value)

  // B1 = 7, C1 = 1, D1 = 5 (the merge oracle's f12-05 grid)
  private val sheet1 = Sheet(SheetName.unsafe("Sheet1"))
    .put(ARef.from0(1, 0), num(7))
    .put(ARef.from0(2, 0), num(1))
    .put(ARef.from0(3, 0), num(5))

  private val book = Workbook(sheet1)
    .withDefinedName("nmU", "Sheet1!$B$1,Sheet1!$D$1")
    .withDefinedName("nmP", "(Sheet1!$B$1,Sheet1!$D$1)")
    .withDefinedName("nmV", "nmU")

  private def plain(f: String, wb: Workbook = book): Either[String, CellValue] =
    wb.evaluateFormula(f, "Sheet1").left.map(_.message)

  /** The formula as an array formula, its 1×1 result unwrapped. */
  @SuppressWarnings(Array("org.wartremover.warts.AsInstanceOf"))
  private def array(f: String, wb: Workbook = book): Either[EvalError, Any] =
    FormulaParser
      .parse(f)
      .left
      .map(e => EvalError.EvalFailed(e.toString, None))
      .flatMap(expr =>
        Evaluator.arrayInstance.eval(
          expr.asInstanceOf[TExpr[Any]],
          wb.sheets.head,
          workbook = Some(wb)
        )
      )
      .map {
        case a: ArrayResult if a.rows == 1 && a.cols == 1 => a(0, 0)
        case other => other
      }

  private def bothModes(f: String, expected: CellValue): Unit =
    assertEquals(plain(f), Right(expected), s"plain $f")
    val arrayValue = array(f) match
      case Right(n: BigDecimal) => Right(CellValue.Number(n))
      case Right(c: CellValue) => Right(c)
      case Left(EvalError.ErrorValue(e, _)) => Right(CellValue.Error(e))
      case other => Left(other.toString)
    assertEquals(arrayValue, Right(expected), s"array $f")

  // ===== The definition parses =====

  test("a top-level union definition parses to the parenthesised union's tree") {
    assertEquals(
      FormulaParser.parseDefinition("Sheet1!$B$1,Sheet1!$D$1"),
      FormulaParser.parse("(Sheet1!$B$1,Sheet1!$D$1)")
    )
    assertEquals(
      FormulaParser.parseDefinition("=Sheet1!$B$1,Sheet1!$D$1"),
      FormulaParser.parse("(Sheet1!$B$1,Sheet1!$D$1)")
    )
  }

  test("every text parse accepts parses the same; other failures keep parse's diagnosis") {
    for text <- List("Sheet1!$B$1:$C$2", "Sheet1!$B$1*2", "OFFSET(Sheet1!$B$1,0,1)", "nmU") do
      assertEquals(FormulaParser.parseDefinition(text), FormulaParser.parse(text), text)
    // values are no union: the cell formula's own error stands
    for text <- List("1,2", "Sheet1!$B$1,", "SUM(") do
      assert(FormulaParser.parseDefinition(text).isLeft, text)
      assertEquals(FormulaParser.parseDefinition(text), FormulaParser.parse(text), text)
  }

  test("a cell formula still refuses a top-level union") {
    assert(FormulaParser.parse("=B1,D1").isLeft)
  }

  // ===== The consumers that take several areas read every area =====

  test("SUM, COUNT, AVERAGE, MAX over a union name: plain cell and array formula (#942)") {
    bothModes("=SUM(nmU)", num(12)) // Excel for Mac 16.115 (merge oracle f12-05 F1 before merge)
    bothModes("=COUNT(nmU)", num(2))
    bothModes("=AVERAGE(nmU)", num(6))
    bothModes("=MAX(nmU)", num(7))
    bothModes("=SUM(nmU,1)", num(13)) // several arguments take the per-argument fold
  }

  test("a parenthesised union definition reads the same") {
    bothModes("=SUM(nmP)", num(12))
  }

  test("AREAS and INDEX's area_num over a union name") {
    bothModes("=AREAS(nmU)", num(2))
    bothModes("=INDEX(nmU,1,1,2)", num(5))
    bothModes("=INDEX(nmU,1,1,1)", num(7))
  }

  test("a name chained to a union name reads its areas") {
    bothModes("=SUM(nmV)", num(12))
    bothModes("=AREAS(nmV)", num(2))
  }

  test("a name whose intersection body names several areas reads them all") {
    // (A1:B2,C1:D2) A1:D1 is A1:B1 and C1:D1: B1 + C1 + D1
    val wb = book.withDefinedName("nmJ", "(Sheet1!$A$1:$B$2,Sheet1!$C$1:$D$2) Sheet1!$A$1:$D$1")
    assertEquals(plain("=SUM(nmJ)", wb), Right(num(13)))
    assertEquals(plain("=AREAS(nmJ)", wb), Right(num(2)))
  }

  test("a reader's LET names do not reach a union name's body") {
    // inside LET, nmK's own reference to nmU still names the workbook name, not the binding
    val wb = book.withDefinedName("nmK", "nmU,Sheet1!$C$1")
    assertEquals(plain("=LET(nmU,100,SUM(nmK))", wb), Right(num(13)))
  }

  test("in a value position a union name is #VALUE!, as a written union is") {
    bothModes("=nmU", value)
    bothModes("=nmU+1", value)
    assertEquals(plain("=(B1,D1)"), Right(value))
  }

  test("COUNTBLANK takes one range: a union name is #VALUE!, as a written union is") {
    bothModes("=COUNTBLANK(nmU)", value)
    bothModes("=COUNTBLANK((B1,D1))", value)
  }

  test("a union name whose areas are on two sheets is #VALUE!") {
    val wb = Workbook(sheet1, Sheet(SheetName.unsafe("Sheet2")).put(ARef.from0(1, 0), num(3)))
      .withDefinedName("nmX", "Sheet1!$B$1,Sheet2!$B$1")
    assertEquals(plain("=SUM(nmX)", wb), Right(value))
  }

  test("a union name that contains itself is an error, never a hang") {
    val wb = book.withDefinedName("nmC", "Sheet1!$B$1,nmC")
    plain("=SUM(nmC)", wb) match
      case Right(CellValue.Error(_)) | Left(_) => ()
      case other => fail(s"a self-containing union name must fail, got $other")
    array("=AREAS(nmC)", wb) match
      case Right(CellValue.Error(_)) | Left(_) => ()
      case other => fail(s"a self-containing union name must fail, got $other")
  }

  test("a sheet-scoped union name reads its unqualified areas on its own sheet") {
    val sheet2 = Sheet(SheetName.unsafe("Sheet2"))
      .put(ARef.from0(1, 0), num(100))
      .put(ARef.from0(3, 0), num(20))
    val wb = Workbook(sheet1, sheet2)
    val scoped = wb.copy(metadata =
      wb.metadata.copy(definedNames =
        wb.metadata.definedNames :+ DefinedName("nmS", "$B$1,$D$1", localSheetId = Some(1))
      )
    )
    assertEquals(plain("=SUM(Sheet2!nmS)", scoped), Right(num(120)))
  }

  test("a sheet-scoped union name's computed areas evaluate on its defining sheet") {
    val sheet2 = Sheet(SheetName.unsafe("Sheet2"))
      .put(ARef.from0(1, 0), num(100))
      .put(ARef.from0(3, 0), num(20))
    def scopedTo1(names: DefinedName*) =
      val wb = Workbook(sheet1, sheet2)
      wb.copy(metadata = wb.metadata.copy(definedNames = wb.metadata.definedNames ++ names))
    val local = scopedTo1(
      DefinedName("nmC", "OFFSET(Sheet1!$A$1,0,3)", localSheetId = Some(0)),
      DefinedName("nmU", "Sheet1!$B$1,nmC", localSheetId = Some(0)),
      // an unqualified computed area reads the defining sheet's cells, not the reader's
      DefinedName("nmO", "OFFSET($A$1,0,3)", localSheetId = Some(0)),
      DefinedName("nmW", "$B$1,nmO", localSheetId = Some(0))
    )
    def fromSheet2(f: String, wb: Workbook) = wb.evaluateFormula(f, "Sheet2").left.map(_.message)
    // B1 + D1 on Sheet1 = 7 + 5, read from Sheet2
    assertEquals(fromSheet2("=SUM(Sheet1!nmU)", local), Right(num(12)))
    assertEquals(fromSheet2("=SUM(Sheet1!nmW)", local), Right(num(12)))
    assertEquals(fromSheet2("=AREAS(Sheet1!nmU)", local), Right(num(2)))
    // a workbook-scoped nmC (Sheet2!B1 = 100) does not shadow the defining sheet's own nmC
    val shadowed = scopedTo1(
      DefinedName("nmC", "Sheet2!$B$1"),
      DefinedName("nmC", "OFFSET(Sheet1!$A$1,0,3)", localSheetId = Some(0)),
      DefinedName("nmU", "Sheet1!$B$1,nmC", localSheetId = Some(0))
    )
    assertEquals(fromSheet2("=SUM(Sheet1!nmU)", shadowed), Right(num(12)))
  }

  // ===== A name reused on several paths expands once, and the area count is bounded =====

  /**
   * Tier_1 = Tier_2,Tier_2; …; the last = Sheet1!$B$1 — Tier_1 denotes 2^(depth-1) copies of B1.
   */
  private def diamond(depth: Int): Workbook =
    val names = (1 until depth).map(i => DefinedName(s"Tier_$i", s"Tier_${i + 1},Tier_${i + 1}")) :+
      DefinedName(s"Tier_$depth", "Sheet1!$B$1")
    val wb = Workbook(sheet1.put(ARef.from0(5, 0), formula("=SUM(Tier_1)")))
    wb.copy(metadata = wb.metadata.copy(definedNames = wb.metadata.definedNames ++ names))

  test("a diamond of union names within the area limit sums every copy") {
    // depth 4: 8 copies of B1 (7)
    assertEquals(plain("=SUM(Tier_1)", diamond(4)), Right(num(56)))
    assertEquals(plain("=AREAS(Tier_1)", diamond(4)), Right(num(8)))
  }

  test("a deep diamond of union names is an error at once, not a hang") {
    val wb = diamond(30) // 2^29 areas
    val started = System.nanoTime()
    val result = plain("=SUM(Tier_1)", wb)
    val failed = result match
      case Left(_) | Right(CellValue.Error(_)) => true
      case _ => false
    assert(failed, result.toString)
    val recalc = wb.recalculate()
    val f1 = recalc.workbook.sheets.head.cells.get(ARef.from0(5, 0)).map(_.value)
    assert(
      !f1.exists {
        case CellValue.Formula(_, Some(CellValue.Number(_)), _) => true
        case _ => false
      },
      f1.toString
    )
    val seconds = (System.nanoTime() - started) / 1e9
    assert(seconds < 5.0, s"took $seconds s")
  }

  test("a workbook-scoped union name expands per reading sheet within one reference") {
    // read from Sheet2: nmTop = Sheet1!nmA,nmW, Sheet1's nmA = nmW, nmW = nmX,nmX, and nmX is
    // Sheet3!A1 on Sheet1 but Sheet3!B1 on Sheet2. nmW expands once per sheet: 2*A1 + 2*B1
    val sheet2 = Sheet(SheetName.unsafe("Sheet2"))
    val sheet3 = Sheet(SheetName.unsafe("Sheet3"))
      .put(ARef.from0(0, 0), num(1))
      .put(ARef.from0(1, 0), num(10))
    val base = Workbook(sheet1, sheet2, sheet3)
    val wb = base.copy(metadata =
      base.metadata.copy(definedNames =
        base.metadata.definedNames ++ Vector(
          DefinedName("nmTop", "Sheet1!nmA,nmW"),
          DefinedName("nmA", "nmW", localSheetId = Some(0)),
          DefinedName("nmW", "nmX,nmX"),
          DefinedName("nmX", "Sheet3!$A$1", localSheetId = Some(0)),
          DefinedName("nmX", "Sheet3!$B$1", localSheetId = Some(1))
        )
      )
    )
    assertEquals(wb.evaluateFormula("=SUM(nmTop)", "Sheet2").left.map(_.message), Right(num(22)))
  }

  test("a union name that draws a random area draws anew at each reference to it") {
    // F1:F10 = 1, 2, 4, …, 512; RndB = one random cell of F1:F10 plus blank A20; RndA = RndB,RndB.
    // Reusing the first draw would make every SUM twice one power of two; two draws mostly differ
    val powers = (0 until 10).foldLeft(sheet1)((s, i) => s.put(ARef.from0(5, i), num(1 << i)))
    val base = Workbook(powers)
      .withDefinedName("RndB", "OFFSET(Sheet1!$F$1,RANDBETWEEN(0,9),0),Sheet1!$A$20")
      .withDefinedName("RndA", "RndB,RndB")
    def twoOfOne(v: CellValue): Boolean = v match
      case CellValue.Number(n) => n > 0 && n.isValidInt && (n.toInt & (n.toInt - 1)) == 0
      case _ => false
    val sums = (1 to 40).map(_ => plain("=SUM(RndA)", base))
    assert(sums.forall(_.isRight), sums.toString)
    assert(sums.exists(_.exists(v => !twoOfOne(v))), s"every sum reused one draw: $sums")
  }

  test("a union name whose computed area reads the name again is a cycle, not a stack overflow") {
    val wb = book.withDefinedName("nmR", "Sheet1!$B$1,OFFSET(Sheet1!$A$1,0,AREAS(nmR))")
    Vector("=SUM(nmR)", "=AREAS(nmR)").foreach { f =>
      val result = plain(f, wb)
      val diagnosis = result match
        case Left(message) => message
        case Right(other) => other.toString
      assert(!diagnosis.toLowerCase.contains("stack"), s"$f: $diagnosis")
      assert(
        result.isLeft || result.exists {
          case CellValue.Error(_) => true
          case _ => false
        },
        s"$f: $diagnosis"
      )
    }
  }

  // ===== Recalculation orders a union name's precedents first =====

  test("recalculate() computes a union name's formula precedents before its reader") {
    val calc = Sheet(SheetName.unsafe("Sheet1"))
      .put(ARef.from0(1, 0), formula("=3+4")) // B1 = 7
      .put(ARef.from0(3, 0), formula("=B1-2")) // D1 = 5
      .put(ARef.from0(5, 0), formula("=SUM(nmU)")) // F1
    val result = Workbook(calc).withDefinedName("nmU", "Sheet1!$B$1,Sheet1!$D$1").recalculate()
    assert(result.isClean, s"expected a clean recalc, got ${result.errors.map(_.render)}")
    val f1 = result.workbook.sheets.head.cells.get(ARef.from0(5, 0)).map(_.value)
    assertEquals(f1.collect { case CellValue.Formula(_, cached, _) => cached }, Some(Some(num(12))))
  }

  test("the dependency graph carries an edge from a union name's reader to every area") {
    val calc = sheet1.put(ARef.from0(5, 0), formula("=SUM(nmU)"))
    val wb = Workbook(calc).withDefinedName("nmU", "Sheet1!$B$1,Sheet1!$D$1")
    val s1 = SheetName.unsafe("Sheet1")
    val edges = QualifiedGraph.of(wb).precedentsOf(QualifiedRef(s1, ARef.from0(5, 0)))
    assert(edges.contains(QualifiedRef(s1, ARef.from0(1, 0))), s"F1 -> B1 missing: $edges")
    assert(edges.contains(QualifiedRef(s1, ARef.from0(3, 0))), s"F1 -> D1 missing: $edges")
    assert(!edges.contains(QualifiedRef(s1, ARef.from0(2, 0))), s"F1 must not read C1: $edges")
  }
