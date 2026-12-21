package com.tjclp.xl.formula

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.formula.eval.WorkbookAudit
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.{DefinedName, Workbook, WorkbookMetadata}
import munit.FunSuite

/**
 * #740: `xl audit` notes a whole-column SUMPRODUCT that skips the blank tail (and why), or whose
 * blank row's product is an error. A note, never a finding. The reasons are the evaluator's own
 * ([[com.tjclp.xl.formula.functions.SumProductTail.NoTail]]).
 */
class AuditSumProductTailSpec extends FunSuite:

  private val S = SheetName.unsafe("S")
  private def num(n: BigDecimal): CellValue = CellValue.Number(n)
  private def a1(s: String): ARef = ARef.parse(s).fold(err => fail(err), identity)

  private def audit(formula: String, names: DefinedName*): WorkbookAudit =
    val data = (1 to 3).foldLeft(Sheet(S)) { (s, r) =>
      s.put(a1(s"A$r"), num(r)).put(a1(s"B$r"), num(r * 2)).put(a1(s"C$r"), num(r))
    }
    val sheet = data.put(a1("E1"), CellValue.Formula(formula, Some(num(0))))
    val wb =
      Workbook(Vector(sheet)).copy(metadata = WorkbookMetadata(definedNames = names.toVector))
    WorkbookAudit.of(wb)

  private def notes(formula: String, names: DefinedName*): Vector[String] =
    audit(formula, names*).sumproductTails.map(_._2)

  test("GH-732: a lone whole-axis position sum reads every position") {
    assertEquals(notes("=SUMPRODUCT(ROW(A:A))"), Vector.empty[String])
    assertEquals(notes("=SUMPRODUCT(ROW(INDEX(A:A,0)))"), Vector.empty[String])
    assertEquals(notes("=SUMPRODUCT(COLUMN(1:1))"), Vector.empty[String])
    assertEquals(notes("=SUMPRODUCT((A:A=\"\")*ROW(A:A))").size, 1)
  }

  test("#740: a random draw in a whole-column SUMPRODUCT gets no tail") {
    val n = notes("=SUMPRODUCT(--(A:A=\"\"),RAND()+A:A*0)")
    assertEquals(n.size, 1)
    assert(n.head.contains("random number"), n.head)
    assert(audit("=SUMPRODUCT(--(A:A=\"\"),RAND()+A:A*0)").isClean)
  }

  test("#740: a whole column left whole in a value position (ROW(A:A)) gets no tail") {
    val n = notes("=SUMPRODUCT(--(A:A=\"\"),ROW(A:A))")
    assertEquals(n.size, 1)
    assert(n.head.contains("ROW"), n.head)
  }

  test("#740: a bounded range beside a whole column gets no tail") {
    val n = notes("=SUMPRODUCT(IF(A1>0,B:B,C1:C5))")
    assertEquals(n.size, 1)
    assert(n.head.contains("bounded range"), n.head)
  }

  test("#740: whole columns mixed with whole rows get no tail") {
    val n = notes("=SUMPRODUCT(--(A:A=\"\"),--(1:1=\"\"))")
    assertEquals(n.size, 1)
    assert(n.head.contains("mixed with whole rows"), n.head)
  }

  test("#758: a whole sheet is distinct from mixed axes in blank-tail diagnostics") {
    assertEquals(notes("=SUMPRODUCT((A:XFD=\"\")*1)"), Vector.empty[String])
    assert(notes("=SUMPRODUCT(1/A:XFD)").exists(_.contains("#DIV/0!")))
  }

  test("#758: the audit explains why unproven whole-sheet products use the retained area") {
    List(
      "=SUMPRODUCT(LET(t,A:XFD*1,t/SUM(t)))",
      """=SUMPRODUCT(CHOOSE(1+--(A:XFD=""),7,{1,2;3,4}))""",
      """=SUMPRODUCT(CHOOSE(1+--(A:XFD=""),7,SEQUENCE(2,2)))"""
    ).foreach { formula =>
      val n = notes(formula)
      assert(n.exists(_.contains("same product")), n)
      assert(!n.exists(_.contains("whole column")), n)
    }
    assertEquals(notes("""=LET(factor,2,SUMPRODUCT((A:XFD="")*factor))"""), Vector.empty[String])
  }

  test("#758: the audit distinguishes an enclosing LET array from a scalar at each call") {
    val product = """SUMPRODUCT(CHOOSE(1+--(A:XFD=""),7,x))"""
    val array = "{1,2;3,4}"
    List(
      s"=LET(x,$array,$product)",
      s"=LET(x,SEQUENCE(2,2),$product)",
      s"=LET(source,$array,x,source,$product)",
      s"=LET(x,$array,result,$product,result)",
      s"=LET(x,2,LET(x,$array,$product))",
      s"=LET(x,$array,LET(x,2,$product)+$product)"
    ).foreach { formula =>
      val n = notes(formula)
      assertEquals(n.size, 1, formula)
      assert(n.exists(_.contains("same product")), n)
    }
    assertEquals(notes(s"=LET(x,$array,LET(x,2,$product))"), Vector.empty[String])
    assertEquals(notes(s"=LET(x,2,$product)"), Vector.empty[String])
    assertEquals(notes(s"=LET(x,1+1,$product)"), Vector.empty[String])
    assertEquals(notes(s"=LET(source,2,x,source,$product)"), Vector.empty[String])
    assertEquals(notes("""=SUMPRODUCT(LET(x,2,(A:XFD="")*x))"""), Vector.empty[String])
    assertEquals(notes(s"=LET(x,{2},$product)"), Vector.empty[String])
  }

  test("#740: a tail whose blank row is an error is noted") {
    val n = notes("=SUMPRODUCT(B:B/C:C)")
    assertEquals(n.size, 1)
    assert(n.head.contains("#DIV/0!"), n.head)
  }

  test(
    "#740: a bare range beside an expression is no false error note (blank row's product is 0)"
  ) {
    assertEquals(notes("=SUMPRODUCT(A:A,--(B:B>0))"), Vector.empty[String])
    assertEquals(notes("=SUMPRODUCT(--(B:B>0),A:A)"), Vector.empty[String])
    // the blank row's product with a bare range is an error when the expression's is
    assertEquals(notes("=SUMPRODUCT(A:A,B:B/C:C)").size, 1)
  }

  test("#740: a bare whole column or name beside ROW(A:A) skips rows that add 0: no note") {
    assertEquals(notes("=SUMPRODUCT(A:A,--(ROW(A:A)>1))"), Vector.empty[String])
    assertEquals(notes("=SUMPRODUCT(Col)", DefinedName("Col", "S!$A:$A")), Vector.empty[String])
    assertEquals(
      notes("=SUMPRODUCT(Col,ROW(A:A))", DefinedName("Col", "S!$A:$A")),
      Vector.empty[String]
    )
  }

  test("#740: an edge range that starts below row 1 reads every row: no note") {
    assertEquals(notes("=SUMPRODUCT((A2:A1048576=\"\")*ROW(A2:A1048576))"), Vector.empty[String])
    assertEquals(
      notes("=SUMPRODUCT(--(A2:A1048576=\"\"),RAND()+A2:A1048576*0)"),
      Vector.empty[String]
    )
  }

  test("#740: shapes with a tail, bounded ranges and non-ranges are not noted") {
    List(
      "=SUMPRODUCT(--(A:A=\"\"))",
      "=SUMPRODUCT((A:A>1)*B:B)",
      "=SUMPRODUCT(A1:A3,B1:B3)",
      "=SUMPRODUCT(SUM(A:A))",
      "=SUM(A:A)"
    ).foreach(f => assertEquals(notes(f), Vector.empty[String], f))
  }

  test("#740: restrictTo keeps the sheet's notes and the audit stays clean") {
    val a = audit("=SUMPRODUCT(--(A:A=\"\"),ROW(A:A))")
    assertEquals(a.restrictTo(S).sumproductTails.size, 1)
    assertEquals(a.restrictTo(SheetName.unsafe("Other")).sumproductTails, Vector.empty)
    assert(a.isClean)
  }

  test("#740: the note agrees with what the evaluator does (a tail counted, or the trimmed sum)") {
    val data = (1 to 3).foldLeft(Sheet(S))((s, r) => s.put(a1(s"A$r"), num(r)))
    def value(f: String): CellValue =
      data.evaluateFormula(f).fold(e => fail(e.message), identity)
    // no note: the 1048573 blank rows past the data are counted
    assertEquals(value("=SUMPRODUCT(--(A:A=\"\"))"), num(1048573))
    // noted: ROW(A:A) keeps the trimmed sum, so the blank rows past the data are not counted
    assertEquals(value("=SUMPRODUCT(--(A:A=\"\"),ROW(A:A)^0)"), num(0))
    assertEquals(notes("=SUMPRODUCT(--(A:A=\"\"),ROW(A:A)^0)").size, 1)
  }
