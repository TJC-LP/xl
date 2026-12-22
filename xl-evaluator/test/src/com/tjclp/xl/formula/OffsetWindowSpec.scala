package com.tjclp.xl.formula

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row, SheetName}
import com.tjclp.xl.cells.{CellValue, FormulaKind}
import com.tjclp.xl.formula.AfterEditSyntax.*
import com.tjclp.xl.formula.eval.DependentRecalculation
import com.tjclp.xl.formula.graph.{CompactGraph, DependencyGraph, QualifiedGraph}
import com.tjclp.xl.formula.graph.DependencyGraph.QualifiedRef
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook
import munit.ScalaCheckSuite
import org.scalacheck.Gen
import org.scalacheck.Prop.*

class OffsetWindowSpec extends ScalaCheckSuite:
  private val data = SheetName.unsafe("Data")
  private val calc = SheetName.unsafe("Calc")
  private def num(n: Int): CellValue = CellValue.Number(BigDecimal(n))
  private def formula(text: String): CellValue = CellValue.Formula(text, None)
  private def cached(text: String, n: Int): CellValue = CellValue.Formula(text, Some(num(n)))

  // Pick the base and destination independently across the grid. This exercises large positive
  // and negative offsets without ever expanding a large range.
  private val window = for
    x <- Gen.choose(0, Column.MaxIndex0 - 4)
    y <- Gen.choose(0, Row.MaxIndex0 - 4)
    w <- Gen.choose(1, 4)
    h <- Gen.choose(1, 4)
    left <- Gen.choose(0, Column.MaxIndex0 - 4)
    top <- Gen.choose(0, Row.MaxIndex0 - 4)
    height <- Gen.option(Gen.choose(1, 4))
    width <- Gen.option(Gen.choose(1, 4))
  yield
    val base = CellRange(ARef.from0(x, y), ARef.from0(x + w - 1, y + h - 1))
    val slots = width match
      case None => height.fold("")(n => s",$n")
      case Some(n) => s",${height.fold("")(_.toString)},$n"
    val call = s"OFFSET(${base.toA1},${top - y},${left - x}$slots)"
    val last = ARef.from0(left + width.getOrElse(w) - 1, top + height.getOrElse(h) - 1)
    (call, CellRange(ARef.from0(left, top), last))

  property("#792: the declared window contains every cell OFFSET selects and no others") {
    forAllNoShrink(window) { (call, expected) =>
      val host = ref"XFD1048576"
      val sheet = Sheet(data).put(host, formula(s"SUM($call)"))
      val wb = Workbook(sheet)
      val reader = QualifiedRef(data, host)
      val graph = QualifiedGraph.of(wb)
      val declared = graph
        .declaredPrecedentsOf(reader)
        .flatMap {
          case QualifiedGraph.Node.Cell(q) => Vector(q)
          case QualifiedGraph.Node.Range(r) => r.range.cells.map(QualifiedRef(r.sheet, _)).toVector
        }
        .toSet
      assertEquals(DependencyGraph.dynamicCells(wb), Set.empty[QualifiedRef], call)
      assertEquals(declared, expected.cells.map(QualifiedRef(data, _)).toSet, call)
      // The evaluator's reference consumer supplies the actual origin and size independently.
      def check(fn: String, value: Int): Unit =
        assertEquals(
          sheet.evaluateFormula(s"=$fn($call)", currentCell = Some(host)),
          Right(num(value)),
          call
        )
      check("ROW", expected.rowStart.index1)
      check("COLUMN", expected.colStart.index1)
      check("ROWS", expected.height)
      check("COLUMNS", expected.width)
      true
    }
  }

  test(
    "#792: editing either corner reaches the reader and its chain, the anchor and outside do not"
  ) {
    val source = Sheet(data).put(ref"B2", num(5)).put(ref"C3", num(7))
    val reads = Sheet(calc)
      .put(ref"B2", cached("SUM(OFFSET(data!$A$1,1,1,2,2))", 12))
      .put(ref"D1", cached("B2*2", 24))
    val wb = Workbook(source, reads)
    val chain = Set(QualifiedRef(calc, ref"B2"), QualifiedRef(calc, ref"D1"))
    val index = DependencyGraph.fromWorkbookDependencyIndex(wb)
    def check(at: ARef, dirty: Set[QualifiedRef]): Unit =
      val edit = Set(QualifiedRef(data, at))
      assertEquals(DependentRecalculation.editCone(wb, edit), edit ++ dirty, at.toA1)
      assertEquals(index.transitiveDependents(edit), dirty, at.toA1)
    List(ref"B2", ref"C3", ref"B3", ref"C2").foreach(check(_, chain))
    List(ref"A1", ref"A2", ref"D3", ref"B4").foreach(check(_, Set.empty))
    val result =
      wb.put(source.put(ref"C3", num(9))).afterEditResult(data, Set(ref"C3"), Clock.system)
    assertEquals(result.errors, Vector.empty)
    assertEquals(result.evaluated(calc), Map(ref"B2" -> num(14), ref"D1" -> num(28)))
  }

  test("#792: the grid corners are valid and an anchor on the reader is only an address") {
    val sheet = Sheet(data)
      .put(ref"A1", num(3))
      .put(ref"XFD1048576", num(8))
      .put(ref"B2", formula("OFFSET(B2,-1,-1)"))
      .put(ref"C3", formula("OFFSET(A1,1048575,16383)*2"))
    val wb = Workbook(sheet)
    assertEquals(DependencyGraph.dynamicCells(wb), Set.empty[QualifiedRef])
    assert(CompactGraph.build(wb).cyclicFormulas.isEmpty)
    val result = wb.recalculate()
    assertEquals(result.errors, Vector.empty)
    assertEquals(result.evaluated(data), Map(ref"B2" -> num(3), ref"C3" -> num(16)))
  }

  test("#792: dynamic, invalid, resized and self-covering windows keep their previous scheduling") {
    val dynamic = List(
      "OFFSET(A1,-1,0)",
      "OFFSET(A1,0,-1)",
      "OFFSET(XFD1048576,0,0,2,1)",
      "OFFSET(XFD1048576,0,0,1,2)",
      "OFFSET(B2,2147483647,0)",
      "OFFSET(B2,0,0,2147483647,1)",
      "OFFSET(A1,0,0,0,1)",
      "OFFSET(A1,0,0,1,-1)",
      "OFFSET(A1,1.5,0)",
      "OFFSET(A1,ROW(),0)",
      "OFFSET(A1,1+1,0)",
      "OFFSET(A1,0,0,COUNTA(A:A),1)",
      "OFFSET(A1,{1;2},0)",
      "OFFSET(INDEX(A1:A2,1),1,0)",
      "OFFSET(Missing!A1,1,0)",
      "OFFSET(A1,0,0)+INDIRECT(\"B3\")",
      "OFFSET(A1,0,0)+RAND()",
      "SUM(A1:OFFSET(A1,2,2))",
      "SUMIF(A1:A3,1,OFFSET(B1,0,0))",
      "SUM(OFFSET(A1,1,1,2,2))",
      "SUM(OFFSET(DATA!A1,1,1,2,2))"
    )
    dynamic.foreach { text =>
      val wb = Workbook(Sheet(data).put(ref"C3", formula(text)))
      assertEquals(DependencyGraph.dynamicCells(wb), Set(QualifiedRef(data, ref"C3")), text)
      assert(
        !QualifiedGraph
          .of(wb)
          .precedentsOf(QualifiedRef(data, ref"C3"))
          .contains(QualifiedRef(data, ref"C3")),
        text
      )
    }
  }

  test(
    "#792: a formula target can read back on an untaken branch without creating a static cycle"
  ) {
    val sheet = Sheet(data)
      .put(ref"A1", formula("OFFSET(C1,0,-1)"))
      .put(ref"B1", formula("IF(FALSE,A1,7)"))
    val wb = Workbook(sheet)
    assertEquals(DependencyGraph.dynamicCells(wb), Set(QualifiedRef(data, ref"A1")))
    assert(CompactGraph.build(wb).cyclicFormulas.isEmpty)
    val result = wb.recalculate()
    assertEquals(result.errors, Vector.empty)
    assertEquals(result.evaluated(data)(ref"A1"), num(7))
  }

  test(
    "#792: replacing a constant by an INDIRECT formula restores deferred reads and refreshes caches"
  ) {
    val before = Sheet(data)
      .put(ref"A1", cached("OFFSET(C1,0,-1)", 2))
      .put(ref"B1", num(2))
      .put(ref"D1", cached("A1+1", 3))
      .put(ref"E1", num(9))
    assertEquals(DependencyGraph.dynamicCells(Workbook(before)), Set.empty[QualifiedRef])
    val wb = Workbook(before.put(ref"B1", cached("INDIRECT(\"E1\")", 2)))
    assertEquals(DependencyGraph.dynamicCells(wb).map(_.ref), Set(ref"A1", ref"B1"))
    val result = wb.afterEditResult(data, Set(ref"B1"), Clock.system)
    assertEquals(result.errors, Vector.empty)
    assertEquals(result.evaluated(data)(ref"D1"), num(10))
  }

  test("#792: array and data-table members and explicitly volatile readers stay dynamic") {
    val block = CellRange(ref"B1", ref"B2")
    val kinds = List(
      FormulaKind.ArrayFormula(block),
      FormulaKind.dynamicArray(block),
      FormulaKind.DataTable(block, false, false, Some(ref"E1"), None)
    )
    kinds.foreach { kind =>
      val sheet = Sheet(data)
        .put(ref"B1", CellValue.Formula("1", None, kind))
        .put(ref"B2", num(2))
        .put(ref"C1", formula("OFFSET(A1,1,1)"))
        .put(ref"C2", CellValue.Formula("OFFSET(A1,0,0)", None, FormulaKind.Normal(ca = true)))
      assertEquals(DependencyGraph.dynamicCells(Workbook(sheet)).map(_.ref), Set(ref"C1", ref"C2"))
    }
  }
