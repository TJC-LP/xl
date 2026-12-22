package com.tjclp.xl.formula

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.formula.graph.DependencyGraph
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook
import munit.FunSuite

/**
 * #864: a structural edit builds the dependency index (which parses every formula) and then asks
 * for the dynamic cells. `dynamicCells` parses a formula only when its text could be dynamic, and
 * any `INDEX(` or `XLOOKUP(` makes it so, so an ordinary `INDEX(…, MATCH(…))` fill-down was parsed
 * twice. The index build now hands its parses of those formulas over; the cells counted dynamic do
 * not change.
 */
class DynamicCellsSharedParsesSpec extends FunSuite:

  private val calc = SheetName.unsafe("Calc")
  private val data = SheetName.unsafe("Data")

  private def formula(s: Sheet, ref: ARef, text: String): Sheet =
    s.put(ref, CellValue.Formula(text, None))

  /** Rows 2..n of a lookup fill-down, plus the shapes that ARE dynamic and a plain sum. */
  private def book(n: Int): Workbook =
    val rows = (2 to n).foldLeft(Sheet(calc)) { (s, r) =>
      val withIndex =
        formula(s, ARef.from1(2, r), s"INDEX(Data!B:B,MATCH(A$r,Data!A:A,0))")
      val withFallback =
        formula(withIndex, ARef.from1(3, r), s"IFERROR(INDEX(Data!C:C,MATCH(A$r,Data!A:A,0)),0)")
      formula(withFallback, ARef.from1(4, r), s"XLOOKUP(A$r,Data!A:A,Data!B:B,0)")
    }
    val shapes = List(
      "COUNTIF(INDEX(Data!A:A,0),\">0\")", // a computed range slot: dynamic
      "SUM(OFFSET(Data!A1,0,0,2,1))", // bounded on this workbook (#792)
      "SUM(Data!A1:A3)" // plain
    ).zipWithIndex.foldLeft(rows) { case (s, (text, i)) =>
      formula(s, ARef.from1(6, i + 2), text)
    }
    Workbook(Vector(Sheet(data).put(ref"A1", 1), shapes))

  test("#864: the index build's parses answer dynamicCells without a second parse") {
    val wb = book(40)
    val (index, parses) = DependencyGraph.fromWorkbookDependencyIndexWithParses(wb)
    assertEquals(index, DependencyGraph.fromWorkbookDependencyIndex(wb))
    val alone = DependencyGraph.dynamicCellsTraced(wb)
    val shared = DependencyGraph.dynamicCellsTraced(wb, parses)
    assertEquals(shared.cells, alone.cells)
    // 39 rows x 3 lookups + COUNTIF(INDEX) + OFFSET; the plain SUM is no candidate
    assertEquals(alone.parses, 39 * 3 + 2)
    assertEquals(shared.parses, 0)
    // The computed slot stays dynamic. Structural edits still invalidate both (#792).
    assertEquals(shared.cells, Set(DependencyGraph.QualifiedRef(calc, ref"F2")))
    assertEquals(
      DependencyGraph.allDynamicReaders(wb, parses),
      Set(
        DependencyGraph.QualifiedRef(calc, ref"F2"),
        DependencyGraph.QualifiedRef(calc, ref"F3")
      )
    )
  }

  test("#864: a formula edited after the build is parsed again, not answered from the old parse") {
    val wb = book(5)
    val (_, parses) = DependencyGraph.fromWorkbookDependencyIndexWithParses(wb)
    // B2 was a plain lookup; it now computes its range
    val edited =
      wb.put(formula(wb(calc).toOption.get, ref"B2", "COUNTIF(INDEX(Data!A:A,0),\">0\")"))
    val shared = DependencyGraph.dynamicCellsTraced(edited, parses)
    assertEquals(shared.cells, DependencyGraph.dynamicCellsTraced(edited).cells)
    assert(shared.cells.contains(DependencyGraph.QualifiedRef(calc, ref"B2")))
    assertEquals(shared.parses, 1)
  }

  test("#864: a book with no lookup or dynamic call keeps no parse from the build") {
    val plain = Workbook(Vector((2 to 10).foldLeft(Sheet(calc)) { (s, r) =>
      formula(s, ARef.from1(2, r), s"SUM(A$r:A${r + 1})")
    }))
    val (_, parses) = DependencyGraph.fromWorkbookDependencyIndexWithParses(plain)
    assertEquals(parses.get(calc, ref"B2", "SUM(A2:A3)"), None)
    assertEquals(DependencyGraph.dynamicCellsTraced(plain, parses).parses, 0)
  }
