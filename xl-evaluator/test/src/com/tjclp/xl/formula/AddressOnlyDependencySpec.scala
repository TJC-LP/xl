package com.tjclp.xl.formula

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.formula.eval.{
  DependentRecalculation,
  IterativeMode,
  RecalcOptions,
  RecalcResult
}
import com.tjclp.xl.formula.graph.DependencyGraph
import com.tjclp.xl.formula.graph.DependencyGraph.QualifiedRef
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.numfmt.NumFmt
import com.tjclp.xl.workbooks.Workbook
import munit.FunSuite

/**
 * #941: ROW, COLUMN, ROWS, COLUMNS, AREAS and CELL with an address-only info type read the address
 * or shape of their reference, never its value. Naming the formula's own cell there is not a
 * circular reference in Excel, so the dependency graph records no edge for it. A value read beside
 * it, or a selector that computes the reference, still is one.
 */
class AddressOnlyDependencySpec extends FunSuite:

  private val S = SheetName.unsafe("S")
  private val options = RecalcOptions(
    clock = Clock.fixedDate(java.time.LocalDate.of(2026, 1, 2)),
    iterative = IterativeMode.Off
  )

  private def book(cells: (String, String)*): Workbook =
    Workbook(cells.foldLeft(Sheet("S")) { case (sheet, (at, text)) =>
      sheet.put(ARef.parse(at).getOrElse(ARef.from0(0, 0)), CellValue.Formula(text, None))
    })

  private def recalc(wb: Workbook): RecalcResult = wb.recalculate(options)

  private def cached(result: RecalcResult, at: String): Option[CellValue] =
    for
      sheet <- result.workbook.sheets.find(_.name == S)
      ref <- ARef.parse(at).toOption
      cell <- sheet.cells.get(ref)
      value <- cell.value match
        case CellValue.Formula(_, cached, _) => cached
        case other => Some(other)
    yield value

  private def circular(result: RecalcResult): Set[String] =
    result.errors.filter(_.error.message.contains("Circular reference")).map(_.ref.toA1).toSet

  private def number(n: Int): Option[CellValue] = Some(CellValue.Number(BigDecimal(n)))

  // The issue's examples, plus AREAS and CELL's address-only info types
  List(
    ("A1", "ROW(A1)", 1),
    ("B1", "COLUMN(B1)", 2),
    ("A1", "ROWS(A1:A2)", 2),
    ("B1", "COLUMNS($A$1:B1)", 2),
    ("C3", "ROW(C3)+COLUMN(C3)", 6),
    ("B2", "AREAS(B2)", 1),
    ("D4", "CELL(\"row\",D4)", 4),
    ("D4", "CELL(\"col\",D4)", 4),
    ("A1", "ROWS(INDEX(A1:A5,0))", 5),
    ("A1", "ROWS(IF(TRUE,A1:A3,A1))", 3)
  ).foreach { (at, formula, expected) =>
    test(s"#941: =$formula in $at is not circular and caches $expected") {
      val result = recalc(book(at -> formula))
      assertEquals(circular(result), Set.empty[String])
      assertEquals(cached(result, at), number(expected))
    }
  }

  test("#941: CELL(\"address\") of its own cell is not circular") {
    val result = recalc(book("B3" -> "CELL(\"address\",B3)"))
    assertEquals(circular(result), Set.empty[String])
    assertEquals(cached(result, "B3"), Some(CellValue.Text("$B$3")))
  }

  test("#941: a running row count over its own column (Excel's numbering idiom) is not circular") {
    val result = recalc(book((2 to 6).map(r => s"A$r" -> s"ROWS($$A$$2:A$r)")*))
    assertEquals(circular(result), Set.empty[String])
    assertEquals((2 to 6).map(r => cached(result, s"A$r")), (1 to 5).map(number))
  }

  // Guards: what the formula does read is still a dependency
  List(
    ("A1", "ROW(A1)+A1"),
    ("A1", "ROWS(INDEX(A:A,A1))"),
    ("A1", "ROWS(OFFSET(B1,A1,0))"),
    ("A1", "CELL(\"contents\",A1)"),
    ("A1", "ROW(IF(A1>0,B1,C1))")
  ).foreach { (at, formula) =>
    test(s"#941: =$formula in $at still reads its own value and stays circular") {
      assertEquals(circular(recalc(book(at -> formula))), Set(at))
    }
  }

  test("#941: ROW of another cell no longer orders after it, but its value still recalculates") {
    val result = recalc(book("A1" -> "ROW(B5)", "B5" -> "A1+1"))
    assertEquals(circular(result), Set.empty[String])
    assertEquals(cached(result, "A1"), number(5))
    assertEquals(cached(result, "B5"), number(6))
  }

  test("#941: a sheet-qualified reference to its own cell is not circular either") {
    val result = recalc(book("C2" -> "ROW(S!C2)*10+COLUMNS(S!A1:C2)"))
    assertEquals(circular(result), Set.empty[String])
    assertEquals(cached(result, "C2"), number(23))
  }

  test("#941: a defined name bound to its own cell, read for its address, is not circular") {
    val wb = book("A3" -> "ROW(here)+ROWS(block)")
      .withDefinedName("here", "S!$A$3")
      .withDefinedName("block", "S!$A$1:$A$4")
    val result = recalc(wb)
    assertEquals(circular(result), Set.empty[String])
    assertEquals(cached(result, "A3"), number(7))
  }

  test("#941: a name read as a value beside the address read stays circular") {
    val wb = book("A3" -> "ROW(here)+here").withDefinedName("here", "S!$A$3")
    assertEquals(circular(recalc(wb)), Set("A3"))
  }

  test("#941: a name that computes its reference still reads its selector") {
    val wb = book("A3" -> "ROW(dyn)").withDefinedName("dyn", "OFFSET(S!$B$1,S!$A$3,0)")
    assertEquals(circular(recalc(wb)), Set("A3"))
  }

  // #1006: a LET binding that is a plain reference reads nothing where it is bound; each use reads
  // it in its own mode, as the eval --at placement check (ValueDependencies) does
  List(
    ("A1", "ROWS(LET(x,A1:A3,x))", 3),
    ("A1", "LET(x,A1:A3,ROWS(x))", 3),
    ("A2", "LET(x,A1:A3,y,x,COLUMNS(y)+ROW(x))", 2),
    ("A1", "LET(x,A1,ROW(x))", 1),
    ("A1", "LET(x,OFFSET(A1,0,0,3,1),ROWS(x))", 3)
  ).foreach { (at, formula, expected) =>
    test(s"#1006: $formula in $at reads its bound reference for its address only") {
      val result = recalc(book(at -> formula))
      assertEquals(circular(result), Set.empty[String], formula)
      assertEquals(cached(result, at), number(expected), formula)
    }
  }

  test("#1006: a bound reference read as a value is still circular, at every use site") {
    List(
      "LET(x,A1:A3,SUM(x))",
      "LET(x,A1:A3,ROWS(x)+SUM(x))",
      "LET(x,A1,x+1)",
      "LET(x,A1:A3,y,x,SUM(y))",
      "LET(x,A1:A3,SUMIF(x,\">0\"))",
      "LET(x,A1:A3,ROWS(x)+LET(x,5,x))+LET(y,A1,y)"
    ).foreach { formula =>
      assertEquals(circular(recalc(book("A1" -> formula))), Set("A1"), formula)
    }
  }

  test("#1006: a bound reference read as a value still orders its precedent first") {
    // B1..B3 are formulas the reader must follow; written after it so insertion order is wrong
    val wb = book(
      "A1" -> "LET(x,B1:B3,SUM(x))",
      "A2" -> "LET(x,B1:B3,SUMIF(x,\">1\"))",
      "A3" -> "LET(x,B2,y,x,y*10)",
      "B1" -> "C1+1",
      "B2" -> "C1+2",
      "B3" -> "C1+3",
      "C1" -> "1"
    )
    val result = recalc(wb)
    assertEquals(result.errors, Vector.empty)
    assertEquals(cached(result, "A1"), number(9))
    assertEquals(cached(result, "A2"), number(9))
    assertEquals(cached(result, "A3"), number(30))
  }

  test("#1006: bindings chained through IF(c, a, a) are walked once each, not exponentially") {
    val depth = sys.props.get("xl.test.letChainDepth").flatMap(_.toIntOption).getOrElse(40)
    val chain = (1 until depth).map(i => s"v_$i,IF(C1,v_${i - 1},v_${i - 1})").mkString(",")
    val wb = book("A1" -> s"LET(v_0,B1:B3,$chain,ROWS(v_${depth - 1}))", "C1" -> "TRUE")
    val result = recalc(wb)
    assertEquals(result.errors, Vector.empty)
    assertEquals(cached(result, "A1"), number(3))
  }

  test("#1006: LETs nested through binding values are walked once per level, not exponentially") {
    // LET(v_1,LET(v_2,…LET(v_30,B1:B3,v_30)…,v_2+0),v_1+0): each binding is itself a LET, read
    // both for its address (where it is bound) and as a value (in its body)
    val depth = 30
    val nested = (1 to depth).foldRight("B1:B3") { (i, inner) =>
      if i == depth then s"LET(v_$i,$inner,v_$i)" else s"LET(v_$i,$inner,SUM(v_$i)+0)"
    }
    val wb = book("A1" -> nested, "B1" -> "C1+1", "B2" -> "C1+2", "B3" -> "C1+3", "C1" -> "1")
    val result = recalc(wb)
    assertEquals(result.errors, Vector.empty)
    assertEquals(cached(result, "A1"), number(9))
  }

  test("#941: the dependency index (deps, structural edits) still records the address read") {
    val wb = book("A1" -> "ROW(B5)", "C1" -> "ROWS(D1:D3)")
    val index = DependencyGraph.fromWorkbookDependencyIndex(wb)
    val b5 = QualifiedRef(S, ARef.from0(1, 4))
    val d2 = QualifiedRef(S, ARef.from0(3, 1))
    assertEquals(index.transitiveDependents(Set(b5)), Set(QualifiedRef(S, ARef.from0(0, 0))))
    assertEquals(index.transitiveDependents(Set(d2)), Set(QualifiedRef(S, ARef.from0(2, 0))))
  }

  // CELL is volatile, but an after-edit pass recomputes only what the edited cells reach (GH-504).
  // "format", "color", "parentheses" and "width" change with an edit to the cell (its style, an
  // autofit widening its column), so the ordering graph keeps their edge: only the position-only
  // info types drop it. A self-reference through one of them therefore stays circular.
  test("#941: CELL(\"format\") of another cell refreshes after an edit restyles that cell") {
    val first = recalc(book("A1" -> "CELL(\"format\",B1)"))
    assertEquals(cached(first, "A1"), Some(CellValue.Text("G")))
    val edited = first.workbook.sheets.find(_.name == S).fold(fail("no sheet S")) { sheet =>
      first.workbook.put(
        sheet
          .put(ARef.from0(1, 0), CellValue.Number(BigDecimal("0.5")))
          .withCellStyle(ARef.from0(1, 0), CellStyle.default.withNumFmt(NumFmt.Percent))
      )
    }
    val after =
      DependentRecalculation.recalculateAfterEdit(edited, S, Set(ARef.from0(1, 0)), options.clock)
    assertEquals(cached(after, "A1"), Some(CellValue.Text("P0")))
  }

  test("#941: CELL(\"format\") of its own cell keeps its edge, so it stays circular") {
    assertEquals(circular(recalc(book("A1" -> "CELL(\"format\",A1)"))), Set("A1"))
  }

  test("#941: the position-only CELL info types are address-only ones") {
    import com.tjclp.xl.formula.graph.ValueDependencies
    assert(
      ValueDependencies.cellPositionOnlyInfoTypes.subsetOf(
        ValueDependencies.cellAddressOnlyInfoTypes
      )
    )
  }
