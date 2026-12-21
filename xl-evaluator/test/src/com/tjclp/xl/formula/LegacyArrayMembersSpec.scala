package com.tjclp.xl.formula

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.{ArrayMode, CellError, CellValue, FormulaKind}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook
import munit.FunSuite

/**
 * #949: a legacy (CSE) array formula over several cells is stored as an anchor holding the formula
 * and constants holding the other elements, as Excel saves it. Recalculation rewrites every
 * element, a reader of a non-anchor element orders after the anchor, and a book without such arrays
 * is unchanged.
 */
class LegacyArrayMembersSpec extends FunSuite:

  private def num(n: Double): CellValue = CellValue.Number(BigDecimal(n))
  private val S = SheetName.unsafe("S")

  private def cse(text: String, range: CellRange, cached: Double): CellValue =
    CellValue.Formula(text, Some(num(cached)), FormulaKind.ArrayFormula(range))

  /** A1=10, A2=20; {=A1:A2*2} over B2:B3 as Excel saves it (B3 a constant); C1 reads B3. */
  private def book(a2: Double = 20): Workbook =
    Workbook(
      Vector(
        Sheet(S)
          .put(ref"A1", num(10))
          .put(ref"A2", num(a2))
          .put(ref"B2", cse("A1:A2*2", CellRange(ref"B2", ref"B3"), 20))
          .put(ref"B3", num(40))
          .put(ref"C1", CellValue.Formula("B3+1", Some(num(41))))
          .put(ref"C2", CellValue.Formula("SUM(B3:B4)", Some(num(40))))
      )
    )

  private def value(wb: Workbook, at: ARef): Option[CellValue] =
    wb.sheets.headOption.flatMap(_.cells.get(at)).map(_.value).map {
      case CellValue.Formula(_, Some(cached), _) => cached
      case other => other
    }

  test("a full recalculation rewrites the array's other cells") {
    val result = book(a2 = 30).recalculate()
    assertEquals(value(result.workbook, ref"B2"), Some(num(20)))
    assertEquals(value(result.workbook, ref"B3"), Some(num(60)))
  }

  test("a blank array cell (an xl-built book) gets its element") {
    val wb = Workbook(
      Vector(
        Sheet(S)
          .put(ref"A1", num(10))
          .put(ref"A2", num(20))
          .put(ref"B2", cse("A1:A2*2", CellRange(ref"B2", ref"B3"), 20))
      )
    )
    assertEquals(value(wb.recalculate().workbook, ref"B3"), Some(num(40)))
  }

  test("a reader of a non-anchor element orders after the anchor (point and range reads)") {
    val result = book(a2 = 30).recalculate()
    assertEquals(value(result.workbook, ref"C1"), Some(num(61)))
    assertEquals(value(result.workbook, ref"C2"), Some(num(60)))
  }

  test("an edit upstream of the anchor reaches the elements and their readers") {
    // A2 already holds the edit; the targeted pass recalculates only its cone
    val result = book(a2 = 30).recalculateAfterEdit(S, Set(ref"A2"), RecalcOptions())
    assertEquals(value(result.workbook, ref"B3"), Some(num(60)))
    assertEquals(value(result.workbook, ref"C1"), Some(num(61)))
    assertEquals(value(result.workbook, ref"C2"), Some(num(60)))
  }

  test("an anchor xl cannot evaluate blocks its own readers, not readers of its other cells") {
    // {=A1:A2+} over B2:C2 does not parse (a cached call to a function xl lacks keeps its value, #1125), so the anchor fails. C2 keeps its saved
    // 7, D1 reads it and computes 14; D2 reads the anchor itself and is blocked.
    val wb = Workbook(
      Vector(
        Sheet(S)
          .put(ref"A1", num(1))
          .put(ref"A2", num(2))
          .put(ref"B2", cse("A1:A2+", CellRange(ref"B2", ref"C2"), 1))
          .put(ref"C2", num(7))
          .put(ref"D1", CellValue.Formula("C2*2", Some(num(14))))
          .put(ref"D2", CellValue.Formula("B2*2", Some(num(2))))
      )
    )
    val edited = Workbook(Vector(wb.sheets.head.put(ref"A1", num(3))))
    List(wb.recalculate(), edited.recalculateAfterEdit(S, Set(ref"A1"), RecalcOptions()))
      .foreach { result =>
        val failed = result.errors.map(_.ref).toSet
        assert(failed.contains(ref"B2"), result.errors)
        assert(failed.contains(ref"D2"), result.errors)
        assert(!failed.contains(ref"D1"), result.errors)
        assertEquals(value(result.workbook, ref"C2"), Some(num(7)))
        assertEquals(value(result.workbook, ref"D1"), Some(num(14)))
      }
  }

  test("an array that evaluates downstream of a failure blocks the readers of its other cells") {
    // U1 has no spec in xl and fails; {=IFERROR(U1,0)+A1:A2} over B2:B3 still evaluates and writes
    // B3 during the pass, but is invalidated by U1. C1 read that uncertified B3: it is blocked too,
    // and B3 keeps its saved 40
    val wb = Workbook(
      Vector(
        Sheet(S)
          .put(ref"A1", num(10))
          .put(ref"A2", num(20))
          .put(ref"U1", CellValue.Formula("A1:A2+", Some(num(0))))
          .put(ref"B2", cse("IFERROR(U1,0)+A1:A2", CellRange(ref"B2", ref"B3"), 10))
          .put(ref"B3", num(40))
          .put(ref"C1", CellValue.Formula("B3+1", Some(num(41))))
      )
    )
    val edited = Workbook(Vector(wb.sheets.head.put(ref"A2", num(30))))
    List(wb.recalculate(), edited.recalculateAfterEdit(S, Set(ref"A2"), RecalcOptions()))
      .foreach { result =>
        val failed = result.errors.map(_.ref).toSet
        assert(Set(ref"U1", ref"B2", ref"C1").subsetOf(failed), result.errors)
        assertEquals(value(result.workbook, ref"B3"), Some(num(40)))
      }
  }

  test("a formula of its own inside a failed array's range still gets its new value") {
    // {=A1:A2+} over B2:B3 fails; B3 holds its own formula (an edit put it there):
    // it computes 35 from A1 = 7 and is written, while the anchor is blocked
    val wb = Workbook(
      Vector(
        Sheet(S)
          .put(ref"A1", num(7))
          .put(ref"A2", num(2))
          .put(ref"B2", cse("A1:A2+", CellRange(ref"B2", ref"B3"), 1))
          .put(ref"B3", CellValue.Formula("A1*5", Some(num(5))))
      )
    )
    val result = wb.recalculate()
    assert(result.errors.map(_.ref).contains(ref"B2"), result.errors)
    assert(!result.errors.map(_.ref).contains(ref"B3"), result.errors)
    assertEquals(value(result.workbook, ref"B3"), Some(num(35)))
  }

  test(
    "view --eval: a reader of a failed array's other cell computes, a reader of the anchor is blocked"
  ) {
    // the targeted evaluation behind `view --eval`, on the failing-anchor book: D1 reads C2 (saved 7)
    val sheet = Sheet(S)
      .put(ref"A1", num(1))
      .put(ref"A2", num(2))
      .put(ref"B2", cse("A1:A2+", CellRange(ref"B2", ref"C2"), 1))
      .put(ref"C2", num(7))
      .put(ref"D1", CellValue.Formula("C2*2", Some(num(0))))
      .put(ref"D2", CellValue.Formula("B2*2", Some(num(2))))
    val wb = Workbook(Vector(sheet))
    val result =
      sheet.evaluateForRangePerCell(CellRange(ref"D1", ref"D2"), Clock.system, Some(wb))
    assertEquals(result.values.get(ref"D1"), Some(num(14)))
    assert(!result.blocked.contains(ref"D1"), result.toString)
    assert(!result.failures.exists(_.ref == ref"D1"), result.toString)
    assert(result.blocked.contains(ref"D2") || result.failures.exists(_.ref == ref"D2"), result)
  }

  test("an array in a cycle blocks readers of its anchor, not readers of its other cells") {
    // A1 reads B3 and the array {=A1:A2*2} reads A1: a cycle, a #REF-style error in a book that
    // does not iterate. C1 reads B3, which the blocked anchor never rewrites: it keeps 41
    val wb = book().update(S, _.put(ref"A1", CellValue.Formula("B3*0+10", Some(num(10)))))
    val result = wb.fold(e => fail(e.toString), _.recalculate())
    val failed = result.errors.map(_.ref).toSet
    assert(failed.contains(ref"B2"), result.errors)
    assert(!failed.contains(ref"C1"), result.errors)
    assertEquals(value(result.workbook, ref"C1"), Some(num(41)))
  }

  test("a lookup whose column index is an array cell keeps its whole table (no stale fold)") {
    // {=A1:A2+1} over B2:B3; A5 looks up column B3 of D10:F10, where F10 computes from A2. The
    // edit moves B3 from 2 to 3, so A5 must order after F10 (below it), not fold on the stale 2.
    val wb = Workbook(
      Vector(
        Sheet(S)
          .put(ref"A1", num(1))
          .put(ref"A2", num(1))
          .put(ref"B2", cse("A1:A2+1", CellRange(ref"B2", ref"B3"), 2))
          .put(ref"B3", num(2))
          .put(ref"A5", CellValue.Formula("VLOOKUP(\"k\",D10:F10,B3,FALSE)", Some(num(50))))
          .put(ref"D10", CellValue.Text("k"))
          .put(ref"E10", num(50))
          .put(ref"F10", CellValue.Formula("A2*100", Some(num(100))))
      )
    )
    val edited = wb.update(S, _.put(ref"A2", num(2))).fold(e => fail(e.toString), identity)
    val result = edited.recalculateAfterEdit(S, Set(ref"A2"), RecalcOptions())
    assertEquals(value(result.workbook, ref"B3"), Some(num(3)))
    assertEquals(value(result.workbook, ref"F10"), Some(num(200)))
    assertEquals(value(result.workbook, ref"A5"), Some(num(200)))
  }

  test("the graph's row index finds exactly the arrays touching a band of rows") {
    val arrays = graph.CompactGraph.MemberArrays(
      Vector(
        (CellRange(ref"F7", ref"F8"), 3),
        (CellRange(ref"B1", ref"B10"), 1),
        (CellRange(ref"D3", ref"D4"), 2)
      )
    )
    def touching(row1: Int, row2: Int): Set[Int] =
      val found = Vector.newBuilder[Int]
      arrays.foreachTouching(row1 - 1, row2 - 1)((_, anchor) => found += anchor)
      found.result().toSet
    assertEquals(touching(5, 5), Set(1))
    assertEquals(touching(3, 7), Set(1, 2, 3))
    assertEquals(touching(8, 8), Set(1, 3))
    assertEquals(touching(11, 12), Set.empty[Int])
  }

  test("#737: one tall spill does not force a scan of every earlier short spill") {
    val n = 4096
    val tall = CellRange(ref"H1", ARef.from0(7, n))
    val short =
      Vector.tabulate(n)(i => (CellRange(ARef.from0(1, i + 1), ARef.from0(3, i + 1)), i + 1))
    val arrays = graph.CompactGraph.MemberArrays((tall, 0) +: short)
    val work = (1 to n).map { row =>
      val found = Vector.newBuilder[Int]
      val visits = arrays.foreachTouching(row, row)((_, id) => found += id)
      assertEquals(found.result(), Vector(row, 0))
      visits
    }.sum
    assert(work < n * 64, s"$work nodes visited for $n point reads")
  }

  test("whole-column readers over many arrays: edges stay linear, readers see the new cells") {
    // n arrays {=A_r*2} over B_r:C_r (C_r a saved 0) and n readers D_r = SUM(C:C)+r. One ordering
    // edge per array into the C:C range node, not one per (reader, array) pair
    val n = 1000
    val sheet = (1 to n).foldLeft(Sheet(S)) { (acc, r) =>
      val row = ARef.from1(1, r)
      acc
        .put(row, num(r))
        .put(ARef.from1(2, r), cse(s"A$r*2", CellRange(ARef.from1(2, r), ARef.from1(3, r)), 0))
        .put(ARef.from1(3, r), num(0))
        .put(ARef.from1(4, r), CellValue.Formula(s"SUM(C:C)+$r", Some(num(0))))
    }
    val wb = Workbook(Vector(sheet))
    val graph = com.tjclp.xl.formula.graph.CompactGraph.build(wb)
    assert(graph.edgeCount < 20 * n, s"${graph.edgeCount} edges for $n arrays and $n readers")
    // every C_r becomes 2r, so SUM(C:C) = n(n+1)
    val total = n.toDouble * (n + 1)
    assertEquals(value(wb.recalculate().workbook, ARef.from1(4, 1)), Some(num(total + 1)))
  }

  test(
    "an array that reads its own other cell is circular, as in Excel; other readers keep going"
  ) {
    // {=SUM(B3:B4)*0+A1:A2*2} over B2:B3 reads B3:B4, which crosses its own B3: a cycle through the
    // range. The array keeps its saved cells, and C1, which reads B3:B4 too, computes from them
    def book(anchor: String) = Workbook(
      Vector(
        Sheet(S)
          .put(ref"A1", num(10))
          .put(ref"A2", num(30))
          .put(ref"B2", cse(anchor, CellRange(ref"B2", ref"B3"), 20))
          .put(ref"B3", num(40))
          .put(ref"B4", num(5))
          .put(ref"C1", CellValue.Formula("SUM(B3:B4)", Some(num(45))))
      )
    )
    List("SUM(B3:B4)*0+A1:A2*2", "B3*0+A1:A2*2").foreach { anchor =>
      val result = book(anchor).recalculate()
      assertEquals(result.errors.map(_.ref), Vector(ref"B2"), s"$anchor: ${result.errors}")
      assertEquals(value(result.workbook, ref"B3"), Some(num(40)))
      assertEquals(value(result.workbook, ref"C1"), Some(num(45)))
    }
  }

  test("a range read that touches only formula cells of an array's range orders nothing") {
    // B3, inside {=A1:A2*2} over B2:B3, holds a formula of its own; A2 reads B3:B4. The real
    // dependencies (B3 <- A1, A2 <- B3, B2 <- A1:A2) have no cycle, so nothing is circular
    val wb = Workbook(
      Vector(
        Sheet(S)
          .put(ref"A1", num(10))
          .put(ref"A2", CellValue.Formula("SUM(B3:B4)", Some(num(0))))
          .put(ref"B2", cse("A1:A2*2", CellRange(ref"B2", ref"B3"), 20))
          .put(ref"B3", CellValue.Formula("A1*5", Some(num(0))))
      )
    )
    val result = wb.recalculate()
    assertEquals(result.errors, Vector.empty)
    assertEquals(value(result.workbook, ref"A2"), Some(num(50)))
    assertEquals(value(result.workbook, ref"B2"), Some(num(20)))
  }

  test(
    "criteria reads over an array column, at two levels of the pass, see the rewritten cells"
  ) {
    // 600 rows (each half past the 256-row slice threshold): {=B*{1,2}} over C:D per row, D saved as 0.
    // E1 reads D1:D300; E2 reads D301:D600, whose arrays evaluate a level later. Column slices
    // are per-column generation (#949): each sums 2*B over its own rows
    val n = 600
    val sheet = (1 to n).foldLeft(Sheet(S)) { (sh, i) =>
      def at(c: String) = ARef.parse(s"$c$i").fold(e => fail(e.toString), identity)
      sh.put(at("A"), num(0))
        // rows 301+ read a formula, so their arrays evaluate a level later than E1
        .put(at("B"), if i <= 300 then num(i) else CellValue.Formula("ROW()", Some(num(0))))
        .put(at("C"), cse(s"B$i*{1,2}", CellRange(at("C"), at("D")), 0))
        .put(at("D"), num(0))
    }
    val wb = Workbook(
      Vector(
        sheet
          .put(ref"E1", CellValue.Formula("SUMIF(A1:A300,0,D1:D300)", Some(num(0))))
          .put(ref"E2", CellValue.Formula("SUMIF(A301:A600,0,D301:D600)", Some(num(0))))
      )
    )
    val result = wb.recalculate()
    assertEquals(result.errors, Vector.empty)
    assertEquals(value(result.workbook, ref"E1"), Some(num((1 to 300).sum * 2)))
    assertEquals(value(result.workbook, ref"E2"), Some(num((301 to n).sum * 2)))
  }

  test("the fill rule: one row repeats down, one column across, past the result is #N/A") {
    val range = CellRange(ref"E1", ref"G2")
    val wb = Workbook(
      Vector(
        Sheet(S)
          .put(ref"A1", num(1))
          .put(ref"A2", num(2))
          .put(ref"E1", cse("A1:A2*10", range, 0))
          .put(ref"H1", cse("{1,2}", CellRange(ref"H1", ref"J2"), 0))
          .put(ref"K1", cse("{1,2;3,4}", CellRange(ref"K1", ref"M3"), 0))
          .put(ref"N1", cse("A1*5", CellRange(ref"N1", ref"O2"), 0))
      )
    )
    val out = wb.recalculate().workbook
    // one column: repeats across
    List(ref"E1" -> 10, ref"F1" -> 10, ref"G1" -> 10, ref"E2" -> 20, ref"F2" -> 20, ref"G2" -> 20)
      .foreach((at, n) => assertEquals(value(out, at), Some(num(n)), at.toA1))
    // one row: repeats down; past its two columns, #N/A
    List(ref"H1" -> 1, ref"I1" -> 2, ref"H2" -> 1, ref"I2" -> 2)
      .foreach((at, n) => assertEquals(value(out, at), Some(num(n)), at.toA1))
    List(ref"J1", ref"J2").foreach(at =>
      assertEquals(value(out, at), Some(CellValue.Error(CellError.NA)), at.toA1)
    )
    // 2x2 in 3x3: the third row and column are #N/A
    assertEquals(value(out, ref"L2"), Some(num(4)))
    List(ref"M1", ref"K3", ref"M3").foreach(at =>
      assertEquals(value(out, at), Some(CellValue.Error(CellError.NA)), at.toA1)
    )
    // a single value fills every cell
    List(ref"N1", ref"O1", ref"N2", ref"O2")
      .foreach(at => assertEquals(value(out, at), Some(num(5)), at.toA1))
  }

  test("an error result fills every cell of the array") {
    val wb = Workbook(
      Vector(
        Sheet(S)
          .put(ref"A1", num(1))
          .put(ref"B1", cse("A1:A2/0", CellRange(ref"B1", ref"B2"), 0))
          .put(ref"B2", num(0))
      )
    )
    val result = wb.recalculate()
    assertEquals(value(result.workbook, ref"B2"), Some(CellValue.Error(CellError.Div0)))
    // the summary counts the formula and its error, not the array's constant cell
    assertEquals(result.evaluated.getOrElse(S, Map.empty).keySet, Set(ref"B1"))
    assertEquals(result.excelErrors.map(_._2), Vector(ref"B1"))
    assert(result.summary.startsWith("Recalculated 1 formula ("), result.summary)
  }

  test("#737: the stored spill and point and range readers refresh together") {
    val wb = Workbook(
      Vector(
        Sheet(S)
          .put(ref"A1", num(1))
          .put(ref"A2", num(5))
          .put(
            ref"B1",
            CellValue.Formula(
              "A1:A2*2",
              Some(num(2)),
              FormulaKind.ArrayFormula(CellRange(ref"B1", ref"B2"), mode = ArrayMode.Dynamic())
            )
          )
          .put(ref"B2", num(4))
          .put(ref"C1", CellValue.Formula("B2*10", Some(num(40))))
          .put(ref"C2", CellValue.Formula("SUM(B2:B3)", Some(num(4))))
      )
    )
    List(
      wb.recalculate(),
      wb.recalculateParallel(2),
      wb.recalculateAfterEdit(S, Set(ref"A2"), RecalcOptions())
    ).foreach { result =>
      assertEquals(result.errors, Vector.empty)
      assertEquals(value(result.workbook, ref"B2"), Some(num(10)))
      assertEquals(value(result.workbook, ref"C1"), Some(num(100)))
      assertEquals(value(result.workbook, ref"C2"), Some(num(10)))
      assert(!result.evaluated.getOrElse(S, Map.empty).contains(ref"B2"))
    }
  }

  test("#737: intersecting array records do not overwrite a legacy member") {
    val kind = FormulaKind.dynamicArray(CellRange(ref"A2", ref"B2"))
    for text <- Vector("SEQUENCE(1,2,100)", "A1:A2+") do
      val sheet = Sheet(S)
        .put(ref"B1", cse("SEQUENCE(3)", CellRange(ref"B1", ref"B3"), 1))
        .put(ref"B2", num(99))
        .put(ref"B3", num(3))
        .put(ref"A2", CellValue.Formula(text, Some(num(100)), kind))
        .put(ref"C1", CellValue.Formula("B2+1", Some(num(100))))
      val result = Workbook(Vector(sheet)).recalculate()
      val expectedErrors = if text == "A1:A2+" then Vector(ref"A2") else Vector.empty
      assertEquals(result.errors.map(_.ref), expectedErrors)
      assertEquals(value(result.workbook, ref"B2"), Some(num(2)))
      assertEquals(value(result.workbook, ref"C1"), Some(num(3)))
  }

  test("#737: stored spills must be anchored, on-grid and within the authoring bound") {
    def eligible(start: ARef, end: ARef, at: ARef = ref"A1"): Boolean =
      eval.DynamicArrayAuthoring.storedSpill(at, FormulaKind.dynamicArray(CellRange(start, end)))
    assert(eligible(ref"A1", ref"A1048576"))
    assert(!eligible(ref"A1", ref"B1048576"))
    assert(!eligible(ref"A1", ref"XFD1048576"))
    assert(!eligible(ref"A1", ref"A2", ref"A2"))
    assert(!eligible(ref"A1", ARef.from0(16384, 0)))
    assert(!eligible(ARef.from0(-1, 0), ref"A1", ARef.from0(-1, 0)))
  }

  test("#737: cross-sheet readers earlier in grid order wait for the spill") {
    val kind = FormulaKind.dynamicArray(CellRange(ref"B2", ref"C2"))
    val source = Sheet(S)
      .put(ref"A1", num(3))
      .put(ref"B2", CellValue.Formula("A1*{1,2}", Some(num(1)), kind))
      .put(ref"C2", num(2))
    val reader = Sheet("First").put(ref"A1", CellValue.Formula("S!C2+1", Some(num(3))))
    val input = Workbook(Vector(reader, source))
    val edited = input.recalculateAfterEdit(S, Set(ref"A1"), RecalcOptions())
    List(input.recalculate(), input.recalculateParallel(2), edited).foreach { result =>
      assertEquals(result.errors, Vector.empty)
      assertEquals(value(result.workbook, ref"A1"), Some(num(7)))
    }
  }

  test("#737: a resized spill leaves readers of the saved member valid after a failure") {
    val kind = FormulaKind.dynamicArray(CellRange(ref"B2", ref"B3"))
    val input = Sheet(S)
      .put(ref"A1", num(10))
      .put(ref"A2", num(30))
      .put(ref"A3", num(55))
      .put(ref"U1", CellValue.Formula("A1:A2+", Some(num(0))))
      .put(ref"B2", CellValue.Formula("IFERROR(U1,0)+A1:A3", Some(num(10)), kind))
      .put(ref"B3", num(40))
      .put(ref"C1", CellValue.Formula("B3+1", Some(num(41))))
      .put(ref"C2", CellValue.Formula("SUM(B3:B4)", Some(num(40))))
    val wb = Workbook(Vector(input))
    val edited = wb.recalculateAfterEdit(S, Set(ref"A2"), RecalcOptions())
    List(wb.recalculate(), wb.recalculateParallel(2), edited).foreach { result =>
      assertEquals(result.errors.map(_.ref).toSet, Set(ref"U1", ref"B2"))
      assertEquals(value(result.workbook, ref"B3"), Some(num(40)))
      assertEquals(value(result.workbook, ref"C1"), Some(num(41)))
      assertEquals(value(result.workbook, ref"C2"), Some(num(40)))
    }
  }

  test("#737: rollback follows a written member but stops at the next unrefreshed spill") {
    val input = Sheet(S)
      .put(ref"A1", num(10))
      .put(ref"A2", num(30))
      .put(ref"U1", CellValue.Formula("A1:A2+", Some(num(0))))
      .put(
        ref"B2",
        CellValue.Formula(
          "IFERROR(U1,0)+A1:A2",
          Some(num(10)),
          FormulaKind.dynamicArray(CellRange(ref"B2", ref"B3"))
        )
      )
      .put(ref"B3", num(40))
      .put(
        ref"D2",
        CellValue.Formula(
          "B3+SEQUENCE(3)",
          Some(num(41)),
          FormulaKind.dynamicArray(CellRange(ref"D2", ref"D3"))
        )
      )
      .put(ref"D3", num(42))
      .put(ref"E1", CellValue.Formula("D3+1", Some(num(43))))
    val result = Workbook(Vector(input)).recalculate()
    assertEquals(result.errors.map(_.ref).toSet, Set(ref"U1", ref"B2", ref"D2"))
    assertEquals(value(result.workbook, ref"B3"), Some(num(40)))
    assertEquals(value(result.workbook, ref"D3"), Some(num(42)))
    assertEquals(value(result.workbook, ref"E1"), Some(num(43)))
  }

  test("#737: a dynamic spill invalidated by an upstream failure keeps its old children") {
    val kind = FormulaKind.dynamicArray(CellRange(ref"B2", ref"B3"))
    val input = Sheet(S)
      .put(ref"A1", num(10))
      .put(ref"A2", num(30))
      .put(ref"U1", CellValue.Formula("A1:A2+", Some(num(0))))
      .put(ref"B2", CellValue.Formula("IFERROR(U1,0)+A1:A2", Some(num(10)), kind))
      .put(ref"B3", num(40))
      .put(ref"C1", CellValue.Formula("B3+1", Some(num(41))))
    val result = Workbook(Vector(input)).recalculate()
    assert(Set(ref"U1", ref"B2", ref"C1").subsetOf(result.errors.map(_.ref).toSet))
    assertEquals(value(result.workbook, ref"B3"), Some(num(40)))
  }

  test(
    "#737: a dynamic spill does not repeat a scalar, pad a shorter result or overwrite a blocker"
  ) {
    val kind = FormulaKind.dynamicArray(CellRange(ref"B1", ref"B3"))
    for formula <- List("SEQUENCE(2)", "SEQUENCE(4)", "12") do
      val input = Sheet(S)
        .put(ref"B1", CellValue.Formula(formula, None, kind))
        .put(ref"B2", num(42))
        .put(ref"B3", num(43))
        .put(ref"B4", num(44))
      val result = Workbook(Vector(input)).recalculate()
      assertEquals(value(result.workbook, ref"B2"), Some(num(42)), formula)
      assertEquals(value(result.workbook, ref"B3"), Some(num(43)), formula)
      assertEquals(value(result.workbook, ref"B4"), Some(num(44)), formula)
  }

  test("#737: a dynamic spill leaves a member's own formula intact") {
    val kind = FormulaKind.dynamicArray(CellRange(ref"B1", ref"B2"))
    val input = Sheet(S)
      .put(ref"B1", CellValue.Formula("SEQUENCE(2)", None, kind))
      .put(ref"B2", CellValue.Formula("2*7", None))
    val result = Workbook(Vector(input)).recalculate()
    assertEquals(
      result.workbook.sheets.head(ref"B2").value,
      CellValue.Formula("2*7", Some(num(14)))
    )
  }

  test("a plain-cell book recalculates exactly as before") {
    val plain = Workbook(
      Vector(
        Sheet(S)
          .put(ref"A1", num(10))
          .put(ref"A2", num(30))
          .put(ref"B2", CellValue.Formula("A1*2", Some(num(0))))
          .put(ref"B3", num(40))
          .put(ref"C1", CellValue.Formula("B3+1", Some(num(0))))
      )
    )
    val result = plain.recalculate()
    assertEquals(value(result.workbook, ref"B3"), Some(num(40)))
    assertEquals(value(result.workbook, ref"C1"), Some(num(41)))
    assertEquals(result.evaluated.getOrElse(S, Map.empty).keySet, Set(ref"B2", ref"C1"))
  }

  test("audit compares a date element with its saved serial, in either date system") {
    // {=A1:A2} over two date cells; B3 holds the serial a saved file reads back
    def dated(date1904: Boolean, b3Offset: Int = 0): Workbook =
      val d1 = java.time.LocalDateTime.of(2028, 1, 1, 0, 0)
      val d2 = d1.plusDays(1)
      def serial(d: java.time.LocalDateTime) =
        num(CellValue.dateTimeToExcelSerial(d, date1904) + b3Offset)
      val wb = Workbook(
        Vector(
          Sheet(S)
            .put(ref"A1", CellValue.DateTime(d1))
            .put(ref"A2", CellValue.DateTime(d2))
            .put(
              ref"B2",
              CellValue.Formula(
                "A1:A2",
                Some(serial(d1)),
                FormulaKind.ArrayFormula(CellRange(ref"B2", ref"B3"))
              )
            )
            .put(ref"B3", serial(d2))
        )
      )
      wb.copy(metadata = wb.metadata.copy(date1904 = date1904))
    assertEquals(dated(date1904 = false).audit.staleArrayMembers, Vector.empty)
    assertEquals(dated(date1904 = true).audit.staleArrayMembers, Vector.empty)
    assertEquals(
      dated(date1904 = false, b3Offset = 1).audit.staleArrayMembers.map(_._1),
      Vector(QualifiedRef(S, ref"B3"))
    )
  }

  test("audit notes a stale or blank array cell and is silent on a current one") {
    val stale = book(a2 = 30).audit.staleArrayMembers
    assertEquals(stale.map(_._1), Vector(QualifiedRef(S, ref"B3")))
    assert(stale.forall(_._2.contains("cached 40, the array at B2 computes 60")), stale.toString)
    assertEquals(book().audit.staleArrayMembers, Vector.empty)
    val blank = Workbook(
      Vector(
        Sheet(S)
          .put(ref"A1", num(10))
          .put(ref"A2", num(20))
          .put(ref"B2", cse("A1:A2*2", CellRange(ref"B2", ref"B3"), 20))
      )
    )
    assertEquals(
      blank.audit.staleArrayMembers.map(_._2),
      Vector("cached blank, the array at B2 computes 40 — run xl recalc")
    )
    // the recalculated book is current again
    assertEquals(book(a2 = 30).recalculate().workbook.audit.staleArrayMembers, Vector.empty)
    // an array downstream of a volatile cell has no fixed value to compare: skipped
    val volatileInput = book(a2 = 30).update(
      S,
      _.put(ref"A1", CellValue.Formula("RAND()*0+10", Some(num(10))))
    )
    assertEquals(
      volatileInput.fold(e => fail(e.toString), _.audit.staleArrayMembers),
      Vector.empty
    )
    // an array in a cycle (A1 reads B3, the array reads A1): recalculation's fixpoint does not
    // rewrite its cells, so audit does not ask for a recalc that cannot clear the note
    val circular = book(a2 = 30).update(
      S,
      _.put(ref"A1", CellValue.Formula("B3*0+10", Some(num(10))))
    )
    assertEquals(circular.fold(e => fail(e.toString), _.audit.staleArrayMembers), Vector.empty)
  }
