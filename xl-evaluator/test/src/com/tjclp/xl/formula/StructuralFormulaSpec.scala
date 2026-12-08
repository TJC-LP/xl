package com.tjclp.xl.formula

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.{CellError, CellValue}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook
import com.tjclp.xl.formula.eval.{StructuralCachePolicy, StructuralEditor}
import com.tjclp.xl.unsafe.*
import munit.FunSuite

/**
 * GH-128 / GH-129: structural editing WITH formula rewriting (the xl-evaluator layer over the pure
 * xl-core cell shift). Covers conditional shifting, #REF! on deletion, range shrink, the
 * insert↔delete identity law, and cross-sheet reference rewriting.
 */
@SuppressWarnings(Array("org.wartremover.warts.OptionPartial"))
class StructuralFormulaSpec extends FunSuite:

  private val S = SheetName.unsafe("S")

  private def sheetNamed(wb: Workbook, n: String): Sheet =
    wb.sheets.find(_.name == SheetName.unsafe(n)).get

  private def formulaCell(s: String): CellValue = CellValue.Formula(s, None)

  test("insert rows shifts local refs at/after the insertion point") {
    val s = new Sheet(name = S)
      .put(ref"B1", formulaCell("=A5"))
      .put(ref"B2", formulaCell("=A1"))
    val r = StructuralEditor.insertRowsChecked(Workbook(Vector(s)), S, at = 2, count = 1).unsafe
    val s2 = sheetNamed(r, "S")
    assertEquals(s2(ref"B1").value, formulaCell("A6")) // A5 (row 4 >= 2) -> A6
    assertEquals(s2(ref"B2").value, formulaCell("A1")) // A1 (row 0 < 2) unchanged
  }

  test("insert rows moves the formula cell itself and still rewrites refs") {
    val s = new Sheet(name = S).put(ref"B5", formulaCell("=A1"))
    val r = StructuralEditor.insertRowsChecked(Workbook(Vector(s)), S, at = 2, count = 1).unsafe
    val s2 = sheetNamed(r, "S")
    assertEquals(s2(ref"B6").value, formulaCell("A1")) // cell B5 (row 4) -> B6; ref A1 unchanged
    assert(!s2.contains(ref"B5"))
  }

  test("delete rows: ref into the deleted band becomes the #REF! literal") {
    val s = new Sheet(name = S).put(ref"B1", formulaCell("=A3"))
    val r = StructuralEditor.deleteRowsChecked(Workbook(Vector(s)), S, at = 2, count = 1).unsafe
    // A3 = row index 2 = the deleted row; GH-629: the formula stays a formula, as Excel writes it
    assertEquals(sheetNamed(r, "S")(ref"B1").value, formulaCell("#REF!"))
  }

  // ===== GH-629: a deleted reference is #REF! IN PLACE; the rest of the formula survives =====

  test("GH-629: delete-rows rewrites the deleted reference, not the whole formula") {
    val s = new Sheet(name = S)
      .put(ref"C5", CellValue.Formula("A1+B3", Some(CellValue.Number(BigDecimal(7)))))
    val r = StructuralEditor.deleteRowsChecked(Workbook(Vector(s)), S, at = 0, count = 1).unsafe
    // row 1 deleted: A1 is gone, B3 moves up to B2, the cell itself moves to C4; cache withdrawn
    assertEquals(sheetNamed(r, "S")(ref"C4").value, CellValue.Formula("#REF!+B2", None))
  }

  test("GH-629: delete-cols rewrites a deleted argument inside a call") {
    val s = new Sheet(name = S).put(ref"Z1", formulaCell("COUNTIF($A:$A,B1)"))
    val r = StructuralEditor.deleteColumnsChecked(Workbook(Vector(s)), S, at = 1, count = 1).unsafe
    assertEquals(sheetNamed(r, "S")(ref"Y1").value, formulaCell("COUNTIF($A:$A,#REF!)"))
  }

  test("GH-629: a deleted range in a range slot is SUM(#REF!); other arguments survive") {
    val s = new Sheet(name = S).put(ref"D1", formulaCell("SUM(A1:A2)+SUM(B1:B2)"))
    val r = StructuralEditor.deleteRowsChecked(Workbook(Vector(s)), S, at = 0, count = 2).unsafe
    // both ranges lie entirely in the deleted band; the cell moves up two rows... no: it is on
    // row 1, which is deleted — so pin the shape on a formula outside the band instead
    val s2 = new Sheet(name = S).put(ref"D5", formulaCell("SUM(A1:A2)+SUM(B3:B4)"))
    val r2 = StructuralEditor.deleteRowsChecked(Workbook(Vector(s2)), S, at = 0, count = 2).unsafe
    assertEquals(sheetNamed(r2, "S")(ref"D3").value, formulaCell("SUM(#REF!)+SUM(B1:B2)"))
    assert(!sheetNamed(r, "S").contains(ref"D1"))
  }

  test("GH-629: a deleted cross-sheet reference is #REF! in the reader's formula") {
    val data = new Sheet(name = SheetName.unsafe("Data")).put(ref"A1", CellValue.Number(1))
    val report = new Sheet(name = SheetName.unsafe("Report"))
      .put(ref"B1", CellValue.Formula("Data!A1*2", Some(CellValue.Number(BigDecimal(2)))))
    val r =
      StructuralEditor
        .deleteRowsChecked(Workbook(Vector(data, report)), SheetName.unsafe("Data"), 0, 1)
        .unsafe
    assertEquals(sheetNamed(r, "Report")(ref"B1").value, CellValue.Formula("#REF!*2", None))
  }

  test("GH-629: the rewritten formula evaluates to the #REF! error value") {
    val s = new Sheet(name = S)
      .put(ref"B1", CellValue.Number(5))
      .put(ref"C5", formulaCell("A1+B3"))
    val r = StructuralEditor.deleteRowsChecked(Workbook(Vector(s)), S, at = 0, count = 1).unsafe
    val edited = sheetNamed(r, "S")
    assertEquals(edited.evaluateFormula("=#REF!+B2"), Right(CellValue.Error(CellError.Ref)))
    assertEquals(edited.evaluateCell(ref"C4"), Right(CellValue.Error(CellError.Ref)))
  }

  test("delete rows: refs after the band shift up") {
    val s = new Sheet(name = S).put(ref"B1", formulaCell("=A5"))
    val r = StructuralEditor.deleteRowsChecked(Workbook(Vector(s)), S, at = 2, count = 1).unsafe
    assertEquals(sheetNamed(r, "S")(ref"B1").value, formulaCell("A4")) // A5 (row 4) -> A4
  }

  test("delete rows: a range straddling the deletion shrinks") {
    val s = new Sheet(name = S).put(ref"B1", formulaCell("=SUM(A1:A10)"))
    val r = StructuralEditor.deleteRowsChecked(Workbook(Vector(s)), S, at = 2, count = 1).unsafe
    assertEquals(sheetNamed(r, "S")(ref"B1").value, formulaCell("SUM(A1:A9)"))
  }

  test("insert then delete the same band is identity on formula refs") {
    val s = new Sheet(name = S).put(ref"B1", formulaCell("=A5"))
    val inserted =
      StructuralEditor.insertRowsChecked(Workbook(Vector(s)), S, at = 2, count = 2).unsafe
    val restored = StructuralEditor.deleteRowsChecked(inserted, S, at = 2, count = 2).unsafe
    assertEquals(sheetNamed(restored, "S")(ref"B1").value, formulaCell("A5"))
  }

  test("insert columns shifts column refs at/after the insertion point") {
    val s = new Sheet(name = S).put(ref"A1", formulaCell("=C1"))
    val r = StructuralEditor.insertColumnsChecked(Workbook(Vector(s)), S, at = 1, count = 1).unsafe
    // C1 (col 2 >= 1) -> D1; cell A1 (col 0 < 1) stays put
    assertEquals(sheetNamed(r, "S")(ref"A1").value, formulaCell("D1"))
  }

  test("delete columns: ref into the deleted band becomes the #REF! literal") {
    val s = new Sheet(name = S).put(ref"A1", formulaCell("=C1"))
    val r = StructuralEditor.deleteColumnsChecked(Workbook(Vector(s)), S, at = 2, count = 1).unsafe
    // C1 = col index 2 = the deleted column
    assertEquals(sheetNamed(r, "S")(ref"A1").value, formulaCell("#REF!"))
  }

  test("cross-sheet references to the edited sheet are rewritten") {
    val data = new Sheet(name = SheetName.unsafe("Data")).put(ref"A5", CellValue.Number(99))
    val report =
      new Sheet(name = SheetName.unsafe("Report")).put(ref"B1", formulaCell("=Data!A5"))
    val r =
      StructuralEditor
        .insertRowsChecked(Workbook(Vector(data, report)), SheetName.unsafe("Data"), 2, 1)
        .unsafe
    assertEquals(sheetNamed(r, "Report")(ref"B1").value, formulaCell("Data!A6"))
  }

  test("references to OTHER sheets are left untouched") {
    val data = new Sheet(name = SheetName.unsafe("Data"))
    val report = new Sheet(name = SheetName.unsafe("Report")).put(ref"B1", formulaCell("=Data!A5"))
    // Edit Report (not Data); the cross-ref to Data must not move.
    val r =
      StructuralEditor
        .insertRowsChecked(Workbook(Vector(data, report)), SheetName.unsafe("Report"), 2, 1)
        .unsafe
    assertEquals(sheetNamed(r, "Report")(ref"B1").value, formulaCell("Data!A5"))
  }

  // ===== GH-428: insert-side clamp at the sheet edge =====

  test("GH-428: a formula ref pushed past the last row degrades to #REF!") {
    val s = new Sheet(name = S)
      .put(ref"B1", formulaCell("A1048576"))
      .put(ref"C1", formulaCell("XFD1"))
    val rows = StructuralEditor.insertRowsChecked(Workbook(Vector(s)), S, at = 0, count = 1).unsafe
    // the formula cell itself moved to B2; its ref had no home past the edge (GH-629: the
    // reference is the #REF! literal; the formula stays a formula)
    assertEquals(sheetNamed(rows, "S")(ref"B2").value, formulaCell("#REF!"))
    val cols =
      StructuralEditor.insertColumnsChecked(Workbook(Vector(s)), S, at = 0, count = 1).unsafe
    assertEquals(sheetNamed(cols, "S")(ref"D1").value, formulaCell("#REF!"))
  }

  test("GH-428: a range end clamps at the edge; a range start pushed past it voids the formula") {
    val s = new Sheet(name = S)
      .put(ref"B1", formulaCell("SUM(A10:A1048576)"))
      .put(ref"C1", formulaCell("SUM(A1048570:A1048576)"))
    val r = StructuralEditor.insertRowsChecked(Workbook(Vector(s)), S, at = 2, count = 2).unsafe
    val s2 = sheetNamed(r, "S")
    assertEquals(s2(ref"B1").value, formulaCell("SUM(A12:A1048576)")) // end pinned at the max
    val voided =
      StructuralEditor.insertRowsChecked(Workbook(Vector(s)), S, at = 0, count = 10).unsafe
    // the formula cell itself moved to C11; its range START passed the edge -> SUM(#REF!)
    assertEquals(sheetNamed(voided, "S")(ref"C11").value, formulaCell("SUM(#REF!)"))
  }

  // ===== GH-427: equals-free rewrite + structural cache invalidation =====

  test("GH-427: rewrite prints the model's equals-free form (no '=' lands in <f>)") {
    val s = new Sheet(name = S).put(ref"B1", formulaCell("A5*2")) // file-canonical form
    val r = StructuralEditor.insertRowsChecked(Workbook(Vector(s)), S, at = 2, count = 1).unsafe
    assertEquals(sheetNamed(r, "S")(ref"B1").value, formulaCell("A6*2"))
  }

  test("structural edits invalidate caches even when every formula reference survives") {
    val cached = Some(CellValue.Number(BigDecimal(4)))
    val s = new Sheet(name = S)
      .put(ref"B1", CellValue.Formula("A5*2", cached))
      .put(ref"B2", CellValue.Formula("A1*3", cached)) // refs above the cut: position unchanged
    val r = StructuralEditor.insertRowsChecked(Workbook(Vector(s)), S, at = 2, count = 1).unsafe
    val s2 = sheetNamed(r, "S")
    assertEquals(s2(ref"B1").value, CellValue.Formula("A6*2", None))
    // Default (unflagged) behaviour is unchanged: B2's cache drops even though nothing it reads
    // moved. `preserveUntouchedCaches` is what opts into the GH-503 narrowing.
    assertEquals(s2(ref"B2").value, CellValue.Formula("A1*3", None))
  }

  // ===== GH-503: opt-in cache preservation for edits the formula cannot have noticed =====

  test("GH-503: preserveUntouchedCaches keeps a cache nothing the edit touched can change") {
    val cached = Some(CellValue.Number(BigDecimal(4)))
    val s = new Sheet(name = S)
      .put(ref"A1", CellValue.Number(BigDecimal(2)))
      .put(ref"B2", CellValue.Formula("A1*3", cached)) // reads A1, above the cut
    val r = StructuralEditor
      .insertRowsChecked(Workbook(Vector(s)), S, at = 20, count = 1, preserveUntouchedCaches = true)
      .unsafe
    assertEquals(sheetNamed(r, "S")(ref"B2").value, CellValue.Formula("A1*3", cached))
  }

  test("GH-503: a RELOCATED formula drops its cache even when its text is identical") {
    // The position-sensitive case: =ROW() keeps its text and changes its answer. `ref` is a
    // POST-shift address while the cone is keyed on PRE-edit ones, so relocation is tested
    // against the post-edit cut rather than by cone membership.
    val cached = Some(CellValue.Number(BigDecimal(30)))
    val s = new Sheet(name = S).put(ref"C30", CellValue.Formula("ROW()", cached))
    val r = StructuralEditor
      .insertRowsChecked(Workbook(Vector(s)), S, at = 19, count = 1, preserveUntouchedCaches = true)
      .unsafe
    assertEquals(sheetNamed(r, "S")(ref"C31").value, CellValue.Formula("ROW()", None))
  }

  test("GH-503: a formula IN the edit's cone drops its cache under the flag too") {
    val cached = Some(CellValue.Number(BigDecimal(777)))
    val s = new Sheet(name = S)
      .put(ref"A25", CellValue.Number(BigDecimal(5)))
      .put(ref"C1", CellValue.Formula("A25*2", cached)) // reads a cell the insert MOVES
    val r = StructuralEditor
      .insertRowsChecked(Workbook(Vector(s)), S, at = 20, count = 1, preserveUntouchedCaches = true)
      .unsafe
    // A25 moved to A26, so the reference is rewritten — a changed question, no cache carried.
    assertEquals(sheetNamed(r, "S")(ref"C1").value, CellValue.Formula("A26*2", None))
  }

  test("GH-503: a shrinking SUM drops its cache under the flag (text changed)") {
    val cached = Some(CellValue.Number(BigDecimal(6)))
    val s = new Sheet(name = S)
      .put(ref"A1", CellValue.Number(BigDecimal(1)))
      .put(ref"A2", CellValue.Number(BigDecimal(2)))
      .put(ref"A3", CellValue.Number(BigDecimal(3)))
      .put(ref"C1", CellValue.Formula("SUM(A1:A3)", cached))
    val r = StructuralEditor
      .deleteRowsChecked(Workbook(Vector(s)), S, at = 1, count = 1, preserveUntouchedCaches = true)
      .unsafe
    assertEquals(sheetNamed(r, "S")(ref"C1").value, CellValue.Formula("SUM(A1:A2)", None))
  }

  // ===== GH-509: CarryForward — every pre-edit cache rides through (the caller marks the
  // book fullCalcOnLoad); only the GH-507 blind closure is still withdrawn =====

  private val carry = StructuralCachePolicy.CarryForward

  private def cachedNum(n: Int): Option[CellValue] = Some(CellValue.Number(BigDecimal(n)))

  test("GH-509: CarryForward keeps the cache of a rewritten, a relocated and a dynamic formula") {
    val s = new Sheet(name = S)
      .put(ref"A25", CellValue.Number(BigDecimal(5)))
      .put(ref"C1", CellValue.Formula("A25*2", cachedNum(777))) // reference rewritten by the shift
      .put(ref"C30", CellValue.Formula("ROW()", cachedNum(30))) // relocated, position-sensitive
      .put(ref"F1", CellValue.Formula("INDIRECT(\"A25\")*2", cachedNum(10))) // dynamic reference
      .put(
        ref"G1",
        CellValue.Formula("F1+1", cachedNum(11))
      ) // static dependent of the dynamic cell
    val r = StructuralEditor
      .insertRowsChecked(Workbook(Vector(s)), S, at = 20, count = 1, policy = carry)
      .unsafe
    val s2 = sheetNamed(r, "S")
    assertEquals(s2(ref"C1").value, CellValue.Formula("A26*2", cachedNum(777)))
    assertEquals(s2(ref"C31").value, CellValue.Formula("ROW()", cachedNum(30)))
    assertEquals(s2(ref"F1").value, CellValue.Formula("INDIRECT(\"A25\")*2", cachedNum(10)))
    assertEquals(s2(ref"G1").value, CellValue.Formula("F1+1", cachedNum(11)))
  }

  test("GH-509: CarryForward drops nothing a resolvable pre-edit book cached, on every axis") {
    // Two sheets, every reference shape the editor rewrites or relocates: local refs above and
    // below the cut, a range the edit shrinks or grows, cross-sheet readers of the edited sheet,
    // a reader through a defined name, a position-sensitive formula and a pre-existing gap. Rows
    // 5-6 and column C hold no formula, so the delete bands remove data but never a formula cell,
    // and the multiset of cached values must be identical before and after each of the four
    // edits — the edit moves caches, never drops them.
    val data = (1 to 10)
      .foldLeft(Sheet("Data")) { (sh, i) =>
        val withInput = sh.put(ARef.from0(0, i - 1), CellValue.Number(BigDecimal(i)))
        if i == 5 || i == 6 then withInput
        else withInput.put(ARef.from0(1, i - 1), CellValue.Formula(s"A$i*2", cachedNum(700 + i)))
      }
      .put(ref"D1", CellValue.Formula("SUM(A1:A10)", cachedNum(55)))
      .put(ref"D2", CellValue.Formula("SUM(B1:B10)", None)) // a gap the file already had
      .put(ref"E3", CellValue.Formula("ROW()+COLUMN()", cachedNum(8)))
    val other = Sheet("Other")
      .put(ref"B1", CellValue.Formula("Data!A7*2", cachedNum(14)))
      .put(ref"B2", CellValue.Formula("SUM(Data!A1:A10)", cachedNum(55)))
      .put(ref"B3", CellValue.Formula("SUM(MyRange)", cachedNum(55)))
      .put(ref"B4", CellValue.Formula("B1+B2", cachedNum(69)))
    val wb = Workbook(data, other).withDefinedName("MyRange", "Data!$A$1:$A$10")
    val target = SheetName.unsafe("Data")
    def caches(w: Workbook): Seq[Option[CellValue]] =
      w.sheets
        .flatMap(_.cells.iterator.map(_.value))
        .collect { case CellValue.Formula(_, cached, _) => cached }
        .sortBy(_.toString)
    val expected = caches(wb)
    assertEquals(expected.size, 15, "premise: the fixture carries 15 formula cells")
    val edits = List(
      "insert rows" -> StructuralEditor
        .insertRowsChecked(wb, target, at = 4, count = 2, policy = carry)
        .unsafe,
      "delete rows" -> StructuralEditor
        .deleteRowsChecked(wb, target, at = 4, count = 2, policy = carry)
        .unsafe,
      "insert cols" -> StructuralEditor
        .insertColumnsChecked(wb, target, at = 0, count = 1, policy = carry)
        .unsafe,
      "delete cols" -> StructuralEditor
        .deleteColumnsChecked(wb, target, at = 2, count = 1, policy = carry)
        .unsafe
    )
    edits.foreach { case (label, edited) =>
      assertEquals(caches(edited), expected, s"$label changed the multiset of cached values")
    }
    // Sanity: the edits really did rewrite text and relocate cells — the caches moved WITH them.
    val inserted = sheetNamed(edits(0)._2, "Data")
    assertEquals(inserted(ref"D1").value, CellValue.Formula("SUM(A1:A12)", cachedNum(55)))
    assertEquals(inserted(ref"B12").value, CellValue.Formula("A12*2", cachedNum(710)))
    assertEquals(inserted(ref"E3").value, CellValue.Formula("ROW()+COLUMN()", cachedNum(8)))
    assertEquals(
      sheetNamed(edits(0)._2, "Other")(ref"B1").value,
      CellValue.Formula("Data!A9*2", cachedNum(14))
    )
    val deleted = sheetNamed(edits(1)._2, "Data")
    assertEquals(deleted(ref"D1").value, CellValue.Formula("SUM(A1:A8)", cachedNum(55)))
    assertEquals(deleted(ref"B5").value, CellValue.Formula("A5*2", cachedNum(707)))
    assertEquals(
      sheetNamed(edits(1)._2, "Other")(ref"B3").value,
      CellValue.Formula("SUM(MyRange)", cachedNum(55))
    )
    assertEquals(
      edits(1)._2.metadata.definedNames.find(_.name == "MyRange").map(_.formula),
      Some("Data!$A$1:$A$8"),
      "the name still shrinks with the edit"
    )
  }

  test("GH-509: the Boolean bridge maps to Invalidate / PreserveUntouched byte-identically") {
    val s = new Sheet(name = S)
      .put(ref"A1", CellValue.Number(BigDecimal(2)))
      .put(ref"A25", CellValue.Number(BigDecimal(5)))
      .put(ref"B2", CellValue.Formula("A1*3", cachedNum(6))) // untouched: kept only under the flag
      .put(ref"C1", CellValue.Formula("A25*2", cachedNum(10))) // rewritten: dropped under both
      .put(ref"C30", CellValue.Formula("ROW()", cachedNum(30))) // relocated: dropped under both
    val wb = Workbook(Vector(s))
    assertEquals(
      StructuralEditor.insertRowsChecked(wb, S, at = 20, count = 1).unsafe,
      StructuralEditor
        .insertRowsChecked(
          wb,
          S,
          at = 20,
          count = 1,
          policy = StructuralCachePolicy.Invalidate
        )
        .unsafe
    )
    assertEquals(
      StructuralEditor
        .insertRowsChecked(wb, S, at = 20, count = 1, preserveUntouchedCaches = true)
        .unsafe,
      StructuralEditor
        .insertRowsChecked(
          wb,
          S,
          at = 20,
          count = 1,
          policy = StructuralCachePolicy.PreserveUntouched
        )
        .unsafe
    )
    assertEquals(
      StructuralEditor
        .deleteColumnsChecked(wb, S, at = 20, count = 1, preserveUntouchedCaches = true),
      StructuralEditor
        .deleteColumnsChecked(
          wb,
          S,
          at = 20,
          count = 1,
          policy = StructuralCachePolicy.PreserveUntouched
        )
    )
    // and the two older policies still differ from CarryForward exactly where GH-503 says
    val kept = sheetNamed(StructuralEditor.insertRowsChecked(wb, S, 20, 1, carry).unsafe, "S")
    assertEquals(kept(ref"C1").value, CellValue.Formula("A26*2", cachedNum(10)))
    assertEquals(kept(ref"C31").value, CellValue.Formula("ROW()", cachedNum(30)))
    val narrowed = sheetNamed(StructuralEditor.insertRowsChecked(wb, S, 20, 1, true).unsafe, "S")
    assertEquals(narrowed(ref"B2").value, CellValue.Formula("A1*3", cachedNum(6)))
    assertEquals(narrowed(ref"C1").value, CellValue.Formula("A26*2", None))
    assertEquals(narrowed(ref"C31").value, CellValue.Formula("ROW()", None))
  }

  test(
    "GH-509: CarryForward still withdraws a reader behind an unparseable name and its dependents"
  ) {
    // The GH-507 closure is the one exception to the carry: a cache the static graph cannot
    // justify at all is withdrawn under every policy, so default and --no-recalc agree on it.
    // `Outer -> Blind` parses, but resolving it needs Blind's malformed union definition (a
    // dangling `,`), which does not.
    val data = (1 to 10).foldLeft(Sheet("Data")) { (sh, i) =>
      sh.put(ARef.from0(0, i - 1), CellValue.Number(BigDecimal(i)))
    }
    val other = Sheet("Other")
      .put(ref"B2", CellValue.Formula("SUM(Outer)", cachedNum(33))) // blind through the alias
      .put(ref"B3", CellValue.Formula("B2*2", cachedNum(66))) // dependent of a blind reader
      .put(ref"B4", CellValue.Formula("ZZZNOTAFUNC(B5)", cachedNum(9))) // itself unparseable
      .put(ref"B5", CellValue.Formula("1+1", cachedNum(2))) // independent, resolvable
      .put(ref"B6", CellValue.Formula("SUM(Data!A1:A10)", cachedNum(55))) // resolvable reader
    val wb = Workbook(data, other)
      .withDefinedName("Blind", "Data!$A$1:$A$3,Data!$A$8:$A$10,")
      .withDefinedName("Outer", "Blind")
    val r =
      StructuralEditor
        .deleteRowsChecked(wb, SheetName.unsafe("Data"), at = 1, count = 1, policy = carry)
        .unsafe
    val o = sheetNamed(r, "Other")
    assertEquals(o(ref"B2").value, CellValue.Formula("SUM(Outer)", None))
    assertEquals(o(ref"B3").value, CellValue.Formula("B2*2", None))
    assertEquals(o(ref"B4").value, CellValue.Formula("ZZZNOTAFUNC(B5)", None))
    assertEquals(o(ref"B5").value, CellValue.Formula("1+1", cachedNum(2)))
    assertEquals(o(ref"B6").value, CellValue.Formula("SUM(Data!A1:A9)", cachedNum(55)))
  }

  test("GH-509: CarryForward keys the blind closure on PRE-edit addresses of relocated cells") {
    // A blind reader ON the edited sheet, below the cut, moves with the insert. The closure is
    // built from the pre-edit book, so its membership must be tested against where the cell WAS,
    // not where it landed — otherwise every relocated blind reader would slip through.
    val data = (1 to 10)
      .foldLeft(Sheet("Data")) { (sh, i) =>
        sh.put(ARef.from0(0, i - 1), CellValue.Number(BigDecimal(i)))
      }
      .put(ref"C30", CellValue.Formula("SUM(Blind)", cachedNum(33))) // blind, relocates to C31
      .put(ref"D30", CellValue.Formula("C30*2", cachedNum(66))) // its dependent, relocates too
      .put(ref"E30", CellValue.Formula("A1*2", cachedNum(777))) // resolvable, relocates, carried
    val wb = Workbook(data).withDefinedName("Blind", "Data!$A$1:$A$3,Data!$A$8:$A$10,")
    val r =
      StructuralEditor
        .insertRowsChecked(wb, SheetName.unsafe("Data"), at = 5, count = 1, policy = carry)
        .unsafe
    val d = sheetNamed(r, "Data")
    assertEquals(d(ref"C31").value, CellValue.Formula("SUM(Blind)", None))
    assertEquals(d(ref"D31").value, CellValue.Formula("C31*2", None))
    assertEquals(d(ref"E31").value, CellValue.Formula("A1*2", cachedNum(777)))
  }

  test(
    "GH-509 review: PreserveUntouched withdraws every reader of a deleted band — direct, #REF!-ed, transitive and cross-sheet — and keeps the rest"
  ) {
    // The LibreOffice reproduction from the #509 review: A1=5, A2=10, B1=SUM(A1:A2), B2=ROW()*10,
    // C1=B1+B2, delete row 2. The truth is B1=5 and C1=#REF!; the pre-edit 15 and 35 must not
    // survive under the policy the CLI's --no-recalc uses, because LibreOffice (default "never
    // recalculate on load") and every cache-only reader display a carried <v> as-is. The
    // withdrawal must be transitive and cross the sheet boundary (Other!A1 reads C1 two hops
    // away) and must spare what the edit provably left alone (D1 and Other!A2 read only A1,
    // above the cut, with unchanged text and address).
    val s = new Sheet(name = S)
      .put(ref"A1", CellValue.Number(BigDecimal(5)))
      .put(ref"A2", CellValue.Number(BigDecimal(10)))
      .put(ref"B1", CellValue.Formula("SUM(A1:A2)", cachedNum(15))) // range the band shortens
      .put(ref"B2", CellValue.Formula("ROW()*10", cachedNum(20))) // deleted with its row
      .put(ref"C1", CellValue.Formula("B1+B2", cachedNum(35))) // reads a deleted cell -> #REF!
      .put(ref"D1", CellValue.Formula("A1*2", cachedNum(10))) // reads above the cut only
    val other = Sheet("Other")
      .put(ref"A1", CellValue.Formula("S!C1*2", cachedNum(70))) // two-hop, cross-sheet
      .put(ref"A2", CellValue.Formula("S!D1+1", cachedNum(11))) // reads a provably unchanged cell
    val r = StructuralEditor
      .deleteRowsChecked(
        Workbook(s, other),
        S,
        at = 1,
        count = 1,
        policy = StructuralCachePolicy.PreserveUntouched
      )
      .unsafe
    val edited = sheetNamed(r, "S")
    assertEquals(edited(ref"B1").value, CellValue.Formula("SUM(A1:A1)", None))
    assertEquals(edited(ref"C1").value, CellValue.Formula("B1+#REF!", None))
    assertEquals(edited(ref"D1").value, CellValue.Formula("A1*2", cachedNum(10)))
    assert(edited.cells.get(ref"B2").isEmpty, "row 2 is gone")
    val o = sheetNamed(r, "Other")
    assertEquals(o(ref"A1").value, CellValue.Formula("S!C1*2", None))
    assertEquals(o(ref"A2").value, CellValue.Formula("S!D1+1", cachedNum(11)))
    // and CarryForward — the library-only policy — is exactly what LibreOffice cannot be trusted
    // with: it keeps the 15 and the 35 by design, for a caller who controls the reader.
    val carried = sheetNamed(
      StructuralEditor
        .deleteRowsChecked(Workbook(s, other), S, at = 1, count = 1, policy = carry)
        .unsafe,
      "S"
    )
    assertEquals(carried(ref"B1").value, CellValue.Formula("SUM(A1:A1)", cachedNum(15)))
    assertEquals(carried(ref"C1").value, CellValue.Formula("B1+#REF!", cachedNum(35)))
  }

  test("deleting a row invalidates the old cached result of a shrinking SUM range") {
    val s = new Sheet(name = S)
      .put(ref"A1", CellValue.Number(BigDecimal(1)))
      .put(ref"A2", CellValue.Number(BigDecimal(2)))
      .put(ref"A3", CellValue.Number(BigDecimal(3)))
      .put(
        ref"C1",
        CellValue.Formula("SUM(A1:A3)", Some(CellValue.Number(BigDecimal(6))))
      )
    val r = StructuralEditor.deleteRowsChecked(Workbook(Vector(s)), S, at = 1, count = 1).unsafe
    assertEquals(
      sheetNamed(r, "S")(ref"C1").value,
      CellValue.Formula("SUM(A1:A2)", None)
    )
  }

  test("moving a position-sensitive formula invalidates its cached result") {
    val s = new Sheet(name = S)
      .put(ref"B2", CellValue.Formula("ROW()", Some(CellValue.Number(BigDecimal(2)))))
    val r = StructuralEditor.insertRowsChecked(Workbook(Vector(s)), S, at = 0, count = 1).unsafe
    assertEquals(sheetNamed(r, "S")(ref"B3").value, CellValue.Formula("ROW()", None))
  }

  test("GH-427: a fully-deleted reference still degrades to #REF! (cache dropped)") {
    val s = new Sheet(name = S)
      .put(ref"B1", CellValue.Formula("A3", Some(CellValue.Number(BigDecimal(7)))))
    val r = StructuralEditor.deleteRowsChecked(Workbook(Vector(s)), S, at = 2, count = 1).unsafe
    assertEquals(sheetNamed(r, "S")(ref"B1").value, CellValue.Formula("#REF!", None))
  }

  // ===== GH-274: INDIRECT and structural edits =====

  test("GH-274: insert row freezes INDIRECT text but shifts INDIRECT ref arguments") {
    val s = new Sheet(name = S)
      .put(ref"B1", formulaCell("=INDIRECT(\"A5\")")) // text is data — frozen (Excel parity)
      .put(ref"C1", formulaCell("=INDIRECT(A5)")) // the A5 ARGUMENT is a real ref — shifts
    val r = StructuralEditor.insertRowsChecked(Workbook(Vector(s)), S, at = 2, count = 1).unsafe
    val s2 = sheetNamed(r, "S")
    assertEquals(s2(ref"B1").value, formulaCell("INDIRECT(\"A5\")"))
    assertEquals(s2(ref"C1").value, formulaCell("INDIRECT(A6)"))
  }

  // ===== GH-455: grouping parens survive the rewrite; untouched sheets ride byte-identical =====

  private def num(i: Int): CellValue = CellValue.Number(BigDecimal(i))

  test("GH-455: insert rows keeps grouping parens and the evaluated value (=E13/(E12*E14))") {
    val s = new Sheet(name = S)
      .put(ref"E12", num(2))
      .put(ref"E13", num(4))
      .put(ref"E14", num(2))
      .put(ref"G1", formulaCell("=E13/(E12*E14)"))
    val before = Workbook(Vector(s)).evaluateFormula("=E13/(E12*E14)", "S")
    assertEquals(before, Right(num(1)))
    val r = StructuralEditor.insertRowsChecked(Workbook(Vector(s)), S, at = 2, count = 2).unsafe
    val s2 = sheetNamed(r, "S")
    assertEquals(s2(ref"G1").value, formulaCell("E15/(E14*E16)"))
    assertEquals(r.evaluateFormula("=E15/(E14*E16)", "S"), before)
  }

  test("GH-455: insert rows keeps the nested grouped divisor (=E12/((E13+E14)/2))") {
    val s = new Sheet(name = S)
      .put(ref"E12", num(6))
      .put(ref"E13", num(2))
      .put(ref"E14", num(4))
      .put(ref"G1", formulaCell("=E12/((E13+E14)/2)"))
    val before = Workbook(Vector(s)).evaluateFormula("=E12/((E13+E14)/2)", "S")
    assertEquals(before, Right(num(2)))
    val r = StructuralEditor.insertRowsChecked(Workbook(Vector(s)), S, at = 2, count = 2).unsafe
    val s2 = sheetNamed(r, "S")
    assertEquals(s2(ref"G1").value, formulaCell("E14/((E15+E16)/2)"))
    assertEquals(r.evaluateFormula("=E14/((E15+E16)/2)", "S"), before)
  }

  test("GH-455: insert rows keeps the grouped sum inside IF/ROUND (tie-out stays 'Yes')") {
    val s = new Sheet(name = S)
      .put(ref"E12", num(6))
      .put(ref"E13", num(2))
      .put(ref"E14", num(4))
      .put(ref"G1", formulaCell("=IF(ROUND(E12-(E13+E14),0)=0,\"Yes\",\"No\")"))
    val r = StructuralEditor.insertRowsChecked(Workbook(Vector(s)), S, at = 2, count = 2).unsafe
    val s2 = sheetNamed(r, "S")
    // GH-484: the rewrite reprints in Excel's bare-comma file form
    assertEquals(
      s2(ref"G1").value,
      formulaCell("IF(ROUND(E14-(E15+E16),0)=0,\"Yes\",\"No\")")
    )
    assertEquals(
      r.evaluateFormula("=IF(ROUND(E14-(E15+E16), 0)=0, \"Yes\", \"No\")", "S"),
      Right(CellValue.Text("Yes"))
    )
  }

  test("GH-455: cross-sheet grouped divisor on a non-edited sheet keeps its parens") {
    val a = new Sheet(name = SheetName.unsafe("A"))
      .put(ref"E12", num(2))
      .put(ref"E13", num(4))
      .put(ref"E14", num(2))
    val b = new Sheet(name = SheetName.unsafe("B"))
      .put(ref"B1", formulaCell("=A!E13/(A!E12*A!E14)"))
    val r =
      StructuralEditor.insertRowsChecked(Workbook(Vector(a, b)), SheetName.unsafe("A"), 2, 2).unsafe
    assertEquals(sheetNamed(r, "B")(ref"B1").value, formulaCell("A!E15/(A!E14*A!E16)"))
    assertEquals(r.evaluateFormula("=A!E15/(A!E14*A!E16)", "B"), Right(num(1)))
  }

  test("GH-455: formulas on a non-participating sheet are byte-identical after insert-rows") {
    val cached = Some(num(7))
    val data = new Sheet(name = SheetName.unsafe("Data")).put(ref"A1", num(1))
    val other = new Sheet(name = SheetName.unsafe("Other")).put(ref"A1", num(7))
    val report = new Sheet(name = SheetName.unsafe("Report"))
      .put(ref"B1", CellValue.Formula("C1/(A1*D1)", cached)) // local refs only
      .put(ref"B2", CellValue.Formula("SUM(Other!A1:A5)", cached)) // refs a DIFFERENT sheet
      .put(
        ref"B3",
        CellValue.Formula("IF(A1,1,0)", cached)
      ) // would canonicalize to ", " if reprinted
    val r = StructuralEditor
      .insertRowsChecked(
        Workbook(Vector(data, other, report)),
        SheetName.unsafe("Data"),
        at = 0,
        count = 3
      )
      .unsafe
    val rep = sheetNamed(r, "Report")
    // Text AND cached values ride untouched: the sheet does not participate in the edit.
    assertEquals(rep(ref"B1").value, CellValue.Formula("C1/(A1*D1)", cached))
    assertEquals(rep(ref"B2").value, CellValue.Formula("SUM(Other!A1:A5)", cached))
    assertEquals(rep(ref"B3").value, CellValue.Formula("IF(A1,1,0)", cached))
  }

  test("GH-455: a two-hop cross-sheet dependent keeps its text but drops its stale cache") {
    val alpha = new Sheet(name = SheetName.unsafe("Alpha")).put(ref"A1", num(10))
    val beta = new Sheet(name = SheetName.unsafe("Beta"))
      .put(ref"A1", num(3))
      .put(ref"X1", CellValue.Formula("Alpha!A1", Some(num(10)))) // hop 1: names Alpha
      .put(ref"Y1", CellValue.Formula("X1*2", Some(num(20)))) // hop 2: never names Alpha
      .put(ref"Z1", CellValue.Formula("A1*3", Some(num(9)))) // independent control
    val r = StructuralEditor
      .insertRowsChecked(
        Workbook(Vector(alpha, beta)),
        SheetName.unsafe("Alpha"),
        at = 0,
        count = 1
      )
      .unsafe
    val out = sheetNamed(r, "Beta")
    // Hop 1 participates: rewritten and uncached (existing behavior).
    assertEquals(out(ref"X1").value, CellValue.Formula("Alpha!A2", None))
    // Hop 2 rides byte-identical in TEXT, but its cache transitively read Alpha: stale, dropped.
    assertEquals(out(ref"Y1").value, CellValue.Formula("X1*2", None))
    // Genuinely independent formula keeps text AND cache untouched.
    assertEquals(out(ref"Z1").value, CellValue.Formula("A1*3", Some(num(9))))
  }

  test("GH-455: a three-hop chain across three sheets is cache-invalidated end to end") {
    val alpha = new Sheet(name = SheetName.unsafe("Alpha")).put(ref"A1", num(10))
    val beta = new Sheet(name = SheetName.unsafe("Beta"))
      .put(ref"B1", CellValue.Formula("Alpha!A1", Some(num(10))))
    val gamma = new Sheet(name = SheetName.unsafe("Gamma"))
      .put(ref"C1", CellValue.Formula("Beta!B1*2", Some(num(20)))) // hop 2: never names Alpha
      .put(ref"D1", CellValue.Formula("C1+1", Some(num(21)))) // hop 3: local ref only
      .put(ref"C2", num(5))
      .put(ref"E1", CellValue.Formula("C2*2", Some(num(10)))) // independent control
    val r = StructuralEditor
      .insertRowsChecked(
        Workbook(Vector(alpha, beta, gamma)),
        SheetName.unsafe("Alpha"),
        at = 0,
        count = 2
      )
      .unsafe
    val out = sheetNamed(r, "Gamma")
    assertEquals(sheetNamed(r, "Beta")(ref"B1").value, CellValue.Formula("Alpha!A3", None))
    assertEquals(out(ref"C1").value, CellValue.Formula("Beta!B1*2", None))
    assertEquals(out(ref"D1").value, CellValue.Formula("C1+1", None))
    assertEquals(out(ref"E1").value, CellValue.Formula("C2*2", Some(num(10))))
  }

  test("GH-455: cross-sheet dynamic refs and their dependents drop stale caches") {
    val alpha = new Sheet(name = SheetName.unsafe("Alpha")).put(ref"A1", num(10))
    val beta = new Sheet(name = SheetName.unsafe("Beta"))
      .put(ref"X1", CellValue.Formula("INDIRECT(\"Alpha!A1\")", Some(num(10))))
      .put(ref"Y1", CellValue.Formula("X1*2", Some(num(20))))
      .put(ref"Z1", CellValue.Formula("1+2", Some(num(3))))
    val r = StructuralEditor
      .insertRowsChecked(
        Workbook(Vector(alpha, beta)),
        SheetName.unsafe("Alpha"),
        at = 0,
        count = 1
      )
      .unsafe
    val out = sheetNamed(r, "Beta")
    // INDIRECT text is data and stays byte-identical, but now resolves to the newly empty A1.
    assertEquals(out(ref"X1").value, CellValue.Formula("INDIRECT(\"Alpha!A1\")", None))
    assertEquals(out(ref"Y1").value, CellValue.Formula("X1*2", None))
    assertEquals(out(ref"Z1").value, CellValue.Formula("1+2", Some(num(3))))
  }

  test("GH-455: a non-edited sheet MENTIONING the edited sheet still rewrites (and only then)") {
    val data = new Sheet(name = SheetName.unsafe("Data"))
    val report = new Sheet(name = SheetName.unsafe("Report"))
      .put(ref"B1", CellValue.Formula("Data!A5*2", Some(num(7)))) // participates: rewritten
      .put(ref"B2", CellValue.Formula("\"Data\"&C1", Some(CellValue.Text("Datax")))) // text only
    val r = StructuralEditor
      .insertRowsChecked(
        Workbook(Vector(data, report)),
        SheetName.unsafe("Data"),
        at = 2,
        count = 1
      )
      .unsafe
    val rep = sheetNamed(r, "Report")
    assertEquals(rep(ref"B1").value, CellValue.Formula("Data!A6*2", None))
    // Mentions "Data" only inside a string literal: the AST gate proves non-participation.
    assertEquals(
      rep(ref"B2").value,
      CellValue.Formula("\"Data\"&C1", Some(CellValue.Text("Datax")))
    )
  }

  test("GH-484: structural rewrites keep Excel's bare-comma file form") {
    val s = new Sheet(name = S)
      .put(ref"B1", formulaCell("IF(A5=1,1,0)"))
      .put(ref"B2", formulaCell("SUMIF(A1:A10,\">2\",C1:C10)"))
    val r = StructuralEditor.insertRowsChecked(Workbook(Vector(s)), S, at = 2, count = 1).unsafe
    val s2 = sheetNamed(r, "S")
    assertEquals(s2(ref"B1").value, formulaCell("IF(A6=1,1,0)"))
    assertEquals(s2(ref"B2").value, formulaCell("SUMIF(A1:A11,\">2\",C1:C11)"))
  }

  // ===== GH-612: whole-column / whole-row references under structural edits =====

  test("GH-612: inserting or deleting rows leaves a whole-column reference unchanged") {
    val s = new Sheet(name = S)
      .put(ref"A5", formulaCell("SUM(E:E)"))
      .put(ref"B5", formulaCell("COUNTIF($E:$E,A5)"))
      .put(ref"C5", formulaCell("SUM(A:C)"))
    val inserted =
      StructuralEditor.insertRowsChecked(Workbook(Vector(s)), S, at = 2, count = 3).unsafe
    val si = sheetNamed(inserted, "S")
    assertEquals(si(ref"A8").value, formulaCell("SUM(E:E)"))
    assertEquals(si(ref"B8").value, formulaCell("COUNTIF($E:$E,A8)"))
    assertEquals(si(ref"C8").value, formulaCell("SUM(A:C)"))
    val deleted =
      StructuralEditor.deleteRowsChecked(Workbook(Vector(s)), S, at = 0, count = 2).unsafe
    val sd = sheetNamed(deleted, "S")
    assertEquals(sd(ref"A3").value, formulaCell("SUM(E:E)"))
    assertEquals(sd(ref"B3").value, formulaCell("COUNTIF($E:$E,A3)"))
    assertEquals(sd(ref"C3").value, formulaCell("SUM(A:C)"))
  }

  test("GH-612: column edits move, widen, narrow or void a whole-column reference") {
    val s = new Sheet(name = S)
      .put(ref"A1", formulaCell("SUM(E:E)"))
      .put(ref"A2", formulaCell("SUM(A:C)"))
      .put(ref"A3", formulaCell("SUM($E:$E)"))
    // insert before E: E:E -> F:F (anchors do not matter for structural edits); A:C widens
    val inserted =
      StructuralEditor.insertColumnsChecked(Workbook(Vector(s)), S, at = 2, count = 1).unsafe
    val si = sheetNamed(inserted, "S")
    assertEquals(si(ref"A1").value, formulaCell("SUM(F:F)"))
    assertEquals(si(ref"A2").value, formulaCell("SUM(A:D)"))
    assertEquals(si(ref"A3").value, formulaCell("SUM($F:$F)"))
    // delete column E entirely: SUM(#REF!); A:C untouched
    val deletedE =
      StructuralEditor.deleteColumnsChecked(Workbook(Vector(s)), S, at = 4, count = 1).unsafe
    val se = sheetNamed(deletedE, "S")
    assertEquals(se(ref"A1").value, formulaCell("SUM(#REF!)"))
    assertEquals(se(ref"A2").value, formulaCell("SUM(A:C)"))
    assertEquals(se(ref"A3").value, formulaCell("SUM(#REF!)"))
    // delete column B inside A:C: narrows to A:B; E:E moves left to D:D
    val deletedB =
      StructuralEditor.deleteColumnsChecked(Workbook(Vector(s)), S, at = 1, count = 1).unsafe
    val sb = sheetNamed(deletedB, "S")
    assertEquals(sb(ref"A1").value, formulaCell("SUM(D:D)"))
    assertEquals(sb(ref"A2").value, formulaCell("SUM(A:B)"))
  }

  test("GH-612: whole-row references move only with row edits") {
    val s = new Sheet(name = S)
      .put(ref"A1", formulaCell("SUM(3:3)"))
      .put(ref"B1", formulaCell("SUM($3:$10)"))
    val insertedRows =
      StructuralEditor.insertRowsChecked(Workbook(Vector(s)), S, at = 0, count = 2).unsafe
    val sr = sheetNamed(insertedRows, "S")
    assertEquals(sr(ref"A3").value, formulaCell("SUM(5:5)"))
    assertEquals(sr(ref"B3").value, formulaCell("SUM($5:$12)"))
    val insertedCols =
      StructuralEditor.insertColumnsChecked(Workbook(Vector(s)), S, at = 0, count = 1).unsafe
    val sc = sheetNamed(insertedCols, "S")
    assertEquals(sc(ref"B1").value, formulaCell("SUM(3:3)"))
    assertEquals(sc(ref"C1").value, formulaCell("SUM($3:$10)"))
    val deletedRow3 =
      StructuralEditor.deleteRowsChecked(Workbook(Vector(s)), S, at = 2, count = 1).unsafe
    val sd = sheetNamed(deletedRow3, "S")
    assertEquals(sd(ref"A1").value, formulaCell("SUM(#REF!)"))
    assertEquals(sd(ref"B1").value, formulaCell("SUM($3:$9)"))
    val deletedInside =
      StructuralEditor.deleteRowsChecked(Workbook(Vector(s)), S, at = 4, count = 2).unsafe
    assertEquals(sheetNamed(deletedInside, "S")(ref"B1").value, formulaCell("SUM($3:$8)"))
  }

  test("GH-612: a defined name over a whole column survives a row insert unchanged") {
    val s = new Sheet(name = S).put(ref"A1", formulaCell("SUM(col)"))
    val wb = Workbook(Vector(s)).withDefinedName("col", "S!$E:$E")
    val r = StructuralEditor.insertRowsChecked(wb, S, at = 0, count = 3).unsafe
    assertEquals(r.metadata.definedNames.map(_.formula), Vector("S!$E:$E"))
    val c = StructuralEditor.insertColumnsChecked(wb, S, at = 0, count = 1).unsafe
    assertEquals(c.metadata.definedNames.map(_.formula), Vector("S!$F:$F"))
  }
