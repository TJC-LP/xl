package com.tjclp.xl

import munit.ScalaCheckSuite
import org.scalacheck.{Gen, Prop}
import org.scalacheck.Prop.*
import com.tjclp.xl.addressing.{ARef, Column, Row, SheetName}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.patch.Patch
import com.tjclp.xl.sheets.{ColumnProperties, RowProperties, Sheet}
import com.tjclp.xl.styles.units.StyleId

/**
 * #907: a Batch applies each run of consecutive Puts in one rebuild of the cell store. The result
 * is the fold of single applications, for every mix of Puts and other patches, with repeated
 * references, existing styled cells and row and column default styles.
 */
class PatchBatchPutRunSpec extends ScalaCheckSuite:

  private def at(col: Int, row: Int): ARef = ARef.from0(col, row)

  // A 6x6 corner, so runs revisit references and hit the styled row and column
  private val genRef: Gen[ARef] = for
    c <- Gen.choose(0, 5)
    r <- Gen.choose(0, 5)
  yield at(c, r)

  private val genValue: Gen[CellValue] = Gen.oneOf(
    Gen.choose(-5, 5).map(n => CellValue.Number(BigDecimal(n))),
    Gen.alphaStr.map(CellValue.Text(_)),
    Gen.const(CellValue.Empty),
    Gen.const(CellValue.Bool(true))
  )

  private val genPatch: Gen[Patch] = Gen.frequency(
    8 -> (for r <- genRef; v <- genValue yield Patch.Put(r, v)),
    1 -> genRef.map(Patch.Remove(_)),
    1 -> (for r <- genRef; s <- Gen.choose(1, 3) yield Patch.SetStyle(r, StyleId(s)))
  )

  private def base(styledAxes: Boolean): Sheet =
    val s = Sheet(SheetName.unsafe("T"))
      .put(at(1, 1), CellValue.Number(BigDecimal(9)))
      .put(at(2, 2), CellValue.Text("keep"))
    val styled = s.put(Patch.SetStyle(at(1, 1), StyleId(2)))
    if !styledAxes then styled
    else
      styled
        .setRowProperties(Row.from0(3), RowProperties(styleId = Some(StyleId(1))))
        .setColumnProperties(Column.from0(4), ColumnProperties(styleId = Some(StyleId(3))))

  private def folded(sheet: Sheet, patches: Vector[Patch]): Sheet =
    patches.foldLeft(sheet)(Patch.applyPatch)

  property("Batch equals the fold of applyPatch (plain sheet)") {
    forAll(Gen.listOfN(40, genPatch).map(_.toVector)) { patches =>
      val sheet = base(styledAxes = false)
      assertEquals(Patch.applyPatch(sheet, Patch.Batch(patches)), folded(sheet, patches))
    }
  }

  property("Batch equals the fold of applyPatch (styled rows and columns)") {
    forAll(Gen.listOfN(40, genPatch).map(_.toVector)) { patches =>
      val sheet = base(styledAxes = true)
      assertEquals(Patch.applyPatch(sheet, Patch.Batch(patches)), folded(sheet, patches))
    }
  }

  test("a long run of Puts to one reference keeps the last") {
    val puts = (1 to 50).map(i => Patch.Put(at(0, 0), CellValue.Number(BigDecimal(i)))).toVector
    val out = Patch.applyPatch(base(false), Patch.Batch(puts))
    assertEquals(out(at(0, 0)).value, CellValue.Number(BigDecimal(50)))
  }

  test("a nested Batch and a run split by another patch apply in order") {
    val run = (0 until 6).map(i => Patch.Put(at(i, 0), CellValue.Number(BigDecimal(i)))).toVector
    val patches = run ++ Vector(Patch.Remove(at(2, 0))) ++ run.take(5) ++ Vector(Patch.Batch(run))
    val sheet = base(true)
    assertEquals(Patch.applyPatch(sheet, Patch.Batch(patches)), folded(sheet, patches))
  }
