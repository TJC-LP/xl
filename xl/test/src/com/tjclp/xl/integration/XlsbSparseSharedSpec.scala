package com.tjclp.xl.integration

import java.nio.file.{Files, Path}
import java.util.zip.ZipFile
import scala.jdk.CollectionConverters.*
import scala.util.Using
import cats.effect.IO
import cats.effect.unsafe.implicits.global
import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.cells.{CellValue, FormulaKind}
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.formula.eval.StructuralEditor
import com.tjclp.xl.io.{Excel, ExcelIO, XlsbStreamEdits}
import com.tjclp.xl.io.streaming.StreamingTransform.CellPatch
import com.tjclp.xl.ooxml.xlsb.Biff12

class XlsbSparseSharedSpec extends FunSuite:
  private def ok[A](v: XLResult[A]): A = v.fold(e => fail(e.message), identity)
  private def directory[A](run: (Path, Path) => A): A =
    val dir = Files.createTempDirectory("xlsb-sparse-shared")
    try
      val source = dir.resolve("source.xlsb")
      Using.resource(
        Option(getClass.getResourceAsStream("/fixtures/sheetjs-sparse-shared.xlsb"))
          .getOrElse(fail("missing source fixture"))
      )(in => Files.copy(in, source))
      run(source, dir)
    finally
      Using.resource(Files.walk(dir))(
        _.iterator.asScala.toVector.reverse.foreach(Files.deleteIfExists)
      )

  private def definitions(p: Path): Vector[Vector[Byte]] = Using.resource(new ZipFile(p.toFile)) {
    z =>
      val bytes =
        Using.resource(z.getInputStream(z.getEntry("xl/worksheets/sheet1.bin")))(_.readAllBytes())
      ok(Biff12.fold("sheet", bytes, 129, 130, Vector.empty[Vector[Byte]]) { (v, r) =>
        Right(if r.kind == 427 then v :+ r.payloadBytes.toVector else v)
      })
  }

  private val master = ARef.from1(7, 5)
  private val follower = ARef.from1(8, 6)
  private val corner = ARef.from1(6, 5)
  private def checkF(v: CellValue, expression: String, number: Int): Unit = v match
    case f: CellValue.Formula =>
      assertEquals(f.expression, expression)
      assertEquals(f.cachedValue, Some(CellValue.Number(number)))
    case other => fail(s"missing formula: $other")

  test("an Excel shared definition uses its actual master, including in filtered row streams") {
    directory { (source, _) =>
      val wb = Excel.read(source.toString); val sheet = wb.sheets(0)
      checkF(sheet(master).value, "ipcSummenproduktIntern($C5,G$2,$A$9,G$1)", 8)
      checkF(sheet(follower).value, "ipcSummenproduktIntern($C6,H$2,$A$9,H$1)", 10)
      val row = ExcelIO
        .instance[IO]
        .readSheetStreamRange(source, sheet.name.value, CellRange(follower, follower))
        .compile
        .toVector
        .unsafeRunSync()
      assertEquals(row.flatMap(_.cells.get(follower.col.index0)), Vector(sheet(follower).value))
    }
  }

  test("source and streaming overwrites keep independent cells and all surviving shared members") {
    directory { (source, dir) =>
      val wb = Excel.read(source.toString); val sheet = wb.sheets(0)
      assertEquals(definitions(source).size, 1)
      for at <- Vector(corner, master, follower); streaming <- Vector(false, true) do
        val out = dir.resolve(s"set-${at.toA1}-$streaming.xlsb")
        if streaming then
          ok(
            XlsbStreamEdits(
              source,
              out,
              Vector(
                XlsbStreamEdits
                  .SheetPatch(sheet.name.value, Map(at -> CellPatch.SetValue(CellValue.Number(99))))
              )
            )
          )
        else ok(Excel.writeXlsb(wb.put(sheet.put(at, CellValue.Number(99))), out.toString))
        val next = Excel.read(out.toString).sheets(0)
        assertEquals(next(at).value, CellValue.Number(99))
        sheet.cells.iterator
          .filter(_.ref != at)
          .foreach(c => assertEquals(next(c.ref).value, c.value, c.ref.toA1))
        if at == corner then assertEquals(definitions(out), definitions(source))
        if at == master then assertEquals(definitions(out), Vector.empty)
    }
  }

  test(
    "checked source row insertion preserves non-corner shared masters and their mixed references"
  ) {
    directory { (source, dir) =>
      val wb = Excel.read(source.toString); val sheet = wb.sheets(0)
      val out = dir.resolve("moved.xlsb")
      val moved = ok(StructuralEditor.insertRowsChecked(wb, sheet.name, 0, 1))
      ok(Excel.writeXlsb(moved, out.toString))
      val result = Excel.read(out.toString).sheets(0)
      val at = ARef.from1(8, 7)
      (result(at).value, moved.sheets(0)(at).value) match
        case (got: CellValue.Formula, expected: CellValue.Formula) =>
          assertEquals(got.expression, "ipcSummenproduktIntern($C7,H$3,$A$10,H$2)")
          assertEquals(got.expression, expected.expression)
          assertEquals(got.cachedValue, Some(CellValue.Text("")))
          assertEquals(got.kind, FormulaKind.Normal(ca = true))
        case other => fail(s"expected shifted formula: $other")
      assertEquals(definitions(out).size, 1)
    }
  }
