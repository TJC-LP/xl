package com.tjclp.xl.integration

import java.nio.file.{Files, Path}
import java.util.zip.ZipFile
import scala.jdk.CollectionConverters.*
import scala.util.Using
import munit.FunSuite
import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.formula.eval.StructuralEditor
import com.tjclp.xl.io.Excel
import com.tjclp.xl.ooxml.xlsb.Biff12
import com.tjclp.xl.workbooks.Workbook

class XlsbNativeDefinedNameEditSpec extends FunSuite:
  private def ok[A](result: XLResult[A]): A = result.fold(e => fail(e.message), identity)
  private def physical(p: Path) = Using.resource(new ZipFile(p.toFile)) { zip =>
    val b = Using.resource(zip.getInputStream(zip.getEntry("xl/workbook.bin")))(_.readAllBytes())
    ok(Biff12.fold("book", b, 131, 132, Map.empty[String, Vector[Byte]]) { (v, r) =>
      if r.kind == 39 then r.string(9, 255).map(n => v.updated(n, r.payloadBytes.toVector))
      else Right(v)
    })
  }
  private def expression(w: Workbook) =
    w.metadata.definedNames.find(_.name == "sales_1").map(_.formula)
  test(
    "a scoped name calling an original macro procedure shifts its native operands without evaluation"
  ) {
    val dir = Files.createTempDirectory("xlsb-native-name")
    try
      val src = dir.resolve("src.xlsb")
      Using.resource(
        Option(getClass.getResourceAsStream("/fixtures/sheetjs-defined-udf.xlsb"))
          .getOrElse(fail("missing UDF fixture"))
      )(in => Files.copy(in, src))
      val source = Excel.read(src.toString); val sheet = SheetName.unsafe("Sheet0")
      val before = physical(src); assertEquals(expression(source), Some("Commission(Sheet0!$A$1)"))
      val syntax = source.sourceContext
        .flatMap(_.xlsb)
        .flatMap(
          _.baseline.sheets.iterator.flatMap(_.cells.gridTrace.flatMap(_.syntax)).nextOption()
        )
        .getOrElse(fail("missing native source syntax"))
      val test = "Commission(A1+Sheet0!$A$1)"
      val positioned = source.sheets.map(s => if s.name == sheet then s.insertRows(0, 1) else s)
      assertEquals(
        syntax.forNames(source, positioned, None, sheet, true, 0, 1)(test),
        Some("Commission(A1+Sheet0!$A$2)")
      )
      assertEquals(
        syntax.forNames(source, positioned, Some(sheet), sheet, true, 0, 1)(test),
        Some("Commission(A2+Sheet0!$A$2)")
      )
      val unchanged = ok(StructuralEditor.deleteColumnsChecked(source, sheet, 1, 1));
      val unfile = dir.resolve("unaffected.xlsb")
      ok(Excel.writeXlsb(unchanged, unfile.toString))
      assertEquals(physical(unfile), before)
      val moved = ok(StructuralEditor.insertRowsChecked(source, sheet, 0, 1));
      val file = dir.resolve("moved.xlsb")
      val expected = Some("Commission(Sheet0!$A$2)")
      assertEquals(expression(moved), expected)
      ok(Excel.writeXlsb(moved, file.toString))
      assertEquals(expression(Excel.read(file.toString)), expected)
      val after = physical(file); assertEquals(after("Commission"), before("Commission"))
      val original = before("sales_1"); val next = after("sales_1")
      assertEquals(original.size, next.size)
      val diff = original.indices.filter(i => original(i) != next(i)).toVector
      // A 5-byte PtgName and PtgRef3d's tag/XTI precede the row: only its low byte changes.
      val rowAt = 13 + 2 * "sales_1".length + 4 + 5 + 3
      assertEquals(diff, Vector(rowAt)); assertEquals(next(rowAt), 1.toByte)
    finally
      Using.resource(Files.walk(dir))(
        _.iterator.asScala.toVector.reverse.foreach(Files.deleteIfExists)
      )
  }
