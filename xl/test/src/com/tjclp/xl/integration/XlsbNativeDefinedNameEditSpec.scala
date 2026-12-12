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

  test("source names can be appended, rebound and used by another name in the same save") {
    val dir = Files.createTempDirectory("xl-native-name-append")
    try
      val src = dir.resolve("source.xlsb")
      Using.resource(
        Option(getClass.getResourceAsStream("/fixtures/sheetjs-defined-udf.xlsb"))
          .getOrElse(fail("UDF fixture"))
      )(Files.copy(_, src))
      val source = Excel.read(src.toString)
      val original = physical(src)
      val first = dir.resolve("first.xlsb")
      val sheet = SheetName.unsafe("Sheet0")
      val edited = ok(
        source
          .withDefinedName("GlobalRate", "Sheet0!$A$1")
          .withDefinedName("LocalRate", "GlobalRate*2", sheet)
      )
      ok(Excel.writeXlsb(edited, first.toString))
      val saved = Excel.read(first.toString)
      assertEquals(
        saved.metadata.definedNames.find(_.name == "LocalRate").map(_.formula),
        Some("GlobalRate*2")
      )
      val savedRecords = physical(first)
      original.foreach((key, raw) => assertEquals(savedRecords(key), raw))
      val second = dir.resolve("second.xlsb")
      ok(Excel.writeXlsb(saved.withDefinedName("GlobalRate", "3"), second.toString))
      assertEquals(
        Excel
          .read(second.toString)
          .metadata
          .definedNames
          .find(_.name == "GlobalRate")
          .map(_.formula),
        Some("3")
      )
      assertEquals(physical(first)("LocalRate"), physical(second)("LocalRate"))
    finally
      Using.resource(Files.walk(dir))(
        _.iterator.asScala.toVector.reverse.foreach(Files.deleteIfExists)
      )
  }

  test("removing a local name reindexes surviving name and cell formulas on another worksheet") {
    import com.tjclp.xl.cells.CellValue
    import com.tjclp.xl.macros.ref
    import com.tjclp.xl.sheets.Sheet
    val dir = Files.createTempDirectory("xl-native-name-removal")
    try
      val src = dir.resolve("source.xlsb")
      val results = Sheet(SheetName.unsafe("Results"))
        .put(ref"A1", CellValue.Formula("Kept+1", Some(CellValue.Number(4))))
      val drop = SheetName.unsafe("Obsolete")
      val base = ok(Workbook(Vector(Sheet(drop), results)).withDefinedName("Local", "42", drop))
        .withDefinedName("Kept", "3")
        .withDefinedName("Alias", "Kept*2")
      ok(Excel.writeXlsb(base, src.toString))
      val source = Excel.read(src.toString)
      val out = dir.resolve("out.xlsb")
      ok(Excel.writeXlsb(ok(source.remove(drop)), out.toString))
      val round = Excel.read(out.toString)
      assertEquals(
        round.metadata.definedNames.map(n => n.name -> n.formula),
        Vector("Kept" -> "3", "Alias" -> "Kept*2")
      )
      assertEquals(round.sheets(0)(ref"A1").value, results(ref"A1").value)
      val again = dir.resolve("removed.xlsb")
      ok(Excel.writeXlsb(round.removeDefinedName("Kept"), again.toString))
      val last = Excel.read(again.toString)
      assertEquals(last.metadata.definedNames.map(_.name), Vector("Alias"))
      assert(
        last.metadata.definedNames.head.formula.contains("#"),
        last.metadata.definedNames.toString
      )
    finally
      Using.resource(Files.walk(dir))(
        _.iterator.asScala.toVector.reverse.foreach(Files.deleteIfExists)
      )
  }
