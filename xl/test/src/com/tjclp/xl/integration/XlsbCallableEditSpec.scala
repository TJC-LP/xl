package com.tjclp.xl.integration

import java.nio.file.Files
import java.util.zip.ZipFile
import scala.util.Using
import scala.jdk.CollectionConverters.*
import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.io.Excel
import com.tjclp.xl.ooxml.xlsb.XlsbParts
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.{DefinedName, Workbook, WorkbookMetadata}

class XlsbCallableEditSpec extends FunSuite:
  test("appending ordinary, XLL and future calls preserves every original source name index") {
    val dir = Files.createTempDirectory("xlsb-source-udf-")
    try
      val from = dir.resolve("source.xlsb")
      val to = dir.resolve("edited.xlsb")
      val name = SheetName.unsafe("S")
      val source = Workbook(
        Vector(Sheet(name)),
        WorkbookMetadata(definedNames = Vector(DefinedName("NA", "", hidden = true)))
      )
      Excel.write(source, from.toString)
      val w = Excel.read(from.toString)
      val f = "COS(NA)+myUdf(1)+IFNA(_xll.External(1),0)"
      Excel.write(w.put(w.sheets(0).put(ARef.from0(0, 0), CellValue.Formula(f))), to.toString)
      val reopened = Excel.read(to.toString)
      reopened.sheets(0).cells.valueAt(ARef.from0(0, 0)) match
        case v: CellValue.Formula => assertEquals(v.expression, f)
        case other => fail(s"missing formula: $other")
      assertEquals(
        reopened.metadata.definedNames.take(2).map(n => (n.name, n.formula, n.hidden)),
        Vector(("NA", "", true), ("myUdf", "", false))
      )
      val book = Using.resource(new ZipFile(to.toFile))(z =>
        Using.resource(z.getInputStream(z.getEntry("xl/workbook.bin")))(in =>
          XlsbParts
            .workbook("book", in.readAllBytes(), model = true)
            .fold(e => fail(e.message), identity)
        )
      )
      assertEquals(book.tables.names.map(_.name), Vector("NA", "myUdf", "_xlfn.IFNA"))
      assertEquals(
        book.context(book.tabs(0), Map.empty).externalNames.values.toVector,
        Vector("_xll.External")
      )
    finally
      Using.resource(Files.walk(dir))(
        _.iterator.asScala.toVector.reverse.foreach(Files.deleteIfExists)
      )
  }

  test("Apache POI bug66682 preserves its unresolved dynamic-array call across XML and BIFF12") {
    import cats.effect.IO
    import cats.effect.unsafe.implicits.global
    import com.tjclp.xl.io.WorkbookConversion
    val dir = Files.createTempDirectory("xlsb-poi-66682-")
    try
      val source = dir.resolve("original.xlsb")
      val xml = dir.resolve("converted.xlsx")
      val result = dir.resolve("restored.xlsb")
      Using.resource(
        Option(getClass.getResourceAsStream("/fixtures/poi-bug66682.xlsb"))
          .getOrElse(fail("missing POI bug66682 fixture"))
      )(in => Files.copy(in, source))
      for (from, to) <- Vector(source -> xml, xml -> result) do
        WorkbookConversion
          .convert[IO](from, to, WorkbookConversion.Policy.AllowLoss)
          .unsafeRunSync()
          .fold(e => fail(e.message), identity)
      Vector(source, xml, result).foreach { path =>
        val w = Excel.read(path.toString)
        assert(
          w.metadata.definedNames.exists(n => n.name == "unknownFunction" && n.formula.isEmpty)
        )
        w.sheets(0).cells.valueAt(ARef.from0(2, 8)) match
          case f: CellValue.Formula =>
            assertEquals(f.expression, "unknownFunction()")
            assert(f.kind.isDynamicArray)
          case v => fail(s"missing dynamic-array formula: $v")
      }
    finally
      Using.resource(Files.walk(dir))(
        _.iterator.asScala.toVector.reverse.foreach(Files.deleteIfExists)
      )
  }
