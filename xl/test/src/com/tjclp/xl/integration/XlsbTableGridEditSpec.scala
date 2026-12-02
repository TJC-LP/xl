package com.tjclp.xl.integration

import java.nio.file.{Files, FileSystems, Path}
import java.util.zip.ZipFile
import scala.util.Using
import scala.jdk.CollectionConverters.*
import cats.effect.IO
import cats.effect.unsafe.implicits.global
import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.io.{Excel, WorkbookConversion}
import com.tjclp.xl.formula.eval.StructuralEditor
import com.tjclp.xl.ooxml.xlsb.{Biff12, Biff12Out, XlsbFormula}
import com.tjclp.xl.sheets.{CellStore, Sheet}
import com.tjclp.xl.tables.{TableColumn, TableSpec}
import com.tjclp.xl.workbooks.{DefinedName, Workbook, WorkbookMetadata}

class XlsbTableGridEditSpec extends FunSuite:
  private def ok[A](r: XLResult[A]) = r.fold(e => fail(e.message), identity)
  test(
    "public grid edits move sorted source tables and calculated-column formulas referring to a different sheet"
  ) {
    val dir = Files.createTempDirectory("xlsb-table-grid-")
    try
      val source = dir.resolve("source.xlsb"); val next = dir.resolve("edited.xlsb")
      val data = SheetName.unsafe("Data"); val rates = SheetName.unsafe("Rates")
      val r = CellRange(ARef.from0(0, 0), ARef.from0(1, 4))
      val s = Sheet(data)
        .withTable(
          TableSpec("Sales", "Sales", r, Vector(TableColumn(1, "Band"), TableColumn(4, "Profit")))
        )
        .put(ARef.from0(4, 0), CellValue.Formula("Rates!A2"))
      val rs = Sheet(rates).put(ARef.from0(0, 1), CellValue.Number(20))
      Excel.write(Workbook(Vector(s, rs)), source.toString)
      val ctx = XlsbFormula.Context(sheets = Map(0 -> "Data", 1 -> "Rates"))
      Using.resource(FileSystems.newFileSystem(source)) { fs =>
        val table = fs.getPath("/xl/tables/table1.bin")
        val original = Files.readAllBytes(table)
        val patched = Biff12Out.encode { o =>
          var id = -1
          ok(Biff12.foldFrames("table", original, ()) { (_, record) =>
            if record.kind == 347 then id = ok(record.int(0))
            if record.kind == 348 && id == 4 then
              val wire = ok(XlsbFormula.encode("Rates!A2*2", ARef.from0(1, 1), ctx))
              o.record(351, Biff12Out.encode(p => { p.byte(0); p.bytes(wire) }))
            if record.kind == 345 then
              def area(p: Biff12Out, a: Int, b: Int, c: Int, d: Int) = {
                p.int(a); p.int(b); p.int(c); p.int(d)
              }
              o.record(530, Biff12Out.encode(p => { p.short(0); area(p, 1, 4, 0, 1) }))
              o.record(
                532,
                Biff12Out.encode(p => { p.short(0); area(p, 1, 4, 1, 1); p.int(0); p.int(0) })
              );
              o.record(533); o.record(531)
            o.record(record.kind, record.payloadBytes); Right(())
          })
        }
        Files.write(table, patched)
      }
      val w = Excel.read(source.toString)
      val afterRates = ok(StructuralEditor.insertRowsChecked(w, rates, 0, 2))
      val afterData = ok(StructuralEditor.insertRowsChecked(afterRates, data, 0, 1))
      Excel.write(afterData, next.toString)
      val finalBook = Excel.read(next.toString)
      assertEquals(finalBook.sheets(0).getTable("Sales").map(_.range.toA1), Some("A2:B6"))
      Using.resource(new ZipFile(next.toFile)) { z =>
        val b =
          Using.resource(z.getInputStream(z.getEntry("xl/tables/table1.bin")))(_.readAllBytes())
        var formula = Option.empty[String]; var sort = Option.empty[(Int, Int)]
        ok(Biff12.foldFrames("table", b, ()) { (_, record) =>
          if record.kind == 351 then
            ok(XlsbFormula.decode(record.payloadBytes.drop(1), ARef.from0(1, 2), ctx)) match
              case XlsbFormula.Decoded.Expression(text, _) => formula = Some(text)
              case _ => fail("opaque calculated column")
          if record.kind == 532 then sort = Some(ok(record.int(2)) -> ok(record.int(6)))
          Right(())
        })
        assertEquals(formula, Some("Rates!A4*2")); assertEquals(sort, Some(2 -> 5))
      }
    finally
      Using.resource(Files.walk(dir))(
        _.iterator.asScala.toVector.reverse.foreach(Files.deleteIfExists)
      )
  }

  test("table-backed workbook names survive checked edits and strict conversion") {
    val dir = Files.createTempDirectory("xlsb-structured-name-")
    try
      val source = dir.resolve("source.xlsb")
      val edited = dir.resolve("edited.xlsb")
      val converted = dir.resolve("converted.xlsx")
      val restored = dir.resolve("restored.xlsb")
      val sheet = Sheet(SheetName.unsafe("Data")).withTable(
        TableSpec(
          "Sales",
          "Sales",
          CellRange(ARef.from0(0, 0), ARef.from0(1, 2)),
          Vector(TableColumn(1, "Band"), TableColumn(2, "Profit"))
        )
      )
      val names =
        Vector(DefinedName("AllSales", "Sales[#All]"), DefinedName("Revenue", "Sales[Profit]"))
      val authored = Workbook(Vector(sheet), WorkbookMetadata(definedNames = names))
      ok(Excel.writeXlsb(authored, source.toString))
      val loaded = Excel.read(source.toString)
      assertEquals(loaded.metadata.definedNames, names)
      val shifted = ok(StructuralEditor.insertRowsChecked(loaded, sheet.name, 0, 2))
      ok(Excel.writeXlsb(shifted, edited.toString))
      assertEquals(Excel.read(edited.toString).metadata.definedNames, names)
      for (from, to) <- Vector(edited -> converted, converted -> restored) do
        val conversion =
          WorkbookConversion.convert[IO](from, to, WorkbookConversion.Policy.Strict).unsafeRunSync()
        assert(conversion.isRight, conversion.toString)
        assertEquals(Excel.read(to.toString).metadata.definedNames, names)
    finally
      Using.resource(Files.walk(dir))(
        _.iterator.asScala.toVector.reverse.foreach(Files.deleteIfExists)
      )
  }
