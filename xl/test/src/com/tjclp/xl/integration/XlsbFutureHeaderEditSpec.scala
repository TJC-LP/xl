package com.tjclp.xl.integration

import java.nio.ByteBuffer
import java.nio.ByteOrder
import java.nio.file.{Files, FileSystems, Path}
import java.util.zip.ZipFile
import scala.util.Using
import scala.jdk.CollectionConverters.*
import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.formula.eval.StructuralEditor
import com.tjclp.xl.io.Excel
import com.tjclp.xl.ooxml.xlsb.{Biff12, Biff12Out, XlsbFRTHeader, XlsbFormula}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.tables.{TableSpec, TableColumn}
import com.tjclp.xl.workbooks.Workbook

class XlsbFutureHeaderEditSpec extends FunSuite:
  private val name = SheetName.unsafe("Data"); private val origin = ARef.from0(0, 0)
  private val ctx = XlsbFormula.Context(sheets = Map(0 -> "Data"))
  private val tail = Array[Byte](41, 73, 0, -110)
  private def ok[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)
  private def build(path: Path, ambiguous: Boolean = false): Unit =
    val range = CellRange(ARef.from0(0, 3), ARef.from0(0, 7))
    val data = Sheet(name)
      .withTable(TableSpec("Records", "Records", range, Vector(TableColumn(1, "Value"))))
      .put(origin, CellValue.Formula("Data!A5"))
    Excel.write(Workbook(Vector(data, Sheet(SheetName.unsafe("Second")))), path.toString)
    Using.resource(FileSystems.newFileSystem(path)) { fs =>
      def alter(part: String, end: Int, id: Int, header: Array[Byte]): Unit =
        val f = fs.getPath("/" + part); val source = Files.readAllBytes(f)
        val updated = Biff12Out.encode { p =>
          ok(Biff12.foldFrames(part, source, ()) { (_, r) =>
            if r.kind == end then
              p.record(35, Biff12Out.encode(o => { o.short(12); o.short(77) }));
              p.record(id, header ++ tail); p.record(36)
            p.record(r.kind, r.payloadBytes); Right(())
          })
        }
        Files.write(f, updated); ()
      val area = ok(XlsbFRTHeader.write(Some(CellRange(ARef.from0(1, 4), ARef.from0(1, 4))), None))
      val formula =
        ok(XlsbFRTHeader.write(None, Some(ok(XlsbFormula.encode("Data!A5", origin, ctx)))))
      alter("xl/workbook.bin", 132, 12345, formula)
      alter("xl/worksheets/sheet1.bin", 130, 1103, area)
      alter("xl/tables/table1.bin", 344, 12347, area)
      alter("xl/styles.bin", 279, 12346, if ambiguous then area else formula)
      val blob = fs.getPath("/xl/embeddings/vendor.bin")
      Files.createDirectories(blob.getParent); Files.write(blob, Array[Byte](1, 127, 3, 42))
    }
  private def temp(f: (Path, Path) => Unit): Unit =
    val dir = Files.createTempDirectory("xlsb-future-header-")
    try f(dir.resolve("in.xlsb"), dir.resolve("out.xlsb"))
    finally
      Using.resource(Files.walk(dir))(
        _.iterator.asScala.toVector.reverse.foreach(Files.deleteIfExists)
      )
  test(
    "public structural save adjusts source future headers in worksheet, table, styles and workbook parts"
  ) {
    temp { (in, out) =>
      build(in)
      val edited = ok(StructuralEditor.insertRowsChecked(Excel.read(in.toString), name, 1, 2))
      Excel.write(edited, out.toString)
      Using.resource(new ZipFile(out.toFile)) { z =>
        def bytes(path: String) =
          Using.resource(z.getInputStream(z.getEntry(path)))(_.readAllBytes())
        for (path, id) <- Vector(
            "xl/workbook.bin" -> 12345,
            "xl/styles.bin" -> 12346,
            "xl/worksheets/sheet1.bin" -> 1103,
            "xl/tables/table1.bin" -> 12347
          )
        do
          val record = ok(
            Biff12.foldWithContext(path, bytes(path), Option.empty[Biff12.Record])((s, r, scope) =>
              Right(
                if r.kind == id && scope.exists(_.targets.exists(_.product == 77)) then Some(r)
                else s
              )
            )
          ).getOrElse(fail(s"missing $path future record"))
          val h = ok(XlsbFRTHeader.read(record));
          assertEquals(record.payloadBytes.drop(h.dataOffset).toVector, tail.toVector)
          if h.sqrefs.nonEmpty then
            assertEquals(ok(h.sqrefs(0).ranges(record)).map(_.toA1), Vector("B7:B7"))
          else
            assertEquals(
              ok(XlsbFormula.decode(h.formulas(0).parsed.toArray, origin, ctx))
                .asInstanceOf[XlsbFormula.Decoded.Expression]
                .text,
              "Data!A7"
            )
        assertEquals(bytes("xl/embeddings/vendor.bin").toVector, Vector[Byte](1, 127, 3, 42))
      }
    }
  }
  test(
    "an unresolved workbook-level range in a shared styles part fails atomically only for a conflicting grid edit"
  ) {
    temp { (in, out) =>
      build(in, true); val w = Excel.read(in.toString)
      val bad = ok(StructuralEditor.insertRowsChecked(w, name, 1, 2))
      val e = Excel.writeXlsb(bad, out.toString).swap.toOption.map(_.message).getOrElse("")
      assert(e.contains("styles.bin") && e.contains("owning worksheet"), e)
      assert(!Files.exists(out))
      val independent = ok(StructuralEditor.insertRowsChecked(w, name, 50, 1))
      Excel.write(independent, out.toString); assert(Files.exists(out))
    }
  }
