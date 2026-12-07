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
import com.tjclp.xl.ooxml.xlsb.{Biff12, Biff12Out, XlsbFormulaGridEdit, XlsbSingleCellMappings}

class XlsbXmlMappingEditSpec extends FunSuite:
  private def ok[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)
  private def part(file: Path, name: String): Array[Byte] =
    Using.resource(new ZipFile(file.toFile)) { z =>
      Using.resource(z.getInputStream(z.getEntry(name)))(_.readAllBytes())
    }
  private val root = "xl/tables/"
  private val single = root + "tableSingleCells1.bin"
  private val repeating = root + "table1.bin"
  private val second = root + "table2.bin"
  private def records(b: Array[Byte]) = ok(
    Biff12.foldFrames("mapping", b, Vector.empty[Biff12.Record])((v, r) => Right(v :+ r))
  )
  private def rect(b: Array[Byte]) = records(b)
    .filter(_.kind == 343)
    .map(r => (ok(r.int(0)), ok(r.int(4)), ok(r.int(8)), ok(r.int(12))))
  private def bindings(b: Array[Byte]) = records(b).collect {
    case r if r.kind == 349 => r.payloadBytes.toVector
  }

  test("checked edits preserve repeating and single-cell XML map bindings and their owning sheet") {
    val dir = Files.createTempDirectory("xlsb-xml-mappings")
    try
      val src = dir.resolve("src.xlsb"); val moved = dir.resolve("moved.xlsb");
      val removed = dir.resolve("removed.xlsb")
      Using.resource(
        Option(getClass.getResourceAsStream("/fixtures/sheetjs-xml-mapped-tables.xlsb"))
          .getOrElse(fail("missing XML-map fixture"))
      )(in => Files.copy(in, src))
      val wb = Excel.read(src.toString); val one = SheetName.unsafe("Foglio1");
      val two = SheetName.unsafe("Foglio2")
      val oldMapped = bindings(part(src, repeating))
      val grown = dir.resolve("expanded.xlsb")
      val smaller = dir.resolve("contracted.xlsb")
      ok(Excel.writeXlsb(ok(StructuralEditor.insertColumnsChecked(wb, one, 10, 1)), grown.toString))
      assertEquals(rect(part(grown, repeating)), Vector((3, 8, 4, 18)))
      assertEquals(bindings(part(grown, repeating)), oldMapped)
      ok(
        Excel.writeXlsb(ok(StructuralEditor.deleteColumnsChecked(wb, one, 10, 1)), smaller.toString)
      )
      assertEquals(rect(part(smaller, repeating)), Vector((3, 8, 4, 16)))
      assertEquals(bindings(part(smaller, repeating)), oldMapped.patch(6, Vector.empty, 1))
      val shiftedOne = ok(StructuralEditor.insertColumnsChecked(wb, one, 0, 1))
      val intermediate = dir.resolve("first.xlsb");
      ok(Excel.writeXlsb(shiftedOne, intermediate.toString))
      assertEquals(rect(part(intermediate, repeating)), Vector((3, 8, 5, 18)))
      assertEquals(part(intermediate, single).toVector, part(src, single).toVector)
      assertEquals(part(intermediate, second).toVector, part(src, second).toVector)
      val shiftedTwo = ok(StructuralEditor.insertRowsChecked(shiftedOne, two, 0, 3))
      val both = ok(StructuralEditor.insertColumnsChecked(shiftedTwo, two, 0, 2))
      ok(Excel.writeXlsb(both, moved.toString))
      assertEquals(rect(part(moved, single)), Vector((5, 5, 9, 9)))
      assertEquals(rect(part(moved, second)), Vector((7, 11, 4, 6)))
      for n <- Vector(single, repeating, second) do
        assert(bindings(part(src, n)).nonEmpty)
        assertEquals(bindings(part(moved, n)), bindings(part(src, n)))
      val originalSidecars = Using.resource(new ZipFile(src.toFile))(
        _.entries.asScala
          .map(_.getName)
          .filter(n => n.toLowerCase.contains("xmlmap") || n.startsWith("customXml/"))
          .toVector
      )
      assert(originalSidecars.nonEmpty)
      originalSidecars.foreach(n => assertEquals(part(moved, n).toVector, part(src, n).toVector))
      val del = ok(StructuralEditor.deleteColumnsChecked(Excel.read(moved.toString), two, 9, 1))
      ok(Excel.writeXlsb(del, removed.toString))
      assertEquals(records(part(removed, single)).map(_.kind), Vector(341, 342))
      assertEquals(part(removed, second).toVector, part(moved, second).toVector)
      assertEquals(Excel.read(removed.toString).sheets.map(_.name), wb.sheets.map(_.name))
    finally
      Using.resource(Files.walk(dir))(
        _.iterator.asScala.toVector.reverse.foreach(Files.deleteIfExists)
      )
  }

  test("deleting an XML binding drops only its map block and its attached Excel UID") {
    def uid(byte: Byte) = Biff12Out.encode { p =>
      p.record(37, Biff12Out.encode(q => { q.short(1); q.short(0x1000); q.short(0x8000) }))
      p.record(3072, Array.fill[Byte](16)(byte)); p.record(38)
    }
    val template = Using.resource(
      new java.util.zip.ZipInputStream(
        Option(getClass.getResourceAsStream("/fixtures/sheetjs-xml-mapped-tables.xlsb"))
          .getOrElse(fail("missing XML-map fixture"))
      )
    ) { in =>
      val found = Iterator
        .continually(Option(in.getNextEntry))
        .takeWhile(_.nonEmpty)
        .flatten
        .exists(_.getName == single)
      assert(found)
      records(in.readAllBytes()).filterNot(r => r.kind == 341 || r.kind == 342)
    }
    def binding(col: Int, marker: Byte) = Biff12Out.encode { p =>
      p.bytes(uid(marker))
      template.foreach { r =>
        val fields = r.payloadBytes
        if r.kind == 343 then
          val data = java.nio.ByteBuffer.wrap(fields).order(java.nio.ByteOrder.LITTLE_ENDIAN)
          data.putInt(8, col); data.putInt(12, col); data.putInt(20, marker.toInt)
        p.record(r.kind, fields)
      }
    }
    def partOf(entries: Array[Byte]*) = Biff12Out.encode { p =>
      p.record(341); entries.foreach(p.bytes); p.record(342)
    }
    def step(column: Int, delta: Int) =
      XlsbFormulaGridEdit.Edit("Data", XlsbFormulaGridEdit.Axis.Columns, column, delta)
    val original = partOf(binding(2, 1), binding(5, 2))
    val result = ok(XlsbSingleCellMappings.move("bindings", original, "Data", Vector(step(2, -1))))
    assertEquals(result.toVector, partOf(binding(4, 2)).toVector)
    val outside =
      XlsbSingleCellMappings.move("bindings", partOf(binding(16383, 1)), "Data", Vector(step(0, 1)))
    assert(outside.isLeft)
  }
