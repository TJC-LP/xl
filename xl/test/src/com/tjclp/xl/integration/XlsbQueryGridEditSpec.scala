package com.tjclp.xl.integration

import java.nio.file.{Files, FileSystems, Path}
import java.util.zip.ZipFile
import scala.jdk.CollectionConverters.*
import scala.util.Using
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.formula.eval.StructuralEditor
import com.tjclp.xl.io.Excel
import com.tjclp.xl.ooxml.xlsb.{Biff12, Biff12Out}
import munit.FunSuite

class XlsbQueryGridEditSpec extends FunSuite:
  private val table = "xl/tables/table1.bin"
  private val query = "xl/queryTables/queryTable1.bin"
  private def ok[A](r: XLResult[A]) = r.fold(e => fail(e.message), identity)
  private def setup(f: (Path, Path) => Unit): Unit =
    val dir = Files.createTempDirectory("xlsb-query-edit-")
    try
      val input = dir.resolve("source.xlsb")
      Using.resource(
        Option(getClass.getResourceAsStream("/query-table-axis/test_decimal.xlsb"))
          .getOrElse(fail("missing pandas query fixture"))
      )(s => Files.copy(s, input))
      f(input, dir.resolve("result.xlsb"))
    finally
      Using.resource(Files.walk(dir))(
        _.iterator.asScala.toVector.reverse.foreach(Files.deleteIfExists)
      )
  private def part(f: Path, n: String) = Using.resource(new ZipFile(f.toFile))(z =>
    Using.resource(z.getInputStream(z.getEntry(n)))(_.readAllBytes())
  )
  private def frames(f: Path, n: String) = ok(
    Biff12.foldFrames(n, part(f, n), Vector.empty[Biff12.Record])((all, r) => Right(all :+ r))
  )
  private def four(r: Biff12.Record, offset: Int) =
    Vector.tabulate(4)(i => ok(r.int(offset + 4 * i)))

  test(
    "pandas query ListObject moves on either axis, keeps refresh data, and resizes its data rows"
  ) {
    setup { (src, dst) =>
      val original = Excel.read(src.toString); val name = original.sheets(0).name
      val operations = Vector(
        ok(StructuralEditor.insertRowsChecked(original, name, 0, 1)) -> "A2:F6",
        ok(StructuralEditor.insertColumnsChecked(original, name, 0, 1)) -> "B1:G5",
        ok(StructuralEditor.deleteRowsChecked(original, name, 2, 1)) -> "A1:F4"
      )
      operations.foreach { (updated, expected) =>
        ok(Excel.writeXlsb(updated, dst.toString))
        assertEquals(Excel.read(dst.toString).sheets(0).tables.values.head.range.toA1, expected)
        val definition = frames(dst, table);
        assertEquals(ok(definition.find(_.kind == 343).getOrElse(fail("missing table")).int(16)), 3)
        val fieldIds = definition.filter(_.kind == 347).map(r => ok(r.int(0)) -> ok(r.int(20)))
        assertEquals(fieldIds, (1 to 6).map(i => i -> i).toVector)
        Vector(
          query,
          "xl/connections.bin",
          "xl/tables/_rels/table1.bin.rels",
          "xl/worksheets/_rels/sheet1.bin.rels"
        ).foreach(n => assert(part(src, n).sameElements(part(dst, n)), n))
      }
    }
  }

  test(
    "a deleted bound column is recorded by provider name; an inserted user column gets coordinated new table and query IDs"
  ) {
    setup { (src, dst) =>
      val wb = Excel.read(src.toString); val name = wb.sheets(0).name
      val original = frames(src, query).filter(_.kind == 457)
      val removed = ok(original(2).string(12, 255));
      ok(Excel.writeXlsb(ok(StructuralEditor.deleteColumnsChecked(wb, name, 2, 1)), dst.toString))
      val q = frames(dst, query)
      assertEquals(q.filter(_.kind == 457).map(r => ok(r.int(8))), Vector(1, 2, 4, 5, 6))
      assertEquals(q.filter(_.kind == 453).map(r => ok(r.string(0, 255))), Vector(removed))
      assertEquals(
        frames(dst, table).filter(_.kind == 347).map(r => ok(r.int(20))),
        Vector(1, 2, 4, 5, 6)
      )
      assert(part(src, "xl/connections.bin").sameElements(part(dst, "xl/connections.bin")))
      ok(Excel.writeXlsb(ok(StructuralEditor.insertColumnsChecked(wb, name, 2, 1)), dst.toString))
      val plus = frames(dst, query); val qs = plus.filter(_.kind == 457);
      val tc = frames(dst, table).filter(_.kind == 347)
      assertEquals(qs.size, 7); assertEquals(qs.map(r => ok(r.int(8))), tc.map(r => ok(r.int(0))))
      assertEquals(qs.map(r => ok(r.int(4))), tc.map(r => ok(r.int(20))))
      assertEquals(ok(qs(2).int(0)) & 1, 1)
      assertEquals(ok(plus.find(_.kind == 449).getOrElse(fail("missing refresh")).int(2)), 8)
    }
  }

  test("native query sort ranges and keys follow the checked axis edit") {
    setup { (src, dst) =>
      Using.resource(FileSystems.newFileSystem(src)) { fs =>
        val p = fs.getPath("/" + query); val original = Files.readAllBytes(p);
        val all = ok(
          Biff12.foldFrames(query, original, Vector.empty[Biff12.Record])((a, r) => Right(a :+ r))
        )
        val at = all.find(_.kind == 450).getOrElse(fail("missing refresh end")).frameOffset
        val sort = Biff12Out.encode { o =>
          o.record(530, Biff12Out.encode(b => { b.short(0); Vector(1, 4, 0, 5).foreach(b.int) }));
          o.record(
            532,
            Biff12Out.encode(b => { b.short(0); Vector(1, 4, 2, 2).foreach(b.int); b.int(0) })
          );
          o.record(533); o.record(531)
        }
        Files.write(p, original.take(at) ++ sort ++ original.drop(at))
      }
      val wb = Excel.read(src.toString);
      ok(
        Excel.writeXlsb(
          ok(StructuralEditor.insertColumnsChecked(wb, wb.sheets(0).name, 0, 1)),
          dst.toString
        )
      )
      val newRecords = frames(dst, query);
      assertEquals(
        four(newRecords.find(_.kind == 530).getOrElse(fail("no sort state")), 2),
        Vector(1, 4, 1, 6)
      )
      assertEquals(
        four(newRecords.find(_.kind == 532).getOrElse(fail("no sort key")), 2),
        Vector(1, 4, 3, 3)
      )
      assertEquals(ok(newRecords.find(_.kind == 447).getOrElse(fail("no query root")).int(6)), 1)
    }
  }

  test("a missing provider field binding refuses an edit before touching an existing destination") {
    setup { (src, dst) =>
      Using.resource(FileSystems.newFileSystem(src)) { fs =>
        val p = fs.getPath("/" + query); val bytes = Files.readAllBytes(p)
        val f = ok(
          Biff12.foldFrames(query, bytes, Option.empty[Biff12.Record])((old, r) =>
            Right(old.orElse(Option.when(r.kind == 457)(r)))
          )
        ).getOrElse(fail("missing query field"))
        java.nio.ByteBuffer
          .wrap(bytes)
          .order(java.nio.ByteOrder.LITTLE_ENDIAN)
          .putInt(f.payloadOffset + 8, 999);
        Files.write(p, bytes)
      }
      val wb = Excel.read(src.toString);
      val edited = ok(StructuralEditor.insertRowsChecked(wb, wb.sheets(0).name, 0, 1))
      Files.writeString(dst, "prior")
      val bad = Excel.writeXlsb(edited, dst.toString);
      assert(bad.left.exists(_.message.contains("field IDs disagree")), bad)
      assertEquals(Files.readString(dst), "prior")
    }
  }

  test(
    "removing the whole linked ListObject removes its private query part and retains its workbook connection"
  ) {
    setup { (src, dst) =>
      val wb = Excel.read(src.toString); val sheet = wb.sheets(0);
      val name = sheet.tables.values.head.name
      ok(Excel.writeXlsb(wb.put(sheet.removeTable(name)), dst.toString))
      Using.resource(new ZipFile(dst.toFile)) { z =>
        val names = z.entries().asScala.map(_.getName).toSet
        assert(!names(table)); assert(!names(query));
        assert(!names("xl/tables/_rels/table1.bin.rels"))
      }
      assert(part(src, "xl/connections.bin").sameElements(part(dst, "xl/connections.bin")))
    }
  }

  test(
    "the Excel connection and query revision identifiers survive strict conversion in both directions"
  ) {
    setup { (src, dst) =>
      val xml = dst.resolveSibling("query.xlsx")
      Excel.write(Excel.read(src.toString), xml.toString)
      val revision = "http://schemas.microsoft.com/office/spreadsheetml/2017/revision16"
      def root(path: String) = ok(
        com.tjclp.xl.ooxml.XmlSecurity
          .parseSafe(new String(part(xml, path), java.nio.charset.StandardCharsets.UTF_8), path)
      )
      val queryXml = root("xl/queryTables/queryTable1.xml")
      val connXml =
        (root("xl/connections.xml") \ "connection").headOption.getOrElse(fail("missing connection"))
      assertEquals(
        queryXml.attribute(revision, "uid").map(_.text),
        Some("{171CCD5C-CAD9-4787-8C43-A8B3B24812A3}")
      )
      assertEquals(
        connXml.attribute(revision, "uid").map(_.text),
        Some("{F530029E-DA1B-4356-BE5B-BAAC42B4150E}")
      )
      assertEquals(queryXml \@ "connectionId", connXml \@ "id")
      assertEquals(
        (queryXml \ "queryTableRefresh" \ "queryTableFields" \ "queryTableField")
          .map(_ \@ "id")
          .toVector,
        (1 to 6).map(_.toString).toVector
      )
      Excel.write(Excel.read(xml.toString), dst.toString)
      for path <- List(query, "xl/connections.bin") do
        def uids(file: Path) =
          frames(file, path).filter(_.kind == 3072).map(_.payloadBytes.toVector)
        assertEquals(uids(dst), uids(src))
      val finalBook = Excel.read(dst.toString)
      assertEquals(
        finalBook.sheets(0).tables.keySet,
        Excel.read(src.toString).sheets(0).tables.keySet
      )
    }
  }
