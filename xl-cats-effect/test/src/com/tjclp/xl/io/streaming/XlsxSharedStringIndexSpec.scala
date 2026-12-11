package com.tjclp.xl.io.streaming

import java.nio.charset.StandardCharsets.UTF_8
import java.nio.file.{Files, Path}
import java.util.zip.{ZipEntry, ZipOutputStream}

import scala.util.Using

import cats.effect.{Deferred, IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite

import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.{XLError, XLException}
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig

class XlsxSharedStringIndexSpec extends CatsEffectSuite:
  private def directory =
    Resource.make(IO.blocking(Files.createTempDirectory("xl-sst-read-test-")))(dir =>
      IO.blocking(Files.delete(dir))
    )
  private def count(dir: Path): Long = Using.resource(Files.list(dir))(_.count())
  private def fixture(table: String, sheet: String): Resource[IO, Path] =
    Resource
      .make(IO.blocking(Files.createTempFile("xl-test-book-", ".xlsx")))(p =>
        IO.blocking(Files.delete(p))
      )
      .evalTap { p =>
        IO.blocking {
          Using.resource(new ZipOutputStream(Files.newOutputStream(p))) { zip =>
            def part(path: String, xml: String): Unit =
              zip.putNextEntry(new ZipEntry(path))
              zip.write(xml.getBytes(UTF_8))
              zip.closeEntry()
            part(
              "xl/workbook.xml",
              """<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
              | xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              | <sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>""".stripMargin
            )
            part(
              "xl/_rels/workbook.xml.rels",
              """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
              | <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
              |</Relationships>""".stripMargin
            )
            part("xl/sharedStrings.xml", table)
            part("xl/worksheets/sheet1.xml", sheet)
          }
        }
      }

  private val rich = """<si><r><rPr><b/><rFont val="A&amp;B"/><family val="2"/></rPr><t>漢字</t></r>
    |<r><t xml:space="preserve"> 🙂 </t></r>
    |<rPh sb="0" eb="2"><t>カンジ</t></rPh><phoneticPr fontId="0" alignment="center"/></si>""".stripMargin
  private val many = (0 until 5200).iterator.map(i => s"<si><t>record-$i</t></si>").mkString
  private val table =
    s"""<sst count="2000000000" uniqueCount="1">$rich$many$rich<si><t>record-1</t></si></sst>"""
  private val sheet = """<worksheet><sheetData>
    |<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>5201</v></c></row>
    |<row r="2"><c r="A2" t="s"><v>5202</v></c><c r="B2" t="s"><v>9999</v></c></row>
    |<row r="3"><c r="A3" t="s"><v>3</v></c></row></sheetData></worksheet>""".stripMargin

  test(
    "disk and materialized lookup agree on duplicate positions, raw run XML, phonetics, and bad indices"
  ) {
    (directory, fixture(table, sheet)).tupled.use { (dir, path) =>
      val excel = ExcelIO.instance[IO].withSpillDir(dir)
      for
        sst <- excel.loadSharedStrings(path, ReaderConfig.permissive)
        expected <- excel.readSheetStream(path, "Data", sst).compile.toVector
        actual <- excel
          .readStream(path)
          .evalTap(_ => IO(assertEquals(count(dir), 2L)))
          .compile
          .toVector
        detail <- excel.streamCellDetails(path, "Data", ref"B1")
        selected <- excel.readSheetStreamRange(path, "Data", ref"A2:B3").compile.toVector
      yield
        assertEquals(actual, expected)
        assertEquals(actual(0).cells(0), actual(0).cells(1))
        assertEquals(detail.value, expected(0).cells(0))
        assertEquals(selected, expected.drop(1))
        assertEquals(actual(1).cells, Map(0 -> CellValue.Text("record-1")))
        assertEquals(count(dir), 0L)
    }
  }

  test("a small table needs no files, long strings spill by weight and retain UTF-16 code units") {
    directory.use { dir =>
      IO.blocking {
        Using.resource(new XlsxSharedStringIndex(Some(dir))) { idx =>
          idx.append(Left("a"))
          assertEquals(count(dir), 0L)
          val long = ("🙂x" * 40000) + 0xd800.toChar
          (1 to 4).foreach(i => idx.append(Left(long + i)))
          idx.finish(None)
          assertEquals(count(dir), 2L)
          assertEquals(idx(-1), CellValue.Empty)
          assertEquals(idx(5), CellValue.Empty)
          List(4, 1, 2, 3, 1, 4).foreach(i => assertEquals(idx(i), CellValue.Text(long + i)))
          assertEquals(idx(0), CellValue.Text("a"))
        }
        assertEquals(count(dir), 0L)
      }
    }
  }

  test("one lookup supports concurrent consumers and backward seeks across spill windows") {
    (directory, fixture(table, sheet)).tupled.use { (dir, path) =>
      ExcelIO.instance[IO].withSpillDir(dir).xmlStrings(path, ReaderConfig.permissive).use {
        lookup =>
          (0 until 4).toList.parTraverse_ { start =>
            IO.blocking {
              (0 until 5200).foreach { n =>
                val index = ((start + n * 103) % 5200)
                assertEquals(lookup(index + 1), CellValue.Text(s"record-$index"))
              }
            }
          }
      }
    }
  }

  test("reader releases both files after early stop, cancellation, and consumer errors") {
    (directory, fixture(table, sheet)).tupled.use { (dir, path) =>
      val rows = ExcelIO.instance[IO].withSpillDir(dir).readStream(path)
      for
        _ <- rows.take(1).compile.drain
        _ <- IO(assertEquals(count(dir), 0L))
        gate <- Deferred[IO, Unit]
        fiber <- rows.evalMap(_ => gate.complete(()) *> IO.never[Unit]).compile.drain.start
        _ <- gate.get
        _ <- IO(assertEquals(count(dir), 2L))
        _ <- fiber.cancel
        _ <- IO(assertEquals(count(dir), 0L))
        error = new Exception("consumer failure")
        res <- rows.evalMap(_ => IO.raiseError[Unit](error)).compile.drain.attempt
      yield
        assertEquals(res, Left(error))
        assertEquals(count(dir), 0L)
    }
  }

  test("a malformed or oversized SST is rejected after migration even for a one-cell read") {
    directory.use { dir =>
      val excel = ExcelIO.instance[IO].withSpillDir(dir)
      val limit = ReaderConfig.permissive.copy(maxUncompressedSize = 135000)
      for
        broken <- fixture(table.stripSuffix("</sst>"), sheet).use(p =>
          excel.readStream(p).take(1).compile.drain.attempt
        )
        capped <- fixture(table, sheet).use(p =>
          excel.xmlStrings(p, limit).use(_ => IO.unit).attempt
        )
      yield
        assert(broken.left.exists(_.getMessage.contains("Failed to parse shared strings")))
        assert(capped.left.exists {
          case e: XLException => e.error.isInstanceOf[XLError.SecurityError]
          case _ => false
        })
        assertEquals(count(dir), 0L)
    }
  }

  test("a scratch directory failure stays an I/O error and does not look like malformed XML") {
    (directory, fixture(table, sheet)).tupled.use { (dir, path) =>
      ExcelIO
        .instance[IO]
        .withSpillDir(dir.resolve("missing"))
        .readStream(path)
        .compile
        .drain
        .attempt
        .map {
          case Left(_: java.nio.file.NoSuchFileException) => ()
          case other => fail(s"expected missing spill directory error, got $other")
        }
    }
  }
