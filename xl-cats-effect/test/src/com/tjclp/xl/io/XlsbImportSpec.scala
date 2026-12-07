package com.tjclp.xl.io

import java.nio.charset.StandardCharsets
import java.nio.file.{Files, FileSystems}

import scala.util.Using

import cats.effect.IO
import munit.CatsEffectSuite

import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.XLError
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.TestFixtures
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig

class XlsbImportSpec extends CatsEffectSuite:
  private lazy val sample = TestFixtures.copyToTemp("poi-sample.xlsb")
  private val excel = ExcelIO.instance[IO]

  test("import the three sheets of the Apache POI workbook with its cached total") {
    excel.readXlsbValues(sample).map { result =>
      val book = result.fold(e => fail(e.message), identity)
      assertEquals(book.sheets.map(_.name.value), Vector("Sheet1", "rich test", "Sheet3"))
      val first = book.sheets(0)
      assertEquals(first(ref"A1").value, CellValue.Text("Lorem"))
      assertEquals(first(ref"B1").value, CellValue.Number(111))
      assertEquals(first(ref"B10").value, CellValue.Number(4995))
      assertEquals(
        book.sheets(1)(ref"A1").value,
        CellValue.Text("The quick brown fox jumps over the lazy dog")
      )
      assert(book.sheets(2).cells.isEmpty)
      assert(book.sourceContext.isEmpty)
    }
  }

  test("follow relocated workbook and absolute sheet targets in UTF-16 relationships") {
    val moved = TestFixtures.copyToTemp("poi-sample.xlsb")
    Using.resource(FileSystems.newFileSystem(moved)) { zip =>
      val rootRels = zip.getPath("/_rels/.rels")
      val rootXml = Files
        .readString(rootRels)
        .replace("UTF-8", "UTF-16")
        .replace("xl/workbook.bin", "other/book.bin")
      Files.writeString(rootRels, rootXml, StandardCharsets.UTF_16)
      Files.createDirectories(zip.getPath("/other/_rels"))
      Files.move(zip.getPath("/xl/workbook.bin"), zip.getPath("/other/book.bin"))
      val rels = Files
        .readString(zip.getPath("/xl/_rels/workbook.bin.rels"))
        .replace("Target=\"worksheets/", "Target=\"/xl/worksheets/")
        .replace("Target=\"sharedStrings.bin", "Target=\"../xl/sharedStrings.bin")
      Files.writeString(zip.getPath("/other/_rels/book.bin.rels"), rels)
    }
    assertEquals(Excel.readXlsbValues(moved.toString), Excel.readXlsbValues(sample.toString))
  }

  for (label, config) <- Seq(
      "entry count" -> ReaderConfig(maxEntryCount = 1),
      "inflated size" -> ReaderConfig(maxUncompressedSize = 150),
      "compression ratio" -> ReaderConfig(maxCompressionRatio = 1),
      "string length" -> ReaderConfig(maxStringLength = 3),
      "cell count" -> ReaderConfig(maxCellCount = 2)
    )
  do
    test(s"honors the $label limit") {
      excel.readXlsbValues(sample, config).map {
        case Left(XLError.SecurityError(_)) => ()
        case other => fail(s"expected SecurityError, got $other")
      }
    }

  test("ordinary XLSX input still reads through its existing API") {
    val xmlBook = TestFixtures.copyToTemp("small-values.xlsx")
    assert(Excel.readXlsbValues(xmlBook.toString).isLeft)
    assert(Excel.read(xmlBook.toString).sheets.nonEmpty)
  }
