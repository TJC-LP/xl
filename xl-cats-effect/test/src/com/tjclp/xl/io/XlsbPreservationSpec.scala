package com.tjclp.xl.io

import java.nio.file.{FileSystems, Files}
import scala.util.Using
import cats.effect.{IO, Resource}
import munit.CatsEffectSuite

import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.{TestFixtures, XlsxWriter}

class XlsbPreservationSpec extends CatsEffectSuite:
  private val excel = ExcelIO.instance[IO]
  private def output = Resource.make(IO.blocking(Files.createTempFile("xl-saved-", ".xlsb")))(p =>
    IO.blocking(Files.deleteIfExists(p)).void
  )

  test("a preserving read retains unknown parts and no-op save is byte-identical") {
    val source = TestFixtures.copyToTemp("poi-sample.xlsb")
    output.use { dest =>
      for
        result <- excel.readXlsb(source)
        book = result.fold(e => fail(e.message), identity)
        saved <- excel.writeXlsb(book, dest)
      yield
        assertEquals(saved, Right(()))
        assertEquals(Files.mismatch(source, dest), -1L)
        book.sheets(0)(ref"B10").value match
          case CellValue.Formula(expression, cached, _) =>
            assertEquals(expression, "SUM(B1:B9)")
            assertEquals(cached, Some(CellValue.Number(4995)))
          case other => fail(s"expected stored formula at B10, got $other")
        assert(XlsxWriter.writeToBytes(book).isLeft)
    }
  }

  test("a replaced source cannot overwrite an existing destination") {
    val source = TestFixtures.copyToTemp("poi-sample.xlsb")
    output.use { dest =>
      for
        result <- excel.readXlsb(source)
        book = result.fold(e => fail(e.message), identity)
        _ <- IO.blocking(Files.write(source, Array[Byte](0, 1, 2)))
        _ <- IO.blocking(Files.writeString(dest, "original"))
        saved <- excel.writeXlsb(book, dest)
      yield
        assert(saved.left.toOption.exists(_.message.contains("changed")))
        assertEquals(Files.readString(dest), "original")
    }
  }

  test("mixed workbooks retain opaque tabs in their original package positions") {
    val source = TestFixtures.copyToTemp("poi-sample.xlsb")
    Using.resource(FileSystems.newFileSystem(source)) { zip =>
      val rels = zip.getPath("/xl/_rels/workbook.bin.rels")
      Files.writeString(
        rels,
        Files
          .readString(rels)
          .replace(
            "relationships/worksheet\" Target=\"worksheets/sheet2.bin",
            "relationships/chartsheet\" Target=\"worksheets/sheet2.bin"
          )
      )
    }
    output.use { dest =>
      for
        result <- excel.readXlsb(source)
        book = result.fold(e => fail(e.message), identity)
        saved <- excel.writeXlsb(book, dest)
      yield
        assertEquals(book.sheets.map(_.name.value), Vector("Sheet1", "Sheet3"))
        assertEquals(
          book.sourceContext.toList.flatMap(_.preservedSheetNames.map(_.value)),
          List("rich test")
        )
        assertEquals(saved, Right(()))
        assertEquals(Files.mismatch(source, dest), -1L)
    }
  }

  test("a raw model edit is never mistaken for a clean copy") {
    val source = TestFixtures.copyToTemp("poi-sample.xlsb")
    output.use { dest =>
      for
        result <- excel.readXlsb(source)
        book = result.fold(e => fail(e.message), identity)
        saved <- excel.writeXlsb(book.copy(sheets = book.sheets.drop(1)), dest)
      yield
        assertEquals(saved, Right(()))
        val written = Excel.readXlsbValues(dest.toString).fold(e => fail(e.message), identity)
        assertEquals(written.sheets.map(_.name.value), Vector("rich test", "Sheet3"))
    }
  }
