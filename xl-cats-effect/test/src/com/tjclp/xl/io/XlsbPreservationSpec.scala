package com.tjclp.xl.io

import java.nio.file.{FileSystems, Files}
import scala.util.Using
import cats.effect.{IO, Resource}
import munit.CatsEffectSuite

import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.sheets.{PageSetup, RepeatColumns, Sheet}
import com.tjclp.xl.workbooks.{DefinedName, Workbook}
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

  test("GH-685: XLSB mixed print titles survive no-op, edit, removal and re-creation") {
    val tab = SheetName.unsafe("O'Brien, Q1")
    val cols = RepeatColumns.parse("B:C").fold(e => fail(e.message), identity)
    val setup = PageSetup(repeatRows = Some((1, 2)), repeatColumns = Some(cols))
    val initial = Workbook(Sheet(tab).withPageSetup(setup)).withDefinedName("Rate", "0.5")
    val rate = DefinedName("Rate", "0.5")
    val title =
      DefinedName(DefinedName.PrintTitles, "'O''Brien, Q1'!$B:$C,'O''Brien, Q1'!$1:$2", Some(0))
    def save(book: Workbook, path: java.nio.file.Path) =
      excel.writeXlsb(book, path).map(_.fold(e => fail(e.message), identity))
    output.flatMap(a => output.map(b => a -> b)).use { (a, b) =>
      for
        _ <- save(initial, a)
        read <- excel.read(a)
        names <- excel.readMetadata(a)
        _ = assertEquals(names.definedNames, Vector(rate, title))
        _ = assertEquals(read.sheets(0).pageSetup.flatMap(_.repeatColumns), Some(cols))
        _ = assertEquals(read.sheets(0).pageSetup.flatMap(_.repeatRows), Some((1, 2)))
        _ = assertEquals(read.metadata.definedNames, Vector(rate))
        _ <- save(read, b)
        _ = assertEquals(Files.mismatch(a, b), -1L)
        changed = read
          .updateAt(0, _.withPageSetup(setup.copy(repeatRows = None)))
          .fold(e => fail(e.message), identity)
        _ <- save(changed, b)
        columns <- excel.read(b)
        _ = assertEquals(
          columns.effectiveDefinedNames,
          Vector(rate, title.copy(formula = "'O''Brien, Q1'!$B:$C"))
        )
        cleared = columns
          .removeDefinedName(DefinedName.PrintTitles, tab)
          .fold(e => fail(e.message), identity)
        _ <- save(cleared, a)
        empty <- excel.read(a)
        _ = assertEquals(empty.effectiveDefinedNames, Vector(rate))
        restored = empty.updateAt(0, _.withPageSetup(setup)).fold(e => fail(e.message), identity)
        _ <- save(restored, b)
        finalBook <- excel.read(b)
      yield assertEquals(finalBook.effectiveDefinedNames, Vector(rate, title))
    }
  }

  test("GH-685: projected XLSB names distinguish explicit changes from a lost qualifier") {
    val title = DefinedName(DefinedName.PrintTitles, "Data!$1:$2", Some(0))
    val dead = DefinedName("FirstValue", "Data!#REF!")
    val literal = DefinedName("Label", "\"Data!#REF!\"")
    val expected = Vector(dead, literal, title)
    def same(names: Vector[DefinedName]) =
      XlsbAxisProjection.sameNames(expected, names, Vector("Data", "Other"))
    val shifted = Vector(dead.copy(formula = "#REF!"), literal, title)
    assert(same(shifted))
    assert(!same(shifted.updated(0, dead.copy(formula = "Other!#REF!"))))
    assert(!same(shifted.updated(1, literal.copy(formula = "\"#REF!\""))))
    assert(!same(shifted.updated(2, title.copy(localSheetId = Some(1)))))
    assert(!same(shifted.updated(2, title.copy(formula = "Data!$1:$3"))))
    assert(!same(Vector(dead, title, title)))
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
