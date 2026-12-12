package com.tjclp.xl.io

import java.nio.file.Files
import java.util.zip.ZipFile
import scala.util.Using
import cats.effect.{IO, Resource}
import munit.CatsEffectSuite

import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.macros.ref
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.ooxml.TestFixtures
import com.tjclp.xl.workbooks.Workbook

class XlsbTabSpec extends CatsEffectSuite:
  private val excel = ExcelIO.instance[IO]
  private def temp = Resource.make(IO.blocking(Files.createTempFile("xl-retab-", ".xlsb")))(p =>
    IO.blocking(Files.deleteIfExists(p)).void
  )

  test(
    "rename, reorder and remove source tabs, then append a sparse sheet with a cross-sheet formula"
  ) {
    val src = TestFixtures.copyToTemp("poi-sample.xlsb")
    temp.use { dest =>
      for
        b <- excel.read(src)
        renamed = b
          .rename(SheetName.unsafe("Sheet1"), SheetName.unsafe("Data Set"))
          .fold(e => fail(e.message), identity)
        removed = renamed.remove("rich test").fold(e => fail(e.message), identity)
        reordered = removed
          .reorder(removed.sheets.reverse.map(_.name))
          .fold(e => fail(e.message), identity)
        fresh = Sheet("Budget").put(
          ref"B2",
          CellValue.Formula("'Data Set'!B1*2", Some(CellValue.Number(222)))
        )
        wb = reordered.put(fresh)
        result <- excel.writeR(wb, dest)
        _ = assertEquals(result, Right(()))
        read <- excel.read(dest)
      yield
        assertEquals(read.sheets.map(_.name.value), Vector("Sheet3", "Data Set", "Budget"))
        assertEquals(read.sheets(1)(ref"A1").value, CellValue.Text("Lorem"))
        assertEquals(
          read.sheets(2)(ref"B2").value,
          CellValue.Formula("'Data Set'!B1*2", Some(CellValue.Number(222)))
        )
        Using.resource(new ZipFile(dest.toFile)) { zip =>
          val rels =
            Using.resource(zip.getInputStream(zip.getEntry("xl/_rels/workbook.bin.rels"))) { in =>
              scala.xml.XML.load(in)
            }
          val worksheets =
            (rels \\ "Relationship").filter(r => (r \\ "@Type").text.endsWith("/worksheet"))
          assertEquals(worksheets.size, 3)
          assert(worksheets.forall(r => (r \\ "@Target").text.startsWith("worksheets/")))
          assert(Option(zip.getEntry("xl/worksheets/sheet2.bin")).isEmpty)
          assert(Option(zip.getEntry("xl/worksheets/_rels/sheet2.bin.rels")).isEmpty)
          assert(Option(zip.getEntry("xl/worksheets/binaryIndex2.bin")).isEmpty)
          assert(Option(zip.getEntry("xl/worksheets/sheet1.bin")).nonEmpty)
        }
    }
  }

  test(
    "a binary cross-sheet token still points at its original sheet after renaming and reordering"
  ) {
    temp.use { source =>
      temp.use { dest =>
        val input = Sheet("Inputs").put(ref"A1", CellValue.Number(20))
        val results = Sheet("Results").put(
          ref"A1",
          CellValue.Formula("Inputs!A1+1", Some(CellValue.Number(21)))
        )
        for
          _ <- excel.write(Workbook(input, results), source)
          original <- excel.read(source)
          renamed = original
            .rename(SheetName.unsafe("Inputs"), SheetName.unsafe("New Inputs"))
            .fold(e => fail(e.message), identity)
          reversed = renamed
            .reorder(renamed.sheets.reverse.map(_.name))
            .fold(e => fail(e.message), identity)
          _ <- excel.write(reversed, dest)
          reopened <- excel.read(dest)
        yield
          assertEquals(reopened.sheets.map(_.name.value), Vector("Results", "New Inputs"))
          assertEquals(
            reopened.sheets(0)(ref"A1").value,
            CellValue.Formula("'New Inputs'!A1+1", Some(CellValue.Number(21)))
          )
      }
    }
  }
