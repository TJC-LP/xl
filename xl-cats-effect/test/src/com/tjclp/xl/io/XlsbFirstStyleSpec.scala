package com.tjclp.xl.io

import java.nio.file.{Files, FileSystems}
import scala.util.Using
import scala.xml.{Elem, XML}
import cats.effect.{IO, Resource}
import munit.CatsEffectSuite
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.macros.ref
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.numfmt.NumFmt
import com.tjclp.xl.workbooks.Workbook

class XlsbFirstStyleSpec extends CatsEffectSuite:
  private val excel = ExcelIO.instance[IO]
  private def file = Resource.make(IO.blocking(Files.createTempFile("xl-first-style-", ".xlsb")))(
    p => IO.blocking(Files.deleteIfExists(p)).void
  )

  test("adding a format allocates the first styles part without overwriting unknown source data") {
    file.use { src =>
      file.use { dest =>
        for
          _ <- excel.write(
            Workbook(Sheet("Data").put(ref"A1", CellValue.Number(BigDecimal("0.25")))),
            src
          )
          _ <- IO.blocking {
            Using.resource(FileSystems.newFileSystem(src)) { zip =>
              val rels = zip.getPath("/xl/_rels/workbook.bin.rels")
              val root = XML.loadString(Files.readString(rels))
              Files.writeString(
                rels,
                root
                  .copy(child = root.child.filterNot(n => (n \@ "Type").endsWith("/styles")))
                  .toString
              )
              // A vendor binary part already occupies the conventional name.
              Files.writeString(zip.getPath("/xl/styles.bin"), "opaque source data")
              val ct = zip.getPath("/[Content_Types].xml")
              Files.writeString(
                ct,
                Files
                  .readString(ct)
                  .replace("application/vnd.ms-excel.styles", "application/x-xl-test-vendor")
              )
            }
          }
          book <- excel.read(src)
          sheet = book.sheets(0)
          registered = sheet.styleRegistry.register(CellStyle.default.withNumFmt(NumFmt.Percent))
          formatted = sheet
            .copy(styleRegistry = registered._1)
            .put(sheet(ref"A1").copy(styleId = Some(registered._2)))
          saved <- excel.writeR(book.put(formatted), dest)
          _ = assertEquals(saved, Right(()))
          check <- excel.read(dest)
        yield
          val tab = check.sheets(0)
          assertEquals(
            tab(ref"A1").styleId.flatMap(i => tab.styleRegistry.styles.lift(i.value)).map(_.numFmt),
            Some(NumFmt.Percent)
          )
          Using.resource(FileSystems.newFileSystem(dest)) { zip =>
            assertEquals(Files.readString(zip.getPath("/xl/styles.bin")), "opaque source data")
            assert(Files.exists(zip.getPath("/xl/styles2.bin")))
          }
      }
    }
  }
