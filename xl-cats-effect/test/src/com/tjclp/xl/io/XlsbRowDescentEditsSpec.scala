package com.tjclp.xl.io

import java.nio.file.{FileSystems, Files, Path}
import scala.util.Using
import cats.effect.{IO, Resource}
import munit.CatsEffectSuite
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.xlsb.XlsbFontMetrics
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook

class XlsbRowDescentEditsSpec extends CatsEffectSuite:
  private val excel = ExcelIO.instance[IO]
  private def file = Resource.make(IO.blocking(Files.createTempFile("source-descent-", ".xlsb")))(
    p => IO.blocking(Files.deleteIfExists(p)).void
  )
  test(
    "adding a row before an existing ACRWDESC retains the owning row; a new worksheet inherits the workbook default"
  ) {
    file.use { src =>
      file.use { dst =>
        val initial =
          Sheet("Original").put(ref"A1", CellValue.Number(1)).put(ref"A4", CellValue.Number(4))
        for
          _ <- excel.write(Workbook(initial), src)
          _ <- IO.blocking(Using.resource(FileSystems.newFileSystem(src)) { zip =>
            val styles = zip.getPath("/xl/styles.bin")
            Files.write(
              styles,
              XlsbFontMetrics
                .styleBinary(styles.toString, Files.readAllBytes(styles))
                .fold(e => fail(e.message), identity)
            )
            val sheet = zip.getPath("/xl/worksheets/sheet1.bin")
            Files.write(
              sheet,
              XlsbFontMetrics
                .sheetBinary(
                  sheet.toString,
                  Files.readAllBytes(sheet),
                  XlsbFontMetrics.Sheet(Some(11), Map(0 -> BigDecimal(15), 3 -> BigDecimal(22)))
                )
                .fold(e => fail(e.message), identity)
            )
          })
          loaded <- excel.read(src)
          changed = loaded
            .put(loaded.sheets(0).put(ref"B2", CellValue.Number(2)))
            .put(Sheet("New").put(ref"E5", CellValue.Number(5)))
          result <- excel.writeR(changed, dst)
          _ = assertEquals(result, Right(()))
        yield Using.resource(FileSystems.newFileSystem(dst)) { zip =>
          def metrics(i: Int) =
            val p = zip.getPath(s"/xl/worksheets/sheet$i.bin")
            XlsbFontMetrics
              .fromBinary(p.toString, Files.readAllBytes(p))
              .fold(e => fail(e.message), identity)
          assertEquals(
            metrics(1),
            XlsbFontMetrics.Sheet(
              Some(11),
              Map(0 -> BigDecimal(15), 1 -> BigDecimal(11), 3 -> BigDecimal(22))
            )
          )
          assertEquals(metrics(2), XlsbFontMetrics.Sheet(Some(11), Map(4 -> BigDecimal(11))))
        }
      }
    }
  }
