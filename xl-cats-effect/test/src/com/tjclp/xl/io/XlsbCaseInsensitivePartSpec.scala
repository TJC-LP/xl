package com.tjclp.xl.io

import java.nio.file.{Files, Path}
import java.util.zip.{ZipEntry, ZipFile, ZipOutputStream}
import scala.jdk.CollectionConverters.*
import scala.util.Using
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.TestFixtures
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig

class XlsbCaseInsensitivePartSpec extends CatsEffectSuite:
  private val api = ExcelIO.instance[IO]
  private def tmp(ext: String) = Resource.make(
    IO.blocking(Files.createTempFile("xlsb-opc-case-", ext))
  )(p => IO.blocking(Files.deleteIfExists(p)).void)
  private val renames = Map(
    "xl/sharedStrings.bin" -> "xl/SharedSTRINGS.bin",
    "xl/styles.bin" -> "xl/STYLES.bin",
    "xl/worksheets/sheet1.bin" -> "xl/worksheets/Sheet1.BIN",
    "xl/_rels/workbook.bin.rels" -> "xl/_RELS/WORKBOOK.bin.RELS"
  )

  private def rewrite(source: Path, out: Path, ambiguous: Boolean): Unit =
    Using.resource(new ZipFile(source.toFile)) { zip =>
      Using.resource(new ZipOutputStream(Files.newOutputStream(out))) { dst =>
        zip.entries().asScala.foreach { e =>
          val name = renames.getOrElse(e.getName, e.getName)
          dst.putNextEntry(new ZipEntry(name))
          Using.resource(zip.getInputStream(e))(_.transferTo(dst))
          dst.closeEntry()
          if ambiguous && e.getName == "xl/styles.bin" then
            dst.putNextEntry(new ZipEntry("xl/styles.bin"))
            Using.resource(zip.getInputStream(e))(_.transferTo(dst))
            dst.closeEntry()
        }
      }
    }

  test(
    "mixed-case parts and overrides resolve on reads, streaming, conversion and edits without changing stored spelling"
  ) {
    (tmp(".xlsb"), tmp(".xlsb"), tmp(".xlsx")).tupled.use { (src, dst, xml) =>
      val origin = TestFixtures.copyToTemp("poi-sample.xlsb")
      for
        _ <- IO.blocking(rewrite(origin, src, false))
        control <- api.read(origin)
        book <- api.read(src)
        _ = assertEquals(
          book.sheets.map(_.cells.values.toVector),
          control.sheets.map(_.cells.values.toVector)
        )
        rows <- api.readSheetStream(src, "Sheet1").compile.toList
        _ = assert(rows.nonEmpty)
        _ <- api.write(book.put(book.sheets(0).put(ref"B1", CellValue.Number(42))), dst)
        edited <- api.read(dst)
        report <- WorkbookConversion.write[IO](edited, xml, WorkbookConversion.Policy.Strict)
      yield
        assertEquals(edited.sheets(0)(ref"B1").value, CellValue.Number(42))
        assert(report.isRight, report.toString)
        Using.resource(new ZipFile(dst.toFile)) { zip =>
          val names = zip.entries().asScala.map(_.getName).toVector
          renames.foreach((original, spelling) => {
            assert(names.contains(spelling)); assert(!names.contains(original))
          })
        }
    }
  }

  test("two physically distinct XLSB parts with equivalent names are rejected before lookup") {
    tmp(".xlsb").use { src =>
      IO.blocking {
        rewrite(TestFixtures.copyToTemp("poi-sample.xlsb"), src, true)
        val r = WorkbookFile.read(src, ReaderConfig.default)
        assert(r.left.exists(_.message.contains("duplicate")))
      }
    }
  }
