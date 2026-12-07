package com.tjclp.xl.io

import java.nio.file.{FileSystems, Files, Path}
import scala.util.Using
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite

import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.xlsb.{Biff12, Biff12Out}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook

class XlsbForeignExtensionSpec extends CatsEffectSuite:
  private val api = ExcelIO.instance[IO]
  private def file(ext: String) = Resource.make(
    IO.blocking(Files.createTempFile("xlsb-vendor-", ext))
  )(p => IO.blocking(Files.deleteIfExists(p)).void)

  test(
    "an edit preserves opaque vendor records and conversion identifies the producer on a known-number collision"
  ) {
    (file(".xlsb"), file(".xlsb"), file(".xlsx")).tupled.use { (source, edited, xml) =>
      val vendor = Biff12Out.encode { out =>
        out.record(35, Array[Byte](2, 14, 1, 0))
        // In an Excel-owned extension this identifier denotes BrtCalcFeature.
        out.record(5097, Array[Byte](0, 0, 0, 0, 2, 0, 0, 0))
        out.record(36)
      }
      for
        _ <- api.write(Workbook(Sheet("Data").put(ref"A1", CellValue.Number(7))), source)
        _ <- IO.blocking(Using.resource(FileSystems.newFileSystem(source)) { zip =>
          val p = zip.getPath("/xl/workbook.bin")
          val before = Files.readAllBytes(p)
          val part = Biff12Out.encode { out =>
            Biff12
              .foldFrames("book", before, ()) { (_, r) =>
                if r.kind == 132 then out.bytes(vendor)
                out.bytes(java.util.Arrays.copyOfRange(before, r.frameOffset, r.endOffset));
                Right(())
              }
              .fold(e => fail(e.message), identity)
          }
          Files.write(p, part)
        })
        wb <- api.read(source)
        _ <- api.write(wb.put(wb.sheets(0).put(ref"B1", CellValue.Number(9))), edited)
        _ <- IO.blocking(Using.resource(FileSystems.newFileSystem(edited)) { zip =>
          assert(
            Files
              .readAllBytes(zip.getPath("/xl/workbook.bin"))
              .toVector
              .containsSlice(vendor.toVector)
          )
        })
        _ <- IO.blocking(Files.writeString(xml, "original"))
        strict <- WorkbookConversion.write[IO](wb, xml, WorkbookConversion.Policy.Strict)
        prior <- IO.blocking(Files.readString(xml))
        reported <- WorkbookConversion.write[IO](wb, xml, WorkbookConversion.Policy.AllowLoss)
      yield
        assert(strict.isLeft)
        assertEquals(prior, "original")
        val losses = reported.fold(e => fail(e.message), _.losses)
        assert(
          losses.exists(l =>
            l.part == "xl/workbook.bin" && l.feature.contains("5097") && l.feature.contains(
              "product 1"
            )
          )
        )
    }
  }
