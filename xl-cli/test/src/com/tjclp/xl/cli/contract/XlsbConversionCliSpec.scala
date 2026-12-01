package com.tjclp.xl.cli.contract

import java.nio.file.{Files, Path}
import cats.effect.{IO, Resource}
import munit.CatsEffectSuite
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.macros.ref
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.workbooks.Workbook
import com.tjclp.xl.sheets.Sheet

class XlsbConversionCliSpec extends CatsEffectSuite:
  private val excel = ExcelIO.instance[IO]
  private def file(ext: String) = Resource.make(
    IO.blocking(Files.createTempFile("xl-convert-cli-", ext))
  )(p => IO.blocking(Files.deleteIfExists(p)).void)

  test("convert can emit a binary workbook with a machine-readable loss report") {
    file(".xlsx").use { src =>
      file(".xlsb").use { out =>
        for
          _ <- excel.write(Workbook(Sheet("Data").put(ref"A1", CellValue.Number(41))), src)
          cmd <- CliHarness.run(
            "-f",
            src.toString,
            "-o",
            out.toString,
            "--json",
            "convert",
            "--allow-loss"
          )
          _ = assertEquals(cmd.exit, 0, cmd.stderr + cmd.stdout)
          wb <- excel.read(out)
        yield
          val envelope = ujson.read(cmd.stdout)
          assert(envelope("ok").bool)
          assert(envelope("data")("written").bool)
          assert(envelope("data")("losses").arrOpt.isDefined)
          assertEquals(wb.sheets(0)(ref"A1").value, CellValue.Number(41))
          assert(wb.sourceContext.flatMap(_.xlsb).isDefined)
      }
    }
  }

  test("a refused destination suffix keeps its existing content") {
    file(".xlsx").use { src =>
      file(".csv").use { out =>
        for
          _ <- excel.write(Workbook(Sheet("Data")), src)
          _ <- IO.blocking(Files.writeString(out, "untouched"))
          cmd <- CliHarness.run("-f", src.toString, "-o", out.toString, "convert")
        yield
          assertEquals(cmd.exit, 2)
          assertEquals(Files.readString(out), "untouched")
      }
    }
  }

  test(
    "strict refusal keeps an existing output and the explicit loss report identifies the opaque part"
  ) {
    file(".xlsx").use { src =>
      file(".xlsb").use { dst =>
        for
          _ <- excel.write(
            Workbook(Sheet("Data").put(ref"A1", CellValue.Text("opaque fixture"))),
            src
          )
          _ <- IO.blocking {
            scala.util.Using.resource(java.nio.file.FileSystems.newFileSystem(src)) { zip =>
              val raw = zip.getPath("/xl/extra.bin")
              Files.write(raw, Array[Byte](1, 2, 3))
              val ct = zip.getPath("/[Content_Types].xml")
              Files.writeString(
                ct,
                Files
                  .readString(ct)
                  .replace(
                    "</Types>",
                    "<Override PartName=\"/xl/extra.bin\" ContentType=\"application/x-xl-test-opaque\"/></Types>"
                  )
              )
            }
            Files.writeString(dst, "existing destination")
          }
          refused <- CliHarness.run("-f", src.toString, "-o", dst.toString, "--json", "convert")
          original <- IO.blocking(Files.readString(dst))
          allowed <- CliHarness.run(
            "-f",
            src.toString,
            "-o",
            dst.toString,
            "--json",
            "convert",
            "--allow-loss"
          )
        yield
          assert(refused.exit != 0, refused.stdout)
          assertEquals(original, "existing destination")
          assertEquals(allowed.exit, 0, allowed.stderr + allowed.stdout)
          assert(
            ujson.read(allowed.stdout)("data")("losses").arr.exists(_("part").str == "xl/extra.bin")
          )
      }
    }
  }

  test("XLSM to XLSX honors the explicit VBA loss policy and preserves the source") {
    file(".xlsm").use { src =>
      file(".xlsx").use { dst =>
        val project = Array[Byte](2, 3, 5, 7)
        for
          _ <- excel.write(Workbook(Sheet("Data").put(ref"A1", CellValue.Number(41))), src)
          _ <- IO.blocking {
            scala.util.Using.resource(java.nio.file.FileSystems.newFileSystem(src)) { zip =>
              Files.write(zip.getPath("/xl/vbaProject.bin"), project)
              def append(path: String, end: String, entry: String): Unit =
                val part = zip.getPath(path)
                Files.writeString(part, Files.readString(part).replace(end, entry + end))
                ()
              append(
                "/[Content_Types].xml",
                "</Types>",
                """<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>"""
              )
              append(
                "/xl/_rels/workbook.xml.rels",
                "</Relationships>",
                """<Relationship Id="vba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>"""
              )
            }
            Files.writeString(dst, "prior contents")
          }
          refused <- CliHarness.run("-f", src.toString, "-o", dst.toString, "--json", "convert")
          prior <- IO.blocking(Files.readString(dst))
          allowed <- CliHarness.run(
            "-f",
            src.toString,
            "-o",
            dst.toString,
            "--json",
            "convert",
            "--allow-loss"
          )
          wb <- excel.read(dst)
        yield
          assert(refused.exit != 0, refused.stdout)
          assertEquals(prior, "prior contents")
          assertEquals(allowed.exit, 0, allowed.stderr + allowed.stdout)
          assertEquals(wb.sheets(0)(ref"A1").value, CellValue.Number(41))
          assert(
            ujson
              .read(allowed.stdout)("data")("losses")
              .arr
              .exists(_("part").str == "xl/vbaProject.bin")
          )
          scala.util.Using.resource(new java.util.zip.ZipFile(dst.toFile)) { z =>
            assert(Option(z.getEntry("xl/vbaProject.bin")).isEmpty)
          }
          scala.util.Using.resource(java.nio.file.FileSystems.newFileSystem(src)) { zip =>
            assert(Files.readAllBytes(zip.getPath("/xl/vbaProject.bin")).sameElements(project))
          }
      }
    }
  }
