package com.tjclp.xl.io

import java.nio.file.{Files, Path}
import java.util.zip.ZipFile
import scala.util.Using

import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite
import com.tjclp.xl.charts.*
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.xlsb.Biff12
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook

class XlsbSparklinesSpec extends CatsEffectSuite:
  private val api = ExcelIO.instance[IO]
  private def check[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)
  private def temp(suffix: String) = Resource.make(
    IO.blocking(Files.createTempFile("sparkline-", suffix))
  )(p => IO.blocking(Files.deleteIfExists(p)).void)
  private def bytes(path: Path, part: String): Array[Byte] =
    Using.resource(new ZipFile(path.toFile)) { zip =>
      Using.resource(zip.getInputStream(zip.getEntry(part)))(_.readAllBytes())
    }
  private val group = SparklineGroup(
    Vector(Sparkline(ref"D4", Some("Data!A2:A6")), Sparkline(ref"D5", Some("Data!B2:B6"))),
    kind = SparklineType.Column,
    emptyCells = SparklineEmptyCells.Gap,
    lineWeight = 1.25,
    minimum = SparklineLimit.Custom(-5),
    maximum = SparklineLimit.Group,
    dates = Some("Data!C2:C6"),
    options = Set(SparklineOption.High, SparklineOption.Negative, SparklineOption.RightToLeft),
    colors = Map(
      SparklineColorRole.Series -> SparklineColor(SparklineInk.Theme(4)),
      SparklineColorRole.Axis -> SparklineColor(SparklineInk.Rgb(0xff123456))
    ),
    revisionUid = Some("{12345678-1234-5678-ABCD-1234567890AB}")
  )
  private val data =
    Sheet("Data").put(ref"A2", CellValue.Number(1)).put(ref"B6", CellValue.Number(9))
  private def newBook = Workbook(
    Vector(data, check(Sheet("Trends").withSparklineGroups(Vector(group))))
  )
  private def groups(wb: Workbook) = check(wb("Trends")).sparklineGroups

  test(
    "cross-sheet sparkline sources, colors, scale, date axis and UID round trip through both ordinary writers"
  ) {
    (temp(".xlsb"), temp(".xlsx"), temp(".xlsb")).tupled.use { (bin, xml, back) =>
      for
        _ <- api.write(newBook, bin)
        loaded <- api.read(bin)
        _ = assertEquals(groups(loaded), Vector(group))
        _ <- api.write(loaded, xml)
        converted <- api.read(xml)
        _ = assertEquals(groups(converted), Vector(group))
        _ <- api.write(converted, back)
        again <- api.read(back)
      yield assertEquals(groups(again), Vector(group))
    }
  }

  test("source-backed edits change and clear sparklines in both formats") {
    List(".xlsb", ".xlsx").traverse_ { ext =>
      (temp(ext), temp(ext), temp(ext)).tupled.use { (source, target, removed) =>
        val revised = group.copy(sparklines = Vector(Sparkline(ref"E8", Some("Data!B2:B6"))))
        for
          _ <- api.write(newBook, source)
          input <- api.read(source)
          edited = check(input("Trends")).copy(sparklineGroups = Vector(revised))
          _ <- api.write(input.put(edited), target)
          read <- api.read(target)
          _ = assertEquals(groups(read), Vector(revised))
          cleared = check(read("Trends")).copy(sparklineGroups = Vector.empty)
          _ <- api.write(read.put(cleared), removed)
          out <- api.read(removed)
        yield
          assertEquals(groups(out), Vector.empty)
          if ext == ".xlsb" then
            val raw = Using.resource(new ZipFile(removed.toFile))(z =>
              Using.resource(z.getInputStream(z.getEntry("xl/worksheets/sheet2.bin")))(
                _.readAllBytes()
              )
            )
            assert(
              !check(
                Biff12.foldFrames("sheet", raw, false)((seen, r) => Right(seen || r.kind == 1058))
              )
            )
      }
    }
  }

  test(
    "local destinations and qualified external-sheet data references shift independently with their anchors"
  ) {
    val source = Sheet("Trends").copy(sparklineGroups =
      Vector(
        group.copy(
          dates = Some("Trends!$C$2:$C$6"),
          sparklines = Vector(
            Sparkline(ref"D4", Some("Trends!$A2:A$6")),
            Sparkline(ref"D8", Some("Data!B2:B6"))
          )
        )
      )
    )
    val shifted = source.insertRows(0, 1)
    assertEquals(
      shifted.sparklineGroups.flatMap(_.sparklines),
      Vector(Sparkline(ref"D5", Some("Trends!$A3:A$7")), Sparkline(ref"D9", Some("Data!B2:B6")))
    )
    assertEquals(shifted.sparklineGroups.flatMap(_.dates), Vector("Trends!$C$3:$C$7"))
    val withoutFirst = shifted.deleteRows(4, 1)
    assertEquals(
      withoutFirst.sparklineGroups.flatMap(_.sparklines.map(_.location)),
      Vector(ref"D8")
    )
    val lostSource = source.shiftChartRefs("Data", false, 1, -1)
    assertEquals(
      lostSource.sparklineGroups.flatMap(_.sparklines).lastOption.flatMap(_.source),
      Some("Data!#REF!")
    )
  }

  test(
    "XML retains an unchanged vendor-decorated sparkline group and refuses an unsafe replacement atomically"
  ) {
    (temp(".xlsx"), temp(".xlsx"), temp(".xlsx")).tupled.use { (src, dst, refused) =>
      val second =
        group.copy(revisionUid = None, sparklines = Vector(Sparkline(ref"G2", Some("Data!A2:A6"))))
      val wb = newBook.put(check(newBook("Trends")).copy(sparklineGroups = Vector(group, second)))
      for
        _ <- api.write(wb, src)
        _ <- IO.blocking(Using.resource(java.nio.file.FileSystems.newFileSystem(src)) { zip =>
          val path = zip.getPath("/xl/worksheets/sheet2.xml")
          val text = Files.readString(path)
          val patched = text.replaceFirst(
            "<x14:sparklineGroup ",
            "<x14:sparklineGroup xmlns:vendor=\"urn:test:vendor\" vendor:guide=\"on\" "
          )
          assert(patched != text); Files.writeString(path, patched)
        })
        stored <- api.read(src)
        untouched = check(stored("Trends"))
        changed = second.copy(lineWeight = 4.0)
        _ <- api.write(stored.put(untouched.copy(sparklineGroups = Vector(group, changed))), dst)
        _ = assert(
          new String(
            bytes(dst, "xl/worksheets/sheet2.xml"),
            java.nio.charset.StandardCharsets.UTF_8
          ).contains("vendor:guide=\"on\"")
        )
        _ <- IO.blocking(Files.writeString(refused, "keep"))
        result <- api
          .write(
            stored.put(
              untouched.copy(sparklineGroups = Vector(group.copy(lineWeight = 5.0), second))
            ),
            refused
          )
          .attempt
      yield
        assert(result.left.exists(_.getMessage.contains("vendor:guide")))
        assertEquals(Files.readString(refused), "keep")
    }
  }

  test("add the first sparkline to a source-backed binary without pre-existing cell formulas") {
    (temp(".xlsb"), temp(".xlsb")).tupled.use { (src, dst) =>
      for
        _ <- api.write(Workbook(Vector(data, Sheet("Trends"))), src)
        wb <- api.read(src)
        next = check(check(wb("Trends")).withSparklineGroups(Vector(group)))
        _ <- api.write(wb.put(next), dst)
        out <- api.read(dst)
      yield assertEquals(groups(out), Vector(group))
    }
  }
