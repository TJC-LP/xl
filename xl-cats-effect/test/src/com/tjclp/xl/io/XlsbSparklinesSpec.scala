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

  private def rezip(bytes: Array[Byte], name: String, f: String => String): Array[Byte] =
    import java.io.{ByteArrayInputStream, ByteArrayOutputStream}
    import java.nio.charset.StandardCharsets.UTF_8
    import java.util.zip.{ZipEntry, ZipInputStream, ZipOutputStream}
    val in = new ZipInputStream(new ByteArrayInputStream(bytes))
    val buffer = new ByteArrayOutputStream(); val out = new ZipOutputStream(buffer)
    Iterator.continually(in.getNextEntry).takeWhile(_ != null).foreach { e =>
      val content = in.readAllBytes()
      out.putNextEntry(new ZipEntry(e.getName))
      out.write(
        if e.getName == name then f(new String(content, UTF_8)).getBytes(UTF_8) else content
      )
      out.closeEntry()
    }
    out.close(); buffer.toByteArray
  private def zipPart(bytes: Array[Byte], name: String): String =
    val in = new java.util.zip.ZipInputStream(new java.io.ByteArrayInputStream(bytes))
    Iterator
      .continually(in.getNextEntry)
      .takeWhile(_ != null)
      .find(_.getName == name)
      .map(_ => new String(in.readAllBytes(), java.nio.charset.StandardCharsets.UTF_8))
      .getOrElse(fail(s"missing $name"))
  private def sparklineXml(groups: String) =
    """<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">""" +
      """<x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">""" +
      groups + "</x14:sparklineGroups></ext></extLst>"
  private def lineGroup(at: String, extra: String = "") =
    s"""<x14:sparklineGroup>$extra<x14:sparklines><x14:sparkline><xm:f>Data!A2:A6</xm:f><xm:sqref>$at</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>"""

  test("spec-legal sparkline groups the model cannot hold read leniently and survive rewrites") {
    import com.tjclp.xl.ooxml.{XlsxReader, XlsxWriter}
    val source = check(
      XlsxWriter.writeToBytes(
        Workbook(Vector(Sheet("Trends").put(ref"A1", CellValue.Number(1)), data))
      )
    )
    val auto = lineGroup("D4", """<x14:colorMarkers auto="1"/>""")
    val cases = Vector(
      // CT_Color allows auto; the model cannot carry it.
      sparklineXml(auto) -> Vector.empty[Sparkline],
      // Two groups claim D4: the first is modelled, the duplicate rides as source XML.
      sparklineXml(lineGroup("D4") + lineGroup("D4")) -> Vector(
        Sparkline(ref"D4", Some("Data!A2:A6"))
      ),
      // An unreadable neighbour does not hide a readable group.
      sparklineXml(auto + lineGroup("D5")) -> Vector(Sparkline(ref"D5", Some("Data!A2:A6")))
    )
    cases.foreach { (ext, modelled) =>
      val bytes = rezip(
        source,
        "xl/worksheets/sheet1.xml",
        s => { assert(s.contains("</worksheet>")); s.replace("</worksheet>", ext + "</worksheet>") }
      )
      val wb = check(XlsxReader.readFromBytes(bytes))
      assertEquals(check(wb("Trends")).sparklineGroups.flatMap(_.sparklines), modelled, ext)
      // A cell edit regenerates the sheet; the source extension rides through unchanged.
      val edited = check(wb.updateAt(0, _.put(ref"B1", CellValue.Number(2))))
      val out = zipPart(check(XlsxWriter.writeToBytes(edited)), "xl/worksheets/sheet1.xml")
      assertEquals(out.split("sparklineGroup>").length, ext.split("sparklineGroup>").length, out)
      if ext.contains("auto=") then assert(out.contains("auto=\"1\""), out)
      // Editing the modelled groups keeps every group the model does not hold.
      val restyled = check(
        wb.updateAt(
          0,
          s => s.copy(sparklineGroups = s.sparklineGroups.map(_.copy(kind = SparklineType.Column)))
        )
      )
      val again = zipPart(check(XlsxWriter.writeToBytes(restyled)), "xl/worksheets/sheet1.xml")
      if ext.contains("auto=") then assert(again.contains("auto=\"1\""), again)
      assertEquals(
        check(
          XlsxReader.readFromBytes(check(XlsxWriter.writeToBytes(restyled))).flatMap(_("Trends"))
        ).sparklineGroups
          .flatMap(_.sparklines),
        modelled
      )
    }
  }
