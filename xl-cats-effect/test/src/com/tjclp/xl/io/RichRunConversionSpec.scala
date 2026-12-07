package com.tjclp.xl.io

import java.nio.file.{Files, Path}
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.TestFixtures
import com.tjclp.xl.richtext.{RichText, TextRun}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook
import munit.CatsEffectSuite

class RichRunConversionSpec extends CatsEffectSuite:
  private val api = ExcelIO.instance[IO]
  private def ok[A](v: XLResult[A]): A = v.fold(e => fail(e.message), identity)
  private def file(make: => Path) =
    Resource.make(IO.blocking(make))(p => IO.blocking(Files.deleteIfExists(p)).void)
  private def temp(s: String) = file(Files.createTempFile("xl-richrun-", s))

  test(
    "independent POI sample keeps its rich runs, theme tints and text through XLSB, XLSX and XLSB"
  ) {
    def values(w: Workbook) = w.sheets.flatMap(s =>
      s.cells.iterator.collect {
        case c if c.value.isInstanceOf[CellValue.RichText] => (s.name, c.ref, c.value)
      }
    )
    (file(TestFixtures.copyToTemp("poi-sample.xlsb")), temp(".xlsx"), temp(".xlsb")).tupled.use {
      (src, xml, bin) =>
        for
          source <- api.read(src)
          expected = values(source)
          _ = assert(expected.nonEmpty)
          first <- WorkbookConversion.convert[IO](src, xml, WorkbookConversion.Policy.AllowLoss);
          _ = ok(first)
          back <- WorkbookConversion.convert[IO](xml, bin, WorkbookConversion.Policy.AllowLoss)
          _ = assert(!ok(back).losses.exists(_.feature.toLowerCase.contains("run property")))
          reopened <- api.read(bin)
        yield assertEquals(values(reopened), expected)
    }
  }

  test(
    "strict conversion identifies a foreign run property and AllowLoss retains the supported font"
  ) {
    val raw = """<rPr xmlns:v="urn:vendor"><rFont val="Verdana"/><b/><v:glow/></rPr>"""
    val sheet = Sheet(SheetName.unsafe("Notes"))
      .put(ARef.from0(0, 0), CellValue.RichText(RichText(Vector(TextRun("A", None, Some(raw))))))
    (temp(".xlsx"), temp(".xlsb")).tupled.use { (src, dst) =>
      for
        s <- api.writeR(Workbook(sheet), src); _ = ok(s)
        strict <- WorkbookConversion.convert[IO](src, dst); _ = assert(strict.isLeft)
        report <- WorkbookConversion.convert[IO](src, dst, WorkbookConversion.Policy.AllowLoss)
        _ = assert(
          ok(report).losses.exists(l => l.part.contains("Notes!A1") && l.feature.contains("glow"))
        )
        out <- api.read(dst)
      yield out.sheets(0)(ARef.from0(0, 0)).value match
        case CellValue.RichText(rt) =>
          assert(rt.runs.exists(_.font.exists(f => f.name == "Verdana" && f.bold)))
        case v => fail(s"lost supported run formatting: $v")
    }
  }

  test(
    "source saves allocate native fonts for edited cells and comments without dropping their scripts"
  ) {
    val raw =
      """<rPr><rFont val="Verdana"/><vertAlign val="superscript"/><family val="2"/><strike/></rPr>"""
    val r = RichText(Vector(TextRun("new", None, Some(raw))))
    (temp(".xlsb"), temp(".xlsb")).tupled.use { (src, dst) =>
      for
        w <- api.writeR(
          Workbook(
            Sheet(SheetName.unsafe("Data")).put(ARef.from0(0, 0), CellValue.Text("original"))
          ),
          src
        );
        _ = ok(w)
        loaded <- api.read(src)
        next = loaded
          .sheets(0)
          .put(ARef.from0(0, 0), CellValue.RichText(r))
          .comment(ARef.from0(1, 0), com.tjclp.xl.cells.Comment(r, Some("A")))
        v <- api.writeR(loaded.put(next), dst); _ = ok(v)
        edited <- api.read(dst)
      yield
        val sh = edited.sheets(0)
        val saved = sh(ARef.from0(0, 0)).value match
          case CellValue.RichText(t) => t
          case other => fail(s"rich text missing: $other")
        assert(saved.runs.exists(_.rawRPrXml.exists(_.contains("superscript"))))
        assert(
          sh.comments(ARef.from0(1, 0))
            .text
            .runs
            .exists(_.rawRPrXml.exists(_.contains("superscript")))
        )
    }
  }
