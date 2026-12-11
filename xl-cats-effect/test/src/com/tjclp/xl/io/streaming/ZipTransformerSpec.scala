package com.tjclp.xl.io.streaming

import java.io.{ByteArrayInputStream, ByteArrayOutputStream}
import java.nio.charset.StandardCharsets.UTF_8
import java.nio.file.{Files, Path}
import java.util.zip.{ZipEntry, ZipFile, ZipOutputStream}
import org.xml.sax.SAXParseException

import scala.util.Using

import cats.effect.{IO, Resource}

import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.io.streaming.StreamingTransform.{CellPatch, WorksheetMetadata}

import com.tjclp.xl.ooxml.XmlUtil
import com.tjclp.xl.ooxml.style.OoxmlStyles
import com.tjclp.xl.styles.CellStyle

import munit.CatsEffectSuite

class ZipTransformerSpec extends CatsEffectSuite:
  private val sheet = "xl/worksheets/sheet1.xml"
  private val styles = "<styleSheet/>"
  private val patches = Map(ARef.from0(0, 0) -> CellPatch.SetValue(CellValue.Text("x & y")))
  private val metadata = WorksheetMetadata(
    addMerges = Set(CellRange(ARef.from0(1, 1), ARef.from0(2, 1)))
  )

  // Several buffers of XML followed by a partial buffer and two more ZIP entries.
  private lazy val worksheet =
    val rows = (1 to 4096).iterator.map(i => s"""<row r="$i"><c r="A$i"><v>$i</v></c></row>""")
    rows.mkString("<worksheet><sheetData>", "", "</sheetData></worksheet>")

  private def archive(xml: Array[Byte], styleXml: String): Array[Byte] =
    val bytes = new ByteArrayOutputStream()
    Using.resource(new ZipOutputStream(bytes)) { zip =>
      zip.setLevel(1)
      def part(name: String, data: Array[Byte]): Unit =
        val entry = new ZipEntry(name)
        entry.setTime(0L)
        zip.putNextEntry(entry)
        zip.write(data)
        zip.closeEntry()
      part(sheet, xml)
      part("xl/styles.xml", styleXml.getBytes(UTF_8))
      part("xl/worksheets/sheet2.xml", "<worksheet/>".getBytes(UTF_8))
    }
    bytes.toByteArray

  private def workbook: Resource[IO, Path] =
    Resource.make(IO.blocking(Files.createTempFile("xl-transform-", ".xlsx")))(p =>
      IO.blocking(Files.deleteIfExists(p)).void
    )

  private def checkRewrite(updated: Option[String]): IO[Unit] =
    workbook.use { file =>
      val xml = worksheet.getBytes(UTF_8)
      val expected = new ByteArrayOutputStream()
      StreamingTransform.transformWorksheetWithMetadata(
        new ByteArrayInputStream(xml),
        expected,
        patches,
        metadata
      )
      for
        _ <- IO.blocking(Files.write(file, archive(xml, styles)))
        _ <- ZipTransformer.transformWithMetadata[IO](file, file, sheet, patches, metadata, updated)
        actual <- IO.blocking(Files.readAllBytes(file))
      yield assert(actual.sameElements(archive(expected.toByteArray, updated.getOrElse(styles))))
    }

  test("streaming the worksheet preserves the buffered archive bytes and subsequent parts") {
    checkRewrite(None)
  }

  test("the styles part can be rewritten after the parser has closed its input") {
    checkRewrite(Some("<styleSheet><fonts/></styleSheet>"))
  }

  test("a malformed tail cannot replace an in-place file after partial output") {
    workbook.use { file =>
      val original = archive(worksheet.stripSuffix("</worksheet>").getBytes(UTF_8), styles)
      for
        _ <- IO.blocking(Files.write(file, original))
        result <- ZipTransformer
          .transformWithMetadata[IO](file, file, sheet, patches, metadata)
          .attempt
        actual <- IO.blocking(Files.readAllBytes(file))
      yield
        result match
          case Left(_: SAXParseException) => ()
          case other => fail(s"Expected a worksheet parse error, got $other")
        assert(actual.sameElements(original))
    }
  }

  private def worksheetText(file: Path): String =
    Using.resource(new ZipFile(file.toFile)) { zip =>
      val entry = Option(zip.getEntry(sheet)).getOrElse(fail("missing worksheet"))
      Using.resource(zip.getInputStream(entry))(in => new String(in.readAllBytes(), UTF_8))
    }

  private lazy val wideRows =
    val value = "🙂" * 5000
    (1 to 55).iterator.map { i =>
      s"""<row r="$i"><c r="A$i" t="inlineStr"><is><t>$value</t></is></c></row>"""
    }.mkString

  test("early edits copy the raw suffix after parsing more than the fixed probe size") {
    workbook.use { file =>
      val prefix =
        """<?xml version="1.0" encoding="UTF-8"?><!DOCTYPE worksheet><worksheet><sheetData>""" +
          wideRows + """<!-- <row r="57"> -->"""
      val tail =
        """<row  r="57"><c r="A57" t="inlineStr"><is><t>&#65;</t></is></c></row>""" +
          """</sheetData><!-- untouched --><pageMargins left="1"/></worksheet>"""
      val input = (prefix + tail).getBytes(UTF_8)
      val target = Map(ARef.from0(0, 55) -> CellPatch.SetValue(CellValue.Number(42)))
      val result = StreamingTransform.transformWorksheetWithEarlyAbort(input, target)
      assert(result.aborted)
      assertEquals(result.abortedAtRow, 57)
      val expected =
        archive(result.outputBytes ++ tail.getBytes(UTF_8), "<styleSheet><fonts/></styleSheet>")
      for
        _ <- IO.blocking(Files.write(file, archive(input, styles)))
        _ <- ZipTransformer
          .transform[IO](file, file, sheet, target, Some("<styleSheet><fonts/></styleSheet>"))
        actual <- IO.blocking(Files.readAllBytes(file))
      yield assert(actual.sameElements(expected))
    }
  }

  test("early abort replays SAX read-ahead, the rest of the probed bytes and the ZIP entry tail") {
    workbook.use { file =>
      val tail = wideRows.drop(
        wideRows.indexOf("""<row r="2">""")
      ) + """</sheetData><!--raw tail--></worksheet>"""
      val prefix = """<worksheet><sheetData><row r="1"><c r="A1"><v>0</v></c></row>"""
      val input = (prefix + tail).getBytes(UTF_8)
      for
        _ <- IO.blocking(Files.write(file, archive(input, styles)))
        _ <- ZipTransformer.transformValues[IO](
          file,
          file,
          sheet,
          Map(ARef.from0(0, 0) -> CellValue.Number(123))
        )
        result <- IO.blocking(worksheetText(file))
      yield
        assert(result.contains("<v>123</v>"))
        assert(result.endsWith(tail))
    }
  }

  test("a noncanonical boundary falls back to the full SAX transform without losing bytes") {
    workbook.use { file =>
      val xml = """<worksheet><sheetData>""" + wideRows.replaceFirst(
        """<row r="2">""",
        """<row customHeight="1" r="2">"""
      ) + "</sheetData></worksheet>"
      val input = xml.getBytes(UTF_8)
      val expected = new ByteArrayOutputStream()
      StreamingTransform.transformWorksheet(new ByteArrayInputStream(input), expected, patches)
      for
        _ <- IO.blocking(Files.write(file, archive(input, styles)))
        _ <- ZipTransformer.transform[IO](file, file, sheet, patches)
        actual <- IO.blocking(Files.readAllBytes(file))
      yield assert(actual.sameElements(archive(expected.toByteArray, styles)))
    }
  }

  for replace <- List(true, false) do
    test(s"range styles cover implicit cells and rows and retain source values, replace=$replace") {
      workbook.use { file =>
        val xml = """<worksheet><sheetData><row r="2"><c r="B2" s="1"><v>9</v></c>
          |<c r="D2"><v>10</v></c></row></sheetData></worksheet>""".stripMargin
        val initial = StylePatcher
          .addStyle(XmlUtil.compact(OoxmlStyles.minimal.toXml), CellStyle.default)
          .fold(e => fail(e.message), _._1)
        val range = CellRange(ARef.from0(0, 0), ARef.from0(2, 2))
        for
          _ <- IO.blocking(Files.write(file, archive(xml.getBytes(UTF_8), initial)))
          result <- ZipTransformer
            .transformStyle[IO](file, file, sheet, range, CellStyle.default, replace)
          actual <- IO.blocking(worksheetText(file))
        yield
          assertEquals(result.cellCount, 9L)
          assertEquals(result.stylesAdded, if replace then 1 else 2)
          val implicitId = if replace then 2 else 3
          assert(actual.contains(s"""<c r="A1" s="$implicitId"></c>"""))
          assert(actual.contains("""<c r="B2" s="2"><v>9</v></c>"""))
          assert(actual.contains(s"""<c r="C2" s="$implicitId"></c>"""))
          assert(actual.contains("""<c r="D2"><v>10</v></c>"""))
          assert(actual.contains(s"""<c r="C3" s="$implicitId"></c>"""))
      }
    }
