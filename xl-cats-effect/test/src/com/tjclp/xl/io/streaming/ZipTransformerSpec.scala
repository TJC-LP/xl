package com.tjclp.xl.io.streaming

import java.io.{ByteArrayInputStream, ByteArrayOutputStream}
import java.nio.charset.StandardCharsets.UTF_8
import java.nio.file.{Files, Path}
import java.util.zip.{ZipEntry, ZipOutputStream}
import org.xml.sax.SAXParseException

import scala.util.Using

import cats.effect.{IO, Resource}

import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.io.streaming.StreamingTransform.{CellPatch, WorksheetMetadata}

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
