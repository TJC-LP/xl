package com.tjclp.xl.io

import java.nio.charset.StandardCharsets.UTF_8
import java.nio.file.{Files, Path, StandardCopyOption}
import java.util.zip.ZipFile

import scala.util.Using

import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite

import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.{WriterConfig, XlsxReader, XmlSecurity}
import com.tjclp.xl.ooxml.xlsb.XlsbBookExtensions
import com.tjclp.xl.workbooks.Workbook

class XlsbForeignFormulaConversionSpec extends CatsEffectSuite:
  private def checked[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)

  private def file(suffix: String): Resource[IO, Path] = Resource.make(
    IO.blocking(Files.createTempFile("foreign-conversion-", suffix))
  )(p => IO.blocking(Files.deleteIfExists(p)).void)

  private def part(path: Path, name: String): Array[Byte] =
    Using.resource(new ZipFile(path.toFile)) { zip =>
      val entry = Option(zip.getEntry(name)).getOrElse(fail(s"missing part $name"))
      Using.resource(zip.getInputStream(entry))(_.readAllBytes())
    }

  private def trip(name: String)(verify: (Path, Path, Workbook) => Unit): IO[Unit] =
    (file(".xlsb"), file(".xlsx"), file(".xlsb")).tupled.use { (source, xml, binary) =>
      IO.blocking {
        val stream = Option(getClass.getResourceAsStream(s"/fixtures/xlsb-interoperability/$name"))
          .getOrElse(fail(s"missing fixture $name"))
        Using.resource(stream)(Files.copy(_, source, StandardCopyOption.REPLACE_EXISTING))
        def read(path: Path) =
          checked(WorkbookFile.read(path, XlsxReader.ReaderConfig.default)).workbook
        def convert(from: Path, to: Path) =
          checked(
            WorkbookConversion.writeSync(
              read(from),
              to,
              WorkbookConversion.Policy.Strict,
              WriterConfig.default
            )
          )
        assertEquals(convert(source, xml).losses.size, 0)
        assertEquals(convert(xml, binary).losses.size, 0)
        verify(xml, binary, read(binary))
      }
    }

  test("a foreign shared formula keeps all 30 cell expressions and cached values in both formats") {
    trip("shared_formula.xlsb") { (xml, _, workbook) =>
      val data = new String(part(xml, "xl/worksheets/sheet1.xml"), UTF_8)
      val nodes = (checked(XmlSecurity.parseSafe(data, "worksheet")) \ "sheetData" \ "row" \ "c")
      assertEquals(nodes.map(_ \@ "r").toVector, (1 to 30).map(i => s"A$i").toVector)
      nodes.foreach { c =>
        assertEquals((c \ "f").text, "1+2")
        assertEquals(BigDecimal((c \ "v").text), BigDecimal(3))
      }
      val sheet = workbook.sheets(0)
      (0 until 30).foreach { row =>
        sheet(ARef.from0(0, row)).value match
          case CellValue.Formula(expression, cache, _) =>
            assertEquals(expression, "1+2")
            assertEquals(cache, Some(CellValue.Number(3)))
          case value => fail(s"expected a formula in row ${row + 1}, found $value")
      }
    }
  }

  test("a foreign defined name and ordered calculation features survive a strict round trip") {
    trip("tdf94627.xlsb") { (xml, binary, workbook) =>
      val expected = Vector("RD", "Single", "FV", "CNMTM", "LET_WF", "LAMBDA_WF", "ARRAYTEXT_WF")
        .map(name => s"microsoft.com:$name")
      val wbXml =
        checked(XmlSecurity.parseSafe(new String(part(xml, "xl/workbook.xml"), UTF_8), "workbook"))
      val features = wbXml \ "extLst" \ "ext" \ "calcFeatures" \ "feature"
      assertEquals(features.map(_ \@ "name").toVector, expected)
      assertEquals(
        (wbXml \ "definedNames" \ "definedName").map(_ \@ "name").toVector,
        Vector("name1")
      )
      val bookPart = "xl/workbook.bin"
      assertEquals(
        checked(XlsbBookExtensions.fromBinary(bookPart, part(binary, bookPart))).calcFeatures,
        expected
      )
      workbook.sheets(0)(ARef.from0(0, 3)).value match
        case CellValue.Formula(expression, _, _) => assertEquals(expression, "name1")
        case value => fail(s"expected the named reference in A4, found $value")
    }
  }
