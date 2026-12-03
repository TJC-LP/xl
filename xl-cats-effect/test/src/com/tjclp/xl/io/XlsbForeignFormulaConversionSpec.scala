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

  private def trip(name: String, xmlSuffix: String = ".xlsx")(
    verify: (Path, Path, Workbook) => Unit
  ): IO[Unit] =
    (file(".xlsb"), file(xmlSuffix), file(".xlsb")).tupled.use { (source, xml, binary) =>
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

  test(
    "a compatibility version and both external workbooks survive an empty leading add-in supplier"
  ) {
    trip("formula_external_sheets_addin.xlsb") { (xml, binary, workbook) =>
      val book =
        checked(XmlSecurity.parseSafe(new String(part(xml, "xl/workbook.xml"), UTF_8), "book"))
      val versions = book \ "extLst" \ "ext" \ "version"
      assertEquals(versions.size, 1)
      assertEquals(versions.map(_ \@ "setVersion").toVector, Vector("2"))
      assertEquals(
        versions.map(_.namespace).toVector,
        Vector(
          "http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion"
        )
      )
      val native =
        checked(XlsbBookExtensions.fromBinary("xl/workbook.bin", part(binary, "xl/workbook.bin")))
      assertEquals(native.compatibility.map(s => s.warnBelow -> s.version), Some(0L -> 2L))
      val expected = Vector(
        "[1]Data!$A$1",
        "SUM([1]Second!$A$1:$A$2)",
        "[2]Data!$A$1",
        "Sheet2!$A$1",
        "'[1]My Sheet'!$A$1"
      )
      // Legal single quotes around simple external qualifiers are optional.
      def normalize(f: String) = f
        .replace("'[1]Data'", "[1]Data")
        .replace("'[2]Data'", "[2]Data")
        .replace("'[1]Second'", "[1]Second")
      val sheet = checked(
        XmlSecurity.parseSafe(new String(part(xml, "xl/worksheets/sheet1.xml"), UTF_8), "sheet")
      )
      val formulas = sheet \ "sheetData" \ "row" \ "c" \ "f"
      assertEquals(formulas.map(n => normalize(n.text)).toVector, expected)
      val reopened = workbook
        .sheets(0)
        .cells
        .iterator
        .map(_.value)
        .collect { case CellValue.Formula(text, _, _) =>
          normalize(text)
        }
        .toVector
      assertEquals(reopened, expected)
    }
  }

  test("Excel's per-sheet full calculation request survives strict conversion") {
    trip("formula_values.xlsb", ".xlsm") { (xml, bin, _) =>
      val sheet = checked(
        XmlSecurity.parseSafe(new String(part(xml, "xl/worksheets/sheet1.xml"), UTF_8), "sheet")
      )
      assertEquals((sheet \ "sheetCalcPr").map(_ \@ "fullCalcOnLoad").toVector, Vector("1"))
      val name = "xl/worksheets/sheet1.bin"
      val restored =
        checked(com.tjclp.xl.ooxml.xlsb.XlsbSheetSettings.fromBinary(name, part(bin, name)))
      assertEquals(restored.recalculate, Some(true))
    }
  }
