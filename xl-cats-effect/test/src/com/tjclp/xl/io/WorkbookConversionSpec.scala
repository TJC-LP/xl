package com.tjclp.xl.io

import java.nio.charset.StandardCharsets.UTF_8
import java.nio.file.{Files, Path}
import java.util.zip.{ZipEntry, ZipFile, ZipOutputStream}
import scala.jdk.CollectionConverters.*
import scala.util.Using
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite

import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.{TestFixtures, WriterConfig, XlsxReader}

class WorkbookConversionSpec extends CatsEffectSuite:
  private def check[A](result: XLResult[A]): A = result.fold(e => fail(e.message), identity)
  private def tmp(ext: String) = Resource.make(
    IO.blocking(Files.createTempFile("xl-conversion-", ext))
  )(p => IO.blocking(Files.deleteIfExists(p)).void)
  private def zipParts(path: Path) = Using.resource(new ZipFile(path.toFile)) { zip =>
    zip
      .entries()
      .asScala
      .filterNot(_.isDirectory)
      .map(e => e.getName -> Using.resource(zip.getInputStream(e))(_.readAllBytes()))
      .toMap
  }
  private def write(path: Path, entries: Map[String, Array[Byte]]): Unit =
    Using.resource(new ZipOutputStream(Files.newOutputStream(path))) { zip =>
      entries.foreach { (k, b) =>
        zip.putNextEntry(new ZipEntry(k)); zip.write(b); zip.closeEntry()
      }
    }
  private def read(path: Path) = check(
    WorkbookFile.read(path, XlsxReader.ReaderConfig.default)
  ).workbook

  test(
    "normal path writes transfer the entire chart drawing graph and core properties bytes both ways"
  ) {
    (tmp(".xlsb"), tmp(".xlsx")).tupled.use { (bin, xml) =>
      IO.blocking {
        val source = TestFixtures.copyToTemp("chart-bar.xlsx")
        val original = zipParts(source)
        val wb = read(source)
        check(WorkbookFile.write(wb, bin, WriterConfig.default))
        val b = zipParts(bin)
        check(WorkbookFile.write(read(bin), xml, WriterConfig.default))
        val x = zipParts(xml)
        val raw = original.keys.filter(n =>
          n.startsWith("xl/charts/") || n.startsWith("xl/drawings/") || n.startsWith("docProps/")
        )
        raw.foreach { n =>
          assert(b.get(n).exists(_.sameElements(original(n))), s"XLSB $n")
          assert(x.get(n).exists(_.sameElements(original(n))), s"converted XLSX $n")
        }
        assertEquals(read(xml).sheets.map(_.name), wb.sheets.map(_.name))
        assertEquals(read(bin).sheets.map(_.charts.size), wb.sheets.map(_.charts.size))
      }
    }
  }

  test(
    "unknown parts block a strict conversion atomically and are named in an explicit lossy report"
  ) {
    (tmp(".xlsx"), tmp(".xlsb")).tupled.use { (src, bin) =>
      IO.blocking {
        val original = zipParts(TestFixtures.copyToTemp("small-values.xlsx"))
        write(src, original.updated("xl/unmodeled/opaque.xml", "<private/>".getBytes(UTF_8)))
        Files.writeString(bin, "original")
        val wb = read(src)
        val strict = WorkbookFile.write(wb, bin, WriterConfig.default)
        assert(strict.left.exists(_.message.contains("xl/unmodeled/opaque.xml")))
        assertEquals(Files.readString(bin), "original")
        val report = check(
          WorkbookConversion.writeSync(
            wb,
            bin,
            WorkbookConversion.Policy.AllowLoss,
            WriterConfig.default
          )
        )
        assert(report.losses.exists(_.part == "xl/unmodeled/opaque.xml"))
        assert(!zipParts(bin).contains("xl/unmodeled/opaque.xml"))
      }
    }
  }

  test(
    "macro-capable destinations retain the VBA project, macro-free conversion requires explicit loss"
  ) {
    (tmp(".xlsm"), tmp(".xlsb"), tmp(".xlsx"), tmp(".xlsm")).tupled.use {
      (src, bin, xml, macroXml) =>
        IO.blocking {
          val old = zipParts(TestFixtures.copyToTemp("small-values.xlsx"))
          def edit(n: String, from: String, to: String) =
            new String(old(n), UTF_8).replace(from, to).getBytes(UTF_8)
          val types = edit(
            "[Content_Types].xml",
            "</Types>",
            """<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>"""
          )
          val rels = edit(
            "xl/_rels/workbook.xml.rels",
            "</Relationships>",
            """<Relationship Id="macro" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>"""
          )
          val raw = Array[Byte](2, 3, 5, 7, 11)
          write(
            src,
            old ++ Map(
              "[Content_Types].xml" -> types,
              "xl/_rels/workbook.xml.rels" -> rels,
              "xl/vbaProject.bin" -> raw
            )
          )
          check(WorkbookFile.write(read(src), bin, WriterConfig.default))
          val wb = read(bin)
          assert(zipParts(bin)("xl/vbaProject.bin").sameElements(raw))
          assert(WorkbookFile.write(wb, xml, WriterConfig.default).isLeft)
          check(WorkbookFile.write(wb, macroXml, WriterConfig.default))
          val m = zipParts(macroXml)
          assert(m("xl/vbaProject.bin").sameElements(raw))
          assert(
            new String(m("[Content_Types].xml"), UTF_8)
              .contains("application/vnd.ms-excel.sheet.macroEnabled.main+xml")
          )
        }
    }
  }

  test(
    "an OOXML what-if table without a preceding input column reports its precise destination limitation"
  ) {
    import com.tjclp.xl.addressing.SheetName
    import com.tjclp.xl.cells.{Cell, CellValue, FormulaKind}
    import com.tjclp.xl.macros.ref
    import com.tjclp.xl.ooxml.XlsxWriter
    import com.tjclp.xl.sheets.Sheet
    import com.tjclp.xl.workbooks.Workbook
    (tmp(".xlsx"), tmp(".xlsb")).tupled.use { (src, bin) =>
      IO.blocking {
        val table: FormulaKind.DataTable =
          FormulaKind.DataTable(ref"A2:C2", false, true, Some(ref"A1"), None)
        val sheet = Sheet(SheetName.unsafe("Sensitivity"))
          .put(Cell(ref"A2", CellValue.Formula("TABLE(A1,)", Some(CellValue.Number(42)), table)))
        check(XlsxWriter.write(Workbook(sheet), src))
        val source = read(src)
        assert(
          WorkbookFile
            .write(source, bin, WriterConfig.default)
            .left
            .exists(_.message.contains("Sensitivity!A2"))
        )
        val report = check(
          WorkbookConversion.writeSync(
            source,
            bin,
            WorkbookConversion.Policy.AllowLoss,
            WriterConfig.default
          )
        )
        assert(report.losses.exists(_.part == "Sensitivity!A2"))
        assertEquals(read(bin).sheets(0)(ref"A2").value, CellValue.Number(42))
      }
    }
  }

  test("ordinary XML workbook writes honor the XML container suffix without regenerating assets") {
    (tmp(".xlsm"), tmp(".xlsx")).tupled.use { (macroFile, plainFile) =>
      IO.blocking {
        val original = TestFixtures.copyToTemp("chart-bar.xlsx")
        check(WorkbookFile.write(read(original), macroFile, WriterConfig.default))
        val m = zipParts(macroFile)
        assert(new String(m("[Content_Types].xml"), UTF_8).contains(XmlWorkbookFlavor.macroType))
        assert(m("xl/charts/chart1.xml").sameElements(zipParts(original)("xl/charts/chart1.xml")))
        check(WorkbookFile.write(read(macroFile), plainFile, WriterConfig.default))
        assert(
          !new String(zipParts(plainFile)("[Content_Types].xml"), UTF_8)
            .contains(XmlWorkbookFlavor.macroType)
        )
      }
    }
  }

  test(
    "external formulas, saved values and a missing-book relationship survive both conversion directions"
  ) {
    import com.tjclp.xl.addressing.SheetName
    import com.tjclp.xl.cells.{Cell, CellValue}
    import com.tjclp.xl.macros.ref
    import com.tjclp.xl.ooxml.XlsxWriter
    import com.tjclp.xl.sheets.Sheet
    import com.tjclp.xl.workbooks.Workbook
    (tmp(".xlsx"), tmp(".xlsb"), tmp(".xlsx"), tmp(".xlsb")).tupled.use { (src, bin, dst, edited) =>
      IO.blocking {
        val f = check(CellValue.formula("[1]Sheet1!A1+2", Some(CellValue.Number(7))))
        check(
          XlsxWriter.write(
            Workbook(
              Sheet(SheetName.unsafe("Summary"))
                .put(Cell(ref"A1", f))
                .put(ref"B1", CellValue.Formula("SUM([1]!Budget)", Some(CellValue.Number(11))))
                .put(
                  ref"C1",
                  CellValue.Formula("'[1]Local Facts'!Budget", Some(CellValue.Number(12)))
                )
                .put(ref"D1", CellValue.Formula("[1]!CacheOnly", Some(CellValue.Number(13))))
            ),
            src
          )
        )
        val old = zipParts(src)
        def replace(n: String, needle: String, text: String) =
          new String(old(n), UTF_8).replace(needle, text).getBytes(UTF_8)
        val missing =
          "http://schemas.microsoft.com/office/2006/relationships/xlExternalLinkPath/xlPathMissing"
        val rels =
          s"""<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="$missing" Target="old.xlsx" TargetMode="External"/></Relationships>"""
        val xlink =
          """<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook r:id="rId1"><sheetNames><sheetName val="Sheet1"/><sheetName val="Local Facts"/></sheetNames><definedNames><definedName name="Budget" refersTo="Sheet1!$A$1:$A$3"/><definedName name="CacheOnly"/><definedName name="Budget" sheetId="1" refersTo="'Local Facts'!$A$1"/></definedNames><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1" t="n"><v>5</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>"""
        write(
          src,
          old ++ Map(
            "xl/externalLinks/externalLink1.xml" -> xlink.getBytes(UTF_8),
            "xl/externalLinks/_rels/externalLink1.xml.rels" -> rels.getBytes(UTF_8),
            "xl/workbook.xml" -> replace(
              "xl/workbook.xml",
              "</sheets>",
              """</sheets><externalReferences><externalReference xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="external1"/></externalReferences>"""
            ),
            "xl/_rels/workbook.xml.rels" -> replace(
              "xl/_rels/workbook.xml.rels",
              "</Relationships>",
              """<Relationship Id="external1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>"""
            ),
            "[Content_Types].xml" -> replace(
              "[Content_Types].xml",
              "</Types>",
              """<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>"""
            )
          )
        )
        check(WorkbookFile.write(read(src), bin, WriterConfig.default))
        check(WorkbookFile.write(read(bin), dst, WriterConfig.default))
        read(dst).sheets(0)(ref"A1").value match
          case CellValue.Formula(expr, cache, _) =>
            assertEquals(expr.replace("'", ""), "[1]Sheet1!A1+2")
            assertEquals(cache, Some(CellValue.Number(7)))
          case value => fail(s"expected formula, got $value")
        Vector(bin, dst).foreach { p =>
          val sheet = read(p).sheets(0)
          Vector(
            (ref"B1", "SUM([1]!Budget)", 11),
            (ref"C1", "'[1]Local Facts'!Budget", 12),
            (ref"D1", "[1]!CacheOnly", 13)
          ).foreach { (a, text, v) =>
            sheet.cells.valueAt(a) match
              case CellValue.Formula(expr, cached, _) =>
                assertEquals(expr, text); assertEquals(cached, Some(CellValue.Number(v)))
              case other => fail(s"external formula missing at ${a.toA1}: $other")
          }
        }
        val base = read(bin)
        val qualified = CellValue.Formula("'[1]Local Facts'!Budget+1", Some(CellValue.Number(13)))
        check(
          WorkbookFile.write(
            base.put(base.sheets(0).put(ref"E1", qualified)),
            edited,
            WriterConfig.default
          )
        )
        assertEquals(read(edited).sheets(0)(ref"E1").value, qualified)
        val parts = zipParts(dst)
        assert(new String(parts("xl/externalLinks/externalLink1.xml"), UTF_8).contains("<v>5"))
        assert(
          new String(parts("xl/externalLinks/_rels/externalLink1.xml.rels"), UTF_8)
            .contains(missing)
        )
      } *> ExcelIO.instance[IO].readStreamByIndex(edited, 1).compile.toVector.map { rows =>
        assertEquals(
          rows.flatMap(_.cells.get(4)).collect { case f: CellValue.Formula => f.expression },
          Vector("'[1]Local Facts'!Budget+1")
        )
      }
    }
  }

  test("protected chart tabs retain physical order, active index, scoped names and chart assets") {
    (tmp(".xlsb"), tmp(".xlsx")).tupled.use { (bin, dst) =>
      IO.blocking {
        val src = TestFixtures.copyToTemp("protected-chart-tab.xlsx")
        val original = zipParts(src)
        check(WorkbookFile.write(read(src), bin, WriterConfig.default))
        val b = zipParts(bin)
        assert(b.contains("xl/chartsheets/sheet2.bin"))
        assert(b("xl/charts/chart1.xml").sameElements(original("xl/charts/chart1.xml")))
        check(WorkbookFile.write(read(bin), dst, WriterConfig.default))
        val x = zipParts(dst)
        def xml(n: String) = scala.xml.XML.loadString(new String(x(n), UTF_8))
        assertEquals(
          (xml("xl/workbook.xml") \ "sheets" \ "sheet").map(_ \@ "name").toVector,
          Vector("Inputs", "Chart", "Summary")
        )
        assertEquals(
          (xml("xl/workbook.xml") \ "bookViews" \ "workbookView").head \@ "activeTab",
          "1"
        )
        assertEquals(
          (xml("xl/workbook.xml") \ "definedNames" \ "definedName")
            .find(n => (n \@ "name") == "LastQuarter")
            .map(_ \@ "localSheetId"),
          Some("2")
        )
        assertEquals(
          (xml("xl/workbook.xml") \ "definedNames" \ "definedName")
            .find(n => (n \@ "name") == "ChartScope")
            .map(_ \@ "localSheetId"),
          Some("1")
        )
        assertEquals((xml("xl/workbook.xml") \ "workbookProtection").head \@ "lockStructure", "1")
        assert(
          (xml("xl/worksheets/sheet1.xml") \ "sheetProtection").head.attribute("password").isDefined
        )
        val cs = xml("xl/chartsheets/sheet2.xml")
        assertEquals((cs \ "sheetViews" \ "sheetView").head \@ "zoomScale", "135")
        assertEquals((cs \ "sheetProtection").head \@ "content", "1")
        assert((cs \ "sheetProtection").head.attribute("password").isDefined)
      }
    }
  }

  test("read Beta 2 sheet property fields with their original layout during conversion") {
    tmp(".xlsx").use { out =>
      val source = TestFixtures.copyToTemp("poi-beta2.xlsb")
      WorkbookConversion.convert[IO](source, out, WorkbookConversion.Policy.AllowLoss).map {
        report =>
          check(report)
          assertEquals(read(out).sheets.map(_.name.value), Vector("Sheet1", "Sheet2", "Sheet3"))
      }
    }
  }

  test("omitted-tab references respect quoted names, external books, strings and 3-D spans") {
    val tabs = new ConversionGridTabs.RemovedTabs(
      Vector("Start", "That's Mine", "MacroData", "End"),
      Set("That's Mine", "MacroData")
    )
    List(
      "MacroData!A1",
      "'That''s Mine'!$B$5",
      "SUM(Start:End!A1)",
      "'Start:End'!A:A",
      "macrodata!LocalName"
    ).foreach(f => assert(tabs.referencedBy(f), f))
    List(
      "\"MacroData!A1\"",
      "[3]MacroData!A1",
      "'[Other.xlsb]That''s Mine'!A1",
      "Table1[MacroData!A1]",
      "Start!A1",
      "AMacroData!A1"
    ).foreach(f => assert(!tabs.referencedBy(f), f))
  }

  test("XLM grid contents and dialog VML objects survive a macro-capable round trip") {
    import com.tjclp.xl.addressing.SheetName
    import com.tjclp.xl.cells.{Cell, CellValue}
    import com.tjclp.xl.macros.ref
    import com.tjclp.xl.ooxml.{XlsxWriter, XmlUtil}
    import com.tjclp.xl.ooxml.xlsb.XlsbFontMetrics
    import com.tjclp.xl.sheets.Sheet
    import com.tjclp.xl.workbooks.Workbook
    (tmp(".xlsm"), tmp(".xlsb"), tmp(".xlsm"), tmp(".xlsx")).tupled.use {
      (src, bin, again, plain) =>
        IO.blocking {
          val grid = Sheet(SheetName.unsafe("Inputs"))
            .put(Cell(ref"A1", CellValue.Number(8)))
            .put(Cell(ref"B1", CellValue.Formula("MacroData!B3", Some(CellValue.Number(12)))))
            .put(Cell(ref"C1", CellValue.Formula("MacroData!B3")))
          val xlm = Sheet(SheetName.unsafe("MacroData")).put(Cell(ref"B3", CellValue.Number(12)))
          val dialog = Sheet(SheetName.unsafe("Dialog"))
          val fixture = Workbook(Vector(grid, xlm, dialog))
          check(
            XlsxWriter.write(
              fixture.copy(metadata =
                fixture.metadata.copy(
                  definedNames =
                    Vector(com.tjclp.xl.workbooks.DefinedName("MacroInput", "MacroData!$B$3"))
                )
              ),
              src
            )
          )
          val old = zipParts(src)
          val macroPath = "xl/macrosheets/custom.xml"; val dialogPath = "xl/dialogsheets/custom.xml"
          val oldRels =
            scala.xml.XML.loadString(new String(old("xl/_rels/workbook.xml.rels"), UTF_8))
          val rs = check(
            com.tjclp.xl.ooxml.Relationships
              .fromXml(oldRels)
              .left
              .map(com.tjclp.xl.error.XLError.InvalidWorkbook.apply)
          )
          val converted = rs.relationships.map { r =>
            r.target match
              case "worksheets/sheet2.xml" =>
                r.copy(`type` = XmlUtil.relTypeMacrosheet, target = "macrosheets/custom.xml")
              case "worksheets/sheet3.xml" =>
                r.copy(`type` = XmlUtil.relTypeDialogsheet, target = "dialogsheets/custom.xml")
              case _ => r
          }
          val root = scala.xml.XML.loadString(new String(old("xl/worksheets/sheet2.xml"), UTF_8))
          val normalMetric = XlsbFontMetrics.Sheet(Some(5), Map(0 -> BigDecimal(8)))
          val macroMetric = XlsbFontMetrics.Sheet(Some(5), Map(2 -> BigDecimal(11)))
          val normal = scala.xml.XML.loadString(new String(old("xl/worksheets/sheet1.xml"), UTF_8))
          val macroSheet =
            ConversionGridTabs.specialXml(XlsbFontMetrics.sheetXml(root, macroMetric), false)
          val d =
            <dialogsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><legacyDrawing r:id="buttonShapes"/></dialogsheet>
          val vml =
            "<xml xmlns:v='urn:schemas-microsoft-com:vml'><v:shape id='Button'/></xml>".getBytes(
              UTF_8
            )
          val parts =
            old.removed("xl/worksheets/sheet2.xml").removed("xl/worksheets/sheet3.xml") ++ Map(
              "xl/worksheets/sheet1.xml" -> ConversionPackage.xmlBytes(
                XlsbFontMetrics.sheetXml(normal, normalMetric)
              ),
              macroPath -> ConversionPackage.xmlBytes(macroSheet),
              dialogPath -> ConversionPackage.xmlBytes(d),
              "xl/drawings/button.vml" -> vml,
              "xl/_rels/workbook.xml.rels" -> ConversionPackage.xmlBytes(
                com.tjclp.xl.ooxml.Relationships(converted).toXml
              ),
              "xl/dialogsheets/_rels/custom.xml.rels" -> s"""<Relationships xmlns="${XmlUtil.nsPackageRels}"><Relationship Id="buttonShapes" Type="${XmlUtil.relTypeVmlDrawing}" Target="../drawings/button.vml"/></Relationships>"""
                .getBytes(UTF_8),
              "[Content_Types].xml" -> new String(old("[Content_Types].xml"), UTF_8)
                .replace("/xl/worksheets/sheet2.xml", "/" + macroPath)
                .replace("/xl/worksheets/sheet3.xml", "/" + dialogPath)
                .replace(
                  "</Types>",
                  """<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/></Types>"""
                )
                .getBytes(UTF_8)
            )
          write(src, parts)
          check(WorkbookFile.write(read(src), bin, WriterConfig.default))
          val b = zipParts(bin)
          assert(b.contains("xl/macrosheets/sheet2.bin"));
          assert(b.contains("xl/dialogsheets/sheet3.bin"))
          assert(b("xl/drawings/button.vml").sameElements(vml))
          assertEquals(
            check(XlsbFontMetrics.fromBinary("macro", b("xl/macrosheets/sheet2.bin"))),
            macroMetric
          )
          assertEquals(
            check(XlsbFontMetrics.fromBinary("sheet", b("xl/worksheets/sheet1.bin"))),
            normalMetric
          )
          assert(check(XlsbFontMetrics.knownBinary("styles.bin", b("xl/styles.bin"))))
          assert(
            WorkbookFile
              .write(read(bin), plain, WriterConfig.default)
              .left
              .exists(_.message.contains("macro sheets require"))
          )
          Files.writeString(plain, "prior")
          assert(
            WorkbookConversion
              .writeSync(read(src), plain, WorkbookConversion.Policy.Strict, WriterConfig.default)
              .isLeft
          )
          assertEquals(Files.readString(plain), "prior")
          val lossy = check(
            WorkbookConversion.writeSync(
              check(XlsxReader.readFromBytes(Files.readAllBytes(src))),
              plain,
              WorkbookConversion.Policy.AllowLoss,
              WriterConfig.default
            )
          )
          assert(
            lossy.losses.exists(l =>
              l.part == "Inputs!B1" && l.feature.contains("omitted macro tab")
            )
          )
          assert(lossy.losses.exists(_.feature.contains("defined name 'MacroInput'")))
          val output = read(plain)
          assertEquals(output.sheets.head(ref"B1").value, CellValue.Number(12))
          assertEquals(
            output.sheets.head(ref"C1").value,
            CellValue.Error(com.tjclp.xl.cells.CellError.Ref)
          )
          assert(
            output.metadata.definedNames.exists(n => n.name == "MacroInput" && n.formula == "#REF!")
          )
          check(WorkbookFile.write(read(bin), again, WriterConfig.default))
          val unpacked = zipParts(again)
          val m = scala.xml.XML.loadString(new String(unpacked("xl/macrosheets/sheet2.xml"), UTF_8))
          assertEquals(m.label, "macrosheet")
          assertEquals(check(XlsbFontMetrics.fromXml("macro", m)), macroMetric)
          assertEquals(
            (m \\ "c").find(n => (n \@ "r") == "B3").map(n => (n \ "v").text),
            Some("12.0")
          )
          val ds =
            scala.xml.XML.loadString(new String(unpacked("xl/dialogsheets/sheet3.xml"), UTF_8))
          assertEquals(ds.label, "dialogsheet"); assert((ds \ "sheetData").isEmpty);
          assert((ds \ "legacyDrawing").nonEmpty)
        }
    }
  }

  test("named cell styles preserve Excel XF ancestry through a binary round trip") {
    (tmp(".xlsb"), tmp(".xlsx")).tupled.use { (bin, dst) =>
      IO.blocking {
        val src = TestFixtures.copyToTemp("named-styles-excel.xlsx")
        check(WorkbookFile.write(read(src), bin, WriterConfig.default))
        check(WorkbookFile.write(read(bin), dst, WriterConfig.default))
        def ancestry(path: Path) = {
          val parts = zipParts(path)
          def xml(n: String) = scala.xml.XML.loadString(new String(parts(n), UTF_8))
          val styles = xml("xl/styles.xml")
          val names = (styles \ "cellStyles" \ "cellStyle").toVector
            .groupMap(n => (n \@ "xfId").toInt)(_ \@ "name")
            .view
            .mapValues(_.toSet)
            .toMap
          val xfs = (styles \ "cellXfs" \ "xf")
            .map(n => n.attribute("xfId").fold(0)(a => a.text.toInt))
            .toVector
          val selection = (xml("xl/worksheets/sheet1.xml") \\ "c").map { c =>
            val idx = c.attribute("s").fold(0)(a => a.text.toInt)
            (c \@ "r") -> names.getOrElse(xfs(idx), Set.empty[String])
          }.toMap
          names.valuesIterator.flatten.toSet -> selection
        }
        assertEquals(ancestry(dst), ancestry(src))
      }
    }
  }

  test("the original Excel 2007 Beta 2 workbook preserves web publishing in both directions") {
    (tmp(".xlsx"), tmp(".xlsb")).tupled.use { (xml, binary) =>
      IO.blocking {
        val source = TestFixtures.copyToTemp("poi-beta2.xlsb")
        def convert(from: Path, to: Path) =
          check(
            WorkbookConversion.writeSync(
              read(from),
              to,
              WorkbookConversion.Policy.Strict,
              WriterConfig.default
            )
          )
        assertEquals(convert(source, xml).losses.size, 0)
        val workbook = check(
          com.tjclp.xl.ooxml.XmlSecurity
            .parseSafe(new String(zipParts(xml)("xl/workbook.xml"), UTF_8), "book")
        )
        val settings = workbook \ "webPublishing"
        assertEquals(settings.map(_ \@ "targetScreenSize").toList, List("800x600"))
        assertEquals(settings.map(_ \@ "codePage").toList, List("1252"))
        assertEquals(convert(xml, binary).losses.size, 0)
        def originalSettings(path: Path) =
          check(
            com.tjclp.xl.ooxml.xlsb.XlsbBookExtensions
              .fromBinary("xl/workbook.bin", zipParts(path)("xl/workbook.bin"))
          ).web
        assertEquals(originalSettings(binary), originalSettings(source))
      }
    }
  }

  test("plain external connections translate as data, including provider-specific query and UID") {
    (tmp(".xlsx"), tmp(".xlsb"), tmp(".xlsx")).tupled.use { (src, bin, dst) =>
      IO.blocking {
        val old = zipParts(TestFixtures.copyToTemp("small-values.xlsx"))
        val uri = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections"
        val c =
          <connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xr16="http://schemas.microsoft.com/office/spreadsheetml/2017/revision16"><connection id="17" name="BI" type="5" refreshedVersion="6" xr16:uid={
            "{00000000-0000-0000-0000-00000000000F}"
          } interval="30"><dbPr connection="DSN=Demo" command="SELECT 7" commandType="2"/><parameters count="1"><parameter name="Period" parameterType="cell" cell="Values!$A$1" refreshOnChange="1"/></parameters></connection></connections>
        val rel = new String(old("xl/_rels/workbook.xml.rels"), UTF_8).replace(
          "</Relationships>",
          s"""<Relationship Id="db" Type="$uri" Target="connections.xml"/></Relationships>"""
        )
        val ct = new String(old("[Content_Types].xml"), UTF_8).replace(
          "</Types>",
          """<Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/></Types>"""
        )
        val rangePart =
          <queryTable xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="Extract" connectionId="17" headers="0" growShrinkType="overwriteClear"/>
        val srp = "xl/worksheets/_rels/sheet1.xml.rels"
        val sheetRel = new String(
          old.getOrElse(
            srp,
            "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'></Relationships>"
              .getBytes(UTF_8)
          ),
          UTF_8
        ).replace(
          "</Relationships>",
          """<Relationship Id="query" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable" Target="../queryTables/extract.xml"/></Relationships>"""
        )
        write(
          src,
          old ++ Map(
            "xl/connections.xml" -> ConversionPackage.xmlBytes(c),
            "xl/_rels/workbook.xml.rels" -> rel.getBytes(UTF_8),
            "xl/queryTables/extract.xml" -> ConversionPackage.xmlBytes(rangePart),
            srp -> sheetRel.getBytes(UTF_8),
            "[Content_Types].xml" -> ct
              .replace(
                "</Types>",
                """<Override PartName="/xl/queryTables/extract.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml"/></Types>"""
              )
              .getBytes(UTF_8)
          )
        )
        check(WorkbookFile.write(read(src), bin, WriterConfig.default));
        assert(zipParts(bin).contains("xl/connections.bin"))
        check(WorkbookFile.write(read(bin), dst, WriterConfig.default))
        val range = scala.xml.XML.loadString(
          new String(zipParts(dst)("xl/queryTables/queryTable1.xml"), UTF_8)
        )
        assertEquals(range \@ "connectionId", "17")
        assertEquals(range \@ "headers", "0")
        assertEquals(range \@ "growShrinkType", "overwriteClear")
        assert(new String(zipParts(dst)(srp), UTF_8).contains("../queryTables/queryTable1.xml"))
        val end = scala.xml.XML.loadString(new String(zipParts(dst)("xl/connections.xml"), UTF_8))
        val conn = (end \ "connection").head
        assertEquals(conn \@ "id", "17"); assertEquals(conn \@ "interval", "30")
        assertEquals((conn \ "dbPr").head \@ "command", "SELECT 7")
        assertEquals((conn \\ "parameter").head \@ "cell", "Values!$A$1")
        assertEquals((conn \\ "parameter").head \@ "refreshOnChange", "1")
        assertEquals(
          conn
            .attribute("http://schemas.microsoft.com/office/spreadsheetml/2017/revision16", "uid")
            .map(_.text),
          Some("{00000000-0000-0000-0000-00000000000F}")
        )
      }
    }
  }

  test(
    "strict conversion retains shared pivot caches, calculated fields and worksheet-view relationships"
  ) {
    import com.tjclp.xl.ooxml.{Relationship, Relationships, XmlUtil}
    (tmp(".xlsx"), tmp(".xlsb"), tmp(".xlsx")).tupled.use { (src, bin, dst) =>
      IO.blocking {
        val wb = zipParts(TestFixtures.copyToTemp("small-values.xlsx"));
        val ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        val defPath = "xl/pivotCache/cache.xml"; val recPath = "xl/pivotCache/data.xml";
        val p1 = "xl/pivotTables/reportA.xml"; val p2 = "xl/pivotTables/reportB.xml"
        val rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
        def x(e: scala.xml.Elem) = ConversionPackage.xmlBytes(e)
        def side(rs: Relationship*) = x(Relationships(rs.toVector).toXml)
        val wbxml = scala.xml.XML.loadString(new String(wb("xl/workbook.xml"), UTF_8))
        val bookRels = scala.xml.XML.loadString(new String(wb("xl/_rels/workbook.xml.rels"), UTF_8))
        val wr = Relationships.fromXml(bookRels).fold(fail(_), identity).relationships
        val srPath = "xl/worksheets/_rels/sheet1.xml.rels";
        val sr = wb
          .get(srPath)
          .toList
          .flatMap(b =>
            Relationships
              .fromXml(scala.xml.XML.loadString(new String(b, UTF_8)))
              .fold(fail(_), identity)
              .relationships
          )
        val cache = <pivotCacheDefinition xmlns={
          ns
        } xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rows" recordCount="2"><cacheSource type="worksheet"><worksheetSource sheet="Data" ref="A1:B3"/></cacheSource><cacheFields count="3"><cacheField name="Region"><sharedItems count="2"><s v="North"/><s v="South"/></sharedItems></cacheField><cacheField name="Revenue"><sharedItems containsNumber="1" containsString="0" containsSemiMixedTypes="0"/></cacheField><cacheField name="Tax" databaseField="0" formula="Revenue*0.25"/></cacheFields></pivotCacheDefinition>
        val rows = <pivotCacheRecords xmlns={
          ns
        } count="2"><r><x v="0"/><n v="12"/></r><r><x v="1"/><n v="20"/></r></pivotCacheRecords>
        def report(n: String) = <pivotTableDefinition xmlns={ns} name={
          n
        } cacheId="777" dataCaption="Values"><location ref="D4:E7" firstHeaderRow="0" firstDataRow="1" firstDataCol="1"/><pivotFields count="3"><pivotField axis="axisRow"><items count="2"><item x="0"/><item x="1"/></items></pivotField><pivotField/><pivotField dataField="1"/></pivotFields><rowFields count="1"><field x="0"/></rowFields><rowItems count="2"><i><x/></i><i><x v="1"/></i></rowItems><dataFields count="1"><dataField fld="2" name="Computed tax"/></dataFields><pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1"/></pivotTableDefinition>
        val mts = Map(
          defPath -> "pivotCacheDefinition",
          recPath -> "pivotCacheRecords",
          p1 -> "pivotTable",
          p2 -> "pivotTable"
        )
        val ov = mts
          .map((p, k) =>
            s"""<Override PartName="/$p" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.$k+xml"/>"""
          )
          .mkString
        val modified = wb ++ Map(
          "[Content_Types].xml" -> new String(wb("[Content_Types].xml"), UTF_8)
            .replace("</Types>", ov + "</Types>")
            .getBytes(UTF_8),
          "xl/workbook.xml" -> x(
            wbxml.copy(child =
              wbxml.child ++ <pivotCaches xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><pivotCache cacheId="777" r:id="cache"/></pivotCaches>
            )
          ),
          "xl/_rels/workbook.xml.rels" -> side(
            (wr :+ Relationship("cache", rel + "pivotCacheDefinition", "pivotCache/cache.xml"))*
          ),
          srPath -> side(
            (sr ++ Vector(
              Relationship("reportA", rel + "pivotTable", "../pivotTables/reportA.xml"),
              Relationship("reportB", rel + "pivotTable", "../pivotTables/reportB.xml")
            ))*
          ),
          "xl/pivotCache/_rels/cache.xml.rels" -> side(
            Relationship("rows", rel + "pivotCacheRecords", "data.xml")
          ),
          defPath -> x(cache),
          recPath -> x(rows),
          p1 -> x(report("North")),
          p2 -> x(report("South")),
          "xl/pivotTables/_rels/reportA.xml.rels" -> side(
            Relationship("cache", rel + "pivotCacheDefinition", "../pivotCache/cache.xml")
          ),
          "xl/pivotTables/_rels/reportB.xml.rels" -> side(
            Relationship("cache", rel + "pivotCacheDefinition", "../pivotCache/cache.xml")
          )
        )
        write(src, modified)
        check(WorkbookFile.write(read(src), bin, WriterConfig.default));
        check(WorkbookFile.write(read(bin), dst, WriterConfig.default))
        val out = zipParts(dst)
        assertEquals(
          out.keys.count(p =>
            p.startsWith("xl/pivotCache/pivotCacheDefinition") && p.endsWith(".xml")
          ),
          1
        )
        def xml(p: String) = scala.xml.XML.loadString(new String(out(p), UTF_8))
        assertEquals(
          (xml("xl/workbook.xml") \\ "pivotCache").map(_ \@ "cacheId").toList,
          List("777")
        )
        assertEquals(
          (xml("xl/pivotCache/pivotCacheDefinition1.xml") \\ "cacheField")(2) \@ "formula",
          "'Revenue'*0.25"
        )
        assertEquals(
          (xml("xl/pivotCache/pivotCacheRecords1.xml") \\ "n").map(_ \@ "v").toList,
          List("12.0", "20.0")
        )
        Vector(1, 2).foreach { i =>
          assertEquals(xml(s"xl/pivotTables/pivotTable$i.xml") \@ "cacheId", "777")
          assertEquals(
            (xml(s"xl/pivotTables/pivotTable$i.xml") \ "location").head \@ "firstDataRow",
            "1"
          )
        }
      }
    }
  }

  test(
    "finite binary rounding is reported for values and formula caches before publishing; overflow never clobbers"
  ) {
    import com.tjclp.xl.addressing.SheetName
    import com.tjclp.xl.cells.{Cell, CellValue}
    import com.tjclp.xl.macros.ref
    import com.tjclp.xl.ooxml.XlsxWriter
    import com.tjclp.xl.sheets.Sheet
    import com.tjclp.xl.workbooks.Workbook
    (tmp(".xlsx"), tmp(".xlsb")).tupled.use { (src, dst) =>
      IO.blocking {
        val value = CellValue.Number(BigDecimal("70.523399999999995"))
        val sh = Sheet(SheetName.unsafe("Amounts"))
          .put(Cell(ref"A1", value))
          .put(Cell(ref"B1", CellValue.Formula("A1", Some(value))))
        check(XlsxWriter.write(Workbook(sh), src))
        Files.writeString(dst, "prior")
        val strict = WorkbookFile.write(read(src), dst, WriterConfig.default)
        assert(strict.left.exists(_.message.contains("absolute error")))
        assertEquals(Files.readString(dst), "prior")
        val report = check(
          WorkbookConversion.writeSync(
            read(src),
            dst,
            WorkbookConversion.Policy.AllowLoss,
            WriterConfig.default
          )
        )
        assertEquals(report.losses.map(_.part).toSet, Set("Amounts!A1", "Amounts!B1"))
        assert(report.losses.forall(_.feature.contains("half an ULP")))
        val result = read(dst).sheets(0)
        val expected = CellValue.Number(BigDecimal.decimal(70.523399999999995d))
        assertEquals(result(ref"A1").value, expected)
        assertEquals(
          result(ref"B1").value.asInstanceOf[CellValue.Formula].cachedValue,
          Some(expected)
        )
        val before = Files.readAllBytes(dst);
        check(
          XlsxWriter.write(
            Workbook(sh.put(Cell(ref"A1", CellValue.Number(BigDecimal("1e309"))))),
            src
          )
        )
        assert(
          WorkbookConversion
            .writeSync(read(src), dst, WorkbookConversion.Policy.AllowLoss, WriterConfig.default)
            .isLeft
        )
        assert(Files.readAllBytes(dst).sameElements(before))
      }
    }
  }

  test(
    "LibreOffice tdf151505 keeps A1:B5 and the selected list values through both strict conversions and an edited source save"
  ) {
    import com.tjclp.xl.addressing.{ARef, CellRange}
    import com.tjclp.xl.ooxml.xlsb.Biff12
    import com.tjclp.xl.sheets.*
    (tmp(".xlsx"), tmp(".xlsb"), tmp(".xlsb")).tupled.use { (xml, bin, edited) =>
      IO.blocking {
        val src = TestFixtures.copyToTemp("xlsb-interoperability/tdf151505.xlsb")
        val orig = read(src)
        val region = CellRange(ARef.from0(0, 0), ARef.from0(1, 4))
        val chosen = Vector("1", "3", "4")
        def state(vals: Vector[String]) =
          AutoFilterState.Filtered(region, Vector(FilterColumn(0, FilterCriteria.Values(vals))))
        assertEquals(orig.sheets(0).autoFilter, Some(state(chosen)))
        check(WorkbookFile.write(orig, xml, WriterConfig.default))
        def parsed(file: Path) =
          scala.xml.XML.loadString(new String(zipParts(file)("xl/worksheets/sheet1.xml"), UTF_8))
        val names = scala.xml.XML.loadString(
          new String(zipParts(xml)("xl/workbook.xml"), UTF_8)
        ) \\ "definedName"
        assert(
          names.exists(n =>
            (n \@ "name") == "_xlnm._FilterDatabase" && (n \@ "hidden") == "1" && n.text == "Sheet1!$A$1:$B$5"
          )
        )
        assert((parsed(xml) \\ "row").exists(n => (n \@ "r") == "3" && (n \@ "hidden") == "1"))
        val f = (parsed(xml) \\ "autoFilter").head; assertEquals(f \@ "ref", "A1:B5");
        assertEquals((f \ "filterColumn").head \@ "colId", "0")
        assertEquals((f \\ "filter").map(_ \@ "val").toVector, chosen)
        check(WorkbookFile.write(read(xml), bin, WriterConfig.default))
        def wire(file: Path) =
          val b = zipParts(file)("xl/worksheets/sheet1.bin")
          val all = check(
            Biff12.foldFrames("sheet", b, Vector.empty[Biff12.Record])((a, r) => Right(a :+ r))
          )
          val frames = all.dropWhile(_.kind != 161).takeWhile(_.kind != 162)
          frames.map(r => r.kind -> r.payloadBytes.toVector)
        assertEquals(wire(bin), wire(src))
        check(
          WorkbookFile.write(
            orig.put(orig.sheets(0).copy(autoFilter = Some(state(Vector("3"))))),
            edited,
            WriterConfig.default
          )
        )
        assertEquals(read(edited).sheets(0).autoFilter, Some(state(Vector("3"))))
        val old = zipParts(src); val after = zipParts(edited)
        assert(old("xl/workbook.bin").sameElements(after("xl/workbook.bin")))
        assertEquals(wire(edited).map(_._1), Vector(161, 163, 165, 167, 166, 164))
      }
    }
  }

  test(
    "unmodeled XML filter column is reported; explicit loss keeps independent standard predicates"
  ) {
    val parts = zipParts(TestFixtures.copyToTemp("small-values.xlsx"))
    (tmp(".xlsx"), tmp(".xlsb")).tupled.use { (src, dst) =>
      IO.blocking {
        val p = "xl/worksheets/sheet1.xml"; val raw = new String(parts(p), UTF_8)
        val filter =
          """<autoFilter ref="A1:B3"><filterColumn colId="0"><filters calendarType="none"><filter val="On"/></filters></filterColumn><filterColumn colId="1"><extLst><ext uri="opaque"><x:future xmlns:x="urn:example">payload</x:future></ext></extLst></filterColumn></autoFilter>"""
        write(
          src,
          parts.updated(p, raw.replace("</sheetData>", "</sheetData>" + filter).getBytes(UTF_8))
        )
        Files.writeString(dst, "keep")
        val source = read(src)
        assert(
          WorkbookFile
            .write(source, dst, WriterConfig.default)
            .left
            .exists(_.message.contains("autoFilter column 1"))
        )
        assertEquals(Files.readString(dst), "keep")
        val report = check(
          WorkbookConversion.writeSync(
            source,
            dst,
            WorkbookConversion.Policy.AllowLoss,
            WriterConfig.default
          )
        )
        assert(report.losses.exists(_.feature.contains("autoFilter column 1")))
        val target = read(dst).sheets(0).autoFilter.collect {
          case com.tjclp.xl.sheets.AutoFilterState.Filtered(_, cols) => cols
        }
        assertEquals(target.map(_.map(_.colId)), Some(Vector(0)))
      }
    }
  }

  test("strict conversion preserves Excel 2010 filter choices and their fallback expression") {
    import com.tjclp.xl.sheets.*
    val long = "0123456789" * 30
    val old = zipParts(TestFixtures.copyToTemp("small-values.xlsx"))
    val p = "xl/worksheets/sheet1.xml"
    val pattern =
      s"""<autoFilter ref="A1:B3"><filterColumn colId="0"><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x14"><filters><x14:filter val="$long"/></filters></mc:Choice><mc:Fallback><customFilters><customFilter operator="notEqual" val="legacy"/></customFilters></mc:Fallback></mc:AlternateContent></filterColumn></autoFilter>"""
    (tmp(".xlsx"), tmp(".xlsb"), tmp(".xlsx")).tupled.use { (src, bin, dst) =>
      IO.blocking {
        write(
          src,
          old.updated(
            p,
            new String(old(p), UTF_8)
              .replace("</sheetData>", "</sheetData>" + pattern)
              .getBytes(UTF_8)
          )
        )
        check(WorkbookFile.write(read(src), bin, WriterConfig.default))
        check(WorkbookFile.write(read(bin), dst, WriterConfig.default))
        val returned = scala.xml.XML.loadString(new String(zipParts(dst)(p), UTF_8))
        val choice = (returned \\ "Choice").head; val fallback = (returned \\ "Fallback").head
        assertEquals((choice \\ "filter").head \@ "val", long)
        assertEquals(
          (choice \\ "filter").head.namespace,
          "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
        )
        assertEquals((fallback \\ "customFilter").head \@ "val", "legacy")
        assertEquals((fallback \\ "customFilter").head \@ "operator", "notEqual")
      }
    }
  }

  test(
    "Microsoft Open XML SDK OLAP workbook retains all six cube hierarchies, dictionaries and pivot views offline"
  ) {
    (tmp(".xlsb"), tmp(".xlsx")).tupled.use { (bin, dst) =>
      IO.blocking {
        val src = TestFixtures.copyToTemp("openxml-sdk/OlapPivotC3.xlsx")
        val report = check(
          WorkbookConversion.writeSync(
            read(src),
            bin,
            WorkbookConversion.Policy.AllowLoss,
            WriterConfig.default
          )
        )
        assert(
          !report.losses.exists(l =>
            l.part.startsWith("xl/pivot") || l.part.startsWith("xl/connections")
          ),
          report.losses.take(5)
        )
        check(WorkbookFile.write(read(bin), dst, WriterConfig.default))
        def snapshot(path: Path) = {
          val parts = zipParts(path)
          def xml(name: String) = scala.xml.XML.loadString(new String(parts(name), UTF_8))
          val rels = (xml("xl/_rels/workbook.xml.rels") \\ "Relationship")
            .map(n => (n \@ "Id") -> (n \@ "Target"))
            .toMap
          val caches = (xml("xl/workbook.xml") \\ "pivotCache").map { c =>
            val rid = c
              .attribute(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
                "id"
              )
              .fold("")(_.text)
            val target = rels(rid);
            val tree = xml(if target.startsWith("/") then target.drop(1) else "xl/" + target)
            val dims = (tree \\ "dimension")
              .map(n => Vector("name", "uniqueName", "caption").map(k => n \@ k))
              .toVector
            val h = (tree \\ "cacheHierarchy")
              .map(n =>
                (
                  n \@ "uniqueName",
                  n \@ "caption",
                  n \@ "dimensionUniqueName",
                  (n \ "fieldsUsage" \ "fieldUsage").map(_ \@ "x").toVector
                )
              )
              .toVector
            val members = (tree \\ "s")
              .filter(_.attribute("c").nonEmpty)
              .map(n => (n \@ "v", n \@ "c"))
              .toVector
            (c \@ "cacheId") -> (dims, h, members)
          }.toMap
          val views = parts.keysIterator
            .filter(n => n.startsWith("xl/pivotTables/pivotTable") && n.endsWith(".xml"))
            .map { n =>
              val t = xml(n);
              (t \@ "name", t \@ "cacheId") -> (
                (t \ "pivotHierarchies" \ "pivotHierarchy").size,
                (t \\ "rowHierarchyUsage").map(_ \@ "hierarchyUsage").toVector,
                (t \\ "colHierarchyUsage").map(_ \@ "hierarchyUsage").toVector
              )
            }
            .toMap
          caches -> views
        }
        val original = snapshot(src); val returned = snapshot(dst)
        assertEquals(returned, original); assertEquals(returned._1.size, 6);
        assertEquals(returned._2.size, 6)
        assert(
          returned._1.values.forall((dims, h, m) => dims.size == 10 && h.size == 12 && m.size == 79)
        )
      }
    }
  }

  test(
    "a pivot-only differential format retains a sparse background color and its label selector"
  ) {
    (tmp(".xlsb"), tmp(".xlsx")).tupled.use { (bin, dst) =>
      IO.blocking {
        val src =
          TestFixtures.copyToTemp(
            "xlsb-interoperability/PivotTableCellFormatsTest_12_WholeLabelColumnSelected.xlsx"
          )
        val r = check(
          WorkbookConversion.writeSync(
            read(src),
            bin,
            WorkbookConversion.Policy.AllowLoss,
            WriterConfig.default
          )
        )
        assert(r.losses.forall(l => !l.part.startsWith("xl/pivot") && !l.part.contains("styles")))
        check(WorkbookFile.write(read(bin), dst, WriterConfig.default))
        val out = zipParts(dst)
        def xml(n: String) = scala.xml.XML.loadString(new String(out(n), UTF_8))
        val styles = (xml("xl/styles.xml") \ "dxfs" \ "dxf").toVector
        val formats = xml("xl/pivotTables/pivotTable1.xml") \ "formats" \ "format"
        assertEquals(formats.size, 1)
        val format = formats.head
        val d = styles((format \@ "dxfId").toInt)
        assertEquals((d \\ "bgColor").head \@ "rgb", "FFFF0000"); assert((d \\ "fgColor").isEmpty)
        assertEquals((format \ "pivotArea").head \@ "labelOnly", "1")

      }
    }
  }

  test(
    "interactive slicer selection, parent registrations, pivot binding and drawing remain connected in both formats"
  ) {
    import com.tjclp.xl.ooxml.xlsb.{XlsbSlicerRefs, XlsbSlicers}
    (tmp(".xlsb"), tmp(".xlsx")).tupled.use { (bin, xml) =>
      IO.blocking {
        val src = TestFixtures.copyToTemp("slicer-interop/Revenue.xlsx")
        check(WorkbookFile.write(read(src), bin, WriterConfig.default))
        check(WorkbookFile.write(read(bin), xml, WriterConfig.default))
        val in = zipParts(src); val out = zipParts(xml); val raw = zipParts(bin)
        val cache = "xl/slicerCaches/slicerCache1"; val view = "xl/slicers/slicer1"
        def parse(data: Array[Byte]) = scala.xml.XML.loadString(new String(data, UTF_8))
        val expected = check(XlsbSlicers.cacheFromXml(cache, parse(in(cache + ".xml"))))
        assertEquals(check(XlsbSlicers.cacheFromBinary(cache, raw(cache + ".bin"))), expected)
        assertEquals(check(XlsbSlicers.cacheFromXml(cache, parse(out(cache + ".xml")))), expected)
        assertEquals(
          check(XlsbSlicers.viewsFromXml(view, parse(out(view + ".xml")))),
          check(XlsbSlicers.viewsFromXml(view, parse(in(view + ".xml"))))
        )
        assert(raw("xl/drawings/drawing1.xml").sameElements(in("xl/drawings/drawing1.xml")))
        assert(out("xl/drawings/drawing1.xml").sameElements(in("xl/drawings/drawing1.xml")))
        for (owner, book) <- Vector("xl/workbook" -> true, "xl/worksheets/sheet1" -> false) do
          val ids = check(XlsbSlicerRefs.fromBinary(owner, raw(owner + ".bin"), book))
          val rels = parse(raw(ConversionPackage.relsPath(owner + ".bin"))) \ "Relationship"
          assertEquals(ids.size, 1)
          assert(
            rels.exists(e =>
              (e \@ "Id") == ids.head && (e \@ "Type") == (if book then XlsbSlicerRefs.cacheRel
                                                           else XlsbSlicerRefs.viewRel)
            )
          )
          assertEquals(
            check(XlsbSlicerRefs.fromXml(owner, parse(out(owner + ".xml")), book)).size,
            1
          )
        val style = parse(out("xl/styles.xml"));
        assertEquals((style \\ "slicerStyles").head \@ "defaultSlicerStyle", "SlicerStyleLight1")
      }
    }
  }

  test(
    "slicer pivot bindings follow the source's physical sheet ID when conversion renumbers tabs"
  ) {
    import com.tjclp.xl.ooxml.xlsb.XlsbSlicers
    (tmp(".xlsx"), tmp(".xlsb")).tupled.use { (src, dst) =>
      IO.blocking {
        val original = zipParts(TestFixtures.copyToTemp("slicer-interop/Revenue.xlsx"))
        val cache = "xl/slicerCaches/slicerCache1.xml"
        def renamed(p: String, a: String, b: String) =
          new String(original(p), UTF_8).replace(a, b).getBytes(UTF_8)
        write(
          src,
          original
            .updated(
              "xl/workbook.xml",
              renamed("xl/workbook.xml", "sheetId=\"1\"", "sheetId=\"37\"")
            )
            .updated(cache, renamed(cache, "tabId=\"1\"", "tabId=\"37\""))
        )
        check(WorkbookFile.write(read(src), dst, WriterConfig.default))
        val p = "xl/slicerCaches/slicerCache1.bin";
        val model = check(XlsbSlicers.cacheFromBinary(p, zipParts(dst)(p))) match
          case c: XlsbSlicers.Cache => c
          case _ => fail("expected pivot slicer cache")
        assertEquals(model.pivots, Vector(XlsbSlicers.Pivot(1, "RegionalSales")))
      }
    }
  }

  test(
    "missing slicer pivot cache refuses strict publication and removes its controls and drawing anchor under explicit loss"
  ) {
    (tmp(".xlsx"), tmp(".xlsb")).tupled.use { (src, dst) =>
      IO.blocking {
        val original = zipParts(TestFixtures.copyToTemp("slicer-interop/Revenue.xlsx"))
        val p = "xl/slicerCaches/slicerCache1.xml"
        write(
          src,
          original.updated(
            p,
            new String(original(p), UTF_8)
              .replace("pivotCacheId=\"1025\"", "pivotCacheId=\"9999\"")
              .getBytes(UTF_8)
          )
        )
        Files.writeString(dst, "keep")
        val wb = read(src)
        assert(
          WorkbookFile
            .write(wb, dst, WriterConfig.default)
            .left
            .exists(_.message.contains("missing pivot field, cache or item"))
        )
        assertEquals(Files.readString(dst), "keep")
        val report = check(
          WorkbookConversion.writeSync(
            wb,
            dst,
            WorkbookConversion.Policy.AllowLoss,
            WriterConfig.default
          )
        )
        assert(
          report.losses.exists(l =>
            l.part == p && l.feature.contains("missing pivot field, cache or item")
          )
        )
        val parts = zipParts(dst);
        assert(
          !parts.keysIterator.exists(n =>
            n.startsWith("xl/slicers/") || n.startsWith("xl/slicerCaches/")
          )
        )
        assert(!new String(parts("xl/drawings/drawing1.xml"), UTF_8).contains("RegionSelector"))
        assert(parts.contains("xl/pivotTables/pivotTable1.bin"))
      }
    }
  }

  test("strict conversion keeps a sparkline and a slicer declared together on the same worksheet") {
    import com.tjclp.xl.charts.{Sparkline, SparklineGroup}
    import com.tjclp.xl.macros.ref
    import com.tjclp.xl.ooxml.xlsb.XlsbSlicerRefs
    (tmp(".xlsb"), tmp(".xlsx")).tupled.use { (bin, xml) =>
      IO.blocking {
        val original = read(TestFixtures.copyToTemp("slicer-interop/Revenue.xlsx"))
        val line = SparklineGroup(Vector(Sparkline(ref"M8", Some("Revenue!B2:B7"))))
        val combined = original.put(check(original.sheets(0).withSparklineGroups(Vector(line))))
        check(WorkbookFile.write(combined, bin, WriterConfig.default)); val native = read(bin)
        assertEquals(
          native.sheets(0).sparklineGroups.map(_.sparklines.map(_.location.toA1)),
          Vector(Vector("M8"))
        )
        check(WorkbookFile.write(native, xml, WriterConfig.default))
        val parts = zipParts(xml);
        val sheet = scala.xml.XML.loadString(new String(parts("xl/worksheets/sheet1.xml"), UTF_8))
        assert((sheet \\ "sparkline").nonEmpty)
        assertEquals(check(XlsbSlicerRefs.fromXml("sheet", sheet, false)).size, 1)
      }
    }
  }

  test("a clipboard workbook keeps its embedded range and both row measurements") {
    import com.tjclp.xl.ooxml.xlsb.{XlsbBookExtensions, XlsbFontMetrics}
    (tmp(".xlsx"), tmp(".xlsb")).tupled.use { (xml, binary) =>
      IO.blocking {
        val src = TestFixtures.copyToTemp("xlsb-interoperability/ClipboardBiff12.xlsb")
        val book = "xl/workbook.bin"
        val sheet = "xl/worksheets/sheet1.bin"
        val input = zipParts(src)
        val original = check(XlsbFontMetrics.fromBinary(sheet, input(sheet)))
        assertEquals(original.default, None)
        assertEquals(original.rows, Map(10 -> BigDecimal(6), 11 -> BigDecimal(6)))
        check(WorkbookFile.write(read(src), xml, WriterConfig.default))
        val output = zipParts(xml)
        val root = check(
          com.tjclp.xl.ooxml.XmlSecurity
            .parseSafe(new String(output("xl/workbook.xml"), UTF_8), "book")
        )
        assertEquals((root \ "oleSize").map(_ \@ "ref").toVector, Vector("G11:H12"))
        Files.writeString(binary, "existing")
        assert(WorkbookFile.write(read(xml), binary, WriterConfig.default).isLeft)
        assertEquals(Files.readString(binary), "existing")
        val report = check(
          WorkbookConversion.writeSync(
            read(xml),
            binary,
            WorkbookConversion.Policy.AllowLoss,
            WriterConfig.default
          )
        )
        assertEquals(
          report.losses.map(_.feature),
          Vector("missing sheet-format descent set to the measured row value of 6 pixels")
        )
        val restored = zipParts(binary)
        assertEquals(
          check(XlsbFontMetrics.fromBinary(sheet, restored(sheet))),
          original.copy(default = Some(BigDecimal(6)))
        )
        assertEquals(
          check(XlsbBookExtensions.fromBinary(book, restored(book))).embeddedRange,
          check(XlsbBookExtensions.fromBinary(book, input(book))).embeddedRange
        )
      }
    }
  }

  test(
    "the package thumbnail retains its registered content type, relationship and exact image in both formats"
  ) {
    (tmp(".xlsx"), tmp(".xlsb"), tmp(".xlsx")).tupled.use { (source, binary, xml) =>
      IO.blocking {
        val initial = com.tjclp.xl.workbooks.Workbook(com.tjclp.xl.sheets.Sheet("Preview"))
        check(com.tjclp.xl.ooxml.XlsxWriter.write(initial, source))
        val raw = zipParts(source)
        val rel = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail"
        val thumb = "docProps/preview.png"
        val image = java.util.Base64.getDecoder.decode(
          "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jG4UAAAAASUVORK5CYII="
        )
        def insert(part: String, closing: String, node: String) = new String(raw(part), UTF_8)
          .replace(closing, node + closing)
          .getBytes(UTF_8)
        val rels = insert(
          "_rels/.rels",
          "</Relationships>",
          s"""<Relationship Id="thumb" Type="$rel" Target="$thumb"/>"""
        )
        val types = insert(
          "[Content_Types].xml",
          "</Types>",
          s"""<Override PartName="/$thumb" ContentType="image/png"/>"""
        )
        write(
          source,
          raw ++ Map(thumb -> image, "_rels/.rels" -> rels, "[Content_Types].xml" -> types)
        )
        check(WorkbookFile.write(read(source), binary, WriterConfig.default))
        check(WorkbookFile.write(read(binary), xml, WriterConfig.default))
        for result <- List(binary, xml) do
          val entries = zipParts(result)
          assertEquals(entries(thumb).toVector, image.toVector)
          val root = check(
            com.tjclp.xl.ooxml.XmlSecurity
              .parseSafe(new String(entries("_rels/.rels"), UTF_8), "_rels/.rels")
          )
          assertEquals(
            (root \ "Relationship").filter(_ \@ "Type" == rel).map(_ \@ "Target").toVector,
            Vector(thumb)
          )
          assert(new String(entries("[Content_Types].xml"), UTF_8).contains("image/png"))
      }
    }
  }

  test(
    "table slicer rebinds a nonsequential source ListObject and retains its filter and drawing"
  ) {
    import com.tjclp.xl.ooxml.xlsb.{XlsbListSlicerSource, XlsbSlicers}
    (tmp(".xlsx"), tmp(".xlsb"), tmp(".xlsx")).tupled.use { (src, bin, back) =>
      IO.blocking {
        val orig = zipParts(TestFixtures.copyToTemp("slicer-interop/Sales.xlsx"))
        val table = "xl/tables/table1"; val cache = "xl/slicerCaches/slicerCache1"
        def fixed(p: String, a: String, b: String) =
          new String(orig(p), UTF_8).replace(a, b).getBytes(UTF_8)
        write(
          src,
          orig
            .updated(
              table + ".xml",
              fixed(
                table + ".xml",
                " id=\"1\" name=\"ActualSales\"",
                " id=\"47\" name=\"ActualSales\""
              )
            )
            .updated(cache + ".xml", fixed(cache + ".xml", "tableId=\"1\"", "tableId=\"47\""))
        )
        val f = check(XlsbListSlicerSource.filter(table, orig(table + ".xml"), false))
        assert(f.isDefined)
        check(WorkbookFile.write(read(src), bin, WriterConfig.default))
        check(WorkbookFile.write(read(bin), back, WriterConfig.default))
        val raw = zipParts(bin); val out = zipParts(back)
        val c = check(XlsbSlicers.cacheFromBinary(cache, raw(cache + ".bin"))) match
          case c: XlsbSlicers.ListCache => c
          case _ => fail("expected table slicer")
        assertEquals(
          (c.name, c.field, c.tableId, c.columnId),
          ("Slicer_Country", "Country", 1L, 1L)
        )
        assertEquals(check(XlsbListSlicerSource.filter(table, raw(table + ".bin"), true)), f)
        assertEquals(check(XlsbListSlicerSource.filter(table, out(table + ".xml"), false)), f)
        assert(raw("xl/drawings/drawing1.xml").sameElements(orig("xl/drawings/drawing1.xml")))
        assert(out("xl/drawings/drawing1.xml").sameElements(orig("xl/drawings/drawing1.xml")))
        val independent = zipParts(TestFixtures.copyToTemp("slicer-interop/Sales.xlsb"))
        assertEquals(check(XlsbSlicers.cacheFromBinary(cache, independent(cache + ".bin"))), c)
        assert(raw(cache + ".bin").sameElements(independent(cache + ".bin")))
      }
    }
  }

  test("unresolved table slicer field fails atomically and is reported on lossy export") {
    (tmp(".xlsx"), tmp(".xlsb")).tupled.use { (source, dest) =>
      IO.blocking {
        val original = zipParts(TestFixtures.copyToTemp("slicer-interop/Sales.xlsx"))
        val cache = "xl/slicerCaches/slicerCache1.xml"
        write(
          source,
          original.updated(
            cache,
            new String(original(cache), UTF_8)
              .replace(" column=\"1\"", " column=\"7\"")
              .getBytes(UTF_8)
          )
        )
        Files.writeString(dest, "existing")
        val w = read(source)
        assert(
          WorkbookFile
            .write(w, dest, WriterConfig.default)
            .left
            .exists(_.message.contains("unknown table slicer column ID"))
        )
        assertEquals(Files.readString(dest), "existing")
        val report = check(
          WorkbookConversion.writeSync(
            w,
            dest,
            WorkbookConversion.Policy.AllowLoss,
            WriterConfig.default
          )
        )
        assert(report.losses.exists(_.part == cache))
        assert(!zipParts(dest).contains("xl/slicerCaches/slicerCache1.bin"))
      }
    }
  }

  test(
    "independent BIFF12 ListObject and table slicer retain the actual column predicate on export"
  ) {
    import com.tjclp.xl.ooxml.xlsb.XlsbListSlicerSource
    (tmp(".xlsx"), tmp(".xlsb")).tupled.use { (out, back) =>
      IO.blocking {
        val source = TestFixtures.copyToTemp("slicer-interop/Sales.xlsb")
        val target = check(
          WorkbookConversion.writeSync(
            read(source),
            out,
            WorkbookConversion.Policy.AllowLoss,
            WriterConfig.default
          )
        )
        assert(
          target.losses.forall(x => x.part == "xl/styles.bin" && x.feature.contains("65535")),
          target.losses.toString
        )
        check(WorkbookFile.write(read(out), back, WriterConfig.default))
        val p = "xl/tables/table1"
        val original = check(XlsbListSlicerSource.filter(p, zipParts(source)(p + ".bin"), true))
        assertEquals(
          check(XlsbListSlicerSource.filter(p, zipParts(out)(p + ".xml"), false)),
          original
        )
        assertEquals(
          check(XlsbListSlicerSource.filter(p, zipParts(back)(p + ".bin"), true)),
          original
        )
        assert(
          zipParts(back)("xl/slicerCaches/slicerCache1.bin").sameElements(
            zipParts(source)("xl/slicerCaches/slicerCache1.bin")
          )
        )
      }
    }
  }

  test("Excel 2013 table slicer references round-trip at their source version") {
    import com.tjclp.xl.ooxml.xlsb.XlsbSlicerRefs
    (tmp(".xlsx"), tmp(".xlsb"), tmp(".xlsx")).tupled.use { (src, bin, back) =>
      IO.blocking {
        val source = zipParts(TestFixtures.copyToTemp("slicer-interop/Sales.xlsx"))
        def change(part: String, book: Boolean) =
          val old = new String(source(part), UTF_8)
          (if book then
             old
               .replace(
                 "{BBE1A952-AA13-448e-AADC-164F8A28A991}",
                 "{46BE6895-7355-4A93-B00E-2C351335B9C9}"
               )
               .replace(
                 "<x14:slicerCaches>",
                 "<x15:slicerCaches xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\">"
               )
               .replace("</x14:slicerCaches>", "</x15:slicerCaches>")
           else
             old.replace(
               "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}",
               "{3A4CF648-6AED-40F4-86FF-DC5316D8AED3}"
             )
          ).getBytes(UTF_8)
        val book = "xl/workbook"; val sheet = "xl/worksheets/sheet1"
        write(
          src,
          source
            .updated(book + ".xml", change(book + ".xml", true))
            .updated(sheet + ".xml", change(sheet + ".xml", false))
        )
        check(WorkbookFile.write(read(src), bin, WriterConfig.default))
        check(WorkbookFile.write(read(bin), back, WriterConfig.default))
        val b = zipParts(bin); val x = zipParts(back)
        for (p, w) <- Vector(book -> true, sheet -> false) do
          assertEquals(
            check(XlsbSlicerRefs.refsBinary(p, b(p + ".bin"), w)).map(_.table),
            Vector(true)
          )
          assertEquals(
            check(
              XlsbSlicerRefs.refsXml(
                p,
                scala.xml.XML.loadString(new String(x(p + ".xml"), UTF_8)),
                w
              )
            ).map(_.table),
            Vector(true)
          )
        assert(b("xl/drawings/drawing1.xml").sameElements(source("xl/drawings/drawing1.xml")))
      }
    }
  }

  test("drawing shape links to cells within the same workbook keep their target fragments") {
    (tmp(".xlsx"), tmp(".xlsb"), tmp(".xlsx")).tupled.use { (src, bin, back) =>
      IO.blocking {
        val original = zipParts(TestFixtures.copyToTemp("chart-bar.xlsx"))
        val drawing = "xl/drawings/drawing1.xml"
        val rels = ConversionPackage.relsPath(drawing)
        val bookmark = "#'Cash Dashboard'!A1"
        val originalRels = new String(original(rels), UTF_8)
        val hyperlink =
          "<Relationship Id=\"go\" Type=\"" + com.tjclp.xl.ooxml.XmlUtil.relTypeHyperlink + "\" Target=\"" + bookmark + "\"/>"
        val updated =
          originalRels.replace("</Relationships>", hyperlink + "</Relationships>").getBytes(UTF_8)
        // Add a real click target to the chart's drawing properties; anchor XML is a portable asset.
        val drawable = scala.xml.XML.loadString(new String(original(drawing), UTF_8))
        def bind(n: scala.xml.Node): scala.xml.Node = n match
          case e: scala.xml.Elem if e.label == "cNvPr" =>
            e.copy(child =
              e.child :+ <a:hlinkClick xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="go"/>
            )
          case e: scala.xml.Elem => e.copy(child = e.child.map(bind))
          case other => other
        val raw = bind(drawable).toString.getBytes(UTF_8)
        val chart = "xl/charts/chart1.xml"
        val book = "xl/workbook.xml"
        val wb = new String(original(book), UTF_8)
          .replace("name=\"ChartData\"", "name=\"Cash Dashboard\"")
          .getBytes(UTF_8)
        val chartXml = new String(original(chart), UTF_8)
          .replace("'ChartData'!", "'Cash Dashboard'!")
          .getBytes(UTF_8)
        write(
          src,
          original
            .updated(rels, updated)
            .updated(drawing, raw)
            .updated(book, wb)
            .updated(chart, chartXml)
        )
        check(WorkbookFile.write(read(src), bin, WriterConfig.default))
        check(WorkbookFile.write(read(bin), back, WriterConfig.default))
        Vector(bin, back).foreach { file =>
          val parts = zipParts(file)
          assert(parts(rels).sameElements(updated))
          assert(parts(drawing).sameElements(raw))
        }
        // The same text still cannot serve as the internal target of a chart part.
        val bad = originalRels.replace("/xl/charts/chart1.xml", bookmark).getBytes(UTF_8)
        write(src, original.updated(rels, bad)); Files.writeString(bin, "existing")
        assert(WorkbookFile.write(read(src), bin, WriterConfig.default).isLeft)
        assertEquals(Files.readString(bin), "existing")
      }
    }
  }

  test(
    "strict conversion preserves root task panes, their dependency relationships, and classification labels"
  ) {
    (tmp(".xlsx"), tmp(".xlsb"), tmp(".xlsx")).tupled.use { (src, bin, dest) =>
      IO.blocking {
        val base = zipParts(TestFixtures.copyToTemp("small-values.xlsx"))
        val rel = "http://schemas.microsoft.com/office/"
        val extra = Map(
          "xl/webextensions/taskpanes.xml" -> "<taskpanes/>",
          "xl/webextensions/webextension1.xml" -> "<webextension/>",
          "xl/webextensions/_rels/taskpanes.xml.rels" ->
            s"""<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="extension1" Type="${rel}2011/relationships/webextension" Target="webextension1.xml"/></Relationships>""",
          "docMetadata/LabelInfo.xml" -> "<labelList/>"
        )
        val root = new String(base("_rels/.rels"), UTF_8).replace(
          "</Relationships>",
          s"""<Relationship Id="panes" Type="${rel}2011/relationships/webextensiontaskpanes" Target="xl/webextensions/taskpanes.xml"/><Relationship Id="labels" Type="${rel}2020/02/relationships/classificationlabels" Target="docMetadata/LabelInfo.xml"/></Relationships>"""
        )
        write(
          src,
          base ++ extra.map((k, v) => k -> v.getBytes(UTF_8)) + ("_rels/.rels" -> root.getBytes(
            UTF_8
          ))
        )
        check(WorkbookFile.write(read(src), bin, WriterConfig.default))
        check(WorkbookFile.write(read(bin), dest, WriterConfig.default))
        for output <- Vector(bin, dest) do
          val parts = zipParts(output)
          extra.foreach((k, v) => assertEquals(new String(parts(k), UTF_8), v))
          val root = scala.xml.XML.loadString(new String(parts("_rels/.rels"), UTF_8))
          val targets = (root \ "Relationship").map(_ \@ "Target")
          assert(
            targets.contains("xl/webextensions/taskpanes.xml") && targets.contains(
              "docMetadata/LabelInfo.xml"
            )
          )
      }
    }
  }

  test("strict conversion carries row and column page breaks across both workbook formats") {
    (tmp(".xlsx"), tmp(".xlsb"), tmp(".xlsx")).tupled.use { (src, bin, out) =>
      IO.blocking {
        val base = zipParts(TestFixtures.copyToTemp("small-values.xlsx"))
        val part = "xl/worksheets/sheet1.xml"
        val original = new String(base(part), UTF_8)
        val breaks =
          """<rowBreaks count="1" manualBreakCount="1"><brk id="16" min="2" max="16383" man="1"/></rowBreaks><colBreaks count="1" manualBreakCount="1"><brk id="3" max="1048575" man="1" pt="1"/></colBreaks>"""
        write(
          src,
          base.updated(
            part,
            original.replace("</worksheet>", breaks + "</worksheet>").getBytes(UTF_8)
          )
        )
        check(WorkbookFile.write(read(src), bin, WriterConfig.default))
        check(WorkbookFile.write(read(bin), out, WriterConfig.default))
        val result = scala.xml.XML.loadString(new String(zipParts(out)(part), UTF_8))
        val row = (result \ "rowBreaks" \ "brk").head
        val col = (result \ "colBreaks" \ "brk").head
        assertEquals((row \@ "id", row \@ "min", row \@ "max"), ("16", "2", "16383"))
        assertEquals((col \@ "id", col \@ "max", col \@ "pt"), ("3", "1048575", "true"))
      }
    }
  }

  test("binary worksheet custom properties keep the named binding and exact opaque payload") {
    (tmp(".xlsx"), tmp(".xlsb"), tmp(".xlsx")).tupled.use { (src, bin, out) =>
      IO.blocking {
        val base = zipParts(TestFixtures.copyToTemp("small-values.xlsx"))
        val sheet = "xl/worksheets/sheet1.xml"
        val part = "xl/customProperty1.bin"
        val bytes = Array[Byte](12, 0, -89, 74)
        val typ =
          "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customProperty"
        val rels =
          s"""<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="p1" Type="$typ" Target="../customProperty1.bin"/></Relationships>"""
        val props =
          """<customProperties><customPr xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="p1" name="Region"/></customProperties>"""
        val sh = new String(base(sheet), UTF_8).replace("</worksheet>", props + "</worksheet>")
        val ct = new String(base("[Content_Types].xml"), UTF_8).replace(
          "</Types>",
          s"""<Override PartName="/$part" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.customProperty"/></Types>"""
        )
        write(
          src,
          base ++ Map(
            sheet -> sh.getBytes(UTF_8),
            "xl/worksheets/_rels/sheet1.xml.rels" -> rels.getBytes(UTF_8),
            part -> bytes,
            "[Content_Types].xml" -> ct.getBytes(UTF_8)
          )
        )
        check(WorkbookFile.write(read(src), bin, WriterConfig.default))
        check(WorkbookFile.write(read(bin), out, WriterConfig.default))
        val parts = zipParts(out)
        assertEquals(parts(part).toVector, bytes.toVector)
        val prop = (scala.xml.XML.loadString(new String(parts(sheet), UTF_8)) \\ "customPr").head
        assertEquals(prop \@ "name", "Region")
        assertEquals(
          prop.attribute(com.tjclp.xl.ooxml.XmlUtil.nsRelationships, "id").map(_.text),
          Some("p1")
        )
      }
    }
  }

  test(
    "lossy conversion omits only the malformed break group and untransferable custom properties"
  ) {
    import com.tjclp.xl.macros.ref
    import com.tjclp.xl.sheets.Sheet
    import com.tjclp.xl.workbooks.Workbook
    import com.tjclp.xl.ooxml.xlsb.{Biff12Out, XlsbSheetSettings, XlsbWriter}
    (tmp(".xlsb"), tmp(".xlsx")).tupled.use { (src, target) =>
      IO.blocking {
        val base = check(
          XlsbWriter.parts(
            Workbook(Sheet("Data").put(ref"A1", com.tjclp.xl.cells.CellValue.Text("kept")))
          )
        ).toMap
        val sheet = "xl/worksheets/sheet1.bin"
        val end = Biff12Out.encode(_.record(130))
        assert(base(sheet).endsWith(end))
        val records = Biff12Out.encode { o =>
          o.record(663, Array[Byte](1))
          o.record(392, Biff12Out.encode(p => { p.int(1); p.int(1) }))
          o.record(396, Array[Byte](0))
          o.record(393)
          o.record(394, Biff12Out.encode(p => { p.int(1); p.int(1) }))
          o.record(396, Biff12Out.encode(p => Vector(3, 0, 99, 1, 0).foreach(p.int)))
          o.record(395)
          o.record(625, Array[Byte](0))
          for (name, rid) <- Vector(
              "Missing" -> "absent",
              "Broken" -> "bad",
              "Repeated" -> "bad",
              "Region" -> "good"
            )
          do o.record(625, Biff12Out.encode(p => { p.wideString(name); p.wideString(rid) }))
        }
        val typ = XlsbSheetSettings.customPropertyRel
        val rels =
          s"""<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="good" Type="$typ" Target="../good.bin"/><Relationship Id="bad" Type="$typ" Target="../bad.bin"/></Relationships>"""
        val brokenRels =
          """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="child" Type="urn:test:child" Target="missing.bin"/></Relationships>"""
        val overrides = Vector("good", "bad")
          .map(n =>
            s"""<Override PartName="/xl/$n.bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.customProperty"/>"""
          )
          .mkString
        val types =
          new String(base("[Content_Types].xml"), UTF_8).replace("</Types>", overrides + "</Types>")
        write(
          src,
          base ++ Map(
            sheet -> (base(sheet).dropRight(end.length) ++ records ++ end),
            "[Content_Types].xml" -> types.getBytes(UTF_8),
            "xl/worksheets/_rels/sheet1.bin.rels" -> rels.getBytes(UTF_8),
            "xl/_rels/bad.bin.rels" -> brokenRels.getBytes(UTF_8),
            "xl/bad.bin" -> Array[Byte](13),
            "xl/good.bin" -> Array[Byte](42)
          )
        )
        Files.writeString(target, "prior destination")
        val wb = read(src)
        val strict = WorkbookConversion.writeSync(
          wb,
          target,
          WorkbookConversion.Policy.Strict,
          WriterConfig.default
        )
        strict match
          case Left(com.tjclp.xl.error.XLError.UnsupportedCapability(_, feature, _)) =>
            assert(
              feature.contains("record 396") && feature.contains("record 625") && feature.contains(
                "Broken"
              ),
              feature
            )
          case other => fail(s"expected a strict loss report, got $other")
        assertEquals(Files.readString(target), "prior destination")
        val report = check(
          WorkbookConversion.writeSync(
            wb,
            target,
            WorkbookConversion.Policy.AllowLoss,
            WriterConfig.default
          )
        )
        val losses = report.losses.filter(_.part == sheet).map(_.feature)
        for expected <- Vector("record 396", "record 625", "Missing", "Broken", "Repeated") do
          assert(losses.exists(_.contains(expected)), losses.toString)
        val parts = zipParts(target)
        val result = scala.xml.XML.loadString(new String(parts("xl/worksheets/sheet1.xml"), UTF_8))
        assert((result \ "rowBreaks").isEmpty)
        assertEquals((result \ "colBreaks" \ "brk") \@ "id", "3")
        assertEquals((result \ "sheetCalcPr") \@ "fullCalcOnLoad", "1")
        assertEquals((result \\ "customPr").map(_ \@ "name").toVector, Vector("Region"))
        assertEquals(parts("xl/good.bin").toVector, Vector[Byte](42))
        assert(!parts.contains("xl/bad.bin"))
        assert(!parts.contains("xl/_rels/bad.bin.rels"))
        assertEquals(read(target).sheets(0)(ref"A1").value, wb.sheets(0)(ref"A1").value)
      }
    }
  }

  test("strict conversion keeps sort order, direction and custom lists") {
    (tmp(".xlsx"), tmp(".xlsb"), tmp(".xlsx")).tupled.use { (src, bin, out) =>
      IO.blocking {
        val base = zipParts(TestFixtures.copyToTemp("small-values.xlsx"))
        val part = "xl/worksheets/sheet1.xml"
        val state =
          """<sortState ref="A1:B6" caseSensitive="1"><sortCondition ref="B2:B6" descending="1" customList="High,Low"/><sortCondition ref="A2:A6"/></sortState>"""
        val xml = new String(base(part), UTF_8).replace("</sheetData>", "</sheetData>" + state)
        write(src, base.updated(part, xml.getBytes(UTF_8)))
        check(WorkbookFile.write(read(src), bin, WriterConfig.default))
        check(WorkbookFile.write(read(bin), out, WriterConfig.default))
        val sort =
          (scala.xml.XML.loadString(new String(zipParts(out)(part), UTF_8)) \ "sortState").head
        val keys = sort \ "sortCondition"
        assertEquals(sort \@ "caseSensitive", "true")
        assertEquals(keys.map(_ \@ "ref").toVector, Vector("B2:B6", "A2:A6"))
        assertEquals(keys.head \@ "descending", "true")
        assertEquals(keys.head \@ "customList", "High,Low")
      }
    }
  }

  test("Office 2010 cross-sheet list validation keeps its formula, range and revision UID") {
    (tmp(".xlsx"), tmp(".xlsb"), tmp(".xlsx")).tupled.use { (src, bin, out) =>
      IO.blocking {
        val base = zipParts(TestFixtures.copyToTemp("small-values.xlsx"))
        val p = "xl/worksheets/sheet1.xml"
        val sheetName = (scala.xml.XML.loadString(
          new String(base("xl/workbook.xml"), UTF_8)
        ) \\ "sheet").head \@ "name"
        val formula =
          s"${com.tjclp.xl.addressing.SheetName.quoteForFormula(sheetName)}!$$A$$1:$$A$$5"
        val uid = "{12345678-1234-4321-9345-123456789ABC}"
        val ext =
          <extLst><ext uri="{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision">
            <x14:dataValidations count="1" disablePrompts="1" xWindow="14" yWindow="22">
              <x14:dataValidation type="list" xr:uid={
            uid
          } allowBlank="1" imeMode="fullAlpha" showInputMessage="1" promptTitle="Select">
                <x14:formula1><xm:f>{formula}</xm:f></x14:formula1><xm:sqref>C2:C8 E3</xm:sqref>
              </x14:dataValidation>
            </x14:dataValidations></ext></extLst>
        val xml = new String(base(p), UTF_8).replace("</worksheet>", ext.toString + "</worksheet>")
        write(src, base.updated(p, xml.getBytes(UTF_8)))
        check(WorkbookFile.write(read(src), bin, WriterConfig.default))
        check(WorkbookFile.write(read(bin), out, WriterConfig.default))
        val root = scala.xml.XML.loadString(new String(zipParts(out)(p), UTF_8))
        val group = (root \\ "dataValidations").head
        val rule = (group \ "dataValidation").head
        assertEquals(group \@ "xWindow", "14")
        assertEquals(rule \@ "imeMode", "fullAlpha")
        assertEquals(
          rule
            .attribute("http://schemas.microsoft.com/office/spreadsheetml/2014/revision", "uid")
            .map(_.text.toUpperCase(java.util.Locale.ROOT)),
          Some(uid)
        )
        assertEquals((rule \\ "f").text, formula)
        assertEquals((rule \ "sqref").text, "C2:C8 E3")
      }
    }
  }

  test("identity conversion publishes the exact XLSB bytes after validating its ZIP entries") {
    val src = TestFixtures.copyToTemp("poi-sample.xlsb")
    tmp(".xlsb").use { dest =>
      WorkbookConversion.convert[IO](src, dest).map { result =>
        assertEquals(check(result).losses, Vector.empty)
        assertEquals(Files.mismatch(src, dest), -1L)
      }
    }
  }
