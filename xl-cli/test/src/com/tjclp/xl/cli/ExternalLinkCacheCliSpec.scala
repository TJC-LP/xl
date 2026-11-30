package com.tjclp.xl.cli

import java.nio.charset.StandardCharsets
import java.nio.file.{Files, Path}
import java.util.zip.{ZipEntry, ZipOutputStream}

import cats.effect.IO
import munit.CatsEffectSuite

import com.tjclp.xl.{*, given}
import com.tjclp.xl.cells.{CellError, CellValue}
import com.tjclp.xl.cli.contract.CliHarness
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.macros.ref

/**
 * #961, end to end on a hand-built book with an `externalLink` part that caches a number, a text, a
 * boolean and an error from a made-up source workbook. Row 1 reads each cached value directly
 * (`[1]Data!$A$1` …); row 2 reads the text through the defined name `ExtText` → `[1]Data!$B$1` and
 * a `LEN` over it. Every formula is saved with Excel's cached value. The source is never loaded, so
 * after `recalc` every formula must still hold the value Excel showed — the name-routed one used to
 * fail, lose its cache and block its dependent.
 */
class ExternalLinkCacheCliSpec extends CatsEffectSuite:

  private val ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
  private val rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  private val pkgRel = "http://schemas.openxmlformats.org/package/2006/relationships"
  private val ct = "application/vnd.openxmlformats-officedocument.spreadsheetml"

  private val parts: Vector[(String, String)] = Vector(
    "[Content_Types].xml" ->
      s"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="$ct.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="$ct.worksheet+xml"/><Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="$ct.externalLink+xml"/></Types>""",
    "_rels/.rels" ->
      s"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="$pkgRel"><Relationship Id="rId1" Type="$rel/officeDocument" Target="xl/workbook.xml"/></Relationships>""",
    "xl/workbook.xml" ->
      s"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="$ns" xmlns:r="$rel"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets><externalReferences><externalReference r:id="rId2"/></externalReferences><definedNames><definedName name="ExtText">[1]Data!$$B$$1</definedName></definedNames></workbook>""",
    "xl/_rels/workbook.xml.rels" ->
      s"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="$pkgRel"><Relationship Id="rId1" Type="$rel/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="$rel/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>""",
    "xl/externalLinks/externalLink1.xml" ->
      s"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="$ns" xmlns:r="$rel"><externalBook r:id="rId1"><sheetNames><sheetName val="Data"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>42</v></cell><cell r="B1" t="str"><v>n/a</v></cell><cell r="C1" t="b"><v>1</v></cell><cell r="D1" t="e"><v>#N/A</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>""",
    "xl/externalLinks/_rels/externalLink1.xml.rels" ->
      s"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="$pkgRel"><Relationship Id="rId1" Type="$rel/externalLinkPath" Target="MadeUpSource.xlsx" TargetMode="External"/></Relationships>""",
    "xl/worksheets/sheet1.xml" ->
      s"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="$ns"><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>[1]Data!$$A$$1</f><v>42</v></c><c r="C1" t="str"><f>[1]Data!$$B$$1</f><v>n/a</v></c><c r="D1" t="b"><f>[1]Data!$$C$$1</f><v>1</v></c><c r="E1" t="e"><f>[1]Data!$$D$$1</f><v>#N/A</v></c></row><row r="2"><c r="A2"><v>7</v></c><c r="B2" t="str"><f>IF(A1=1,[1]Data!$$B$$1,A2)</f><v>n/a</v></c><c r="C2" t="str"><f>ExtText</f><v>n/a</v></c><c r="D2"><f>LEN(C2)</f><v>3</v></c></row></sheetData></worksheet>"""
  )

  private def source(): IO[Path] = IO.blocking {
    val out = Files.createTempFile("xl-961-src-", ".xlsx")
    val zos = new ZipOutputStream(Files.newOutputStream(out))
    try
      parts.foreach { (name, text) =>
        zos.putNextEntry(new ZipEntry(name))
        zos.write(text.getBytes(StandardCharsets.UTF_8))
        zos.closeEntry()
      }
    finally zos.close()
    out
  }

  private def cachedValues(path: Path): IO[Map[String, Option[CellValue]]] =
    ExcelIO.instance[IO].read(path).map { wb =>
      val sheet = wb.sheets.headOption.getOrElse(fail("no sheet"))
      Vector(ref"B1", ref"C1", ref"D1", ref"E1", ref"B2", ref"C2", ref"D2").map { at =>
        at.toA1 -> (sheet(at).value match
          case CellValue.Formula(_, cached, _) => cached
          case other => fail(s"${at.toA1} should stay a formula, got $other"))
      }.toMap
    }

  test("recalc: every formula over the external book keeps the value Excel cached") {
    for
      src <- source()
      out <- IO.blocking(Files.createTempFile("xl-961-out-", ".xlsx"))
      run <- CliHarness.run("-f", src.toString, "-o", out.toString, "recalc")
      values <- cachedValues(out)
    yield
      assertEquals(run.exit, 0, run.toString)
      assert(!run.stderr.contains("RECALC_ERRORS"), run.stderr)
      assertEquals(
        values,
        Map(
          "B1" -> Some(CellValue.Number(BigDecimal(42))),
          "C1" -> Some(CellValue.Text("n/a")),
          "D1" -> Some(CellValue.Bool(true)),
          "E1" -> Some(CellValue.Error(CellError.NA)),
          "B2" -> Some(CellValue.Text("n/a")),
          "C2" -> Some(CellValue.Text("n/a")),
          "D2" -> Some(CellValue.Number(BigDecimal(3)))
        )
      )
  }

  test("view --eval: the name-routed external cell shows its cache without a warning") {
    for
      src <- source()
      run <- CliHarness.run("-f", src.toString, "view", "A2:D2", "--eval", "--format", "csv")
    yield
      assertEquals(run.exit, 0, run.toString)
      assert(!run.stderr.contains("EVAL_FAILED"), run.stderr)
      assert(run.stdout.contains("n/a,n/a,3"), run.stdout)
  }

  test("eval: a name into the external book explains why it cannot be read") {
    for
      src <- source()
      run <- CliHarness.run("-f", src.toString, "eval", "=ExtText")
    yield
      assertEquals(run.exit, 3, run.toString)
      assert(run.stderr.contains("External workbook reference [1]Data!B1"), run.stderr)
      assert(run.stderr.contains("external workbooks are not loaded"), run.stderr)
  }
