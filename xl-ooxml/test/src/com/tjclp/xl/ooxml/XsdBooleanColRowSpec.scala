package com.tjclp.xl.ooxml

import java.nio.charset.StandardCharsets
import java.nio.file.{Files, Path}
import java.util.zip.{ZipEntry, ZipFile, ZipOutputStream}

import com.tjclp.xl.addressing.{Column, Row}
import com.tjclp.xl.api.*
import com.tjclp.xl.codec.CellCodec.given
import com.tjclp.xl.macros.ref
import munit.FunSuite

/**
 * GH-969: `<col>` and `<row>` flags are `xsd:boolean`, so `"true"` is as valid as `"1"`.
 * LibreOffice Calc writes `hidden="true"` / `collapsed="false"`; reading only `"1"` as true made
 * its hidden columns and rows visible, and the next in-memory write unhid them.
 */
class XsdBooleanColRowSpec extends FunSuite:

  // The shape LibreOffice writes for a hidden column B and a hidden, collapsed row 2
  private val libreOfficeCols =
    """<cols><col min="1" max="1" width="11.52" customWidth="false" hidden="false" collapsed="false"/>""" +
      """<col min="2" max="2" width="11.52" customWidth="false" hidden="true" collapsed="true"/>""" +
      """<col min="3" max="3" width="20" customWidth="true" hidden="false" collapsed="false"/></cols>"""
  private val libreOfficeRows =
    """<row r="1" customFormat="false" ht="12.8" hidden="false" customHeight="false"><c r="A1"><v>1</v></c></row>""" +
      """<row r="2" customFormat="false" ht="12.8" hidden="true" customHeight="false" collapsed="true"><c r="A2"><v>2</v></c></row>""" +
      """<row r="3" customFormat="false" ht="30" hidden="false" customHeight="true"><c r="A3"><v>3</v></c></row>"""

  test("GH-969: hidden/collapsed/customWidth=\"true\" on <col> read as true, \"false\" as false") {
    val src = fixture(libreOfficeCols, libreOfficeRows)
    val sheet = XlsxReader
      .read(src)
      .flatMap(_("Sheet1"))
      .fold(e => fail(s"read failed: $e"), identity)
    val a = sheet.getColumnProperties(Column.from0(0))
    val b = sheet.getColumnProperties(Column.from0(1))
    val c = sheet.getColumnProperties(Column.from0(2))
    assertEquals((a.hidden, a.collapsed, a.customWidth), (false, false, false))
    assertEquals((b.hidden, b.collapsed, b.customWidth), (true, true, false))
    assertEquals((c.hidden, c.collapsed, c.customWidth), (false, false, true))
    Files.deleteIfExists(src)
  }

  test("GH-969: hidden/collapsed=\"true\" on <row> read as true") {
    val src = fixture(libreOfficeCols, libreOfficeRows)
    val sheet = XlsxReader
      .read(src)
      .flatMap(_("Sheet1"))
      .fold(e => fail(s"read failed: $e"), identity)
    val r1 = sheet.getRowProperties(Row.from1(1))
    val r2 = sheet.getRowProperties(Row.from1(2))
    assertEquals((r1.hidden, r1.collapsed), (false, false))
    assertEquals((r2.hidden, r2.collapsed), (true, true))
    Files.deleteIfExists(src)
  }

  test("GH-969: an in-memory write keeps a LibreOffice-hidden column and row hidden") {
    val src = fixture(libreOfficeCols, libreOfficeRows)
    val edited = for
      wb <- XlsxReader.read(src)
      sheet <- wb("Sheet1")
    yield wb.put(sheet.put(ref"D1" -> "x"))
    val wb1 = edited.fold(e => fail(s"edit failed: $e"), identity)
    for config <- List(WriterConfig(), WriterConfig.saxStax) do
      val out = Files.createTempFile("xsd-boolean", ".xlsx")
      XlsxWriter.writeWith(wb1, out, config).fold(e => fail(s"write failed: $e"), identity)
      val xml = zipEntryString(out, "xl/worksheets/sheet1.xml")
      val colB = """<col [^>]*min="2"[^>]*>""".r.findFirstIn(xml).getOrElse(fail(s"no col B: $xml"))
      assert(colB.contains("hidden=\"1\""), s"column B unhidden ($config): $xml")
      val row2 = """<row [^>]*r="2"[^>]*>""".r.findFirstIn(xml).getOrElse(fail(s"no row 2: $xml"))
      assert(row2.contains("hidden=\"1\""), s"row 2 unhidden ($config): $xml")
      val row3 = """<row [^>]*r="3"[^>]*>""".r.findFirstIn(xml).getOrElse(fail(s"no row 3: $xml"))
      assert(row3.contains("customHeight=\"1\""), s"row 3 lost its custom height ($config): $xml")
      Files.deleteIfExists(out)
    Files.deleteIfExists(src)
  }

  test("GH-969: XmlUtil.isXsdTrue accepts the xsd:boolean true lexicals only") {
    assert(XmlUtil.isXsdTrue(Some("1")))
    assert(XmlUtil.isXsdTrue(Some("true")))
    assert(!XmlUtil.isXsdTrue(Some("0")))
    assert(!XmlUtil.isXsdTrue(Some("false")))
    assert(!XmlUtil.isXsdTrue(Some("")))
    assert(!XmlUtil.isXsdTrue(None))
  }

  // ========== helpers ==========

  private def zipEntryString(path: Path, entry: String): String =
    val zf = new ZipFile(path.toFile)
    try
      val is = zf.getInputStream(zf.getEntry(entry))
      try new String(is.readAllBytes(), StandardCharsets.UTF_8)
      finally is.close()
    finally zf.close()

  private def writeEntry(out: ZipOutputStream, name: String, content: String): Unit =
    out.putNextEntry(new ZipEntry(name))
    out.write(content.getBytes("UTF-8"))
    out.closeEntry()

  private def fixture(colsXml: String, rowsXml: String): Path =
    val path = Files.createTempFile("xsd-boolean-fixture", ".xlsx")
    val out = new ZipOutputStream(Files.newOutputStream(path))
    try
      writeEntry(
        out,
        "[Content_Types].xml",
        """<?xml version="1.0"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"""
      )
      writeEntry(
        out,
        "_rels/.rels",
        """<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""
      )
      writeEntry(
        out,
        "xl/workbook.xml",
        """<?xml version="1.0"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>"""
      )
      writeEntry(
        out,
        "xl/_rels/workbook.xml.rels",
        """<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"""
      )
      writeEntry(
        out,
        "xl/worksheets/sheet1.xml",
        s"""<?xml version="1.0"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  $colsXml
  <sheetData>$rowsXml</sheetData>
</worksheet>"""
      )
    finally out.close()
    path
