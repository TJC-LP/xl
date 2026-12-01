package com.tjclp.xl.ooxml

import java.nio.charset.StandardCharsets
import java.nio.file.{Files, Path}
import java.util.zip.ZipFile

import com.tjclp.xl.api.*
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.macros.ref
import com.tjclp.xl.sheets.styleSyntax.*
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.numfmt.NumFmt
import munit.FunSuite

/**
 * GH-995: a built-in id that reads as its Excel code (`d-mmm-yy` for id 15) is written back under
 * that id with no `<numFmt>` declaration, as Excel writes it, and reads back the same.
 */
class BuiltInNumFmtIdSpec extends FunSuite:

  private def entry(path: Path, name: String): String =
    val zf = new ZipFile(path.toFile)
    try new String(zf.getInputStream(zf.getEntry(name)).readAllBytes(), StandardCharsets.UTF_8)
    finally zf.close()

  test("GH-995: id 15 is written as numFmtId 15, undeclared, on both backends") {
    val style = CellStyle.default.withNumFmtId(15, NumFmt.Custom("d-mmm-yy"))
    val sheet = Sheet("Data")
      .put(ref"A1", CellValue.Number(BigDecimal("45000.25")))
      .withCellStyle(ref"A1", style)
    for config <- List(WriterConfig(), WriterConfig.saxStax) do
      val out = Files.createTempFile("builtin-numfmt", ".xlsx")
      XlsxWriter.writeWith(Workbook(sheet), out, config).fold(e => fail(s"write: $e"), identity)
      val styles = entry(out, "xl/styles.xml")
      assert(styles.contains("numFmtId=\"15\""), s"id 15 lost ($config): $styles")
      assert(!styles.contains("d-mmm-yy"), s"a built-in must not be declared ($config): $styles")
      val reread = XlsxReader.read(out).flatMap(_("Data")).fold(e => fail(s"read: $e"), identity)
      val back = reread.cells.get(ref"A1").flatMap(_.styleId).flatMap(reread.styleRegistry.get)
      assertEquals(back.map(_.numFmt), Some(NumFmt.Custom("d-mmm-yy")))
      Files.deleteIfExists(out)
  }

  test("GH-995: the same code with no built-in id is still declared as a custom format") {
    val sheet = Sheet("Data")
      .put(ref"A1", CellValue.Number(BigDecimal(1)))
      .withCellStyle(ref"A1", CellStyle.default.withNumFmt(NumFmt.Custom("d-mmm-yy")))
    val out = Files.createTempFile("builtin-numfmt-custom", ".xlsx")
    XlsxWriter.write(Workbook(sheet), out).fold(e => fail(s"write: $e"), identity)
    val styles = entry(out, "xl/styles.xml")
    assert(styles.contains("formatCode=\"d-mmm-yy\""), styles)
    Files.deleteIfExists(out)
  }

  test("GH-995: a locale-dependent currency id keeps its \"$\" code declared, on both backends") {
    // undeclared, Excel would show ids 5-8 and 41-44 in the reader's currency (£, €)
    val code = NumFmt.excelBuiltInCodes.getOrElse(44, fail("no code for id 44"))
    val style = CellStyle.default.withNumFmtId(44, NumFmt.Custom(code))
    val sheet = Sheet("Data")
      .put(ref"A1", CellValue.Number(BigDecimal("1234.5")))
      .withCellStyle(ref"A1", style)
    for config <- List(WriterConfig(), WriterConfig.saxStax) do
      val out = Files.createTempFile("builtin-numfmt-44", ".xlsx")
      XlsxWriter.writeWith(Workbook(sheet), out, config).fold(e => fail(s"write: $e"), identity)
      val styles = entry(out, "xl/styles.xml")
      assert(styles.contains("numFmtId=\"164\""), s"\"$$\" code not declared ($config): $styles")
      assert(!styles.contains("numFmtId=\"44\""), s"bare locale id 44 written ($config): $styles")
      Files.deleteIfExists(out)
  }
