package com.tjclp.xl.ooxml

import java.nio.charset.StandardCharsets
import java.nio.file.{Files, Path}
import java.util.zip.ZipFile

import com.tjclp.xl.api.*
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.style.WorkbookStyles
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

  test("GH-995: a declared locale currency code stays declared; a bare locale id stays bare") {
    // Excel shows an undeclared 5-8 / 41-44 in the reader's currency (£, €); a file that declares
    // the code pins "$". Both must survive a fresh write as they were read.
    val code44 = NumFmt.excelBuiltInCodes.getOrElse(44, fail("no code for id 44"))
    val stylesXml = scala.xml.XML.loadString(
      s"""<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
         |<numFmts count="1"><numFmt numFmtId="44" formatCode="${scala.xml.Utility.escape(
          code44
        )}"/></numFmts>
         |<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
         |<fills count="1"><fill><patternFill patternType="none"/></fill></fills>
         |<borders count="1"><border/></borders>
         |<cellXfs count="3"><xf numFmtId="0"/><xf numFmtId="44"/><xf numFmtId="5"/></cellXfs>
         |</styleSheet>""".stripMargin
    )
    val read = WorkbookStyles.fromXml(stylesXml).fold(e => fail(e), identity)
    val declared = read.styleAt(1).getOrElse(fail("no xf 1"))
    val bare = read.styleAt(2).getOrElse(fail("no xf 2"))
    // #1071: a declared low id keeps its slot, and the writer declares the code there again
    assertEquals(declared.numFmtId, Some(44), "a declared locale code keeps its slot")
    assertEquals(bare.numFmtId, Some(5), "a bare locale id keeps its id")
    val sheet = Sheet("Data")
      .put(ref"A1", CellValue.Number(BigDecimal("1234.5")))
      .put(ref"A2", CellValue.Number(BigDecimal("1234.5")))
      .withCellStyle(ref"A1", declared)
      .withCellStyle(ref"A2", bare)
    for config <- List(WriterConfig(), WriterConfig.saxStax) do
      val out = Files.createTempFile("builtin-numfmt-locale", ".xlsx")
      XlsxWriter.writeWith(Workbook(sheet), out, config).fold(e => fail(s"write: $e"), identity)
      val styles = entry(out, "xl/styles.xml")
      assert(
        styles.contains(
          s"""<numFmt formatCode="${scala.xml.Utility.escape(code44)}" numFmtId="44""""
        ) ||
          styles.contains(
            s"""<numFmt numFmtId="44" formatCode="${scala.xml.Utility.escape(code44)}""""
          ),
        s"declared \"$$\" code lost ($config): $styles"
      )
      assert(styles.contains("numFmtId=\"5\""), s"bare id 5 lost ($config): $styles")
      assert(
        !styles.contains(scala.xml.Utility.escape(NumFmt.excelBuiltInCodes.getOrElse(5, "?"))),
        s"bare id 5 must not be declared as \"$$\" ($config): $styles"
      )
      Files.deleteIfExists(out)
  }

  test("GH-995: a bare locale id and the same declared code stay two styles on a fresh write") {
    // A bare 5 reads as the en-US "$" code, the code a file can declare to pin "$". Deduplicating
    // them into one xf would move one group to the other's currency behaviour.
    val code5 = NumFmt.excelBuiltInCodes.getOrElse(5, fail("no code for id 5"))
    val bare = CellStyle.default.withNumFmtId(5, NumFmt.Custom(code5))
    val declared = CellStyle.default.withNumFmt(NumFmt.Custom(code5))
    assertNotEquals(bare.canonicalKey, declared.canonicalKey)
    for (first, second) <- List(bare -> declared, declared -> bare) do
      val sheet = Sheet("Data")
        .put(ref"A1", CellValue.Number(BigDecimal("1234.5")))
        .put(ref"A2", CellValue.Number(BigDecimal("1234.5")))
        .withCellStyle(ref"A1", first)
        .withCellStyle(ref"A2", second)
      for config <- List(WriterConfig(), WriterConfig.saxStax) do
        val out = Files.createTempFile("builtin-numfmt-merge", ".xlsx")
        XlsxWriter.writeWith(Workbook(sheet), out, config).fold(e => fail(s"write: $e"), identity)
        val styles = entry(out, "xl/styles.xml")
        assert(styles.contains("numFmtId=\"164\""), s"declared code lost ($config): $styles")
        assert(styles.contains("numFmtId=\"5\""), s"bare id 5 lost ($config): $styles")
        Files.deleteIfExists(out)
  }
