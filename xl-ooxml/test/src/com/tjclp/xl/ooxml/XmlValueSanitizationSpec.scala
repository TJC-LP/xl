package com.tjclp.xl.ooxml

import java.nio.charset.StandardCharsets
import java.nio.file.{Files, Path}
import java.util.zip.ZipFile

import com.tjclp.xl.api.Workbook
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.worksheet.OoxmlCell
import com.tjclp.xl.sheets.Sheet
import munit.FunSuite

/**
 * GH-237 (control-char sanitization) + GH-238/GH-984 (numerics: plain decimals within a ±20
 * exponent, never Java's `1.0E+10`; Excel's `1E-300` form beyond it).
 *
 * Both write paths (ScalaXml `toXml` + SaxStax `writeCharacters`) share `XmlUtil.sanitizeXmlText`
 * and `XmlUtil.plainNumber`, so output is backend-independent and OOXML-valid.
 */
class XmlValueSanitizationSpec extends FunSuite:

  // ===== plainNumber: never scientific notation in <v> (GH-238) =====

  test("plainNumber renders large/small magnitudes as plain decimals") {
    assertEquals(XmlUtil.plainNumber(BigDecimal("1E20")), "100000000000000000000")
    assertEquals(XmlUtil.plainNumber(BigDecimal("1E-7")), "0.0000001")
    assertEquals(XmlUtil.plainNumber(BigDecimal(30)), "30")
    assertEquals(XmlUtil.plainNumber(BigDecimal("1234.50")), "1234.50")
  }

  test("plainNumber(Double) keeps normal serials identical to the old toString") {
    assertEquals(XmlUtil.plainNumber(45292.0), "45292.0")
    assertEquals(XmlUtil.plainNumber(45292.5), "45292.5")
  }

  test("OoxmlCell number cell emits a plain decimal in <v> (no E)") {
    val cell = OoxmlCell(ref"A1", CellValue.Number(BigDecimal("1E20")), None, "n")
    val v = (cell.toXml \\ "v").text
    assertEquals(v, "100000000000000000000")
    assert(!v.toUpperCase.contains("E"), s"scientific notation leaked into <v>: $v")
  }

  // ===== plainNumber: Excel's E notation past a ±20 exponent (GH-984) =====

  test("GH-984: plainNumber writes tiny numbers in Excel's E notation, not hundreds of digits") {
    assertEquals(XmlUtil.plainNumber(BigDecimal("1E-300")), "1E-300")
    assertEquals(XmlUtil.plainNumber(BigDecimal("-2E-300")), "-2E-300")
    assertEquals(XmlUtil.plainNumber(BigDecimal("0.000000000000000000001")), "1E-21")
    assertEquals(
      XmlUtil.plainNumber(BigDecimal("1.2345678901234567E-300")),
      "1.2345678901234567E-300"
    )
    assertEquals(XmlUtil.plainNumber(BigDecimal("4.9E-324")), "4.9E-324")
  }

  test("GH-984: plainNumber writes huge numbers in E notation with an explicit + sign") {
    assertEquals(XmlUtil.plainNumber(BigDecimal("1E+21")), "1E+21")
    assertEquals(
      XmlUtil.plainNumber(BigDecimal("-1.7976931348623157E+308")),
      "-1.7976931348623157E+308"
    )
    // the same value with trailing zeros in the unscaled digits
    assertEquals(XmlUtil.plainNumber(BigDecimal("1000000000000000000000")), "1E+21")
    assertEquals(XmlUtil.plainNumber(BigDecimal("1.50E+25")), "1.5E+25")
  }

  test("GH-984: plainNumber keeps exponents within ±20 byte-identical to toPlainString") {
    val kept = List(
      "1E-20",
      "-1.2345678901234567E-20",
      "1E+20",
      "1.2345678901234567E+20",
      "123456789012345678",
      "0.1",
      "0.30000000000000004",
      "9007199254740993",
      "-45292.25",
      "1234.50",
      "0.00",
      "0",
      "1E-7"
    )
    kept.foreach { s =>
      val n = BigDecimal(s)
      assertEquals(XmlUtil.plainNumber(n), n.bigDecimal.toPlainString, s)
    }
  }

  test("GH-984: plainNumber is bounded for exponents far outside a double (GH-797 writer site)") {
    assertEquals(XmlUtil.plainNumber(BigDecimal("1E+999999999")), "1E+999999999")
    assertEquals(XmlUtil.plainNumber(BigDecimal("-1E-999999999")), "-1E-999999999")
    assertEquals(XmlUtil.plainNumber(BigDecimal("100E+2147483647")), "1E+2147483649")
    assertEquals(XmlUtil.plainNumber(BigDecimal("0E-500")), "0")
    assertEquals(XmlUtil.plainNumber(BigDecimal("0E+500")), "0")
  }

  test("GH-984: plainNumber(Double) writes tiny serials in E notation too") {
    assertEquals(XmlUtil.plainNumber(1e-300), "1E-300")
    assertEquals(XmlUtil.plainNumber(-2.5e300), "-2.5E+300")
  }

  private def zipEntryString(path: Path, entry: String): String =
    val zip = new ZipFile(path.toFile)
    try
      Option(zip.getEntry(entry)) match
        case Some(e) => new String(zip.getInputStream(e).readAllBytes(), StandardCharsets.UTF_8)
        case None => fail(s"missing zip entry $entry")
    finally zip.close()

  List("SaxStax" -> WriterConfig.saxStax, "ScalaXml" -> WriterConfig.scalaXml).foreach {
    case (label, config) =>
      test(
        s"GH-984: $label writer stores tiny and huge numbers in E notation and reads them back"
      ) {
        val values = List(
          ref"A1" -> BigDecimal("1E-300"),
          ref"A2" -> BigDecimal("-2.2250738585072014E-308"),
          ref"A3" -> BigDecimal("1.7976931348623157E+308"),
          ref"A4" -> BigDecimal("0.1"),
          ref"A5" -> BigDecimal("1E+20")
        )
        // the issue's second trigger: a formula whose cached result is tiny
        val cached = CellValue.Formula("B2-B3", Some(CellValue.Number(BigDecimal("-2E-300"))))
        val sheet = values
          .foldLeft(Sheet("S")) { case (s, (r, n)) => s.put(r, CellValue.Number(n)) }
          .put(ref"B1", cached)
        val path = Files.createTempFile(s"gh984-$label", ".xlsx")
        try
          XlsxWriter
            .writeWith(Workbook(Vector(sheet)), path, config)
            .fold(e => fail(s"$label write failed: $e"), identity)
          val xml = zipEntryString(path, "xl/worksheets/sheet1.xml")
          List(
            "1E-300",
            "-2.2250738585072014E-308",
            "1.7976931348623157E+308",
            "0.1",
            "100000000000000000000",
            "-2E-300"
          )
            .foreach(v => assert(xml.contains(s"<v>$v</v>"), s"<v>$v</v> missing: $xml"))
          val reread = XlsxReader.read(path).fold(e => fail(s"read failed: $e"), identity)
          val back = reread.sheets.headOption.getOrElse(fail("no sheet"))
          values.foreach { case (r, n) =>
            assertEquals(back.cells.get(r).map(_.value), Some(CellValue.Number(n)), r.toA1)
          }
          val cachedBack = back.cells.get(ref"B1").map(_.value) match
            case Some(CellValue.Formula(_, c, _)) => c
            case other => fail(s"B1 is not a formula: $other")
          assertEquals(cachedBack, Some(CellValue.Number(BigDecimal("-2E-300"))))
        finally Files.deleteIfExists(path)
      }
  }

  // ===== sanitizeXmlText: strip XML-illegal control chars (GH-237) =====

  test("sanitizeXmlText strips C0 control chars but keeps tab/newline/CR") {
    // U+0001 and U+001F are XML-illegal; tab/newline/CR are legal and must survive.
    val withControls = "a" + 1.toChar + "b" + 31.toChar + "c"
    assertEquals(XmlUtil.sanitizeXmlText(withControls), "abc")
    val withWhitespace = "a" + 9.toChar + "b" + 10.toChar + "c" + 13.toChar + "d"
    assertEquals(XmlUtil.sanitizeXmlText(withWhitespace), withWhitespace)
  }

  test("sanitizeXmlText returns the same instance for already-clean text (fast path)") {
    val s = "clean text"
    assert(XmlUtil.sanitizeXmlText(s) eq s)
  }

  test("sanitizeXmlText preserves astral characters (emoji surrogate pairs)") {
    val emoji = "hi " + new String(Character.toChars(0x1f600)) // grinning face
    assertEquals(XmlUtil.sanitizeXmlText(emoji), emoji)
  }

  test("OoxmlCell text cell round-trips control characters through ST_Xstring") {
    val cell = OoxmlCell(ref"A1", CellValue.Text("a" + 1.toChar + "b"), None, "inlineStr")
    assertEquals((cell.toXml \\ "t").text, "a_x0001_b")
  }

  test("ST_Xstring encodes forbidden XML code units and protects literal escape sequences") {
    val mixed =
      "a" + 0.toChar + 0xffff.toChar + 0xfffe.toChar + 0xd834.toChar + "🙂_xFFFF_" + 0xdc01.toChar
    for encoded <- Vector(XmlUtil.escapeXstring(mixed), XmlUtil.escapeXstringAttr(mixed)) do
      assertEquals(XmlUtil.decodeXstring(scala.xml.XML.loadString(s"<t>$encoded</t>").text), mixed)
  }
