package com.tjclp.xl.ooxml.xlsb

import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.richtext.{RichText, TextRun}
import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.styles.font.Font
import com.tjclp.xl.workbooks.Workbook
import munit.FunSuite

class XlsbRunFontsSpec extends FunSuite:
  private def ok[A](v: XLResult[A]): A = v.fold(e => fail(e.message), identity)
  private val baseline =
    ok(XlsbWriter.parts(Workbook(Sheet(SheetName.unsafe("Data"))))).toMap.apply("xl/styles.bin")

  test(
    "distinct OOXML run escapements and decorations reference full native fonts with the same modeled appearance"
  ) {
    val a =
      """<rPr><rFont val="Aptos"/><sz val="11"/><charset val="177"/><family val="2"/><scheme val="minor"/><b val="false"/><strike/><vertAlign val="superscript"/><color theme="4" tint="0.3"/></rPr>"""
    val b = a.replace("superscript", "subscript")
    val prep = ok(XlsbRunFonts.prepare(Iterator("A1" -> a, "A2" -> b, "A3" -> a)).flatMap(_.strict))
    val original = ok(XlsbStyleXml.records("styles", baseline)).rows(XlsbStyleXml.fonts)
    val bound = ok(XlsbRunFonts.bind("styles", baseline, prep, original.size))
    assertNotEquals(bound.ids(a), bound.ids(b))
    val rows = ok(XlsbStyleXml.records("styles", bound.bytes)).rows(XlsbStyleXml.fonts)
    assertEquals(rows.size, original.size + 2)
    for (xml, script) <- Vector(a -> 1, b -> 2) do
      val r = rows(bound.ids(xml)); val raw = r.payloadBytes
      assertEquals(raw(6).toInt, script)
      assertEquals(raw(2) & 8, 8); assertEquals(raw(9).toInt, 2); assertEquals(raw(10) & 255, 177)
      assertEquals(raw(20).toInt, 2); assertEquals(raw(12) >>> 1, 3); assertEquals(raw(13).toInt, 4)
    val value = CellValue.RichText(
      RichText(Vector(TextRun("A", None, Some(a)), TextRun("🌱", None, Some(b))))
    )
    val encoded =
      ok(XlsbRichString.write(value, Map(Font.default -> 0), 0, rows.size, None, bound.ids))
    val view = java.nio.ByteBuffer.wrap(encoded).order(java.nio.ByteOrder.LITTLE_ENDIAN)
    val span = 5 + 2 * 3
    assertEquals(view.getInt(span), 2)
    assertEquals(view.getShort(span + 6).toInt, bound.ids(a));
    assertEquals(view.getShort(span + 10).toInt, bound.ids(b))
  }

  test("unknown run extensions report their property and first source location") {
    val e = """<rPr xmlns:v="urn:vendor"><b/><v:glow/></rPr>"""
    val p = ok(XlsbRunFonts.prepare(Iterator("Data!D12" -> e)))
    assert(p.strict.isLeft)
    assert(
      p.losses.exists((at, why) =>
        at == "Data!D12" && why.contains("urn:vendor") && why.contains("glow")
      )
    )
  }
