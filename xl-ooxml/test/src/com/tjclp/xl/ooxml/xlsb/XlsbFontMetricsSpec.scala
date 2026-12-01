package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import com.tjclp.xl.ooxml.XmlSecurity

class XlsbFontMetricsSpec extends FunSuite:
  private val sheet = Biff12Out.encode { out =>
    out.record(129); out.record(145)
    out.record(0, Biff12Out.encode(p => p.int(7))); out.record(146); out.record(130)
  }

  test(
    "binary worksheet defaults and row descents retain their namespace and numbers through XML"
  ) {
    val expected = XlsbFontMetrics.Sheet(Some(11), Map(7 -> BigDecimal(23)))
    val bin =
      XlsbFontMetrics.sheetBinary("sheet.bin", sheet, expected).fold(e => fail(e.message), identity)
    val ids = Biff12
      .foldFrames("worksheet", bin, Vector.empty[Int])((xs, r) => Right(xs :+ r.kind))
      .fold(e => fail(e.message), identity)
    assert(ids.containsSlice(Vector(37, 1024, 38, 0)), ids.toString)
    assert(ids.containsSlice(Vector(37, 1045, 38, 485)), ids.toString)
    assertEquals(XlsbFontMetrics.fromBinary("sheet.bin", bin), Right(expected))
    val xml = XlsbFontMetrics.sheetXml(
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>,
      expected
    )
    val parsed =
      XmlSecurity.parseSafe(xml.toString, "worksheet").fold(e => fail(e.message), identity)
    assertEquals(XlsbFontMetrics.fromXml("sheet.xml", parsed), Right(expected))
    val flags = XlsbFontMetrics.styleXml(<styleSheet><fonts count="1"><font/></fonts></styleSheet>)
    assert(
      XlsbFontMetrics.knownXml(
        XmlSecurity.parseSafe(flags.toString, "styles").fold(e => fail(e.message), identity)
      )
    )
  }

  test("a fractional XML descent cannot be encoded as a whole binary pixel") {
    val data = XlsbFontMetrics.Sheet(Some(BigDecimal("0.25")), Map.empty)
    assert(XlsbFontMetrics.sheetBinary("sheet.bin", sheet, data).isLeft)
  }
