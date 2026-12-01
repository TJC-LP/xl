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

  test(
    "worksheet cells inherit the metrics namespace declarations while local extensions keep their meaning"
  ) {
    val input =
      <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="urn:relationship">
        <sheetData><row r="1"><c r="A1"><v>41</v></c></row></sheetData>
        <extLst><ext xmlns:x14ac="urn:vendor"><x14ac:item/></ext></extLst>
      </worksheet>
    val updated =
      XlsbFontMetrics.sheetXml(input, XlsbFontMetrics.Sheet(Some(5), Map(0 -> BigDecimal(5))))
    val text = updated.toString
    assertEquals(
      """xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"""".r
        .findAllIn(text)
        .size,
      1
    )
    val parsed = XmlSecurity.parseSafe(text, "sheet.xml").fold(e => fail(e.message), identity)
    assertEquals((parsed \ "sheetData" \ "row" \ "c" \ "v").text, "41")
    assertEquals(
      (parsed \ "extLst" \ "ext" \ "item").map(_.namespace).toVector,
      Vector("urn:vendor")
    )
  }

  test("rows that contain only a measured descent are emitted sparsely with the default height") {
    val metrics = XlsbFontMetrics.Sheet(
      Some(5),
      Map(1 -> BigDecimal(6), 7 -> BigDecimal(7), 1000000 -> BigDecimal(8))
    )
    val bytes =
      XlsbFontMetrics.sheetBinary("sheet.bin", sheet, metrics).fold(e => fail(e.message), identity)
    assertEquals(XlsbFontMetrics.fromBinary("sheet.bin", bytes), Right(metrics))
    val headers = Biff12.fold("sheet.bin", bytes, 129, 130, Vector.empty[Int]) { (acc, r) =>
      if r.kind == 0 then r.int(0).map(acc :+ _) else Right(acc)
    }
    assertEquals(headers, Right(Vector(1, 7, 1000000)))
    val xml =
      <worksheet xmlns:x="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"><sheetData><row r="8"/><row x:dyDescent="9"/></sheetData></worksheet>
    assertEquals(
      XlsbFontMetrics.fromXml("sheet.xml", xml),
      Right(XlsbFontMetrics.Sheet(None, Map(8 -> BigDecimal(9))))
    )
  }
