package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import com.tjclp.xl.error.XLResult

class XlsbNonGridSpec extends FunSuite:
  private def ok[A](x: XLResult[A]) = x.fold(e => fail(e.message), identity)

  test(
    "chart sheets retain their selected view, VBA code name, editing protection, header and drawing reference"
  ) {
    val root =
      <chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetPr codeName="ChartModel"/><sheetViews><sheetView workbookViewId="0" tabSelected="1" zoomScale="135"/></sheetViews><sheetProtection content="1" objects="0" password="BEEF"/><headerFooter><oddHeader>Page &amp;P</oddHeader></headerFooter><drawing r:id="rId7"/></chartsheet>
    val raw = ok(XlsbChartSheet.binary("chart", root))
    val x = ok(XlsbChartSheet.fromBinary("chart", raw))
    assertEquals(x.unknown, Vector.empty)
    assertEquals((x.xml \ "sheetPr").head \@ "codeName", "ChartModel")
    assertEquals((x.xml \ "sheetViews" \ "sheetView").head \@ "zoomScale", "135")
    assertEquals((x.xml \ "sheetProtection").head \@ "password", "BEEF")
    assertEquals((x.xml \ "sheetProtection").head \@ "content", "1")
    assertEquals((x.xml \ "sheetProtection").head \@ "objects", "0")
    assertEquals((x.xml \ "headerFooter" \ "oddHeader").text, "Page &P")
  }

  test("ISO protection records carry sheet restrictions and a required zero legacy verifier") {
    val e =
      <sheetProtection sheet="1" objects="0" scenarios="1" selectLockedCells="1" formatRows="0" algorithmName="SHA-512" spinCount="100000" hashValue="AQID" saltValue="BAUG"/>
    assert(
      XlsbProtection
        .binary(
          e % new scala.xml.UnprefixedAttribute("password", "FEED", scala.xml.Null),
          XlsbProtection.Owner.Sheet
        )
        .isLeft
    )
    val payload = ok(XlsbProtection.binary(e, XlsbProtection.Owner.Sheet))
    val sheet = Biff12Out.encode { out => out.record(129); out.bytes(payload); out.record(130) }
    val read = ok(XlsbProtection.fromPart("ws", sheet, XlsbProtection.Owner.Sheet))
      .getOrElse(fail("missing protection"))
    e.attributes.asAttrMap.foreach((k, v) => assertEquals(read \@ k, v))
  }
