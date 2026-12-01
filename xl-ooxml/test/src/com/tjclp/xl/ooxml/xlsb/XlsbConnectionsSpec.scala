package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import com.tjclp.xl.error.XLResult

class XlsbConnectionsSpec extends FunSuite:
  private def ok[A](a: XLResult[A]) = a.fold(e => fail(e.message), identity)

  test(
    "ODBC, OLAP and web query settings survive a binary round trip without resolving their sources"
  ) {
    val src =
      <connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><connection id="14" name="Revenue" type="5" background="1" refreshOnLoad="1" interval="30" saveData="1" description="Monthly input"><dbPr connection="DSN=wherever" command="SELECT id FROM demo" serverCommand="alt" commandType="2"/><olapPr local="1" localConnection="sample.cub" rowDrillCount="9" serverFont="1"/></connection><connection id="22" name="Table" type="4"><webPr url="https://example.invalid/table?q=p" htmlFormat="rtf" htmlTables="1" parsePre="1" post="values"><tables count="3"><s v="Items"/><x v="2"/><m/></tables></webPr></connection></connections>
    val bin = ok(XlsbConnections.binary("connections", src))
    val xml = ok(XlsbConnections.fromBinary("connections", bin))
    val c = (xml \ "connection").toVector
    assertEquals(c.map(_ \@ "id"), Vector("14", "22"))
    assertEquals(c(0) \@ "refreshOnLoad", "1")
    assertEquals(c(0) \@ "description", "Monthly input")
    assertEquals((c(0) \ "dbPr").head \@ "command", "SELECT id FROM demo")
    assertEquals((c(0) \ "olapPr").head \@ "serverFont", "1")
    assertEquals((c(1) \ "webPr").head \@ "url", "https://example.invalid/table?q=p")
    assertEquals((c(1) \ "webPr" \ "tables" \ "s").head \@ "v", "Items")
    assert(ok(XlsbConnections.binary("connections", xml)).sameElements(bin))
  }

  test("unsupported providers do not produce a partial connection or expose a secret command") {
    val source =
      <connections><connection id="2" name="Test" type="7"><unknown command="do-not-include"/></connection></connections>
    val r = XlsbConnections.binary("connections", source)
    assert(r.isLeft)
    assert(
      r.left.exists(e => e.message.contains("unknown") && !e.message.contains("do-not-include"))
    )
  }

  test(
    "query parameters round-trip prompt, text, integer, Boolean, double and absolute sheet range"
  ) {
    val source =
      <connections><connection id="2" name="Report" type="4"><webPr url="https://example.invalid"/><parameters count="6"><parameter name="prompt" prompt="Period?"/><parameter name="text" parameterType="value" string="Prior"/><parameter name="count" parameterType="value" integer="-7"/><parameter name="switch" parameterType="value" boolean="1"/><parameter name="amount" parameterType="value" double="1.25"/><parameter name="selection" sqlType="12" parameterType="cell" refreshOnChange="1" cell="'Periods FY'!$A$1:$A$5"/></parameters></connection></connections>
    val context = XlsbFormula.Context(sheets = Map(7 -> "Periods FY"))
    val wire = ok(XlsbConnections.binary("connections", source, context))
    val root = ok(XlsbConnections.fromBinary("connections", wire, context))
    val items = (root \\ "parameter").toVector
    val values = Vector("prompt", "string", "integer", "boolean", "double", "cell")
      .zip(items)
      .map((key, e) => e \@ key)
    assertEquals(values, Vector("Period?", "Prior", "-7", "1", "1.25", "'Periods FY'!$A$1:$A$5"))
    assert(XlsbConnections.binary("connections", source).isLeft)
  }
