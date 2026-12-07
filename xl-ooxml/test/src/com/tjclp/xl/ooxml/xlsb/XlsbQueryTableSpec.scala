package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import com.tjclp.xl.error.XLResult

class XlsbQueryTableSpec extends FunSuite:
  private def ok[A](r: XLResult[A]) = r.fold(e => fail(e.message), identity)
  test(
    "query table refresh layout retains unique field IDs, ListObject bindings and deleted fields"
  ) {
    val x =
      <queryTable name="Query_1" connectionId="4" headers="0" growShrinkType="overwriteClear" removeDataOnSave="1" backgroundRefresh="0"><queryTableRefresh nextId="17" fieldIdWrapped="1" unboundColumnsLeft="1" minimumVersion="3"><queryTableFields count="2"><queryTableField id="3" name="Revenue" tableColumnId="4"/><queryTableField id="5" name="Commission" dataBound="0" fillFormulas="1"/></queryTableFields><queryTableDeletedFields count="1"><deletedField name="Month"/></queryTableDeletedFields></queryTableRefresh></queryTable>
    val b = ok(XlsbQueryTable.write("range", x)); val back = ok(XlsbQueryTable.read("range", b))
    val rows = (back \\ "queryTableField").toVector
    assertEquals(rows.map(_ \@ "id"), Vector("3", "5"));
    assertEquals(rows(0) \@ "tableColumnId", "4")
    assertEquals((back \\ "deletedField").head \@ "name", "Month")
    assertEquals(back \@ "removeDataOnSave", "1");
    assertEquals(back \@ "growShrinkType", "overwriteClear")
    val bytes = ok(XlsbQueryTable.write("range", back)); assert(bytes.sameElements(b))
  }
  test("text connections retain UTF-8, escaped control delimiters and typed fixed-width fields") {
    val x =
      <connections><connection id="5" name="Ledger" type="6"><textPr sourceFile="data.txt" codePage="65001" decimal="," thousands="." comma="1" tab="0" delimiter="_x0000_" qualifier="singleQuote" firstRow="2"><textFields count="3"><textField/><textField type="text" position="8"/><textField type="YMD" position="22"/></textFields></textPr></connection></connections>
    val b = ok(XlsbConnections.binary("connections", x));
    val e = ok(XlsbConnections.fromBinary("connections", b))
    val text = (e \\ "textPr").head
    assertEquals(text \@ "codePage", "65001"); assertEquals(text \@ "delimiter", "_x0000_")
    assertEquals(
      (text \\ "textField").map(n => n \@ "type").toVector,
      Vector("general", "text", "YMD")
    )
    val bytes = ok(XlsbConnections.binary("connections", e)); assert(bytes.sameElements(b))
  }
