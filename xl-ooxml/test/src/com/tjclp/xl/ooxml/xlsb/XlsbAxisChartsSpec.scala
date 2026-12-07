package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import scala.xml.{Elem, XML}
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.sheets.{CellStore, Sheet}
import com.tjclp.xl.workbooks.Workbook

class XlsbAxisChartsSpec extends FunSuite:
  private val n = SheetName.unsafe("Data")
  private def wb(pairs: (Int, Int)*) = Workbook(
    Vector(
      Sheet(n, CellStore.from(pairs.map((r, v) => Cell(ARef.from0(0, r), CellValue.Number(v)))))
    )
  )
  private def chart(formula: String) = XML.loadString(
    s"""<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:vendor="urn:opaque">
    <c:chart><c:plotArea><c:scatterChart><c:ser><c:yVal><c:numRef><c:f>$formula</c:f><c:numCache>
    <c:formatCode>0.00</c:formatCode><c:ptCount val="3"/><c:pt idx="0" vendor:id="original"><c:v>20</c:v></c:pt>
    <c:pt idx="2"><c:v>50</c:v></c:pt><c:extLst><c:ext uri="op"><vendor:marker/></c:ext></c:extLst>
    </c:numCache></c:numRef></c:yVal></c:ser></c:scatterChart></c:plotArea></c:chart></c:chartSpace>"""
  )
  private def vals(e: Elem) = (e \\ "pt").map(x => (x \@ "idx", (x \ "v").text)).toList
  test(
    "preserved scatter chart range and its numerical cache follow a row insert without losing custom DrawingML"
  ) {
    val original = chart("Data!$A$2:$A$4")
    val before = wb(1 -> 20, 3 -> 50); val after = wb(1 -> 21, 2 -> 25, 4 -> 50)
    val edit = XlsbFormulaGridEdit.Edit("Data", XlsbFormulaGridEdit.Axis.Rows, 2, 1)
    val out = XlsbAxisCharts.patch(original, original, before, after, Vector(edit), Map.empty)
    assertEquals((out \\ "f").text, "Data!$A$2:$A$5")
    assertEquals(vals(out), List("0" -> "21", "1" -> "25", "3" -> "50"))
    assertEquals((out \\ "ptCount").head \@ "val", "4")
    assertEquals((out \\ "formatCode").text, "0.00")
    assertEquals((out \\ "marker").size, 1)
    assertEquals((out \\ "pt").head.attribute("urn:opaque", "id").map(_.text), Some("original"))
    val alreadyUpdated = chart("Data!$A$2:$A$5")
    assertEquals(
      (XlsbAxisCharts
        .patch(original, alreadyUpdated, before, after, Vector(edit), Map.empty) \\ "f").text,
      "Data!$A$2:$A$5"
    )
  }
  test(
    "a source formula with unchanged extent refreshes changed values while a dead range drops its cache"
  ) {
    val original = chart("Data!$A$2:$A$4")
    val before = wb(1 -> 20, 3 -> 50)
    val unrelated = XlsbFormulaGridEdit.Edit("Data", XlsbFormulaGridEdit.Axis.Rows, 12, 1)
    val updated =
      XlsbAxisCharts.patch(original, original, before, wb(1 -> 24), Vector(unrelated), Map.empty)
    assertEquals((updated \\ "f").text, "Data!$A$2:$A$4")
    assertEquals(vals(updated), List("0" -> "24"))
    val deleted = XlsbAxisCharts.patch(
      original,
      original,
      before,
      wb(),
      Vector(unrelated.copy(first = 1, delta = -3)),
      Map.empty
    )
    assertEquals((deleted \\ "f").text, "#REF!")
    assert((deleted \\ "numCache").isEmpty)
  }
