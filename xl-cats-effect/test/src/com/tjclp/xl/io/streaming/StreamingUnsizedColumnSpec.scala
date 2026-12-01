package com.tjclp.xl.io.streaming

import java.io.{ByteArrayInputStream, ByteArrayOutputStream}
import java.nio.charset.StandardCharsets

import munit.FunSuite

import com.tjclp.xl.addressing.Column
import com.tjclp.xl.sheets.ColumnProperties
import com.tjclp.xl.styles.units.StyleId

/**
 * GH-1004: Excel opens a `<col>` without `width` at width 0, which hides the column. The streamed
 * `<cols>` rewrite gives an unsized column the width an unsized column already has, from the
 * source's `<sheetFormatPr>`, without `customWidth`.
 */
class StreamingUnsizedColumnSpec extends FunSuite:

  private def sheetXml(sheetFormatPr: String): String =
    s"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
       |<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
       |$sheetFormatPr<cols><col min="1" max="1" width="20" customWidth="1"/></cols>
       |<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
       |</worksheet>""".stripMargin

  private def transform(sheetFormatPr: String): String =
    val columns = Map(
      Column.from0(0) -> ColumnProperties(width = Some(20.0)),
      Column.from0(2) -> ColumnProperties(styleId = Some(StyleId(1)))
    )
    val out = new ByteArrayOutputStream()
    StreamingTransform.transformWorksheetWithMetadata(
      new ByteArrayInputStream(sheetXml(sheetFormatPr).getBytes(StandardCharsets.UTF_8)),
      out,
      Map.empty,
      StreamingTransform.WorksheetMetadata(columns = columns)
    )
    out.toString("UTF-8")

  private def colC(xml: String): String =
    """<col [^>]*min="3"[^>]*>""".r.findFirstIn(xml).getOrElse(fail(s"no col C: $xml"))

  test("GH-1004: a streamed style-only column is written at Excel's unsized width") {
    val col = colC(transform(""))
    assert(col.contains("width=\"9.140625\""), col)
    assert(!col.contains("customWidth"), col)
    assert(col.contains("style=\"1\""), col)
  }

  test("GH-1004: the streamed unsized width follows the source's defaultColWidth") {
    val col = colC(transform("""<sheetFormatPr defaultColWidth="12.5" defaultRowHeight="15"/>"""))
    assert(col.contains("width=\"12.5\""), col)
  }

  test("GH-1004: the streamed unsized width follows the source's baseColWidth") {
    val col = colC(transform("""<sheetFormatPr baseColWidth="10" defaultRowHeight="16"/>"""))
    assert(col.contains("width=\"11.42578125\""), col)
  }
