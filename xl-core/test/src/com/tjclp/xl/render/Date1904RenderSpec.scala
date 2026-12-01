package com.tjclp.xl.render

import munit.FunSuite

import com.tjclp.xl.addressing.{CellRange, SheetName}
import com.tjclp.xl.cells.{CellValue, DateSystem}
import com.tjclp.xl.cf.CfOverlay
import com.tjclp.xl.macros.ref
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.sheets.styleSyntax.withCellStyle
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.color.ThemePalette
import com.tjclp.xl.styles.numfmt.NumFmt

/**
 * #970: the renderers draw a date-formatted serial in the date system they are given. 45656 is
 * 2028-12-31 in the 1904 system and 2024-12-30 in the 1900 system, which the overloads without a
 * system keep.
 */
class Date1904RenderSpec extends FunSuite:

  private val dateFmt = NumFmt.Custom("yyyy-mm-dd")
  // the sheet's cells show the year alone: a full date overflows the default column into `####`
  private val yearFmt = NumFmt.Custom("yyyy")
  private val serial = CellValue.Number(BigDecimal(45656))

  private val sheet = Sheet(SheetName.unsafe("S"))
    .put(ref"A1", serial)
    .put(ref"A2", CellValue.Formula("A1+1", Some(CellValue.Number(BigDecimal(45657)))))
    .withCellStyle(ref"A1", CellStyle.default.withNumFmt(yearFmt))
    .withCellStyle(ref"A2", CellStyle.default.withNumFmt(yearFmt))
  private val range = CellRange(ref"A1", ref"A2")

  test("renderedContent reads a serial in the given system") {
    assertEquals(
      RenderUtils.renderedContent(serial, dateFmt, DateSystem.Excel1904).text,
      "2028-12-31"
    )
    assertEquals(RenderUtils.renderedContent(serial, dateFmt).text, "2024-12-30")
    val cached = CellValue.Formula("A1+1", Some(CellValue.Number(BigDecimal(45657))))
    assertEquals(
      RenderUtils.renderedContent(cached, dateFmt, DateSystem.Excel1904).text,
      "2029-01-01"
    )
  }

  test("HTML and SVG draw a 1904 book's dates") {
    val html = HtmlRenderer.toHtml(
      sheet,
      range,
      includeStyles = true,
      includeComments = true,
      theme = ThemePalette.office,
      applyPrintScale = false,
      showLabels = false,
      overlay = CfOverlay.empty,
      dateSystem = DateSystem.Excel1904
    )
    assert(html.contains(">2028<") && html.contains(">2029<"), html)
    val svg = SvgRenderer.toSvg(
      sheet,
      range,
      includeStyles = true,
      theme = ThemePalette.office,
      showLabels = false,
      showGridlines = false,
      overlay = CfOverlay.empty,
      dateSystem = DateSystem.Excel1904
    )
    assert(svg.contains(">2028<") && svg.contains(">2029<"), svg)
  }

  test("the overloads without a system keep the 1900 reading") {
    assert(HtmlRenderer.toHtml(sheet, range).contains(">2024<"))
    assert(SvgRenderer.toSvg(sheet, range).contains(">2024<"))
  }
