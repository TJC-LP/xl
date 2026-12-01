package com.tjclp.xl.render

import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.api.*
import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.macros.ref
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.sheets.syntax.*
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.color.Color
import com.tjclp.xl.styles.fill.Fill
import munit.FunSuite

/**
 * GH-1003: a position with no cell record shows its row's default style, else its column's, the way
 * Excel draws an empty cell in a formatted row or column. A cell that has a record keeps its own
 * style, even none.
 */
class AxisStyleRenderSpec extends FunSuite:

  private val yellow = CellStyle.default.withFill(Fill.Solid(Color.fromRgb(255, 255, 0)))
  private val blue = CellStyle.default.withFill(Fill.Solid(Color.fromRgb(0, 0, 255)))

  /** Row 5 yellow, column C blue; no cell records at all. */
  private val base: Sheet =
    Sheet("Data").withRowStyle(ref"A5".row, yellow).withColumnStyle(ref"C1".col, blue)

  private val range = CellRange(ref"A1", ref"D6")

  private def styleAt(s: Sheet, r: ARef): Option[CellStyle] =
    s.effectiveStyleId(r).flatMap(s.styleRegistry.get)

  test("GH-1003: effectiveStyleId falls back to the row style, then the column style") {
    assertEquals(styleAt(base, ref"B5"), Some(yellow))
    assertEquals(styleAt(base, ref"C5"), Some(yellow), "the row wins where both apply")
    assertEquals(styleAt(base, ref"C9"), Some(blue))
    assertEquals(base.effectiveStyleId(ref"B2"), None)
  }

  test("GH-1003: a cell record keeps its own style, even none") {
    val s = base.put(Cell(ref"B5", CellValue.Number(BigDecimal(1))))
    assertEquals(s.effectiveStyleId(ref"B5"), None)
  }

  test("GH-1003: HTML draws an empty position in a styled row with the row's fill") {
    val html = base.toHtml(range)
    assert(html.toUpperCase.contains("#FFFF00"), s"row 5 must be yellow: $html")
    assert(html.toUpperCase.contains("#0000FF"), s"column C must be blue: $html")
  }

  test("GH-1003: SVG draws an empty position in a styled row or column with its fill") {
    val svg = base.toSvg(range).toUpperCase
    assert(svg.contains("#FFFF00"), "row 5 must be yellow")
    assert(svg.contains("#0000FF"), "column C must be blue")
  }

  test("GH-1003: a sheet with no row or column styles renders as before") {
    val plain = Sheet("Data")
    val withDefault = Sheet("Data").withColumnStyle(ref"C1".col, CellStyle.default)
    assertEquals(withDefault.toHtml(range), plain.toHtml(range))
    assertEquals(withDefault.toSvg(range), plain.toSvg(range))
  }

  test("GH-1003: an unstyled record in a styled row is not painted with the row's fill") {
    val s = Sheet("Data")
      .withRowStyle(ref"A5".row, yellow)
      .put(Cell(ref"A5", CellValue.Number(BigDecimal(1))))
    assertEquals(styleAt(s, ref"A5"), None)
    assertEquals(styleAt(s, ref"B5"), Some(yellow))
  }
