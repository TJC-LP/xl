package com.tjclp.xl.sheets

import com.tjclp.xl.render.TextMeasure
import com.tjclp.xl.styles.font.Font

/**
 * Column widths in Excel's units (#975). A stored `<col width>` counts characters of the workbook's
 * Normal font's widest digit plus 5 px of cell padding; ECMA-376 §18.3.1.13 turns it into pixels
 * and back at that font's digit width. Calibri 11, Excel's default Normal font, has a 7 px digit,
 * which is what a workbook of unknown font gets.
 */
private[xl] object ColumnUnits:

  /** Cell padding in px: 2 left margin + 2 right margin + 1 gridline (OOXML/POI convention). */
  private val PaddingPx = 5.0

  /** Excel's stock `baseColWidth` (characters) of a sheet that states none. */
  private val StockBaseColWidth = 8

  /** The digit width in px of `normal` (the workbook's Normal font), Calibri 11's when unknown. */
  def digitPx(normal: Option[Font]): Int =
    normal.flatMap(TextMeasure.maxDigitWidthPx).getOrElse(TextMeasure.CalibriDigitPx)

  /**
   * What CELL("width") reports for a stored column width: the pixels the stored width draws at,
   * back to whole characters, rounding to the nearest (observed in Excel for Mac for Calibri 11:
   * 9.33 → 9, 9.5 → 10).
   */
  def characters(stored: Double, digitPx: Int): Int =
    val dw = digitPx.toDouble
    val pixels = math.floor((256 * stored + math.floor(128.0 / dw)) / 256 * dw)
    math.max(0, math.floor((pixels - PaddingPx) / dw + 0.5)).toInt

  /**
   * What CELL("width") reports for a column with no stored width and no `defaultColWidth`: the
   * column Excel draws for `baseColWidth` characters (8 when the sheet states none), whose pixel
   * width rounds up to a multiple of 8 (64 px for 8 characters of Calibri 11, i.e. 8.43 → 8).
   */
  def unsizedCharacters(baseColWidth: Option[Int], digitPx: Int): Int =
    val dw = digitPx.toDouble
    val px = math.ceil((baseColWidth.getOrElse(StockBaseColWidth) * dw + PaddingPx) / 8.0) * 8.0
    math.max(0, math.floor((px - PaddingPx) / dw + 0.5)).toInt
