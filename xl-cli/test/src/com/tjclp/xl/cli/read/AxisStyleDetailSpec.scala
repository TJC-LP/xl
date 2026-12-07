package com.tjclp.xl.cli.read

import cats.effect.unsafe.implicits.global
import munit.FunSuite

import com.tjclp.xl.{Sheet, Workbook}
import com.tjclp.xl.api.*
import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.macros.ref
import com.tjclp.xl.sheets.syntax.*
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.color.Color
import com.tjclp.xl.styles.fill.Fill

/**
 * GH-1003: `cell` on a position with no record reports its row's default style, else its column's,
 * as Excel shows it; a record keeps its own style, even none.
 */
class AxisStyleDetailSpec extends FunSuite:

  private val yellow = CellStyle.default.withFill(Fill.Solid(Color.fromRgb(255, 255, 0)))
  private val blue = CellStyle.default.withFill(Fill.Solid(Color.fromRgb(0, 0, 255)))

  private val sheet: Sheet =
    Sheet("S")
      .withRowStyle(ref"A5".row, yellow)
      .withColumnStyle(ref"C1".col, blue)
      .put(Cell(ref"A5", CellValue.Number(BigDecimal(1))))

  private def styleAt(a: com.tjclp.xl.addressing.ARef): Option[CellStyle] =
    new InMemorySource(Workbook(Vector(sheet)))
      .detail(sheet.name, a, withStyle = true)
      .unsafeRunSync()
      .record
      .style

  test("GH-1003: cell on an empty position in a styled row reports the row style") {
    assertEquals(styleAt(ref"C5"), Some(yellow))
  }

  test("GH-1003: cell on an empty position in a styled column reports the column style") {
    assertEquals(styleAt(ref"C9"), Some(blue))
  }

  test("GH-1003: a record with no style keeps none, and an unstyled position stays unstyled") {
    assertEquals(styleAt(ref"A5"), None)
    assertEquals(styleAt(ref"B2"), None)
  }
