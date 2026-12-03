package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.style.StyleIndex
import com.tjclp.xl.styles.{CellStyle, Dxf}
import com.tjclp.xl.styles.border.*
import com.tjclp.xl.styles.color.Color

class XlsbDiagonalDxfSpec extends FunSuite:
  private def ok[A](v: XLResult[A]): A = v.fold(e => fail(e.message), identity)
  test("native DXF diagonal side, up and down flags round-trip and combine over a base border") {
    val line = BorderSide(BorderStyle.DashDot, Color.Rgb(0xff2244aa))
    val delta = Dxf(border = Some(Border.none.withDiagonal(DiagonalBorder.up(line))))
    val bytes = ok(XlsbStyles.write(StyleIndex.empty, Vector(delta)))
    assertEquals(ok(XlsbDxfs.read("styles", bytes)), Vector(Some(delta)))
    val under = Border.none
      .withBottom(BorderSide(BorderStyle.Medium))
      .withDiagonal(DiagonalBorder.down(BorderSide(BorderStyle.Thin)))
    val result = delta.applyTo(CellStyle.default.withBorder(under)).border
    assertEquals(result.diagonal, DiagonalBorder.both(line));
    assertEquals(result.bottom, under.bottom)
  }
