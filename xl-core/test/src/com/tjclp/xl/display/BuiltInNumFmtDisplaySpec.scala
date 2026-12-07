package com.tjclp.xl.display

import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.styles.numfmt.NumFmt
import munit.FunSuite

/**
 * GH-995: a style that names one of Excel's built-in number formats by id alone displays as Excel
 * shows that id. Ids 5, 6, 8, 13 and 15-20 were folded into Currency, Fraction, Date and Time.
 */
class BuiltInNumFmtDisplaySpec extends FunSuite:

  // 2023-03-15 06:00
  private val serial = CellValue.Number(BigDecimal("45000.25"))

  private def shown(id: Int, value: CellValue = serial): String =
    NumFmtFormatter.formatValue(value, NumFmt.fromId(id).getOrElse(fail(s"id $id unknown")))

  test("GH-995: date and time ids 15-20 display in Excel's own format") {
    assertEquals(shown(15), "15-Mar-23")
    assertEquals(shown(16), "15-Mar")
    assertEquals(shown(17), "Mar-23")
    assertEquals(shown(18), "6:00 AM")
    assertEquals(shown(19), "6:00:00 AM")
    assertEquals(shown(20), "6:00")
  }

  test("GH-995: currency ids 5-8 keep their decimals and parenthesized negatives") {
    val neg = CellValue.Number(BigDecimal("-1234.5"))
    assert(shown(5, neg).contains("($1,235)"), shown(5, neg))
    assert(shown(6, neg).contains("($1,235)"), shown(6, neg))
    assert(shown(8, neg).contains("($1,234.50)"), shown(8, neg))
    assert(shown(5, CellValue.Number(BigDecimal("1234.5"))).startsWith("$1,235"))
  }

  test("GH-995: the code-only ids read as their Excel code; xl's own named ids are unchanged") {
    assertEquals(NumFmt.fromId(15), Some(NumFmt.Custom("d-mmm-yy")))
    assertEquals(NumFmt.fromId(13), Some(NumFmt.Custom("# ??/??")))
    assertEquals(NumFmt.fromId(7), Some(NumFmt.Currency))
    assertEquals(NumFmt.fromId(14), Some(NumFmt.Date))
    assertEquals(NumFmt.fromId(21), Some(NumFmt.Time))
    assert(NumFmt.isBuiltInCode(15, "d-mmm-yy"))
    assert(!NumFmt.isBuiltInCode(164, "d-mmm-yy"))
  }
