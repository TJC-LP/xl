package com.tjclp.xl.sheets

import java.time.LocalDate

import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.api.*
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.codec.CellCodec.given
import com.tjclp.xl.macros.ref
import com.tjclp.xl.patch.Patch
import com.tjclp.xl.sheets.syntax.*
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.fill.Fill
import com.tjclp.xl.styles.color.Color
import com.tjclp.xl.styles.font.Font
import com.tjclp.xl.styles.numfmt.NumFmt
import munit.FunSuite

/**
 * GH-1002: a cell newly created in a row or column that has a default style takes that style, the
 * way Excel formats a value typed into a formatted row or column: the row's style when the row has
 * one, else the column's. A cell that already exists keeps its own style, even none.
 */
class AxisStyleInheritanceSpec extends FunSuite:

  private val bold = CellStyle.default.withFont(Font.default.withBold(true))
  private val currency = CellStyle.default.withNumFmt(NumFmt.Currency)
  private val yellow = CellStyle.default.withFill(Fill.Solid(Color.fromRgb(255, 255, 0)))

  /** Column C currency, row 5 yellow. */
  private val base: Sheet =
    Sheet("Data").withColumnStyle(ref"C1".col, currency).withRowStyle(ref"A5".row, yellow)

  private def styleAt(sheet: Sheet, ref: ARef): Option[CellStyle] =
    sheet.cells.get(ref).flatMap(_.styleId).flatMap(sheet.styleRegistry.get)

  test("GH-1002: put(ref, CellValue) in a styled column takes the column style") {
    val s = base.put(ref"C7", CellValue.Number(BigDecimal(100)))
    assertEquals(styleAt(s, ref"C7"), Some(currency))
  }

  test("GH-1002: a styled row wins over a styled column; an unstyled position stays unstyled") {
    val s = base
      .put(ref"C5", CellValue.Number(BigDecimal(1)))
      .put(ref"A5", CellValue.Number(BigDecimal(2)))
      .put(ref"A7", CellValue.Number(BigDecimal(3)))
    assertEquals(styleAt(s, ref"C5"), Some(yellow))
    assertEquals(styleAt(s, ref"A5"), Some(yellow))
    assertEquals(s.cells.get(ref"A7").flatMap(_.styleId), None)
  }

  test("GH-1002: an existing cell keeps its own style, including none") {
    val withPlain = Sheet("Data")
      .put(ref"C7", CellValue.Number(BigDecimal(1)))
      .withColumnStyle(ref"C1".col, currency)
    val rewritten = withPlain.put(ref"C7", CellValue.Number(BigDecimal(2)))
    assertEquals(rewritten.cells.get(ref"C7").flatMap(_.styleId), None)

    val withBold = Sheet("Data").put(ref"C7", 1, bold).withColumnStyle(ref"C1".col, currency)
    assertEquals(styleAt(withBold.put(ref"C7", 2), ref"C7"), Some(bold))
  }

  test("GH-1002: the typed single put, varargs put and putTyped inherit") {
    val single = base.put(ref"C7", 100)
    assertEquals(styleAt(single, ref"C7"), Some(currency))
    val batch = base.put(ref"C8" -> 1, ref"B5" -> 2, ref"B9" -> 3)
    assertEquals(styleAt(batch, ref"C8"), Some(currency))
    assertEquals(styleAt(batch, ref"B5"), Some(yellow))
    assert(
      styleAt(batch, ref"B9").forall(_ == CellStyle.default),
      s"B9: ${styleAt(batch, ref"B9")}"
    )
    val typed = base.putTyped(ref"C9" -> 1, ref"D5" -> 2)
    assertEquals(styleAt(typed, ref"C9"), Some(currency))
    assertEquals(styleAt(typed, ref"D5"), Some(yellow))
  }

  test("GH-1002: a codec's number format merges into the inherited style") {
    val s = Sheet("Data").withColumnStyle(ref"C1".col, bold).put(ref"C7", LocalDate.of(2026, 3, 15))
    val style = styleAt(s, ref"C7").getOrElse(fail("C7 has no style"))
    assert(style.font.bold, s"column bold lost: $style")
    assertEquals(style.numFmt, NumFmt.Date)
  }

  test(
    "GH-1002: an explicit style on put merges over the inherited one, as over an existing cell's"
  ) {
    // put(ref, value, style) keeps the base's number format when `style` has General, the rule it
    // applies to an existing cell; a new cell's base is now its column's style
    val s = base.put(ref"C7", 100, bold)
    assertEquals(styleAt(s, ref"C7"), Some(bold.withNumFmt(NumFmt.Currency)))
    val pct = CellStyle.default.withNumFmt(NumFmt.Percent)
    assertEquals(styleAt(base.put(ref"C8", 1, pct), ref"C8"), Some(pct))
  }

  test("GH-1002: Patch.Put and PutArray inherit") {
    val s = base
      .put(Patch.Put(ref"C7", CellValue.Number(BigDecimal(1))))
      .put(Patch.PutArray(ref"C10", Vector(Vector(CellValue.Number(BigDecimal(2))))))
    assertEquals(styleAt(s, ref"C7"), Some(currency))
    assertEquals(styleAt(s, ref"C10"), Some(currency))
  }

  test("GH-1002: putRange, fillBy, tabulate, putRow and putCol inherit") {
    val range = CellRange(ref"B5", ref"C6")
    val n = (i: Int) => CellValue.Number(BigDecimal(i))
    val putRange =
      base.putRange(range, Vector(n(1), n(2), n(3), n(4))).fold(e => fail(e.toString), identity)
    val filled = base.fillBy(range)((_, _) => n(1))
    val tabulated = base.tabulate(range)((_, _) => n(1))
    for s <- List(putRange, filled, tabulated) do
      assertEquals(styleAt(s, ref"B5"), Some(yellow))
      assertEquals(styleAt(s, ref"C5"), Some(yellow))
      assertEquals(styleAt(s, ref"C6"), Some(currency))
      assertEquals(s.cells.get(ref"B6").flatMap(_.styleId), None)
    val row =
      base.putRow(ref"A5".row, ref"A1".col, Vector(n(1))).fold(e => fail(e.toString), identity)
    assertEquals(styleAt(row, ref"A5"), Some(yellow))
    val col =
      base.putCol(ref"C1".col, ref"A8".row, Vector(n(1))).fold(e => fail(e.toString), identity)
    assertEquals(styleAt(col, ref"C8"), Some(currency))
  }

  test("GH-1002: withValues inherits for references that had no cell") {
    val existing = base.put(ref"C2", CellValue.Number(BigDecimal(0)), CellStyle.default)
    val s = existing.withValues(
      IArray(ref"C2", ref"C3", ref"A9"),
      IArray(
        CellValue.Number(BigDecimal(1)),
        CellValue.Number(BigDecimal(2)),
        CellValue.Number(BigDecimal(3))
      )
    )
    assertEquals(styleAt(s, ref"C3"), Some(currency))
    assertEquals(s.cells.get(ref"A9").flatMap(_.styleId), None)
    assertEquals(s.cells.get(ref"C2").map(_.value), Some(CellValue.Number(BigDecimal(1))))
    assertEquals(
      s.cells.get(ref"C2").flatMap(_.styleId),
      existing.cells.get(ref"C2").flatMap(_.styleId)
    )
  }

  test("GH-1002: inheritedStyleId reads row first, then column") {
    assertEquals(base.inheritedStyleId(ref"C5"), base.getRowProperties(ref"A5".row).styleId)
    assertEquals(base.inheritedStyleId(ref"C9"), base.getColumnProperties(ref"C1".col).styleId)
    assertEquals(base.inheritedStyleId(ref"B9"), None)
  }

  test("GH-1002: a Formatted value's number format merges into the inherited style") {
    val s = Sheet("Data")
      .withColumnStyle(ref"C1".col, bold)
      .put(
        ref"C7",
        com.tjclp.xl.formatted.Formatted(CellValue.Number(BigDecimal(1234.5)), NumFmt.Currency)
      )
    assertEquals(styleAt(s, ref"C7"), Some(bold.withNumFmt(NumFmt.Currency)))
  }

  test(
    "GH-1002: a merged number format drops a read style's numFmtId, so it is not written as General"
  ) {
    // a style read from a file carries numFmtId Some(0) for General; the writer prefers the id
    val readBold = bold.withNumFmtId(0, NumFmt.General)
    val s = Sheet("Data")
      .withColumnStyle(ref"C1".col, readBold)
      .put(
        ref"C7",
        com.tjclp.xl.formatted.Formatted(CellValue.Number(BigDecimal(5)), NumFmt.Currency)
      )
    val style = styleAt(s, ref"C7").getOrElse(fail("no style"))
    assertEquals(style.numFmt, NumFmt.Currency)
    assertEquals(style.numFmtId, None)
  }

  test("GH-1002: the range helpers replace an existing record outright, as before") {
    // only a position with no cell inherits; an existing unstyled cell stays unstyled
    val n = (i: Int) => CellValue.Number(BigDecimal(i))
    val existing = base.put(com.tjclp.xl.cells.Cell(ref"C7", n(0)))
    val range = CellRange(ref"C7", ref"C8")
    val putRange =
      existing.putRange(range, Vector(n(1), n(2))).fold(e => fail(e.toString), identity)
    val filled = existing.fillBy(range)((_, _) => n(1))
    val tabulated = existing.tabulate(range)((_, _) => n(1))
    val col =
      existing
        .putCol(ref"C1".col, ref"A7".row, Vector(n(1), n(2)))
        .fold(e => fail(e.toString), identity)
    for s <- List(putRange, filled, tabulated, col) do
      assertEquals(s.cells.get(ref"C7").flatMap(_.styleId), None)
      assertEquals(styleAt(s, ref"C8"), Some(currency))
  }

  test("GH-1002: a full copy keeps an unstyled source unstyled; a values-only copy inherits") {
    given com.tjclp.xl.ops.FormulaSupport = com.tjclp.xl.ops.FormulaSupport.textOnly
    val src = base.put(com.tjclp.xl.cells.Cell(ref"A1", CellValue.Number(BigDecimal(5))))
    val from = CellRange(ref"A1", ref"A1")
    val to = CellRange(ref"C7", ref"C7")
    def copy(valuesOnly: Boolean): Sheet =
      SheetEdits
        .copyRangeReporting(src, src, from, to, valuesOnly)
        .fold(e => fail(e.toString), _._1)
    assertEquals(copy(valuesOnly = false).cells.get(ref"C7").flatMap(_.styleId), None)
    assertEquals(styleAt(copy(valuesOnly = true), ref"C7"), Some(currency))
  }

  test("GH-1002: a date or percent typed into a new cell of a currency column takes its own kind") {
    // Excel switches a new cell in a currency column to a date when a date is typed, and to a
    // percent for a percent; a plain number keeps the column's currency
    val date = base.put(ref"C7", LocalDate.of(2026, 3, 15))
    assertEquals(styleAt(date, ref"C7").map(_.numFmt), Some(NumFmt.Date))
    val pct = base.put(
      ref"C8",
      com.tjclp.xl.formatted.Formatted(CellValue.Number(BigDecimal("0.5")), NumFmt.Percent)
    )
    assertEquals(styleAt(pct, ref"C8").map(_.numFmt), Some(NumFmt.Percent))
    assertEquals(styleAt(base.put(ref"C9", 5), ref"C9").map(_.numFmt), Some(NumFmt.Currency))
    val typed = base.putTyped(ref"C10" -> LocalDate.of(2026, 3, 15))
    assertEquals(styleAt(typed, ref"C10").map(_.numFmt), Some(NumFmt.Date))
  }

  test("GH-1002: a currency amount typed into a new cell of a date or percent column is currency") {
    // Excel shows $100 typed into a date column as $100.00, not as a 1900 date (nor 10000%)
    val money = com.tjclp.xl.formatted.Formatted(CellValue.Number(BigDecimal(100)), NumFmt.Currency)
    for axis <- List(
        NumFmt.Date,
        NumFmt.Custom("d-mmm-yy"),
        NumFmt.Percent,
        NumFmt.Custom("0.0%")
      )
    do
      val s = Sheet("Data").withColumnStyle(ref"C1".col, CellStyle.default.withNumFmt(axis))
      assertEquals(
        styleAt(s.put(ref"C7", money), ref"C7").map(_.numFmt),
        Some(NumFmt.Currency),
        axis.toString
      )
  }

  test(
    "GH-1002: a plain number or a custom currency column is not displaced by currency or Decimal"
  ) {
    // BigDecimal infers Decimal: a plain number keeps the currency column's format
    assertEquals(
      styleAt(base.put(ref"C9", BigDecimal("5.25")), ref"C9").map(_.numFmt),
      Some(NumFmt.Currency)
    )
    val money = com.tjclp.xl.formatted.Formatted(CellValue.Number(BigDecimal(100)), NumFmt.Currency)
    for code <- List("\"$\"#,##0.00", "[$€-407]#,##0.00", "_(\"$\"* #,##0.00_)") do
      val custom = CellStyle.default.withNumFmt(NumFmt.Custom(code))
      val s = Sheet("Data").withColumnStyle(ref"C1".col, custom).put(ref"C7", money)
      assertEquals(styleAt(s, ref"C7"), Some(custom), code)
  }

  test("GH-1002: a date typed into a date column keeps the column's date format") {
    val dMmmYy = CellStyle.default.withNumFmt(NumFmt.Custom("d-mmm-yy"))
    val s =
      Sheet("Data").withColumnStyle(ref"C1".col, dMmmYy).put(ref"C7", LocalDate.of(2026, 3, 15))
    assertEquals(styleAt(s, ref"C7"), Some(dMmmYy))
  }

  test("GH-1002: an existing currency cell keeps the General-only rule for an inferred date") {
    val s = Sheet("Data").put(ref"C7", 1, currency).put(ref"C7", LocalDate.of(2026, 3, 15))
    assertEquals(styleAt(s, ref"C7").map(_.numFmt), Some(NumFmt.Currency))
  }
