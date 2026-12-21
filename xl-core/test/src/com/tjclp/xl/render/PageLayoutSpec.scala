package com.tjclp.xl.render

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.macros.ref
import com.tjclp.xl.render.PageLayout.{Options, Order, Plan}
import com.tjclp.xl.sheets.{
  ColumnProperties,
  PageMargins,
  PageSetup,
  PaperSize,
  PrintOptions,
  RepeatColumns,
  RowProperties,
  Sheet
}
import munit.FunSuite

class PageLayoutSpec extends FunSuite:
  private def checked[A](result: XLResult[A]): A = result.fold(err => fail(err.toString), identity)
  private def plan(sheet: Sheet, opts: Options = Options()): Plan = checked(
    PageLayout.plan(sheet, opts)
  )
  private def grid(setup: PageSetup): Sheet = Sheet("Grid").copy(pageSetup = Some(setup))
  private val area = CellRange(ref"A1", ref"O68")
  private val setup = PageSetup(
    printArea = Some(area),
    paperSize = Some(PaperSize.A4),
    repeatRows = Some(1 -> 2),
    repeatColumns = Some(checked(RepeatColumns.parse("A:B")))
  )
  private val fixture =
    grid(setup).copy(defaultColumnWidth = Some(11.0), defaultRowHeight = Some(15.0))

  test("A4 with repeated titles tiles the print area in down-then-over order") {
    val result = plan(fixture)
    assertEquals(
      result.pages.map(_.range.toA1),
      Vector(
        "A1:G48",
        "A49:G68",
        "H1:L48",
        "H49:L68",
        "M1:O48",
        "M49:O68"
      )
    )
    assertEquals(result.pages.map(_.number), (1 to 6).toVector)
    assertEquals(result.pages(0).titleRows, None)
    assertEquals(result.pages(0).titleColumns, None)
    assertEquals(result.pages(3).titleRows, Some(ref"A1".row -> ref"A2".row))
    assertEquals(result.pages(3).titleColumns, Some(ref"A1".col -> ref"B1".col))
    assertEqualsDouble(result.pages(3).content.width, 7 * 93 * 0.75, 1e-8)
    assertEqualsDouble(result.pages(3).content.height, 22 * 15.0, 1e-8)
    assertEquals(
      plan(fixture, Options(order = Order.OverThenDown)).pages.map(_.range.toA1),
      Vector("A1:G48", "H1:L48", "M1:O48", "A49:G68", "H49:L68", "M49:O68")
    )
  }

  test("manual breaks win even when a hidden row or column follows the break") {
    val sheet = grid(setup.copy(printArea = Some(CellRange(ref"A1", ref"E6"))))
      .setRowProperties(ref"A3".row, RowProperties(hidden = true))
      .setColumnProperties(ref"C1".col, ColumnProperties(hidden = true))
    val result = plan(
      sheet,
      Options(breakAfterRows = Set(ref"A2".row, ref"A3".row), breakAfterColumns = Set(ref"C1".col))
    )
    assertEquals(result.pages.map(_.range.toA1), Vector("A1:B2", "A4:B6", "D1:E2", "D4:E6"))
    assertEqualsDouble(result.pages(3).content.width, 4 * 54.0, 1e-8)
    assertEqualsDouble(result.pages(3).content.height, 5 * 15.0, 1e-8)
  }

  test("explicit area overrides the print area and repeats only preceding titles") {
    val page = plan(fixture, Options(area = Some(CellRange(ref"B5", ref"D8")))).pages(0)
    assertEquals(page.range.toA1, "B5:D8")
    assertEquals(page.titleColumns, Some(ref"A1".col -> ref"A1".col))
    assertEquals(page.titleRows, Some(ref"A1".row -> ref"A2".row))
    assertEqualsDouble(page.content.width, 4 * 93 * 0.75, 1e-8)
  }

  test("fit finds the largest whole percent, never enlarges and respects explicit scale") {
    val wide = PageSetup(
      printArea = Some(CellRange(ref"A1", ref"J60")),
      fitToWidth = Some(1),
      fitToHeight = Some(0)
    )
    // 511.2 points available for ten 54-point columns.
    val result = plan(grid(wide))
    assertEquals(result.scalePercent, 94)
    assertEquals(result.pages.size, 2)
    assertEquals(plan(grid(wide.copy(fitToHeight = Some(1)))).scalePercent, 76)
    assertEquals(plan(grid(wide.copy(fitToPage = Some(false), scale = 125))).scalePercent, 125)
    assertEquals(
      plan(grid(wide.copy(printArea = Some(CellRange(ref"A1", ref"B2"))))).scalePercent,
      100
    )
    assertEquals(
      plan(
        grid(wide.copy(fitToPage = Some(true), fitToWidth = None, fitToHeight = None))
      ).scalePercent,
      76
    )
  }

  test("GH-686: an omitted fit count means one page even when the other count is zero") {
    val tall = PageSetup(printArea = Some(CellRange(ref"A1", ref"J60")))
    val wide = tall.copy(printArea = Some(CellRange(ref"A1", ref"J20")))
    val fits = Vector(
      tall.copy(fitToWidth = Some(1)),
      wide.copy(fitToHeight = Some(1)),
      tall.copy(fitToWidth = Some(0)),
      wide.copy(fitToHeight = Some(0))
    )
    val results = fits.map(s => plan(grid(s)))
    assertEquals(results.map(_.scalePercent), Vector(76, 94, 76, 94))
    assert(results.forall(_.pages.size == 1))
  }

  test("GH-686: fit ignores manual breaks on both axes, fixed scale honors them") {
    val settings = PageSetup(
      printArea = Some(CellRange(ref"A1", ref"J60")),
      fitToWidth = Some(1),
      fitToHeight = Some(0)
    )
    val breaks = Options(breakAfterRows = Set(ref"A5".row), breakAfterColumns = Set(ref"C1".col))
    assertEquals(plan(grid(settings), breaks), plan(grid(settings)))
    val fixed = settings.copy(fitToPage = Some(false), scale = 75)
    assertEquals(
      plan(grid(fixed), breaks).pages.map(_.range.toA1),
      Vector("A1:C5", "A6:C60", "D1:J5", "D6:J60")
    )
  }

  test("landscape paper centers headings, titles and body between the reserved margins") {
    val opts = PrintOptions(Some(true), Some(true), Some(true), Some(true))
    val sheet = grid(setup.copy(orientation = Some("landscape"), printOptions = opts))
    val result = plan(
      sheet,
      Options(area = Some(CellRange(ref"D4", ref"E5")), headerHeight = 54, footerHeight = 80)
    )
    val box = result.printable
    val content = result.pages(0).content
    assertEqualsDouble(result.paper.width, 297 * 72 / 25.4, 1e-8)
    assertEqualsDouble(result.paper.height, 210 * 72 / 25.4, 1e-8)
    assertEqualsDouble(box.y, 75.6, 1e-8)
    assertEqualsDouble(box.height, result.paper.height - 75.6 - 101.6, 1e-8)
    assertEqualsDouble(content.width, 4 * 54 + 30.0, 1e-8)
    assertEqualsDouble(content.height, 4 * 15 + 18.0, 1e-8)
    assertEqualsDouble(content.x, box.x + (box.width - content.width) / 2, 1e-8)
    assertEqualsDouble(content.y, box.y + (box.height - content.height) / 2, 1e-8)
    assertEquals(result.printOptions, opts)
  }

  test("empty, fully hidden and used ranges") {
    val blank = Sheet("Data")
    assert(plan(blank).pages.isEmpty)
    val sheet = blank.put(Cell(ref"C3", CellValue.Text("data")))
    assertEquals(plan(sheet).pages.map(_.range.toA1), Vector("C3:C3"))
    assert(plan(sheet.setRowProperties(ref"C3".row, RowProperties(hidden = true))).pages.isEmpty)
    assert(
      plan(sheet.setColumnProperties(ref"C3".col, ColumnProperties(hidden = true))).pages.isEmpty
    )
  }

  test("invalid inputs, oversized cells, impossible titles and excessive plans fail safely") {
    assert(PageLayout.plan(grid(setup.copy(margins = Some(PageMargins(left = 9))))).isLeft)
    assert(PageLayout.plan(grid(setup.copy(fitToWidth = Some(-1)))).isLeft)
    assert(PageLayout.plan(fixture, Options(headerHeight = Double.NaN)).isLeft)
    assert(PageLayout.plan(fixture, Options(breakAfterRows = Set(Row.from0(-1)))).isLeft)
    assert(
      PageLayout.plan(fixture, Options(area = Some(CellRange(ARef.from0(-1, 0), ref"B2")))).isLeft
    )
    assert(
      PageLayout
        .plan(fixture.setColumnProperties(ref"B1".col, ColumnProperties(width = Some(250.0))))
        .isLeft
    )
    assert(PageLayout.plan(grid(setup.copy(repeatRows = Some(1 -> 48)))).isLeft)
    val large = CellRange(ref"A1", ARef(Column.from0(Column.MaxIndex0), Row.from0(5000)))
    assert(PageLayout.plan(grid(setup.copy(printArea = Some(large)))).isLeft)
  }

  test("plans are deterministic, fit the printable box and cover each visible body cell once") {
    for
      scale <- List(25, 70, 100, 175, 250)
      order <- Order.values
    do
      val sheet = grid(setup.copy(scale = scale))
        .setColumnProperties(ref"E1".col, ColumnProperties(hidden = true))
        .setRowProperties(ref"A4".row, RowProperties(hidden = true))
      val opts = Options(
        breakAfterRows = Set(ref"A7".row),
        breakAfterColumns = Set(ref"F1".col),
        order = order
      )
      val result = plan(sheet, opts)
      assertEquals(plan(sheet, opts), result)
      val box = result.printable
      result.pages.foreach { page =>
        val c = page.content
        assert(c.x >= box.x && c.y >= box.y)
        assert(c.x + c.width <= box.x + box.width + 1e-8)
        assert(c.y + c.height <= box.y + box.height + 1e-8)
        assert(page.titleRows.forall(_._2.index0 < page.range.rowStart.index0))
        assert(page.titleColumns.forall(_._2.index0 < page.range.colStart.index0))
      }
      val visible = area.cells.filter(c => c.row.index0 != 3 && c.col.index0 != 4)
      visible.foreach(c => assertEquals(result.pages.count(_.range.contains(c)), 1))
  }

  test("an exactly fitting row of columns uses the whole width at 72 percent") {
    val settings = PageSetup(
      scale = 72,
      margins = Some(PageMargins(left = 0.5, right = 0.5)),
      printArea = Some(CellRange(ref"A1", ref"J1"))
    )
    val sheet = grid(settings).copy(defaultColumnWidth = Some(11.875))
    val fixed = plan(sheet)
    val fitted = plan(sheet.withPageSetup(settings.copy(fitToWidth = Some(1))))
    assertEquals((fixed.pages.size, fitted.scalePercent), (1, 72))
    assertEqualsDouble(fixed.pages(0).content.width, 540, 1e-9)
    assertEquals(plan(sheet.withPageSetup(settings.copy(scale = 73))).pages.size, 2)
  }

  test("a negative title size cannot shrink printed content below zero") {
    val sheet = grid(PageSetup(repeatRows = Some(1 -> 1)))
      .setRowProperties(ref"A1".row, RowProperties(height = Some(-30.0)))
    val result = PageLayout.plan(sheet, Options(area = Some(CellRange(ref"A2", ref"A2"))))
    assert(result.isLeft, result.toString)
  }

  test("non-finite dimensions cannot silently drop or expand visible rows and columns") {
    val bad = List(Double.NaN, Double.PositiveInfinity, Double.NegativeInfinity, -1.0)
    bad.foreach { size =>
      assert(PageLayout.plan(fixture.copy(defaultRowHeight = Some(size))).isLeft)
      assert(PageLayout.plan(fixture.copy(defaultColumnWidth = Some(size))).isLeft)
      assert(
        PageLayout
          .plan(fixture.setRowProperties(ref"A3".row, RowProperties(height = Some(size))))
          .isLeft
      )
      assert(
        PageLayout
          .plan(fixture.setColumnProperties(ref"D1".col, ColumnProperties(width = Some(size))))
          .isLeft
      )
    }
  }

  test("wrapped text uses deterministic character estimates without platform font metrics") {
    import com.tjclp.xl.sheets.styleSyntax.*
    import com.tjclp.xl.styles.CellStyle
    import com.tjclp.xl.styles.alignment.Align
    // 60 px available after padding. At 7 px per character, nine characters take two lines.
    val wrap = CellStyle.default.withAlign(Align(wrapText = true))
    val sheet = Sheet("Text").put(ref"A1", CellValue.Text("iiii iiii")).withCellStyle(ref"A1", wrap)
    val result = plan(sheet)
    assertEqualsDouble(result.pages(0).content.height, 30.0, 1e-8)
  }
