package com.tjclp.xl.ooxml.xlsb

import java.util.zip.ZipFile
import scala.util.Using

import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row, SheetName}
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.TestFixtures
import com.tjclp.xl.render.PageLayout
import com.tjclp.xl.sheets.*
import com.tjclp.xl.styles.color.{Color, ThemeSlot}
import com.tjclp.xl.styles.units.StyleId

class XlsbSheetLayoutSpec extends FunSuite:
  private val blank = Sheet(SheetName.unsafe("Layout"))
  private def expect[A](x: XLResult[A]): A = x.fold(e => fail(e.message), identity)

  private def roundTripSetup(setup: PageSetup): Sheet =
    val s = blank.withPageSetup(setup)
    val bytes = Biff12Out.encode { out =>
      out.record(129)
      out.bytes(expect(XlsbSheetLayout.prefix(s, Map.empty)))
      out.record(145)
      out.record(146)
      out.bytes(expect(XlsbSheetLayout.printSettings(s)))
      out.record(130)
    }
    expect(XlsbSheetLayout.read("layout.bin", bytes, blank))

  test("GH-686: saved counts on a fixed-scale sheet do not activate Fit To") {
    val result = roundTripSetup(
      PageSetup(scale = 80, fitToWidth = Some(1), fitToHeight = Some(1), fitToPage = Some(false))
    )
    assertEquals(result.pageSetup.flatMap(_.fitToPage), Some(false))
    val area = CellRange(ARef.from0(0, 0), ARef.from0(0, 59))
    val plan = expect(PageLayout.plan(result, PageLayout.Options(area = Some(area))))
    assertEquals((plan.scalePercent, plan.pages.size), (80, 2))
  }

  test("GH-686: preserve a paper code with unknown dimensions in XLSB") {
    val sheet = roundTripSetup(PageSetup(unmodeledPaperCode = Some(13)))
    assertEquals(sheet.pageSetup.flatMap(_.unmodeledPaperCode), Some(13))
    assert(PageLayout.plan(sheet).isLeft)
  }

  test("Excel worksheet layout recovers view, print scaling and margins") {
    Using.resource(new ZipFile(TestFixtures.copyToTemp("poi-sample.xlsb").toFile)) { zip =>
      val bytes = Using.resource(zip.getInputStream(zip.getEntry("xl/worksheets/sheet1.bin")))(
        _.readAllBytes()
      )
      val s = expect(XlsbSheetLayout.read("sheet1.bin", bytes, blank))
      assertEquals(s.defaultColumnWidth, None)
      assertEquals(s.baseColumnWidth, Some(8))
      assertEquals(s.defaultRowHeight, None)
      assert(s.rowProperties.isEmpty)
      assertEquals(s.viewSettings.flatMap(_.zoomScale), Some(100))
      assertEquals(s.viewSettings.flatMap(_.tabSelected), Some(true))
      assertEquals(s.pageSetup.flatMap(_.margins), Some(PageMargins.default))
      assertEquals(s.pageSetup.flatMap(_.orientation), Some("portrait"))
    }
  }

  test(
    "layout records preserve dimensions, merged cells, defaults, hidden groups, frozen scroll and print options"
  ) {
    val anchor = ARef.from0(2, 5)
    val scroll = ARef.from0(7, 12)
    val merge = CellRange(ARef.from0(1, 3), ARef.from0(3, 6))
    val props = RowProperties(
      Some(24.35),
      hidden = true,
      styleId = Some(StyleId(5)),
      outlineLevel = Some(4),
      collapsed = true
    )
    val col = ColumnProperties(
      Some(12.5),
      hidden = true,
      styleId = Some(StyleId(5)),
      outlineLevel = Some(3),
      collapsed = true
    )
    val page = PageSetup(
      95,
      Some("landscape"),
      Some(2),
      Some(0),
      Some(
        HeaderFooter(oddHeader = Some("&Ltitle"), firstFooter = Some("&P"), differentFirst = true)
      ),
      Some(PageMargins.default),
      fitToPage = Some(true),
      paperSize = Some(PaperSize.A4),
      printOptions = PrintOptions(Some(true), Some(false), Some(false), Some(true))
    )
    val view = SheetView(
      false,
      Some(125),
      Some(false),
      Some("pageBreakPreview"),
      Some(100),
      Some(75),
      Some(ARef.from0(3, 4))
    )
    val s = blank.copy(
      defaultColumnWidth = Some(11.5),
      defaultRowHeight = Some(18.0),
      rowProperties = Map(Row.from0(9) -> props),
      columnProperties = Map(Column.from0(2) -> col, Column.from0(3) -> col),
      mergedRanges = Set(merge),
      tabColor = Some(Color.Theme(ThemeSlot.Accent3, -0.25)),
      freezePane = Some(FreezePane.At(anchor, Some(scroll))),
      viewSettings = Some(view),
      pageSetup = Some(page)
    )
    val remap = Map(5 -> 0)
    val prefix = expect(XlsbSheetLayout.prefix(s, remap))
    val row = expect(XlsbSheetLayout.rowHeader(s, 9, Vector.empty, remap))
    val bytes = Biff12Out.encode { out =>
      out.record(129)
      out.bytes(prefix)
      out.record(145)
      out.record(0, row)
      out.record(146)
      out.bytes(expect(XlsbSheetLayout.merges(s)))
      out.bytes(expect(XlsbSheetLayout.printSettings(s)))
      out.record(130)
    }
    val result = expect(XlsbSheetLayout.read("layout.bin", bytes, blank))
    assertEquals(result.defaultColumnWidth, s.defaultColumnWidth)
    assertEquals(result.defaultRowHeight, s.defaultRowHeight)
    val paneFlags = expect(Biff12.foldFrames("layout", prefix, Option.empty[Int]) { (flags, r) =>
      if r.kind == 151 then r.byte(28).map(Some(_)) else Right(flags)
    })
    assertEquals(paneFlags, Some(3))
    val oldEncoding = bytes.clone()
    expect(Biff12.foldFrames("layout", bytes, ()) { (_, r) =>
      if r.kind == 151 then oldEncoding(r.payloadOffset + 28) = 2
      Right(())
    })
    assertEquals(expect(XlsbSheetLayout.read("layout", oldEncoding, blank)).freezePane, None)
    assertEquals(result.freezePane, s.freezePane)
    assertEquals(result.pageSetup, s.pageSetup)
    assertEquals(result.viewSettings, s.viewSettings)
    assertEquals(result.tabColor, s.tabColor)
    assertEquals(result.mergedRanges, s.mergedRanges)
    assertEquals(result.rowProperties(Row.from0(9)), props.copy(styleId = Some(StyleId(0))))
    assertEquals(result.columnProperties(Column.from0(3)), col.copy(styleId = None))
  }

  test("reject out-of-grid, dangling style indices and unrepresentable columns") {
    assert(XlsbSheetLayout.rowHeader(blank, Row.MaxIndex0 + 1, Vector.empty, Map.empty).isLeft)
    assert(XlsbSheetLayout.rowHeader(blank, 0, Vector((0, 1200)), Map.empty).isLeft)
    assert(
      XlsbSheetLayout
        .prefix(
          blank.copy(columnProperties =
            Map(Column.from0(2) -> ColumnProperties(styleId = Some(StyleId(18))))
          ),
          Map.empty
        )
        .isLeft
    )
    assert(
      XlsbSheetLayout
        .prefix(blank.copy(defaultColumnWidth = Some(Double.PositiveInfinity)), Map.empty)
        .isLeft
    )
  }

  test("zero print scale in LibreOffice and Aspose files means the default print scale") {
    val bytes = Biff12Out.encode { out =>
      out.record(129)
      out.record(
        478,
        Biff12Out.encode { p =>
          Vector(0, 0, 0, 0, 0, 1, 1, 1).foreach(p.int)
          p.short(0x84)
          p.int(-1)
        }
      )
      out.record(130)
    }
    assertEquals(
      expect(XlsbSheetLayout.read("sheet.bin", bytes, blank)).pageSetup.map(_.scale),
      Some(100)
    )
  }

  test("an invalid active zoom remains a structural error even with valid cached view scales") {
    val bytes = Biff12Out.encode { p =>
      p.record(129)
      val view = new Array[Byte](30)
      view(18) = 1
      view(20) = 100
      p.record(137, view); p.record(138); p.record(130)
    }
    assert(
      XlsbSheetLayout
        .read("sheet1.bin", bytes, blank)
        .left
        .toOption
        .exists(_.message.contains("invalid view zoom"))
    )
  }

  test("an inherited column width and its explicit width flag survive independently") {
    val sheet = blank.copy(
      baseColumnWidth = Some(10),
      columnProperties = Map(
        Column.from0(2) -> ColumnProperties(width = Some(15.5), customWidth = false)
      )
    )
    val bytes = Biff12Out.encode { o =>
      o.record(129); o.bytes(expect(XlsbSheetLayout.prefix(sheet, Map.empty))); o.record(145);
      o.record(146); o.record(130)
    }
    val reopened = expect(XlsbSheetLayout.read("sheet", bytes, blank))
    assertEquals(reopened.baseColumnWidth, Some(10))
    assertEquals(reopened.defaultColumnWidth, None)
    assertEquals(reopened.columnProperties, sheet.columnProperties)
  }
