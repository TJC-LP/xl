package com.tjclp.xl.ooxml.xlsb

import java.util.zip.ZipFile

import scala.util.Using

import munit.FunSuite

import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.TestFixtures
import com.tjclp.xl.ooxml.style.{OoxmlStyles, StyleIndex}
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.alignment.{Align, HAlign, VAlign}
import com.tjclp.xl.styles.border.{Border, BorderSide, BorderStyle}
import com.tjclp.xl.styles.color.{Color, ThemeSlot}
import com.tjclp.xl.styles.fill.{Fill, PatternType}
import com.tjclp.xl.styles.font.{Font, Underline}
import com.tjclp.xl.styles.numfmt.NumFmt

class XlsbStylesSpec extends FunSuite:
  private def expect[A](result: XLResult[A]): A = result.fold(e => fail(e.message), identity)

  test("Excel-authored styles keep XF/font positions for cell and rich string indices") {
    val source = TestFixtures.copyToTemp("poi-sample.xlsb")
    val bytes = Using.resource(new ZipFile(source.toFile)) { zip =>
      Using.resource(zip.getInputStream(zip.getEntry("xl/styles.bin")))(_.readAllBytes())
    }
    val styles = expect(XlsbStyles.read("xl/styles.bin", bytes))
    assertEquals(styles.fonts.size, 11)
    assertEquals(styles.cellStyles.size, 3)
    assertEquals(styles.xfIds, Vector(0, 0, 0))
    assertEquals(styles.normalFont, styles.fonts.headOption)
    assertEquals(styles.fonts(0).color, Some(Color.Theme(ThemeSlot.Dark1, 0)))
    assertEquals(styles.fonts(1).italic, true)
    assertEquals(styles.fonts(2).bold, true)
    assertEquals(styles.fonts(6).name, "Courier")
    assertEquals(styles.fonts(7).color, Some(Color.fromRgb(192, 0, 0)))
    assertEquals(styles.fonts(10).sizePt, 14.0)
    assertEquals(styles.fonts(10).underline, Underline.Single)
    assertEquals(styles.cellStyles(1).font, styles.fonts(8))
    assertEquals(styles.cellStyles(2).font, styles.fonts(3))
    assertEquals(styles.fills, Vector(Fill.None, OoxmlStyles.defaultGray125))
  }

  test(
    "fresh styles round-trip workbook default, custom and built-in formats, pattern, border, alignment and theme"
  ) {
    val mono = Font(
      name = "Consolas",
      sizePt = 12.5,
      bold = true,
      italic = true,
      underline = Underline.DoubleAccounting,
      color = Some(Color.Theme(ThemeSlot.Accent3, -0.5))
    )
    val ink = Color.fromRgb(1, 128, 254)
    val format = NumFmt.Custom("#,##0.00;[Red](#,##0.00)")
    val style = CellStyle(
      mono,
      Fill.Pattern(Some(ink), None, PatternType.DarkUp),
      Border(left = BorderSide(BorderStyle.DashDot, ink), bottom = BorderSide(BorderStyle.Double)),
      format,
      None,
      Align(HAlign.CenterContinuous, VAlign.Middle, true, 3, 135)
    )
    val date = CellStyle.default.withNumFmt(NumFmt.Date)
    val index = StyleIndex.fromStyles(
      Vector(CellStyle.default, style, date),
      Map.empty,
      Font.default.withName("Aptos")
    )
    val bytes = expect(XlsbStyles.write(index))
    assertEquals(expect(XlsbStyles.write(index)).toVector, bytes.toVector)
    val styles = expect(XlsbStyles.read("styles", bytes))
    assertEquals(styles.normalFont.map(_.name), Some("Aptos"))
    assertEquals(styles.cellStyles(0).font.name, "Aptos")
    assertEquals(styles.cellStyles(1), style.copy(numFmtId = Some(164)))
    assertEquals(styles.cellStyles(2).numFmt, NumFmt.Date)
    assertEquals(styles.cellStyles(2).numFmtId, Some(14))
    assertEquals(styles.customNumFmts, Vector(164 -> format))
  }

  test("style values outside the BIFF12 field ranges produce typed errors") {
    val styles = Vector(
      CellStyle(font = Font(name = "a" * 32)),
      CellStyle(font = Font(sizePt = 10.031)),
      CellStyle(align = Align(indent = 256)),
      CellStyle(numFmt = NumFmt.Custom("0" * 256))
    )
    styles.foreach { style =>
      assert(
        XlsbStyles
          .write(StyleIndex.fromStyles(Vector(CellStyle.default, style), Map.empty, Font.default))
          .isLeft
      )
    }
  }

  test("inconsistent style-table counts and missing cell-XF references report parse errors") {
    val missingMaster = Biff12Out.encode { out =>
      out.record(278)
      out.record(617, Biff12Out.encode(_.int(1)))
      out.record(47, new Array[Byte](16))
      out.record(618)
      out.record(279)
    }
    assert(XlsbStyles.read("styles", missingMaster).isLeft)
    val badCount = Biff12Out.encode { out =>
      out.record(278)
      out.record(611, Biff12Out.encode(_.int(2)))
      out.record(612)
      out.record(279)
    }
    assert(XlsbStyles.read("styles", badCount).isLeft)
  }

  test("an undeclared 0xffff number format from an Aspose pivot sheet falls back to General") {
    def source(fmt: Int, defined: Boolean) = Biff12Out.encode { o =>
      def group(start: Int, kind: Int, b: Array[Byte]): Unit =
        o.record(start, Biff12Out.encode(_.int(1))); o.record(kind, b); o.record(start + 1)
      o.record(278)
      if defined then
        group(615, 44, Biff12Out.encode(p => { p.short(fmt); p.wideString("0.0000") }))
      group(626, 47, Biff12Out.encode(p => { p.short(0xffff); p.bytes(Array.fill[Byte](14)(0)) }))
      group(
        617,
        47,
        Biff12Out.encode(p => { p.short(0); p.short(fmt); p.bytes(Array.fill[Byte](12)(0)) })
      )
      o.record(279)
    }
    val fallback = expect(XlsbStyles.read("styles", source(0xffff, false))).cellStyles(0)
    assertEquals(fallback.numFmt, NumFmt.General); assertEquals(fallback.numFmtId, Some(0))
    val custom = expect(XlsbStyles.read("styles", source(0xffff, true))).cellStyles(0)
    assertEquals(custom.numFmt, NumFmt.Custom("0.0000"));
    assertEquals(custom.numFmtId, Some(0xffff))
    assert(XlsbStyles.read("styles", source(0xfffe, false)).isLeft)
  }
