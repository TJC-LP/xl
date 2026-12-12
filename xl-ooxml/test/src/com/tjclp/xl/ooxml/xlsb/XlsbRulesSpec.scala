package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.cf.*
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.style.StyleIndex
import com.tjclp.xl.sheets.*
import com.tjclp.xl.styles.{Dxf, DxfFont}
import com.tjclp.xl.styles.border.{Border, BorderSide, BorderStyle}
import com.tjclp.xl.styles.color.{Color, ThemeSlot}
import com.tjclp.xl.styles.fill.Fill
import com.tjclp.xl.styles.font.Underline
import com.tjclp.xl.styles.numfmt.NumFmt

class XlsbRulesSpec extends FunSuite:
  private def expect[A](v: XLResult[A]): A = v.fold(e => fail(e.message), identity)
  private val encode: XlsbRuleFields.Encode = (expr, at) =>
    XlsbFormula.encode(expr, at, shared = true)
  private val decode: XlsbRuleFields.Decode = (bytes, at) =>
    XlsbFormula.decode(bytes, at, shared = true).map {
      case XlsbFormula.Decoded.Expression(s, _) => Some(s)
      case _ => None
    }
  private def sheet(groups: Array[Byte]*) = Biff12Out.encode { p =>
    p.record(129)
    p.record(145)
    p.record(146)
    groups.foreach(p.bytes)
    p.record(130)
  }

  private val rs = Vector(CellRange(ARef.from0(2, 1), ARef.from0(3, 11)))
  private val paint = Dxf(
    Some(
      DxfFont(
        Some(false),
        Some(true),
        Some(true),
        Some(Underline.Double),
        Some(Color.Theme(ThemeSlot.Accent6, 0))
      )
    ),
    Some(Fill.Solid(Color.fromRgb(12, 42, 99))),
    Some(Border(left = BorderSide(BorderStyle.Double, Color.fromRgb(2, 7, 127)))),
    Some(NumFmt.Custom("0.0000"))
  )
  private val yellow = Color.fromRgb(255, 255, 0)

  test("LibreOffice corpus CellIs rule decodes from independently supplied BIFF12 record bodies") {
    def hex(s: String) = java.util.HexFormat.of.parseHex(s)
    val styles = Biff12Out.encode { p =>
      p.record(278)
      p.record(505, Biff12Out.encode(_.int(1)))
      p.record(507, hex("00800000010002000c0005ff0000ffff00ff"))
      p.record(506)
      p.record(279)
    }
    val dxfs = expect(XlsbDxfs.read("styles", styles))
    val rendered = Dxf(fill = Some(Fill.Solid(yellow)))
    assertEquals(dxfs, Vector(Some(rendered)))
    val cf = Biff12Out.encode { p =>
      p.record(461, hex("01000000000000000100000002000000110000000400000004000000"))
      p.record(
        463,
        hex(
          "010000000000000000000000010000000500000000000000000000000000030000000000000000000000ffffffff030000001e050000000000"
        )
      )
      p.record(464)
      p.record(462)
    }
    val result = expect(XlsbConditionalFormats.read("sheet", sheet(cf), decode, dxfs))
    val rs = Vector(CellRange(ARef.from0(4, 2), ARef.from0(4, 17)))
    assert(result.opaque.isEmpty)
    assertEquals(
      result.blocks,
      Vector(
        ConditionalFormat.Rules(
          rs,
          Vector(CfRule.CellIs(CfOperator.GreaterThan, "5", None, Some(rendered), 1))
        )
      )
    )
  }

  test("DXF, thresholds, three-point scales, bars, filters and reference-based rules round-trip") {
    val styles = expect(XlsbStyles.write(StyleIndex.empty, Vector(paint)))
    val ds = expect(XlsbDxfs.read("styles", styles))
    assertEquals(ds, Vector(Some(paint)))
    val rules = Vector(
      CfRule.CellIs(CfOperator.Between, "1", Some("3"), Some(paint), 1, true),
      CfRule.Expression("C2>1", Some(paint), 2),
      CfRule.Top10(5, true, true, Some(paint), 3),
      CfRule.Text(CfTextOp.Contains, "A", Some(paint), 4),
      CfRule.ColorScale(
        CfPoint(Cfvo.Min, yellow),
        Some(CfPoint(Cfvo.Percentile(50), Color.Theme(ThemeSlot.Accent2, 0))),
        CfPoint(Cfvo.Max, yellow),
        5
      ),
      CfRule.DataBar(Cfvo.Num(0), Cfvo.Formula("C2"), yellow, false, 6)
    )
    val blocks = Vector(ConditionalFormat.Rules(rs, rules))
    val cf = expect(XlsbConditionalFormats.write(blocks, encode, Map(paint -> 0)))
    val read = expect(XlsbConditionalFormats.read("sheet", sheet(cf), decode, ds))
    assert(read.opaque.isEmpty)
    assertEquals(read.blocks, blocks)
  }

  test("list, custom, Any and between validations carry hints, null/empty strings and formulas") {
    val msgs = DvMessages(
      true,
      true,
      Some("Enter"),
      Some(""),
      Some("Error"),
      Some("Invalid"),
      DvErrorStyle.Warning
    )
    val vals = Vector(
      DvKind.List("\"A,B\""),
      DvKind.Custom("C2>1"),
      DvKind.AnyValue,
      DvKind.Bounded(DvBoundedType.Whole, DvOperator.Between, "1", Some("99"))
    ).map(k => DataValidation.Rules(rs, k, false, false, msgs))
    val bytes = expect(XlsbValidations.write(vals, encode))
    assertEquals(expect(XlsbValidations.read("sheet", sheet(bytes), decode)), vals)
  }

  test("a single-bound comparison ignores Excel's stored zero second operand") {
    // Native operator and PtgNum fields from Excel's conversion of Apache POI 39634.xls.
    val zero = java.util.HexFormat.of().parseHex("090000001f000000000000000000000000")
    val group = Biff12Out.encode { p =>
      p.record(573, Biff12Out.encode(q => { q.short(0); q.int(0); q.int(0); q.int(0); q.int(1) }))
      p.record(
        64,
        Biff12Out.encode { q =>
          q.int(0x480302); q.int(1); q.int(12); q.int(51); q.int(6); q.int(6)
          (0 until 4).foreach(_ => q.int(-1))
          q.bytes(zero); q.bytes(zero)
        }
      )
      p.record(574)
    }
    val result = expect(XlsbValidations.read("sheet", sheet(group), decode))
    val rule =
      result.collectFirst { case d: DataValidation.Rules => d }.getOrElse(fail("missing rule"))
    assertEquals(
      rule.kind,
      DvKind.Bounded(DvBoundedType.Decimal, DvOperator.GreaterThan, "0", None)
    )
    val rewritten = expect(XlsbValidations.write(result, encode))
    assertEquals(expect(XlsbValidations.read("sheet", sheet(rewritten), decode)), result)
  }

  test("unmodeled differential styles keep the entire source CF block opaque") {
    val bytes = expect(
      XlsbConditionalFormats.write(
        Vector(ConditionalFormat.Rules(rs, Vector(CfRule.Expression("1", Some(paint), 1)))),
        encode,
        Map(paint -> 0)
      )
    )
    val read = expect(XlsbConditionalFormats.read("sheet", sheet(bytes), decode, Vector(None)))
    assert(read.blocks.isEmpty)
    assertEquals(read.opaque.map(_.toVector), Vector(bytes.toVector))
  }

  test("adding the first differential style inserts a counted section ahead of table styles") {
    val source = Biff12Out.encode { o =>
      o.record(278); o.record(508); o.record(509); o.record(279)
    }
    val (bytes, ids) = expect(XlsbRuleOverlay.extendDxfs("styles", source, Vector(paint, paint)))
    assertEquals(ids, Map(paint -> 0))
    val kinds =
      expect(Biff12.foldFrames("styles", bytes, Vector.empty[Int])((v, r) => Right(v :+ r.kind)))
    assertEquals(kinds, Vector(278, 505, 507, 506, 508, 509, 279))
    assertEquals(expect(XlsbDxfs.read("styles", bytes)), Vector(Some(paint)))
  }
