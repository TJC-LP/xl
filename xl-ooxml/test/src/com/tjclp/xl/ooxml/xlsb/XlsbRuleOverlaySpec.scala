package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cf.*
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.style.StyleIndex
import com.tjclp.xl.sheets.*
import com.tjclp.xl.styles.{Dxf, DxfFont}

class XlsbRuleOverlaySpec extends FunSuite:
  private def expect[A](v: XLResult[A]): A = v.fold(e => fail(e.message), identity)
  private val encode: XlsbRuleFields.Encode = (s, a) => XlsbFormula.encode(s, a, shared = true)
  private val decode: XlsbRuleFields.Decode = (b, a) =>
    XlsbFormula.decode(b, a, shared = true).map {
      case XlsbFormula.Decoded.Expression(s, _) => Some(s)
      case _ => None
    }

  test(
    "edits preserve opaque CF records, append differential formats and replace only modeled validations"
  ) {
    val s = Sheet(SheetName.unsafe("Sales"))
    val a = CellRange(ARef.from0(0, 0), ARef.from0(2, 3))
    val dxf = Dxf(font = Some(DxfFont(italic = Some(true))))
    val bold = Dxf(font = Some(DxfFont(bold = Some(true))))
    val cf1 = ConditionalFormat.Rules(Vector(a), Vector(CfRule.Expression("A1>3", Some(dxf), 1)))
    val cf2 = ConditionalFormat.Rules(Vector(a), Vector(CfRule.Expression("A1>9", Some(bold), 2)))
    val target =
      ConditionalFormat.Rules(Vector(a), Vector(CfRule.Expression("A1<10", Some(dxf), 3)))
    val v1 = DataValidation.Rules(Vector(a), DvKind.Custom("A1>3"))
    val v2 = DataValidation.Rules(Vector(a), DvKind.Custom("A1<8"))
    val styleBytes = expect(XlsbStyles.write(StyleIndex.empty, Vector(dxf, bold)))
    val (updated, ids) = expect(
      XlsbRuleOverlay.extendDxfs(
        "styles",
        styleBytes,
        Vector(dxf, Dxf(fill = Some(com.tjclp.xl.styles.fill.Fill.None)))
      )
    )
    assertEquals(ids(dxf), 0)
    assertEquals(expect(XlsbDxfs.read("styles", updated)).size, 3)
    val first = expect(XlsbConditionalFormats.write(Vector(cf1), encode, ids))
    val opaque = expect(XlsbConditionalFormats.write(Vector(cf2), encode, Map(bold -> 1)))
    val oldVal = expect(XlsbValidations.write(Vector(v1), encode))
    val original = Biff12Out.encode { p =>
      p.record(129); p.record(145); p.record(146); p.bytes(first); p.bytes(opaque); p.bytes(oldVal);
      p.record(130)
    }
    val before = s.copy(conditionalFormats = Vector(cf1), dataValidations = Vector(v1))
    val after = s.copy(conditionalFormats = Vector(target), dataValidations = Vector(v2))
    val overlay = expect(
      XlsbRuleOverlay.patch(
        "sheet",
        original,
        before,
        after,
        decode,
        encode,
        Vector(Some(dxf), None),
        ids
      )
    )
    val reread =
      expect(XlsbConditionalFormats.read("sheet", overlay, decode, Vector(Some(dxf), None)))
    assertEquals(reread.blocks, Vector(target))
    assertEquals(reread.opaque.map(_.toVector), Vector(opaque.toVector))
    assertEquals(expect(XlsbValidations.read("sheet", overlay, decode)), Vector(v2))
    assertEquals(
      expect(
        XlsbRuleOverlay.patch(
          "sheet",
          original,
          before,
          before,
          decode,
          encode,
          Vector.empty,
          Map.empty
        )
      ).toVector,
      original.toVector
    )
  }
