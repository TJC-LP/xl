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

  test(
    "known validation ACUIDs follow their relocated owners and disappear with deleted validations"
  ) {
    val one = CellRange(ARef.from0(0, 0), ARef.from0(0, 1))
    val two = CellRange(ARef.from0(2, 3), ARef.from0(2, 4))
    val rules = Vector(
      DataValidation.list("\"A,B\"").copy(ranges = Vector(one)),
      DataValidation.list("\"C,D\"").copy(ranges = Vector(two))
    )
    val before = Sheet(SheetName.unsafe("S")).copy(dataValidations = rules)
    val written = expect(XlsbValidations.write(rules, encode))
    def source(product: Int) = Biff12Out.encode { o =>
      o.record(129); o.record(145); o.record(146); var id = 0
      expect(Biff12.foldFrames("validation", written, ()) { (_, r) =>
        if r.kind == 64 then
          id += 1;
          o.record(
            37,
            Biff12Out.encode(p => { p.short(1); p.short(0x1000); p.short(product | 0x8000) })
          )
          o.record(3072, Array.fill[Byte](16)(id.toByte)); o.record(38)
        o.record(r.kind, r.payloadBytes); Right(())
      });
      o.record(130)
    }
    def associations(bytes: Array[Byte]) =
      var id = Vector.empty[Byte]
      expect(Biff12.foldFrames("validation", bytes, Vector.empty[(Vector[Byte], String)]) {
        (a, r) =>
          if r.kind == 3072 then id = r.payloadBytes.toVector
          if r.kind == 64 then
            val value = a :+ (id -> expect(XlsbRuleFields.sqref(r, 4))._1(0).toA1);
            id = Vector.empty; Right(value)
          else Right(a)
      })
    val shifted = before.insertRows(0, 2)
    val edits = Vector(com.tjclp.xl.context.XlsbAxisStep("sheet", true, 0, 2))
    val added = DataValidation
      .list("\"new\"")
      .copy(ranges = Vector(CellRange(ARef.from0(5, 0), ARef.from0(5, 1))))
    val reversed = shifted.copy(dataValidations = added +: shifted.dataValidations.reverse)
    val result = expect(
      XlsbRuleOverlay.patch(
        "sheet",
        source(0),
        before,
        reversed,
        decode,
        encode,
        Vector.empty,
        Map.empty,
        edits
      )
    )
    assertEquals(
      associations(result),
      Vector(
        Vector.empty[Byte] -> "F1:F2",
        Vector.fill[Byte](16)(2) -> "C6:C7",
        Vector.fill[Byte](16)(1) -> "A3:A4"
      )
    )
    val deleted = before.deleteRows(0, 2)
    val shrink = expect(
      XlsbRuleOverlay.patch(
        "sheet",
        source(0),
        before,
        deleted,
        decode,
        encode,
        Vector.empty,
        Map.empty,
        Vector(edits(0).copy(delta = -2))
      )
    )
    assertEquals(associations(shrink), Vector(Vector.fill[Byte](16)(2) -> "C2:C3"))
    assert(
      XlsbRuleOverlay
        .patch(
          "sheet",
          source(82),
          before,
          reversed,
          decode,
          encode,
          Vector.empty,
          Map.empty,
          edits
        )
        .isLeft
    )
  }
