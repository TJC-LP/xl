package com.tjclp.xl.ooxml.xlsb

import java.nio.file.Files
import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.cf.{CfRule, ConditionalFormat}
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.{TestFixtures, XlsxReader}

class XlsbIconSetsSpec extends FunSuite:
  private def expect[A](x: XLResult[A]): A = x.fold(e => fail(e.message), identity)
  private val encode: XlsbRuleFields.Encode = (e, r) => XlsbFormula.encode(e, r, shared = true)
  private val decode: XlsbRuleFields.Decode = (b, r) =>
    XlsbFormula.decode(b, r, shared = true).map {
      case XlsbFormula.Decoded.Expression(s, _) => Some(s); case _ => None
    }

  test("openpyxl corpus icon set survives OOXML-to-BIFF12 conversion") {
    val zip = TestFixtures.copyToTemp("condformat.xlsx")
    val sheet = expect(XlsxReader.read(zip)).sheets(0)
    val icon = sheet.conditionalFormats
      .collectFirst {
        case c @ ConditionalFormat.Rules(_, rs, _) if rs.exists {
              case p: CfRule.Preserved => p.xml.contains("3Arrows"); case _ => false
            } =>
          c
      }
      .getOrElse(fail("expected icon-set fixture"))
    val encoded = expect(XlsbConditionalFormats.write(Vector(icon), encode, Map.empty))
    val bytes = Biff12Out.encode { p =>
      p.record(129); p.record(145); p.record(146); p.bytes(encoded); p.record(130)
    }
    val result = expect(XlsbConditionalFormats.read("sheet", bytes, decode, Vector.empty))
    assert(result.opaque.isEmpty)
    val parsed = result.blocks
      .collectFirst { case ConditionalFormat.Rules(_, Vector(p: CfRule.Preserved), _) =>
        expect(XlsbIconSets.parse(p))
      }
      .getOrElse(fail("unrecognized icon rule"))
    assertEquals(parsed.kind.xmlToken, "3Arrows")
    assertEquals(parsed.points.map(_._2), Vector(true, true, true))
    assert(parsed.show && !parsed.reverse)
    assertEquals(
      expect(XlsbConditionalFormats.write(result.blocks, encode, Map.empty)).toVector,
      encoded.toVector
    )
  }

  test("icon set thresholds preserve formula, strict comparison, reverse and icon-only display") {
    val xml =
      """<cfRule type="iconSet" priority="2"><iconSet iconSet="3Symbols" reverse="1" showValue="0"><cfvo type="num" val="0"/><cfvo type="formula" val="A1" gte="0"/><cfvo type="percentile" val="90"/></iconSet></cfRule>"""
    val rule: CfRule.Preserved = CfRule.Preserved(xml, Some(2), None)
    val block =
      ConditionalFormat.Rules(Vector(CellRange(ARef.from0(0, 0), ARef.from0(1, 4))), Vector(rule))
    val b = expect(XlsbConditionalFormats.write(Vector(block), encode, Map.empty))
    val sheet = Biff12Out.encode(p => {
      p.record(129); p.record(145); p.record(146); p.bytes(b); p.record(130)
    })
    val parsed =
      expect(XlsbConditionalFormats.read("w", sheet, decode, Vector.empty)).blocks.collectFirst {
        case ConditionalFormat.Rules(_, Vector(v: CfRule.Preserved), _) =>
          expect(XlsbIconSets.parse(v))
      }
    assertEquals(parsed, Some(expect(XlsbIconSets.parse(rule))))
  }
