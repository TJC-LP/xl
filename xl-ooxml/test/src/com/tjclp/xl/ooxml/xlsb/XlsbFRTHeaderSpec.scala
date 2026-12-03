package com.tjclp.xl.ooxml.xlsb
import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.error.XLResult

class XlsbFRTHeaderSpec extends FunSuite:
  private def ok[A](v: XLResult[A]) = v.fold(e => fail(e.message), identity)
  private def record(payload: Array[Byte]) = ok(
    Biff12.foldFrames(
      "future",
      Biff12Out.encode(_.record(1043, payload)),
      Option.empty[Biff12.Record]
    )((_, r) => Right(Some(r)))
  ).getOrElse(fail("missing frame"))
  test(
    "Aspose sparkline's source formula and destination round-trip through the standard FRT header"
  ) {
    val source = java.util.HexFormat
      .of()
      .parseHex(
        "060000000100000002000000010000000300000003000000030000000300000001000000020000000f000000000000003b0000010000000500000000c000c0"
      )
    val r = record(source)
    val frt = ok(XlsbFRTHeader.read(r))
    assertEquals(frt.dataOffset, source.length)
    assertEquals(frt.sqrefs.map(_.flags), Vector(2))
    val ranges = ok(frt.sqrefs(0).ranges(r))
    assertEquals(ranges, Vector(CellRange(ARef.from0(3, 3), ARef.from0(3, 3))))
    val formula = frt.formulas(0).parsed.toArray
    assertEquals(
      ok(
        XlsbFormula.decode(
          formula,
          ARef.from0(3, 3),
          XlsbFormula.Context(sheets = Map(0 -> "Trends"))
        )
      ).asInstanceOf[XlsbFormula.Decoded.Expression].text,
      "Trends!A2:A6"
    )
    assertEquals(
      ok(XlsbFRTHeader.write(ranges.headOption, Some(formula))).toVector,
      source.toVector
    )
  }
  test("short FRTBlank, null SqRfX, relationship text and producer tail have distinct boundaries") {
    assertEquals(ok(XlsbFRTHeader.read(record(Array[Byte](7, 0, 1)))).dataOffset, 0)
    val raw = Biff12Out.encode { p =>
      p.int(10); p.int(1); p.int(2); p.int(-1); p.short(3); p.short(114); p.short(73); p.short(100);
      p.byte(77)
    }
    val frt = ok(XlsbFRTHeader.read(record(raw)))
    assertEquals(frt.sqrefs.map(_.count), Vector(-1)); assertEquals(frt.relId, Some("rId"));
    assertEquals(frt.dataOffset, raw.length - 1)
    assert(XlsbFRTHeader.read(record(raw.take(17))).isLeft)
    assert(XlsbFRTHeader.write(None, Some(Array[Byte](1, 0, 0, 0))).isLeft)
  }
