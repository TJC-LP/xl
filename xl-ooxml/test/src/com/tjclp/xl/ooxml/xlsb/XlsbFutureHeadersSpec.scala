package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import java.util.Arrays
import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.error.XLResult

class XlsbFutureHeadersSpec extends FunSuite:
  private def ok[A](x: XLResult[A]): A = x.fold(e => fail(e.message), identity)
  private def area(first: Int, last: Int, col: Int = 0) =
    CellRange(ARef.from0(col, first), ARef.from0(col, last))
  private val zero = ARef.from0(0, 0)
  private val ctx = XlsbFormula.Context(sheets = Map(0 -> "Data"))
  private val edit = XlsbFormulaGridEdit.Edit("Data", XlsbFormulaGridEdit.Axis.Rows, 2, -2)
  private val tail = Array[Byte](3, 0, 114, 0, 105, 0, 100, 0, -128, 2, 0, 111)
  private def wrap(producer: Int, id: Int, payload: Array[Byte], nested: Boolean = false) =
    Biff12Out.encode { out =>
      out.record(129); out.record(145); out.record(146)
      if nested then out.record(37, Array[Byte](1, 0, 1, 0, 7, 0))
      out.record(35, Biff12Out.encode(p => { p.short(1); p.short(producer) }))
      out.record(0x23f0, Array[Byte](7, 5)); out.record(id, payload); out.record(36)
      if nested then out.record(38)
      out.record(130)
    }
  private def frame(b: Array[Byte], id: Int) = ok(
    Biff12.foldFrames("part", b, Option.empty[Biff12.Record])((s, r) =>
      Right(if r.kind == id then Some(r) else s)
    )
  ).getOrElse(fail("missing record"))
  private def fformula(p: Biff12Out, b: Array[Byte]): Unit =
    val count = ByteBuffer.wrap(b).order(ByteOrder.LITTLE_ENDIAN).getInt(0)
    p.int(2); p.int(count); p.int(b.length - 8 - count); p.bytes(b.slice(4, 4 + count));
    p.bytes(b.drop(8 + count))
  private def ordinary(b: Biff12.Record, at: Int): (Array[Byte], Int) =
    val c = ok(b.int(at + 4)); val n = ok(b.int(at + 8)); val p = b.payloadBytes
    Biff12Out.encode(o => {
      o.int(c); o.bytes(p.slice(at + 12, at + 12 + c)); o.int(n);
      o.bytes(p.slice(at + 12 + c, at + 12 + c + n))
    }) -> (at + 12 + c + n)
  private def expression(b: Array[Byte]) = ok(XlsbFormula.decode(b, zero, ctx)) match
    case XlsbFormula.Decoded.Expression(s, _) => s
    case x => fail(s"missing expression $x")

  test(
    "foreign nested future record relocates every header field, preserving producer bytes and flags"
  ) {
    val first = ok(XlsbFormula.encode("SUM(A5,{1,2})", zero, ctx))
    val second = ok(XlsbFormula.encode("Data!B6", zero, ctx))
    val payload = Biff12Out.encode { p =>
      p.int(0x4000000f); p.int(2)
      p.int(10); XlsbWriter.writeRange(p, area(5, 6)); p.int(2);
      XlsbWriter.writeRange(p, area(2, 3))
      p.int(2); p.int(2); p.int(3)
      Vector(area(0, 0), area(2, 3), area(4, 7, 1)).foreach(r => XlsbWriter.writeRange(p, r))
      p.int(2); p.int(-1)
      p.int(2); fformula(p, first); fformula(p, second); p.bytes(tail)
    }
    // The foreign record deliberately uses Excel's protection ID.
    val bytes = wrap(77, 1103, payload, nested = true)
    val result =
      ok(XlsbAxisWorksheet("worksheet", bytes, SheetName.unsafe("Data"), edit, ctx)).bytes
    val f = frame(result, 1103)
    assertEquals(ok(f.int(0)), 0x4000000f); assertEquals(ok(f.int(8)), 14)
    assertEquals(ok(XlsbSheetObjects.range(f, 12)), area(3, 4)); assertEquals(ok(f.int(28)), 7)
    assertEquals(ok(XlsbSheetObjects.range(f, 32)), area(2, 3))
    assertEquals(ok(f.int(48)), 2); assertEquals(ok(f.int(52)), 6); assertEquals(ok(f.int(56)), 2)
    assertEquals(ok(XlsbSheetObjects.range(f, 60)), area(0, 0));
    assertEquals(ok(XlsbSheetObjects.range(f, 76)), area(2, 5, 1))
    assertEquals(ok(f.int(92)), 2); assertEquals(ok(f.int(96)), -1); assertEquals(ok(f.int(100)), 2)
    val (a, j) = ordinary(f, 104); val (b, k) = ordinary(f, j)
    assertEquals(expression(a), "SUM(A3,{1,2})"); assertEquals(expression(b), "Data!B4")
    assertEquals(f.payloadBytes.drop(k).toVector, tail.toVector)
    assertEquals(frame(result, 0x23f0).payloadBytes.toVector, Vector[Byte](7, 5))
  }

  test(
    "an Excel-authored sparkline shape moves its location and explicit 3-D source independently"
  ) {
    // Headless Aspose independently emitted this BrtSparkline for the D4 location and Trends!A2:A6.
    val data = java.util.HexFormat
      .of()
      .parseHex(
        "060000000100000002000000010000000300000003000000030000000300000001000000020000000f000000000000003b0000010000000500000000c000c0"
      )
    val e = XlsbFormulaGridEdit.Edit("Trends", XlsbFormulaGridEdit.Axis.Rows, 1, 1)
    val context = XlsbFormula.Context(sheets = Map(0 -> "Trends"))
    val b = wrap(0, 1043, data)
    val out = frame(
      ok(XlsbFutureHeaders("sheet", b, Some("Trends"), e, context, Set.empty, worksheet = true)),
      1043
    )
    assertEquals(ok(XlsbSheetObjects.range(out, 16)).toA1, "D5:D5")
    val wire = ordinary(out, 36)._1
    assertEquals(
      ok(XlsbFormula.decode(wire, zero, context)).asInstanceOf[XlsbFormula.Decoded.Expression].text,
      "Trends!A3:A7"
    )
  }

  test(
    "unspecified sheet and relative formula origins only fail when they affect the requested move"
  ) {
    def block(r: CellRange) = wrap(
      31,
      1234,
      Biff12Out.encode { p => p.int(1); p.int(1); p.int(2); XlsbWriter.writeRange(p, r) }
    )
    val before = block(area(0, 0));
    assert(Arrays.equals(ok(XlsbFutureHeaders("book", before, None, edit, ctx, Set.empty)), before))
    val ambiguous = XlsbFutureHeaders("book", block(area(7, 11)), None, edit, ctx, Set.empty)
    assert(ambiguous.swap.toOption.exists(_.message.contains("owning worksheet")))
    val relative = ok(XlsbFormula.encode("A5", ARef.from0(0, 1), ctx, shared = true))
    val b = wrap(9, 7777, Biff12Out.encode(p => { p.int(4); p.int(1); fformula(p, relative) }))
    assert(Arrays.equals(ok(XlsbFutureHeaders("other", b, Some("Other"), edit, ctx, Set.empty)), b))
    val err = XlsbFutureHeaders("sheet", b, Some("Data"), edit, ctx, Set.empty).swap.toOption
      .map(_.message)
      .getOrElse("")
    assert(err.contains("FRTFormula[0]") && err.contains("origin"), err)
    val malformed = wrap(9, 7777, Biff12Out.encode(p => { p.int(1); p.int(Int.MaxValue) }))
    assert(XlsbFutureHeaders("sheet", malformed, Some("Data"), edit, ctx, Set.empty).isLeft)
  }

  test(
    "a staged producer-data edit keeps a retained reference header live, but an authored header is final"
  ) {
    def p(r: CellRange, suffix: Int) = wrap(
      3,
      9992,
      Biff12Out.encode(x => {
        x.int(1); x.int(1); x.int(2); XlsbWriter.writeRange(x, r); x.int(suffix)
      })
    )
    val before = p(area(5, 6), 27)
    val newData = p(area(5, 6), 28)
    val mask = ok(XlsbFutureHeaders.retained("table", before, newData))
    val out = frame(
      ok(
        XlsbFutureHeaders(
          "table",
          newData,
          Some("Data"),
          edit,
          ctx,
          Set.empty,
          retained = Some(mask)
        )
      ),
      9992
    )
    assertEquals(ok(XlsbSheetObjects.range(out, 12)), area(3, 4)); assertEquals(ok(out.int(28)), 28)
    val authored = p(area(12, 18), 30)
    val skipped = ok(XlsbFutureHeaders.retained("table", before, authored))
    assert(
      Arrays.equals(
        ok(
          XlsbFutureHeaders(
            "table",
            authored,
            Some("Data"),
            edit,
            ctx,
            Set.empty,
            retained = Some(skipped)
          )
        ),
        authored
      )
    )
  }
  test(
    "a conditional rule's relative origin belongs to the recognized Excel parent CF14 collection"
  ) {
    val origin = ARef.from0(2, 2)
    val formula = ok(XlsbFormula.encode("A5", origin, ctx, shared = true))
    val header = ok(XlsbFRTHeader.write(Some(CellRange(origin, ARef.from0(2, 8))), None))
    val condition = ok(XlsbFRTHeader.write(None, Some(formula)))
    def group(product: Int) = Biff12Out.encode(p => {
      p.record(129); p.record(35, Biff12Out.encode(o => { o.short(1); o.short(product) }));
      p.record(1046, header); p.record(1048, condition); p.record(1049); p.record(1047);
      p.record(36); p.record(130)
    })
    val e = edit.copy(first = 3, delta = 2)
    val valid =
      ok(XlsbFutureHeaders("sheet", group(0), Some("Data"), e, ctx, Set.empty, worksheet = true))
    val raw = ok(XlsbFRTHeader.read(frame(valid, 1048))).formulas(0).parsed
    assertEquals(
      ok(XlsbFormula.decode(raw.toArray, origin, ctx, shared = true))
        .asInstanceOf[XlsbFormula.Decoded.Expression]
        .text,
      "A7"
    )
    assert(
      XlsbFutureHeaders(
        "sheet",
        group(63),
        Some("Data"),
        e,
        ctx,
        Set.empty,
        worksheet = true
      ).isLeft
    )
  }

  test(
    "deleting sparkline destinations removes only emptied Excel groups and leaves other producer bodies intact"
  ) {
    def groups(producer: Int, all: Boolean, sibling: Boolean = false) = Biff12Out.encode { p =>
      p.record(129); p.record(145); p.record(146)
      p.record(35, Biff12Out.encode(o => { o.short(14); o.short(producer) }))
      if sibling then p.record(7777, Array[Byte](0, 0, 0, 0, 44))
      p.record(1058)
      def group(destinations: Vector[Int]): Unit =
        p.record(1041); p.record(1056)
        destinations.foreach { row =>
          p.record(1043, ok(XlsbFRTHeader.write(Some(area(row, row)), None)))
        }
        p.record(1057); p.record(1042)
      group(Vector(2)); group(if all then Vector(3) else Vector(3, 5))
      p.record(1059); p.record(36); p.record(130)
    }
    def change(bytes: Array[Byte]) =
      ok(XlsbAxisWorksheet("ws", bytes, SheetName.unsafe("Data"), edit, ctx)).bytes
    def kinds(b: Array[Byte]) =
      ok(Biff12.foldFrames("ws", b, Vector.empty[Int])((s, r) => Right(s :+ r.kind)))
    val some = change(groups(0, false))
    assertEquals(kinds(some).count(_ == 1043), 1); assertEquals(kinds(some).count(_ == 1041), 1)
    val survivor = frame(some, 1043);
    assertEquals(
      ok(ok(XlsbFRTHeader.read(survivor)).sqrefs(0).ranges(survivor)),
      Vector(area(3, 3))
    )
    assertEquals(kinds(change(groups(0, true))), Vector(129, 145, 146, 130))
    assertEquals(
      kinds(change(groups(0, true, sibling = true))),
      Vector(129, 145, 146, 35, 7777, 36, 130)
    )
    val foreign = change(groups(77, true))
    assertEquals(kinds(foreign).count(_ == 1043), 2)
    assertEquals(ok(XlsbFRTHeader.read(frame(foreign, 1043))).sqrefs(0).flags, 7)
  }

  test("an AC-only body is opaque while that same body nested under FRT has structural metadata") {
    val payload = ok(XlsbFRTHeader.write(Some(area(6, 6)), None))
    def input(nested: Boolean) = Biff12Out.encode { p =>
      p.record(129)
      if nested then p.record(35, Array[Byte](1, 0, 8, 0))
      p.record(37, Array[Byte](1, 0, 2, 0, 9, 0)); p.record(9911, payload); p.record(38)
      if nested then p.record(36)
      p.record(130)
    }
    val ac = input(false)
    assert(
      Arrays.equals(ok(XlsbFutureHeaders("sheet", ac, Some("Data"), edit, ctx, Set.empty)), ac)
    )
    val r =
      frame(ok(XlsbFutureHeaders("sheet", input(true), Some("Data"), edit, ctx, Set.empty)), 9911)
    assertEquals(ok(ok(XlsbFRTHeader.read(r)).sqrefs(0).ranges(r)), Vector(area(4, 4)))
  }

  test(
    "a traversable future formula retains an unknown native function while translating its 3-D operand"
  ) {
    val tokens = java.util.HexFormat.of().parseHex("5a00000400000000c041ee7e")
    val parsed = Biff12Out.encode(p => { p.int(tokens.length); p.bytes(tokens); p.int(0) })
    assert(ok(XlsbFormula.decode(parsed, zero, ctx)).isInstanceOf[XlsbFormula.Decoded.Opaque])
    val header = ok(XlsbFRTHeader.write(None, Some(parsed)))
    val file = wrap(77, 7772, header ++ tail)
    val result = frame(ok(XlsbFutureHeaders("book", file, None, edit, ctx, Set.empty)), 7772)
    val fields = ok(XlsbFRTHeader.read(result))
    val expected = parsed.clone();
    ByteBuffer.wrap(expected).order(ByteOrder.LITTLE_ENDIAN).putInt(7, 2)
    assertEquals(fields.formulas(0).parsed, expected.toVector)
    assertEquals(result.payloadBytes.drop(fields.dataOffset).toVector, tail.toVector)
  }

  test("Excel revision UIDs inside a future block keep their opaque GUID bytes") {
    val in = wrap(0, 3072, Array.tabulate[Byte](16)(i => (2 * i + 1).toByte))
    val retained = ok(XlsbFutureHeaders.retained("sheet", in, in))
    val out = ok(
      XlsbFutureHeaders(
        "sheet",
        in,
        Some("Data"),
        edit,
        ctx,
        Set.empty,
        worksheet = true,
        retained = Some(retained)
      )
    )
    assertEquals(out.toVector, in.toVector)
  }
