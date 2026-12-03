package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import java.util.HexFormat
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.error.{XLError, XLResult}

class XlsbFormulaReindexSpec extends FunSuite:
  private val origin = ARef.from0(0, 0)
  private def ok[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)
  private def decoded(b: Array[Byte], ctx: XlsbFormula.Context) = ok(
    XlsbFormula.decode(b, origin, ctx)
  ) match
    case XlsbFormula.Decoded.Expression(s, _) => s
    case e => fail(e.toString)
  private def frame(tokens: Array[Byte], extra: Array[Byte] = Array.emptyByteArray) =
    Biff12Out.encode { o =>
      o.int(tokens.length); o.bytes(tokens); o.int(extra.length); o.bytes(extra)
    }
  private def hex(s: String): Array[Byte] = HexFormat.of().parseHex(s)

  test(
    "rewrites one-based local names and XTI references without touching equal integers and UTF-16 text"
  ) {
    val ctx = XlsbFormula.Context(Map(2 -> "Costs"), Map(1 -> "Input", 2 -> "U"))
    val s = "Input+Costs!$B4+U+1&\"Input\""
    val input = ok(XlsbFormula.encode(s, origin, ctx))
    val orig = input.clone()
    val rewritten =
      ok(XlsbFormulaReindex.rewrite(input, Map(1 -> Some(4), 2 -> Some(7)), Map(2 -> Some(9))))
    val after = XlsbFormula.Context(Map(9 -> "New"), Map(4 -> "Tax", 7 -> "Rate"))
    assertEquals(decoded(rewritten, after), "Tax+New!$B4+Rate+1&\"Input\"")
    assertEquals(input.toVector, orig.toVector)
    assertEquals(ok(XlsbFormulaReindex.rewrite(input, Map(99 -> None))).toVector, input.toVector)
  }

  test("resizing for removed names and sheets adjusts conditional branch offsets and tokens") {
    val ctx = XlsbFormula.Context(Map(1 -> "Lost"), Map(1 -> "Removed"))
    val code = ok(XlsbFormula.encode("IF(1,Removed+1,CHOOSE(2,Lost!A1,3))", origin, ctx))
    val after = ok(XlsbFormulaReindex.rewrite(code, Map(1 -> None), Map(1 -> None)))
    assertEquals(decoded(after, XlsbFormula.Context()), "IF(1,#NAME?+1,CHOOSE(2,#REF!,3))")
    // IF skip length counts the shorter replacement branch and its four-byte PtgAttrGoTo.
    val ifAttr = after.indexWhere(_ == 0x19.toByte)
    assertEquals((after(ifAttr + 2) & 255) | ((after(ifAttr + 3) & 255) << 8), 10)
  }

  test("external names keep their external name-table ID unless the source is explicitly local") {
    val b = frame(hex("59020003000000"))
    val foreign = ok(XlsbFormulaReindex.rewrite(b, Map(3 -> Some(12)), Map(2 -> Some(1))))
    assertEquals(foreign.toVector, frame(hex("59010003000000")).toVector)
    val local = ok(XlsbFormulaReindex.rewrite(b, Map(3 -> Some(12)), Map(2 -> Some(1)), Set(2)))
    assertEquals(local.toVector, frame(hex("5901000c000000")).toVector)
  }

  test("array auxiliary bytes remain exact after token size changes") {
    val ctx = XlsbFormula.Context(names = Map(1 -> "Removed"))
    val original = ok(XlsbFormula.encode("SUM({1,2},Removed)", origin, ctx))
    val result = ok(XlsbFormulaReindex.rewrite(original, Map(1 -> None)))
    assertEquals(decoded(result, XlsbFormula.Context()), "SUM({1,2},#REF!)")
    def suffix(b: Array[Byte]) =
      b.drop(4 + java.nio.ByteBuffer.wrap(b).order(java.nio.ByteOrder.LITTLE_ENDIAN).getInt(0))
    assertEquals(suffix(result).toVector, suffix(original).toVector)
  }

  test(
    "a malformed token or unsupported opcode refuses a structural edit without altering source"
  ) {
    assert(XlsbFormulaReindex.rewrite(frame(hex("4301")), Map(1 -> Some(2))).isLeft)
    val unknown = frame(hex("18fe"))
    assert(
      XlsbFormulaReindex
        .rewrite(unknown, Map(1 -> Some(2)))
        .left
        .toOption
        .exists(_.isInstanceOf[XLError.UnsupportedCapability])
    )
    assertEquals(ok(XlsbFormulaReindex.rewrite(unknown, Map.empty)).toVector, unknown.toVector)
  }

  test(
    "scan resident PtgList identities and ordinals without evaluating the surrounding function"
  ) {
    val structured = hex("1819000012000100000000000100")
    val all = hex("1819000000000200000000000000")
    val b = frame(structured ++ all ++ hex("4202fe7e"))
    assertEquals(ok(XlsbFormulaReindex.tableReferences(b)), Vector(1 -> Some(0 -> 1), 2 -> None))
    val deleted = structured.clone(); deleted(5) = 0x10
    assertEquals(ok(XlsbFormulaReindex.tableReferences(frame(deleted))), Vector.empty)
    assert(XlsbFormulaReindex.tableReferences(frame(hex("18fe"))).isLeft)
  }
