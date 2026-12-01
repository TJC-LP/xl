package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import java.util.HexFormat
import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.error.{XLResult, XLError}

class XlsbFormulaGridEditSpec extends FunSuite:
  import XlsbFormulaGridEdit.{Axis, Edit}
  private def ok[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)
  private def a(c: Int, r: Int) = ARef.from1(c, r)
  private val at = a(4, 6)
  private val ctx = XlsbFormula.Context(sheets =
    Map(1 -> "Sales", 3 -> "Other", 4 -> "First:Sales", 9 -> "[1]Sales")
  )
  private def frame(tokens: Array[Byte], extra: Array[Byte] = Array.emptyByteArray) =
    Biff12Out.encode { o =>
      o.int(tokens.length); o.bytes(tokens); o.int(extra.length); o.bytes(extra)
    }
  private def decoded(
    b: Array[Byte],
    at: ARef,
    context: XlsbFormula.Context = ctx,
    shared: Boolean = false
  ): String =
    ok(XlsbFormula.decode(b, at, context, shared)) match
      case XlsbFormula.Decoded.Expression(s, _) => s
      case x => fail(x.toString)
  private def hex(s: String) = HexFormat.of().parseHex(s)
  private def translated(
    s: String,
    edit: Edit,
    next: ARef = at,
    owner: String = "Sales",
    context: XlsbFormula.Context = ctx,
    shared: Boolean = false
  ): String =
    val b = ok(XlsbFormula.encode(s, at, context, shared))
    val result = ok(XlsbFormulaGridEdit.rewrite(b, at, next, owner, edit, context, shared))
    decoded(result, next, context, shared)

  test(
    "insert shifts relative and absolute axes, retains whole-axis shapes, and leaves other sheets alone"
  ) {
    val expr = "A1+$B$4+Other!$A4+Sales!C4+SUM(B:B)+SUM(2:4)"
    assertEquals(
      translated(expr, Edit("sales", Axis.Rows, 2, 2), a(4, 8)),
      "A1+$B$6+Other!$A4+Sales!C6+SUM(B:B)+SUM(2:6)"
    )
    assertEquals(
      translated("B1+SUM(B:C)+SUM(3:3)", Edit("Sales", Axis.Columns, 1, 1), a(5, 6)),
      "C1+SUM(C:D)+SUM(3:3)"
    )
  }

  test("deletion contracts edge and internal intervals, invalidating fully removed references") {
    val edit = Edit("Sales", Axis.Rows, 1, -2)
    assertEquals(
      translated("SUM(A1:A2,A2:A5,A4:A5,A1:A5)", edit, a(4, 4)),
      "SUM(A1:A1,A2:A3,A2:A3,A1:A3)"
    )
    assertEquals(translated("SUM(A2:A3)+$B$3", edit, a(4, 4)), "SUM(#REF!)+#REF!")
    val offGrid = Edit("Sales", Axis.Rows, 1048575, 1)
    assertEquals(
      translated("A1048576+SUM(A1048575:A1048576)", offGrid),
      "#REF!+SUM(A1048575:A1048576)"
    )
  }

  test(
    "a single-sheet edit moves a qualified operand, preserves multi-sheet spans and external locations"
  ) {
    assertEquals(
      translated(
        "SUM('First:Sales'!A2)+Sales!A2+'[1]Sales'!A2",
        Edit("Sales", Axis.Rows, 1, 2),
        owner = "Other"
      ),
      "SUM('First:Sales'!A2)+Sales!A4+'[1]Sales'!A2"
    )
    val raw = ok(XlsbFormula.encode("Sales!A4", at, ctx))
    assert(
      XlsbFormulaGridEdit
        .rewrite(raw, at, at, "Other", Edit("Sales", Axis.Rows, 1, 1), XlsbFormula.Context())
        .isLeft
    )
    assertEquals(
      ok(
        XlsbFormulaGridEdit.rewrite(
          raw,
          at,
          at,
          "Other",
          Edit("Sales", Axis.Rows, 1, 1),
          XlsbFormula.Context(),
          unaffectedXtis = Set(1)
        )
      ).toVector,
      raw.toVector
    )
  }

  test("relative shared tokens resolve against old origin and rebase against the moved member") {
    assertEquals(
      translated("A1+A4+$A4+A$1", Edit("Sales", Axis.Rows, 2, 1), a(4, 7), shared = true),
      "A1+A5+$A5+A$1"
    )
    val raw = ok(XlsbFormula.encode("A1", at, ctx, shared = true))
    assertEquals(
      ok(
        XlsbFormulaGridEdit.rewrite(
          raw,
          at,
          at,
          "Sales",
          Edit("Sales", Axis.Rows, 90, 1),
          ctx,
          true
        )
      ).toVector,
      raw.toVector
    )
  }

  test("traversable opaque calls keep their bytes, operand classes and array payloads") {
    val raw = ok(XlsbFormula.encode("SUM({1,2},B3)", at, ctx))
    val cce = ByteBuffer.wrap(raw).order(ByteOrder.LITTLE_ENDIAN).getInt(0)
    val orig = raw.clone()
    raw(4 + cce - 2) = 0xee.toByte; raw(4 + cce - 1) = 0x7e
    assert(ok(XlsbFormula.decode(raw, at, ctx)).isInstanceOf[XlsbFormula.Decoded.Opaque])
    val result = ok(
      XlsbFormulaGridEdit.rewrite(raw, at, a(4, 7), "Sales", Edit("Sales", Axis.Rows, 1, 1), ctx)
    )
    assertEquals(result.drop(4 + cce).toVector, raw.drop(4 + cce).toVector)
    assertEquals(result(4 + cce - 2), 0xee.toByte)
    val copy = result.clone(); copy(4 + cce - 2) = orig(4 + cce - 2);
    copy(4 + cce - 1) = orig(4 + cce - 1)
    assertEquals(decoded(copy, a(4, 7)), "SUM({1,2},B4)")
  }

  test("shared anchors and cached memory areas use ancillary coordinates in the matching order") {
    val exp = frame(hex("0103000000"), hex("02000000"))
    val after =
      ok(XlsbFormulaGridEdit.rewrite(exp, at, at, "Sales", Edit("Sales", Axis.Columns, 1, 1), ctx))
    assertEquals(after.toVector, frame(hex("0103000000"), hex("03000000")).toVector)
    val gone =
      ok(XlsbFormulaGridEdit.rewrite(exp, at, at, "Sales", Edit("Sales", Axis.Columns, 2, -1), ctx))
    assertEquals(decoded(gone, at), "#REF!")
    val code = hex("26000000001b0025000000000200000000c000c025010000000300000000c000c00f19100000")
    val extra = Biff12Out.encode { o => o.int(2); List(1, 2, 0, 0, 4, 6, 0, 1).foreach(o.int) }
    val updated = ok(
      XlsbFormulaGridEdit.rewrite(
        frame(code, extra),
        at,
        a(4, 4),
        "Sales",
        Edit("Sales", Axis.Rows, 1, -2),
        ctx
      )
    )
    assertEquals(
      updated.drop(4 + code.length + 4).toVector,
      Biff12Out.encode { o => List(1, 2, 4, 0, 1).foreach(o.int) }.toVector
    )
  }

  test("table column ordinals move within their resized table, including a removed column") {
    val table =
      XlsbFormula.Table("Sales", "Grid", "Grid", CellRange(a(2, 1), a(4, 6)), Vector("A", "B", "C"))
    val c = ctx.copy(tables = Map(1 -> table))
    val b = ok(XlsbFormula.encode("SUM(Grid[C])", at, c))
    val inserted =
      ok(XlsbFormulaGridEdit.rewrite(b, at, a(5, 6), "Sales", Edit("Sales", Axis.Columns, 2, 1), c))
    val after = c.copy(tables =
      Map(
        1 -> table.copy(range = CellRange(a(2, 1), a(5, 6)), columns = Vector("A", "New", "B", "C"))
      )
    )
    assertEquals(decoded(inserted, a(5, 6), after), "SUM(Grid[C])")
    val removed =
      ok(XlsbFormulaGridEdit.rewrite(b, at, at, "Sales", Edit("Sales", Axis.Columns, 3, -1), c))
    assertEquals(decoded(removed, at, c), "SUM(#REF!)")
  }
