package com.tjclp.xl.ooxml.xlsb
import munit.FunSuite
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.error.XLResult

class XlsbDeletedXtiSpec extends FunSuite:
  private def ok[A](x: XLResult[A]) = x.fold(e => fail(e.message), identity)
  private val origin = ARef.from0(0, 0)
  test(
    "known missing sheet endpoints produce #REF! even when stale coordinates still follow the token"
  ) {
    import XlsbFormulaTables.{Supplier, Xti}
    val table = XlsbFormulaTables(
      suppliers = Vector(Supplier.Self),
      xtis = Vector(Xti(0, -1, -1), Xti(0, -1, -1), Xti(0, -2, -2), Xti(9, -1, -1))
    )
    val ctx = table.context(Vector.empty, -1, Map.empty)
    assertEquals(ctx.deletedXtis, Set(0, 1))
    // Actual MyBrokenRange, MyDataTypes and OneRange from calamine tests/formula_values.xlsb.
    val bytes = Vector(
      "0f0000003d010006000000060000000000030000000000",
      "0f0000003b000000000000050000000000000000000000",
      "090000003a010000000000000000000000"
    ).map(java.util.HexFormat.of().parseHex)
    bytes.foreach { raw =>
      val expr = ok(XlsbFormula.decode(raw, origin, ctx, shared = true))
      assertEquals(expr.asInstanceOf[XlsbFormula.Decoded.Expression].text, "#REF!")
      val saved = ok(
        XlsbFormulaGridEdit.rewrite(
          raw,
          origin,
          ARef.from0(0, 1),
          "Data",
          XlsbFormulaGridEdit.Edit("Data", XlsbFormulaGridEdit.Axis.Rows, 0, 1),
          ctx,
          shared = true
        )
      )
      assertEquals(saved.toVector, raw.toVector)
    }
    val unbound = bytes(2).clone(); unbound(5) = 3
    assert(ok(XlsbFormula.decode(unbound, origin, ctx)).isInstanceOf[XlsbFormula.Decoded.Opaque])
    assert(
      XlsbFormulaGridEdit
        .rewrite(
          unbound,
          origin,
          ARef.from0(0, 1),
          "Data",
          XlsbFormulaGridEdit.Edit("Data", XlsbFormulaGridEdit.Axis.Rows, 0, 1),
          ctx
        )
        .isLeft
    )
  }
