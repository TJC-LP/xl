package com.tjclp.xl.ooxml.xlsb
import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.context.XlsbAxisStep
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.tables.{TableColumn, TableSpec}

class XlsbSortedTableShiftSpec extends FunSuite:
  private def ok[A](x: XLResult[A]) = x.fold(e => fail(e.message), identity)
  private def range(a: String) = CellRange.parse(a).fold(fail(_), identity)
  test(
    "the native table sort follows a verified grid shift, including insertions within its sort range"
  ) {
    val t = TableSpec(
      "Sales",
      "Sales",
      range("C3:D6"),
      Vector(TableColumn(1, "Region"), TableColumn(7, "Total"))
    )
    val source = ok(XlsbTables.write(t, 1, XlsbFormula.Context()))
    val sorted = Biff12Out.encode { p =>
      ok(Biff12.foldFrames("table", source, ()) { (_, r) =>
        if r.kind == 345 then
          p.record(
            530,
            Biff12Out.encode(o => { o.short(0); XlsbWriter.writeRange(o, range("C4:D6")) })
          )
          p.record(
            532,
            Biff12Out.encode(o => {
              o.short(1); XlsbWriter.writeRange(o, range("D4:D6")); o.int(123); o.int(0)
            })
          )
          p.record(533); p.record(531)
        p.record(r.kind, r.payloadBytes); Right(())
      })
    }
    val target = t.copy(range = range("C5:D9"))
    val steps = Vector(XlsbAxisStep("sheet", true, 1, 2), XlsbAxisStep("sheet", true, 6, 1))
    val out =
      ok(XlsbTableOverlay.patch("table", sorted, t, target, 1, XlsbFormula.Context(), steps))
    val coords = ok(
      Biff12.foldFrames("table", out, Vector.empty[String])((s, r) =>
        if r.kind == 530 || r.kind == 532 then XlsbSheetObjects.range(r, 2).map(a => s :+ a.toA1)
        else Right(s)
      )
    )
    assertEquals(coords, Vector("C6:D9", "D6:D9"))
    assert(XlsbTableOverlay.patch("table", sorted, t, target, 1, XlsbFormula.Context()).isLeft)
    assert(
      XlsbTableOverlay
        .patch(
          "table",
          sorted,
          t,
          target.copy(columns = target.columns.reverse),
          1,
          XlsbFormula.Context(),
          steps
        )
        .isLeft
    )
  }

  test(
    "calculated and totals formulas follow referenced sheets without overwriting a user-edited total"
  ) {
    val ctx =
      XlsbFormula.Context(sheets = Map(0 -> "Data", 1 -> "Rates"), currentSheet = Some("Data"))
    val e = XlsbFormulaGridEdit.Edit("Rates", XlsbFormulaGridEdit.Axis.Rows, 1, 2)
    val steps = Vector(XlsbAxisTableFormulas.Step(e, Map.empty))
    def part(total: String) = Biff12Out.encode(o => {
      o.record(
        343,
        Biff12Out.encode { p =>
          XlsbWriter.writeRange(p, range("A1:B5")); p.int(0); p.int(1); p.int(1); p.int(1)
        }
      )
      o.record(347, Biff12Out.encode(_.int(17)))
      o.record(
        351,
        Biff12Out.encode(p => {
          p.byte(0); p.bytes(ok(XlsbFormula.encode("Rates!A2+1", ARef.from0(0, 1), ctx)))
        })
      )
      o.record(
        352,
        Biff12Out.encode(p => {
          p.byte(0); p.bytes(ok(XlsbFormula.encode(total, ARef.from0(0, 4), ctx)))
        })
      )
      o.record(348); o.record(344)
    })
    val src = part("SUM(Rates!A2:A5)")
    val edited = part("Rates!C10")
    val next = ok(XlsbAxisTableFormulas("table", src, edited, "Data", steps, ctx, Set.empty))
    val rendered = ok(Biff12.foldFrames("table", next, Vector.empty[String]) { (acc, r) =>
      if r.kind == 351 || r.kind == 352 then
        XlsbFormula
          .decode(r.payloadBytes.drop(1), ARef.from0(0, if r.kind == 351 then 1 else 4), ctx)
          .map {
            case XlsbFormula.Decoded.Expression(text, _) => acc :+ text
            case _ => fail("expected rendered table expression")
          }
      else Right(acc)
    })
    assertEquals(rendered, Vector("Rates!A4+1", "Rates!C10"))
  }

  test(
    "deleting the original first data row leaves Excel's calculated-column relative formula at its new first data row"
  ) {
    // From a headless Aspose workbook and its independent first-data-row deletion.
    val raw = java.util.HexFormat.of().parseHex("000b000000440100000000c01e02000500000000")
    def file(last: Int) = Biff12Out.encode { o =>
      o.record(
        343,
        Biff12Out.encode { p =>
          XlsbWriter.writeRange(p, range(s"A1:B$last")); p.int(0); p.int(1); p.int(1); p.int(0)
        }
      )
      o.record(347, Biff12Out.encode(_.int(1))); o.record(348)
      o.record(347, Biff12Out.encode(_.int(2))); o.record(351, raw); o.record(348); o.record(344)
    }
    val edit = XlsbFormulaGridEdit.Edit("Data", XlsbFormulaGridEdit.Axis.Rows, 1, -1)
    val staged = file(4)
    val next = ok(
      XlsbAxisTableFormulas(
        "table",
        file(5),
        staged,
        "Data",
        Vector(XlsbAxisTableFormulas.Step(edit, Map.empty)),
        XlsbFormula.Context(),
        Set.empty
      )
    )
    assert(java.util.Arrays.equals(next, staged))
  }
