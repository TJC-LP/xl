package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.error.XLResult

class XlsbAxisPivotsSpec extends FunSuite:
  private def ok[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)
  private def move(rows: Boolean, at: Int, by: Int) = XlsbFormulaGridEdit.Edit(
    "Tabelle1",
    if rows then XlsbFormulaGridEdit.Axis.Rows else XlsbFormulaGridEdit.Axis.Columns,
    at,
    by
  )
  private def frame(bytes: Array[Byte], kind: Int) =
    ok(
      Biff12.foldFrames("x", bytes, Vector.empty[Biff12.Record])((s, r) =>
        Right(if r.kind == kind then s :+ r else s)
      )
    )(0)
  // The source-range and view body fields are taken from the headless XLSB export of
  // Apache POI's ExcelPivotTableSample.xlsx, which contains two independently authored pivot views.
  private val input = java.util.HexFormat
    .of()
    .parseHex("0000020800000054006100620065006c006c006500310000000000030000000000000002000000")
  private def cache(flags: Int, range: Array[Byte]) = Biff12Out.encode(o => {
    o.record(179, Array[Byte](3, 3, 3, flags.toByte) ++ Array.fill[Byte](17)(0));
    o.record(185, Array.fill[Byte](8)(0))
    o.record(187, range); o.record(188); o.record(186); o.record(180)
  })
  private val noName = (_: Option[String], _: String) => None
  test(
    "local range source moves, requests refresh for resized data and preserves the existing cache snapshot"
  ) {
    val b = cache(17, input)
    val shifted = ok(XlsbAxisPivots.cache("cache", b, Vector(move(true, 0, 1)), noName))
    assertEquals(ok(XlsbSheetObjects.range(frame(shifted, 187), 23)).toA1, "A2:C5")
    assertEquals(ok(frame(shifted, 179).byte(3)), 17)
    val resized = ok(XlsbAxisPivots.cache("cache", b, Vector(move(true, 2, 1)), noName))
    assertEquals(ok(XlsbSheetObjects.range(frame(resized, 187), 23)).toA1, "A1:C5")
    assertEquals(ok(frame(resized, 179).byte(3)), 23)
    assert(XlsbAxisPivots.cache("cache", cache(1, input), Vector(move(true, 2, -1)), noName).isLeft)
    assert(XlsbAxisPivots.cache("cache", b, Vector(move(false, 2, -1)), noName).isLeft)
  }
  test(
    "named table source retains its exact binding, external workbooks never follow local edits"
  ) {
    val named = Biff12Out.encode(o => { o.byte(1); o.byte(0); o.byte(0); o.wideString("Sales") })
    val b = cache(17, named)
    val n = ok(
      XlsbAxisPivots.cache(
        "cache",
        b,
        Vector(move(true, 2, 1)),
        (_, name) =>
          Option.when(name == "Sales")("Tabelle1" -> CellRange(ARef.from0(0, 0), ARef.from0(3, 4)))
      )
    )
    assertEquals(frame(n, 187).payloadBytes.toVector, named.toVector)
    assertEquals(ok(frame(n, 179).byte(3)), 23)
    val external = cache(
      17,
      Biff12Out.encode(p => {
        p.byte(0); p.byte(0); p.byte(3); p.wideString("Tabelle1"); p.wideString("rId1");
        p.bytes(input.takeRight(16))
      })
    )
    assert(
      java.util.Arrays.equals(
        external,
        ok(XlsbAxisPivots.cache("cache", external, Vector(move(true, 1, 2)), noName))
      )
    )
  }
  test(
    "a pivot report and its first data/header indices move as a unit; partial edits identify the report"
  ) {
    val original = Biff12Out.encode(o => {
      o.record(280, Array.fill[Byte](12)(16));
      o.record(314, Biff12Out.encode(p => Vector(2, 6, 0, 3, 3, 4, 1, 0, 0).foreach(p.int)));
      o.record(315)
    })
    val moved =
      ok(XlsbAxisPivots.report("report", original, Vector(move(true, 1, 2), move(false, 0, 1))))
    val next = frame(moved, 314)
    assertEquals(ok(XlsbSheetObjects.range(next, 0)).toA1, "B5:E9")
    assertEquals((ok(next.int(16)), ok(next.int(20)), ok(next.int(24))), (5, 6, 2))
    assert(XlsbAxisPivots.report("report", original, Vector(move(true, 4, -1))).isLeft)
  }

  test("cache and view root revision prefixes retain their original bytes and edit offsets") {
    def prefix(owner: Int) = Biff12Out.encode { out =>
      out.record(37, Array[Byte](1, 0, 0, 16, owner.toByte, -128))
      out.record(3072, (1 to 16).map(_.toByte).toArray)
      out.record(38)
    }
    val uid = prefix(0)
    val source = cache(17, input)
    val edit = Vector(move(true, 0, 1))
    val bare = ok(XlsbAxisPivots.cache("cache", source, edit, noName))
    val withId = ok(XlsbAxisPivots.cache("cache", uid ++ source, edit, noName))
    assertEquals(withId.toVector, (uid ++ bare).toVector)
    val view = Biff12Out.encode { out =>
      out.record(280, Array.fill[Byte](12)(16))
      out.record(314, Biff12Out.encode(q => Vector(2, 6, 0, 3, 3, 4, 1, 0, 0).foreach(q.int)))
      out.record(315)
    }
    val moved = ok(XlsbAxisPivots.report("report", view, edit))
    assertEquals(
      ok(XlsbAxisPivots.report("report", uid ++ view, edit)).toVector,
      (uid ++ moved).toVector
    )
    assert(XlsbAxisPivots.cache("cache", prefix(88) ++ source, edit, noName).isLeft)
    assert(XlsbAxisPivots.cache("cache", uid ++ uid ++ source, edit, noName).isLeft)
  }

  test("a two-column PivotTable page layout covers both label/value pairs") {
    val report = Biff12Out.encode { p =>
      p.record(280, new Array[Byte](16))
      p.record(314, Biff12Out.encode(q => Vector(4, 7, 0, 1, 5, 5, 1, 1, 2).foreach(q.int)))
      p.record(315)
    }
    assert(XlsbAxisPivots.report("pivot", report, Vector(move(false, 3, 1))).isLeft)
    assertEquals(
      ok(XlsbAxisPivots.report("pivot", report, Vector(move(false, 5, 1)))).toVector,
      report.toVector
    )
  }
