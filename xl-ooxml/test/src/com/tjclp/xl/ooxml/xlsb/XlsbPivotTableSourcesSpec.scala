package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.tables.{TableColumn, TableSpec}

class XlsbPivotTableSourcesSpec extends FunSuite:
  private def ok[A](v: XLResult[A]): A = v.fold(e => fail(e.message), identity)
  private val source = Biff12Out.encode { p =>
    // A real Excel-revision ACUID can precede BrtBeginPivotCacheDef.
    p.record(37, Biff12Out.encode(_.int(0))); p.record(3072, new Array[Byte](16)); p.record(38)
    p.record(179); p.record(185, new Array[Byte](8))
    p.record(
      187,
      Biff12Out.encode { q => q.byte(1); q.byte(0); q.byte(0); q.wideString("Revenue") }
    )
    p.record(188); p.record(186); p.record(180)
  }
  private val table = TableSpec(
    "Revenue",
    "Revenue",
    CellRange(ARef.from0(1, 2), ARef.from0(2, 12)),
    Vector(TableColumn(1, "Name"), TableColumn(2, "Value")),
    showTotalsRow = true
  )
  test(
    "rename pivot source names and convert removed table sources to the fixed worksheet range excluding totals"
  ) {
    val after = table.copy(name = "Sales", displayName = "Sales")
    val renamed = ok(
      XlsbPivotTableSources.patch(
        "cache",
        source,
        "Quarter",
        Vector(XlsbPivotTableSources.Change(table, Some(after)))
      )
    ).getOrElse(fail("missing rename"))
    assert(renamed.toVector.containsSlice("Sales".getBytes("UTF-16LE").toVector))
    val removed = ok(
      XlsbPivotTableSources.patch(
        "cache",
        renamed,
        "Quarter",
        Vector(XlsbPivotTableSources.Change(after, None))
      )
    ).getOrElse(fail("missing range update"))
    ok(Biff12.foldFrames("cache", removed, ()) { (_, r) =>
      if r.kind != 187 then Right(())
      else
        for
          flags <- r.byte(0); scope <- r.byte(2); name <- r.string(3, 31);
          range <- XlsbSheetObjects.range(r, 7 + 2 * name.length)
        yield
          assertEquals(flags, 0); assertEquals(scope, 2); assertEquals(name, "Quarter")
          assertEquals(range, CellRange(ARef.from0(1, 2), ARef.from0(2, 11)))
    })
  }
  test("changing a pivot-backed field schema requires reconciling cached fields first") {
    val altered =
      table.copy(columns = table.columns.updated(1, table.columns(1).copy(name = "Other")))
    assert(
      XlsbPivotTableSources
        .patch(
          "cache",
          source,
          "Quarter",
          Vector(XlsbPivotTableSources.Change(table, Some(altered)))
        )
        .isLeft
    )
  }
