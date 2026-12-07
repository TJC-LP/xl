package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row, SheetName}
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.sheets.*
import com.tjclp.xl.styles.color.Color

class XlsbLayoutOverlaySpec extends FunSuite:
  private val base = Sheet(SheetName.unsafe("Layout"))
  private def expect[A](x: XLResult[A]): A = x.fold(e => fail(e.message), identity)
  private def records(b: Array[Byte]) = expect(
    Biff12.foldFrames("s", b, Vector.empty[(Int, Array[Byte])])((a, r) =>
      Right(a :+ (r.kind -> r.payloadBytes))
    )
  )

  private val source = Biff12Out.encode { p =>
    p.record(129)
    p.record(
      147,
      Biff12Out.encode { q =>
        q.short(0x4c9); q.byte(3); q.long(0); q.int(-1); q.int(-1); q.wideString("MacroCodeName")
      }
    )
    p.record(390)
    p.record(
      60,
      Biff12Out.encode { q => q.int(2); q.int(6); q.int(2560); q.int(0); q.short(6) }
    ) // custom width and best-fit
    p.record(391)
    p.record(145)
    p.record(
      0,
      Biff12Out.encode { q =>
        q.int(15); q.int(0); q.short(300); q.short(3); q.byte(1); q.int(1); q.int(3); q.int(3)
      }
    )
    p.record(4, Biff12Out.encode { q => q.int(3); q.int(0); q.byte(1) })
    p.record(146)
    p.record(
      478,
      Biff12Out.encode { q =>
        Vector(9, 100, 1200, 1200, 4, 1, 1, 1).foreach(q.int); q.short(0x8);
        q.wideString("printer9")
      }
    )
    p.record(35, Biff12Out.encode(_.int(17)))
    p.record(1, Array[Byte](7, 6, 5))
    p.record(36)
    p.record(130)
  }

  test(
    "editing widths, notes-independent row properties, margins and tab color respects other source fields"
  ) {
    val old = expect(XlsbSheetLayout.read("s", source, base))
    val newRange = CellRange(ARef.from0(2, 2), ARef.from0(4, 2))
    val changed = old.copy(
      tabColor = Some(Color.fromRgb(17, 31, 98)),
      columnProperties = old.columnProperties
        .updated(Column.from0(4), ColumnProperties(width = Some(11.5), hidden = true)),
      rowProperties = old.rowProperties
        .updated(Row.from0(15), RowProperties(height = Some(32)))
        .updated(Row.from0(2), RowProperties(hidden = true)),
      mergedRanges = Set(newRange),
      pageSetup = old.pageSetup.map(_.copy(scale = 125, margins = Some(PageMargins.default)))
    )
    val out = expect(XlsbLayoutOverlay.patch("s", source, old, changed, Map.empty))
    val reread = expect(XlsbSheetLayout.read("s", out, base))
    assertEquals(reread.tabColor, changed.tabColor)
    assertEquals(reread.pageSetup, changed.pageSetup)
    assertEquals(reread.rowProperties, changed.rowProperties)
    assertEquals(reread.columnProperties, changed.columnProperties)
    assertEquals(reread.mergedRanges, changed.mergedRanges)
    val original = records(source); val edited = records(out)
    def first(rs: Vector[(Int, Array[Byte])], id: Int) =
      rs.find(_._1 == id).getOrElse(fail(s"missing $id"))._2
    assertEquals(first(edited, 147).drop(11).toVector, first(original, 147).drop(11).toVector)
    assertEquals(first(edited, 478).drop(8).toVector, first(original, 478).drop(8).toVector)
    assertEquals(first(edited, 4).toVector, first(original, 4).toVector)
    assertEquals(edited.filter(_._1 == 60).map(x => x._2(16) & 4), Vector(4, 4, 4))
    val updatedRow = edited.filter(_._1 == 0).last._2
    assertEquals(updatedRow(10), 3.toByte)
    assertEquals(updatedRow.drop(12).toVector, first(original, 0).drop(12).toVector)
    assertEquals(
      edited.takeRight(4).map((id, b) => id -> b.toVector),
      original.takeRight(4).map((id, b) => id -> b.toVector)
    )
    assertEquals(
      expect(XlsbLayoutOverlay.patch("s", source, old, old, Map.empty)).toVector,
      source.toVector
    )
  }
