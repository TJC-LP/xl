package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.{XlsxReader, XlsxWriter}
import com.tjclp.xl.ooxml.worksheet.AutoFilterCodec
import com.tjclp.xl.sheets.*
import com.tjclp.xl.styles.{Dxf, DxfFont}
import com.tjclp.xl.workbooks.Workbook

class XlsbFiltersSpec extends FunSuite:
  private def expect[A](v: XLResult[A]): A = v.fold(e => fail(e.message), identity)
  private val range = CellRange(ARef.from0(1, 1), ARef.from0(12, 19))
  private val dx = Dxf(font = Some(DxfFont(bold = Some(true))))
  private val cols = Vector(
    FilterColumn(
      0,
      FilterCriteria
        .Values(Vector("yes", "å"), true, Vector(FilterDateGroup(FilterDatePart.Month, 2025, 10)))
    ),
    FilterColumn(
      1,
      FilterCriteria.Custom(
        Vector(
          CustomFilter(FilterCompareOp.GreaterThan, FilterOperand.Number(42)),
          CustomFilter(FilterCompareOp.LessThanOrEqual, FilterOperand.Number(90))
        ),
        true
      )
    ),
    FilterColumn(2, FilterCriteria.Dynamic(DynamicFilterKind.ThisMonth, Some(45658), Some(45689))),
    FilterColumn(3, FilterCriteria.Top10(15, top = false, percent = true, appliedValue = Some(81))),
    FilterColumn(4, FilterCriteria.ColorFilter(0, true, Some(dx))),
    FilterColumn(5, FilterCriteria.IconFilter(FilterIconSet.ThreeArrows, 2)),
    FilterColumn(
      6,
      FilterCriteria.Custom(Vector(CustomFilter(FilterCompareOp.Equal, FilterOperand.Bool(true)))),
      hiddenButton = true
    ),
    FilterColumn(
      7,
      FilterCriteria.Custom(
        Vector(CustomFilter(FilterCompareOp.NotEqual, FilterOperand.NonBlanks))
      ),
      showButton = false
    ),
    FilterColumn(
      8,
      FilterCriteria.Custom(Vector(CustomFilter(FilterCompareOp.Equal, FilterOperand.Text("a*"))))
    )
  )
  private val state = AutoFilterState.Filtered(range, cols)
  private val blank = Sheet(SheetName.unsafe("Filtered"))
  private def worksheet(filter: Array[Byte]): Array[Byte] = Biff12Out.encode { out =>
    out.record(129); out.record(145); out.record(146); out.bytes(filter); out.record(130)
  }
  test(
    "all classic filter families preserve native operands, comparison operators and column buttons"
  ) {
    val bytes = worksheet(expect(XlsbFilters.write(Some(state), Map(dx -> 0))))
    val result = expect(XlsbFilters.read("sheet", bytes, Vector(Some(dx))))
    assertEquals(result.state, Some(state))
    assert(!result.opaqueColumns)
    val moved = range.copy(end = ARef.from0(13, 22))
    val newCols = cols.updated(0, cols(0).copy(hiddenButton = true))
    val after = AutoFilterState.Filtered(moved, newCols)
    val updated =
      expect(XlsbFilterOverlay.patch("sheet", bytes, Some(state), Some(after), Map(dx -> 0)))
    assertEquals(expect(XlsbFilters.read("sheet", updated, Vector(Some(dx)))).state, Some(after))
  }

  test("XLSX writes newly authored filter differential styles and reads the same criteria") {
    val workbook = Workbook(blank.copy(autoFilter = Some(state)))
    val bytes = expect(XlsxWriter.writeToBytes(workbook))
    val read = expect(XlsxReader.readFromBytes(bytes))
    assertEquals(read.sheets(0).autoFilter, Some(state))
  }

  test("column insertion and deletion remap criteria relative to their shifted filter range") {
    val s = blank.copy(autoFilter = Some(state))
    val moved = s.insertColumns(3, 2)
    val expected = cols.map(c => if c.colId >= 2 then c.copy(colId = c.colId + 2) else c)
    assertEquals(
      moved.autoFilter,
      Some(AutoFilterState.Filtered(range.copy(end = ARef.from0(14, 19)), expected))
    )
    val deleted = s.deleteColumns(2, 1)
    assertEquals(
      deleted.autoFilter,
      Some(
        AutoFilterState.Filtered(
          range.copy(end = ARef.from0(11, 19)),
          cols
            .filterNot(_.colId == 1)
            .map(c => if c.colId > 1 then c.copy(colId = c.colId - 1) else c)
        )
      )
    )
  }

  test(
    "opaque extension inside a filter column keeps that source filter range and refuses destructive criteria replacement"
  ) {
    val original = Biff12Out.encode { p =>
      p.record(161, Biff12Out.encode(o => Vector(1, 19, 1, 12).foreach(o.int)))
      p.record(163, Biff12Out.encode(o => { o.int(0); o.short(0) }))
      p.record(35, Biff12Out.encode(_.int(0))); p.record(1112, Array[Byte](1)); p.record(36)
      p.record(164); p.record(162)
    }
    val bytes = worksheet(original)
    val raw = expect(XlsbFilters.read("s", bytes))
    assert(raw.opaqueColumns)
    assertEquals(raw.state, Some(AutoFilterState.Ranged(range)))
    assert(XlsbFilterOverlay.patch("s", bytes, raw.state, Some(state), Map(dx -> 0)).isLeft)
  }

  test(
    "two custom predicates decode Microsoft's AND=0 and OR=1 wire values independently of our writer"
  ) {
    val fs = Vector(
      CustomFilter(FilterCompareOp.GreaterThan, FilterOperand.Number(2)),
      CustomFilter(FilterCompareOp.LessThan, FilterOperand.Number(5))
    )
    for (raw, and) <- Vector(0 -> true, 1 -> false) do
      val b = Biff12Out.encode { p =>
        p.record(161, Biff12Out.encode(o => Vector(1, 19, 1, 12).foreach(o.int)));
        p.record(163, Biff12Out.encode(o => { o.int(1); o.short(0) }))
        p.record(172, Biff12Out.encode(_.int(raw)))
        p.record(174, Biff12Out.encode(o => { o.byte(4); o.byte(4); o.double(2) }))
        p.record(174, Biff12Out.encode(o => { o.byte(4); o.byte(1); o.double(5) }))
        p.record(173); p.record(164); p.record(162)
      }
      val state = Some(
        AutoFilterState.Filtered(range, Vector(FilterColumn(1, FilterCriteria.Custom(fs, and))))
      )
      assertEquals(expect(XlsbFilters.read("sheet", worksheet(b))).state, state)
      val serial = expect(XlsbFilters.write(state)); assert(serial.sameElements(b))
  }

  test(
    "editing one standard predicate leaves a neighboring unknown native filter column byte-for-byte intact"
  ) {
    val a = FilterColumn(0, FilterCriteria.Values(Vector("A", "B")))
    val b = FilterColumn(0, FilterCriteria.Values(Vector("B")))
    val old = expect(XlsbFilters.write(Some(AutoFilterState.Filtered(range, Vector(a)))))
    val extra = Biff12Out.encode { p =>
      p.record(163, Biff12Out.encode(o => { o.int(1); o.short(0) }));
      p.record(35, Biff12Out.encode(_.int(0xe02))); p.record(1112, Array[Byte](7, 8)); p.record(36);
      p.record(164)
    }
    val suffix = Biff12Out.encode(_.record(162))
    val bytes = worksheet(old.dropRight(suffix.length) ++ extra ++ suffix)
    val before = expect(XlsbFilters.read("sheet", bytes))
    assertEquals(before.unmodeledColumnIds, Vector(1));
    assertEquals(before.state, Some(AutoFilterState.Filtered(range, Vector(a))))
    val next = Some(AutoFilterState.Filtered(range, Vector(b)))
    val updated = expect(XlsbFilterOverlay.patch("sheet", bytes, before.state, next))
    assert(updated.toVector.containsSlice(extra.toVector))
    assertEquals(expect(XlsbFilters.read("sheet", updated)).state, next)
  }

  test(
    "Office 2010 string lists and icons keep both the modern filter and legacy fallback in XLSB and XLSX"
  ) {
    val text = "long" * 80
    val fallback: FilterCriteria.Custom = FilterCriteria.Custom(
      Vector(CustomFilter(FilterCompareOp.Equal, FilterOperand.Text("legacy")))
    )
    val cases = Vector(
      FilterCriteria.Alternate(FilterCriteria.Values(Vector(text)), Some(fallback)),
      FilterCriteria
        .Alternate(FilterCriteria.IconFilter(FilterIconSet.ThreeStars, 2), Some(fallback)),
      FilterCriteria.Alternate(
        FilterCriteria.Custom(
          Vector(CustomFilter(FilterCompareOp.NotEqual, FilterOperand.Text(text)))
        ),
        None
      )
    )
    cases.zipWithIndex.foreach { (k, i) =>
      val filter = Some(AutoFilterState.Filtered(range, Vector(FilterColumn(i, k))))
      val raw = expect(XlsbFilters.write(filter));
      val back = expect(XlsbFilters.read("sheet", worksheet(raw)))
      assertEquals(back.state, filter); assert(!back.opaqueColumns)
      val frames = expect(
        Biff12.foldFrames("filter", raw, Vector.empty[Int])((ids, r) => Right(ids :+ r.kind))
      )
      val modern = Vector(1177, 1181, 1180)(i)
      assert(frames.contains(modern), frames)
      val wb = Workbook(blank.copy(autoFilter = filter))
      val xml = expect(XlsxWriter.writeToBytes(wb))
      assertEquals(expect(XlsxReader.readFromBytes(xml)).sheets(0).autoFilter, filter)
    }
  }

  test(
    "filter strings preserve XML control escapes, literal escape spellings and supplementary Unicode"
  ) {
    val vals = Vector(" x ", "ab" + 0.toChar + "cd", "_x0041_", "🍎")
    val state =
      Some(AutoFilterState.Filtered(range, Vector(FilterColumn(0, FilterCriteria.Values(vals)))))
    val xml = expect(XlsxWriter.writeToBytes(Workbook(blank.copy(autoFilter = state))))
    assertEquals(expect(XlsxReader.readFromBytes(xml)).sheets(0).autoFilter, state)
    assertEquals(
      expect(XlsbFilters.read("s", worksheet(expect(XlsbFilters.write(state))))).state,
      state
    )
  }
