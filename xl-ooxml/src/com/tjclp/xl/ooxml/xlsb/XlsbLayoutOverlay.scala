package com.tjclp.xl.ooxml.xlsb

import java.util.Arrays

import cats.syntax.all.*
import com.tjclp.xl.addressing.{Column, Row}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.sheets.*

/**
 * Apply only changed worksheet layout fields to existing binary records. Cell values and all
 * unrelated original bytes remain verbatim. Worksheet binary indexes must follow these edits.
 */
private[xl] object XlsbLayoutOverlay:
  import XlsbWorksheetSpans.*

  def patch(
    path: String,
    source: Array[Byte],
    before: Sheet,
    after: Sheet,
    styleIds: Map[Int, Int]
  ): XLResult[Array[Byte]] =
    val defaults =
      before.baseColumnWidth != after.baseColumnWidth || before.defaultColumnWidth != after.defaultColumnWidth || before.defaultRowHeight != after.defaultRowHeight
    val columns = before.columnProperties != after.columnProperties
    val changedRows = (before.rowProperties.keySet ++ after.rowProperties.keySet).filter(k =>
      before.rowProperties.get(k) != after.rowProperties.get(k)
    )
    val merged = before.mergedRanges != after.mergedRanges
    val view = before.viewSettings != after.viewSettings || before.freezePane != after.freezePane
    val page = before.pageSetup != after.pageSetup
    val tab = before.tabColor != after.tabColor
    def fit(s: Sheet) = s.pageSetup.map(p => (p.fitToPage, p.fitToWidth, p.fitToHeight))
    val fitChanged = fit(before) != fit(after)
    if !(defaults || columns || changedRows.nonEmpty || merged || view || page || tab) then
      Right(source)
    else
      for
        parts <- collect(path, source)
        // Only encode the changed property families. An unrelated unknown style is allowed.
        prefix <- XlsbSheetLayout.prefix(
          after.copy(columnProperties = if columns then after.columnProperties else Map.empty),
          styleIds
        )
        margins <-
          if page then XlsbSheetLayout.printSettings(after) else Right(Array.emptyByteArray)
        merges <- if merged then XlsbSheetLayout.merges(after) else Right(Array.emptyByteArray)
        freshBytes = Biff12Out.encode { p =>
          p.record(129); p.bytes(prefix); p.record(145); p.record(146); p.bytes(merges);
          p.bytes(margins); p.record(130)
        }
        fresh <- collect(path, freshBytes)
        _ <- if merged then knownGroup(parts, 177, 178, Set(176)) else Right(())
        updates = Vector.newBuilder[Patch]
        _ = if tab || fitChanged then
          single(parts, fresh, 147, updates) { (old, n) =>
            if tab then copy(n, 3, old, 3, 8)
            if fitChanged then bits(old, n, 1, 1) // fFitToPage
          }
        _ = if defaults || before.rowProperties != after.rowProperties || columns then
          single(parts, fresh, 485, updates) { (old, n) =>
            if before.defaultColumnWidth != after.defaultColumnWidth then copy(n, 0, old, 0, 4)
            if before.baseColumnWidth != after.baseColumnWidth then copy(n, 4, old, 4, 2)
            if before.defaultRowHeight != after.defaultRowHeight then {
              copy(n, 6, old, 6, 2); bits(old, n, 8, 1)
            }
            if changedRows.nonEmpty then old(10) = n(10)
            if columns then old(11) = n(11)
          }
        _ = if merged then
          single(parts, fresh, 148, updates)((old, n) => copy(n, 0, old, 0, 16))
          group(parts, fresh, 177, 178, freshBytes, updates)
        _ <-
          if view then viewEdits(parts, fresh, source, freshBytes, before, after, updates)
          else Right(())
        _ = if page then pageEdits(parts, fresh, before, after, freshBytes, updates)
        _ <- if columns then columnEdits(path, parts, fresh, before, after, updates) else Right(())
        rows <-
          if changedRows.nonEmpty then
            rowEdits(
              path,
              source,
              before,
              after,
              styleIds,
              changedRows.map(_.index0).toVector.sorted
            )
          else Right(Vector.empty)
        bytes <- render(path, source, updates.result() ++ rows)
      yield bytes

  private def knownGroup(rs: SheetRecords, start: Int, end: Int, body: Set[Int]): XLResult[Unit] =
    rs.first(start).fold[XLResult[Unit]](Right(())) { begin =>
      rs.after(begin, end).toRight(begin.invalid("missing collection end")).flatMap { close =>
        val members = rs.records
          .filter(r => r.frameOffset >= begin.endOffset && r.frameOffset < close.frameOffset)
        val size = members.iterator.map(r => (r.endOffset - r.frameOffset).toLong).sum
        Either.cond(
          members.forall(r => body(r.kind)) && size == close.frameOffset - begin.endOffset,
          (),
          XLError.UnsupportedCapability(
            "edit worksheet collection",
            begin.location,
            "unmodeled source records inside collection"
          )
        )
      }
    }

  private type Builder = scala.collection.mutable.Builder[Patch, Vector[Patch]]
  private def copy(a: Array[Byte], from: Int, b: Array[Byte], to: Int, count: Int): Unit =
    System.arraycopy(a, from, b, to, count)
  private def bits(a: Array[Byte], b: Array[Byte], at: Int, mask: Int): Unit = a(at) =
    ((a(at) & ~mask) | (b(at) & mask)).toByte

  private def single(old: SheetRecords, fresh: SheetRecords, id: Int, out: Builder)(
    edit: (Array[Byte], Array[Byte]) => Unit
  ): Unit =
    (old.first(id), fresh.first(id)) match
      case (Some(r), Some(n)) =>
        val raw = r.payloadBytes
        if raw.length >= n.payloadSize || id == 147 || id == 478 then
          edit(raw, n.payloadBytes)
          out += frame(r, raw)
        else out += frame(r, n.payloadBytes)
      case (None, Some(n)) =>
        out += old.insertion(id, Biff12Out.encode(_.record(id, n.payloadBytes)))
      case (Some(r), None) =>
        if id == 485 then
          // Removing a modeled default resets those fields but preserves unknown default flags.
          val raw = r.payloadBytes
          val n = raw.clone(); le(n).putInt(0, -1); le(n).putShort(4, 8); le(n).putShort(6, 300)
          n(8) = (n(8) & ~1).toByte; n(10) = 0; n(11) = 0
          edit(raw, n); out += frame(r, raw)
        else out += Patch(r.frameOffset, r.endOffset, Array.emptyByteArray)
      case _ => ()

  private def group(
    old: SheetRecords,
    fresh: SheetRecords,
    begin: Int,
    end: Int,
    bytes: Array[Byte],
    out: Builder
  ): Unit =
    val replacement =
      fresh.range(begin, end).fold(Array.emptyByteArray)((a, b) => Arrays.copyOfRange(bytes, a, b))
    old.range(begin, end) match
      case Some((a, b)) => out += Patch(a, b, replacement)
      case None if replacement.nonEmpty => out += old.insertion(begin, replacement)
      case _ => ()

  private def viewEdits(
    old: SheetRecords,
    fresh: SheetRecords,
    src: Array[Byte],
    newBytes: Array[Byte],
    before: Sheet,
    after: Sheet,
    out: Builder
  ): XLResult[Unit] =
    old.first(137) match
      case None => group(old, fresh, 133, 134, newBytes, out); Right(())
      case Some(r) =>
        val n = fresh.first(137)
        val a = before.viewSettings.getOrElse(SheetView.default);
        val b = after.viewSettings.getOrElse(SheetView.default)
        val raw = r.payloadBytes
        if raw.length < 30 then Left(r.invalid("short sheet view"))
        else
          if a != b then
            val canonical = n.map(_.payloadBytes).getOrElse {
              val p = new Array[Byte](30); p(0) = 4; le(p).putShort(18, 100); p
            }
            if a.showGridLines != b.showGridLines then bits(raw, canonical, 0, 4)
            if a.tabSelected != b.tabSelected then bits(raw, canonical, 0, 64)
            if a.view != b.view then copy(canonical, 2, raw, 2, 4)
            if a.topLeftCell != b.topLeftCell then copy(canonical, 6, raw, 6, 8)
            if a.zoomScale != b.zoomScale then copy(canonical, 18, raw, 18, 2)
            if a.zoomScaleNormal != b.zoomScaleNormal then copy(canonical, 20, raw, 20, 2)
            if a.zoomScaleSheetLayoutView != b.zoomScaleSheetLayoutView then
              copy(canonical, 22, raw, 22, 2)
            if a.zoomScalePageLayoutView != b.zoomScalePageLayoutView then
              copy(canonical, 24, raw, 24, 2)
            out += frame(r, raw)
          val end = old.after(r, 138).fold(r.endOffset)(_.frameOffset)
          val window = old.records.filter(x => x.frameOffset >= r.endOffset && x.frameOffset < end)
          if before.freezePane != after.freezePane then
            val newPane = fresh
              .first(151)
              .map(n => Biff12Out.encode(_.record(151, n.payloadBytes)))
              .getOrElse(Array.emptyByteArray)
            window.find(_.kind == 151) match
              case Some(pane) => out += Patch(pane.frameOffset, pane.endOffset, newPane)
              case None if newPane.nonEmpty => out += Patch(r.endOffset, r.endOffset, newPane)
              case _ => ()
            // Selections belong to panes. Keep their cell ranges and remap the active selection
            // if its pane disappeared; obsolete secondary selections must not refer to that pane.
            val paneId = after.freezePane
              .collect {
                case FreezePane.At(anchor, _) if anchor.row.index0 != 0 || anchor.col.index0 != 0 =>
                  if anchor.row.index0 == 0 then 1 else if anchor.col.index0 == 0 then 2 else 0
              }
              .getOrElse(3)
            val selections = window.filter(_.kind == 152)
            selections.traverse(s => s.int(0).map(_ -> s)).map { indexed =>
              val chosen = indexed.find(_._1 == paneId).orElse(indexed.headOption)
              indexed.foreach { (id, item) =>
                if chosen.exists(_._2.frameOffset == item.frameOffset) then
                  if id != paneId then {
                    val p = item.payloadBytes; le(p).putInt(0, paneId); out += frame(item, p)
                  }
                else out += Patch(item.frameOffset, item.endOffset, Array.emptyByteArray)
              }
            }
          else Right(())

  private def pageEdits(
    old: SheetRecords,
    fresh: SheetRecords,
    before: Sheet,
    after: Sheet,
    bytes: Array[Byte],
    out: Builder
  ): Unit =
    val a = before.pageSetup.getOrElse(PageSetup.default);
    val b = after.pageSetup.getOrElse(PageSetup.default)
    if a.margins != b.margins then single(old, fresh, 476, out)((raw, n) => copy(n, 0, raw, 0, 48))
    if a.printOptions != b.printOptions && b.printOptions != PageSetup.default.printOptions then
      single(old, fresh, 477, out) { (raw, _) =>
        raw(0) = XlsbPageSetup.flags(b.printOptions, raw(0)).toByte
      }
    val paperChanged = b.paperSize.isDefined && a.paperSize != b.paperSize
    if paperChanged || a.scale != b.scale || a.orientation != b.orientation || a.fitToWidth != b.fitToWidth || a.fitToHeight != b.fitToHeight
    then
      single(old, fresh, 478, out) { (raw, n) =>
        if paperChanged then copy(n, 0, raw, 0, 4)
        if a.scale != b.scale then copy(n, 4, raw, 4, 4)
        if a.orientation != b.orientation then bits(raw, n, 32, 0x42)
        if a.fitToWidth != b.fitToWidth then copy(n, 24, raw, 24, 4)
        if a.fitToHeight != b.fitToHeight then copy(n, 28, raw, 28, 4)
      }
    if a.headerFooter != b.headerFooter then
      (old.first(479), fresh.first(479)) match
        case (Some(r), Some(n)) =>
          val replacement = n.payloadBytes
          val raw = r.payloadBytes
          replacement(0) = ((raw(0) & ~3) | (replacement(0) & 3)).toByte
          replacement(1) = raw(1)
          out += frame(r, replacement)
        case _ => group(old, fresh, 479, 480, bytes, out)

  private def columnEdits(
    path: String,
    old: SheetRecords,
    fresh: SheetRecords,
    before: Sheet,
    after: Sheet,
    out: Builder
  ): XLResult[Unit] =
    // Split a source column span around edits, retaining unmodeled flag bits and style IDs on
    // every retained piece. A new span occupies its proper position among ordered columns.
    def spans(rs: SheetRecords) =
      rs.all(60).traverse { r =>
        for
          a <- r.int(0)
          b <- r.int(4)
          _ <- Either.cond(
            a >= 0 && a <= b && b <= Column.MaxIndex0,
            (),
            r.invalid("invalid source column bounds")
          )
        yield (a, b, r)
      }
    for
      source <- spans(old)
      canon <- spans(fresh)
      _ <- knownGroup(old, 390, 391, Set(60))

      _ <- Either.cond(
        old.all(390).size <= 1,
        (),
        XLError
          .UnsupportedCapability("edit column formats", path, "multiple source column collections")
      )
    yield
      val originals = source.flatMap((low, high, r) => (low to high).map(_ -> r)).toMap
      val planned = canon.flatMap((low, high, r) => (low to high).map(_ -> r)).toMap
      val intervals = (originals.keySet ++ planned.keySet).toVector.sorted
        .foldLeft(Vector.empty[(Int, Int, Option[Biff12.Record], Option[Biff12.Record], Boolean)]) {
          (acc, col) =>
            val same = before.columnProperties.get(Column.from0(col)) == after.columnProperties.get(
              Column.from0(col)
            )
            val o = originals.get(col); val n = planned.get(col)
            acc.lastOption match
              case Some((first, last, x, y, z))
                  if x == o && y == n && z == same && last + 1 == col =>
                acc.updated(acc.size - 1, (first, col, o, n, same))
              case _ => acc :+ ((col, col, o, n, same))
        }
      val body = Biff12Out.encode { p =>
        intervals.foreach { (first, last, o, n, same) =>
          n.foreach { fresh =>
            val canonical = fresh.payloadBytes
            val raw = o.map(_.payloadBytes).getOrElse(canonical)
            le(raw).putInt(0, first); le(raw).putInt(4, last)
            if !same && o.nonEmpty then
              val a = before.columnProperties.getOrElse(Column.from0(first), ColumnProperties())
              val b = after.columnProperties.getOrElse(Column.from0(first), ColumnProperties())
              if a.width != b.width || a.customWidth != b.customWidth then {
                copy(canonical, 8, raw, 8, 4); bits(raw, canonical, 16, 2)
              }
              if a.styleId != b.styleId then copy(canonical, 12, raw, 12, 4)
              if a.hidden != b.hidden then bits(raw, canonical, 16, 1)
              if a.outlineLevel != b.outlineLevel then bits(raw, canonical, 17, 7)
              if a.collapsed != b.collapsed then bits(raw, canonical, 17, 16)
            p.record(60, raw)
          }
        }
      }
      val bytes =
        if body.isEmpty then body
        else Biff12Out.encode { p => p.record(390); p.bytes(body); p.record(391) }
      old.range(390, 391) match
        case Some((a, b)) => out += Patch(a, b, bytes)
        case None if bytes.nonEmpty => out += old.insertion(390, bytes)
        case _ => ()

  private def rowEdits(
    path: String,
    source: Array[Byte],
    before: Sheet,
    after: Sheet,
    ids: Map[Int, Int],
    changed: Vector[Int]
  ): XLResult[Vector[Patch]] =
    val patches = Vector.newBuilder[Patch]
    def insertRows(from: Int, until: Int, at: Int): XLResult[Unit] =
      changed.slice(from, until).traverse_ { idx =>
        if !after.rowProperties.contains(Row.from0(idx)) then Right(())
        else
          XlsbSheetLayout.rowHeader(after, idx, Vector.empty, ids).map { payload =>
            patches += Patch(at, at, Biff12Out.encode(_.record(0, payload)), idx)
            ()
          }
      }
    Biff12
      .fold(path, source, 129, 130, 0) { (cursor, r) =>
        if r.kind == 146 then insertRows(cursor, changed.size, r.frameOffset).map(_ => changed.size)
        else if r.kind != 0 || cursor == changed.size then Right(cursor)
        else
          for
            index <- r.int(0)
            until = changed.indexWhere(_ >= index, cursor) match
              case -1 => changed.size
              case i => i
            _ <- insertRows(cursor, until, r.frameOffset)
            next <-
              if !changed.lift(until).contains(index) then Right(until)
              else
                for
                  _ <- r.byte(16)
                  newHeader <- XlsbSheetLayout.rowHeader(after, index, Vector.empty, ids)
                yield
                  val p = r.payloadBytes; val key = Row.from0(index)
                  val a = before.rowProperties.getOrElse(key, RowProperties());
                  val b = after.rowProperties.getOrElse(key, RowProperties())
                  if a.height != b.height then {
                    copy(newHeader, 8, p, 8, 2); bits(p, newHeader, 11, 32)
                  }
                  if a.styleId != b.styleId then {
                    copy(newHeader, 4, p, 4, 4); bits(p, newHeader, 11, 64)
                  }
                  if a.hidden != b.hidden then bits(p, newHeader, 11, 16)
                  if a.collapsed != b.collapsed then bits(p, newHeader, 11, 8)
                  if a.outlineLevel != b.outlineLevel then bits(p, newHeader, 11, 7)
                  patches += frame(r, p)
                  until + 1
          yield next
      }
      .map(_ => patches.result())
