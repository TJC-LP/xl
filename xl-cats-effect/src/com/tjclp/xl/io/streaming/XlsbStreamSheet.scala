package com.tjclp.xl.io.streaming

import java.io.{ByteArrayOutputStream, InputStream, OutputStream}
import java.nio.{ByteBuffer, ByteOrder}
import scala.collection.mutable
import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row, SheetName}
import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.error.{XLError, XLException, XLResult}
import com.tjclp.xl.io.XlsbStreamEdits.SheetPatch
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.{
  Biff12,
  Biff12Out,
  XlsbEditedCell,
  XlsbFormula,
  XlsbSheetLayout,
  XlsbSourceGroups
}
import com.tjclp.xl.ooxml.style.WorkbookStyles
import com.tjclp.xl.sheets.{RowProperties, Sheet}
import com.tjclp.xl.styles.units.StyleId

/**
 * Copy complete frames in untouched rows. One edited row is buffered so missing cells can precede
 * their successor's cell/value metadata, and its physical column spans can be rebuilt.
 */
private[io] object XlsbStreamSheet:
  import StreamingTransform.CellPatch
  final case class Result(
    removedSharedReferences: Int,
    occupancyChanged: Boolean,
    valuesChanged: Boolean,
    formulasChanged: Boolean
  )
  private def ok[A](r: XLResult[A]): A = r.fold(e => throw XLException(e), identity)
  private def encoded(kind: Int, bytes: Array[Byte]) = Biff12Out.encode(_.record(kind, bytes))
  private def number(data: Array[Byte], at: Int) =
    ByteBuffer.wrap(data).order(ByteOrder.LITTLE_ENDIAN).getInt(at)

  def write(
    path: String,
    in: InputStream,
    out: OutputStream,
    patch: SheetPatch,
    name: SheetName,
    styles: WorkbookStyles,
    xf: Int => Int,
    context: XlsbFormula.Context,
    epoch: Boolean,
    config: ReaderConfig,
    mergePlan: XlsbStreamLayouts.MergePlan,
    metrics: XlsbStreamDescent.Metrics = XlsbStreamDescent.none
  ): Result =
    def fail(s: String): Nothing = throw XLException(XLError.ParseError(path, s))
    val shell = Sheet(
      name,
      rowProperties = patch.metadata.rowProps.view
        .mapValues(p => p.copy(styleId = p.styleId.map(i => StyleId(xf(i.value)))))
        .toMap,
      columnProperties = patch.metadata.columns.view
        .mapValues(p => p.copy(styleId = p.styleId.map(i => StyleId(xf(i.value)))))
        .toMap
    )
    val identityStyles = styles.cellStyles.indices.map(i => i -> i).toMap
    val pending = mutable.TreeSet.from(
      patch.cells.keysIterator.map(_.row.index0) ++ patch.metadata.rowProps.keysIterator
        .map(_.index0)
    )
    val byRow = patch.cells.toVector.groupMap(_._1.row.index0)((r, v) => (r.col.index0, v))
    val valueRows = scala.collection.immutable.SortedMap.from(
      byRow.iterator
        .map((r, entries) =>
          r -> entries.collect {
            case (c, p) if !p.isInstanceOf[CellPatch.SetStyle] => c
          }
        )
        .filter(_._2.nonEmpty)
    )
    var row = -1
    var grid = false
    var ended = false
    var seenData = false
    var active = Option.empty[ByteArrayOutputStream]
    // Definitions are needed only when an edit removes the actual master. They expire at the
    // bottom of the original sharing bounds, after every member pointing at that cell is seen.
    val dissolved = mutable.Map.empty[ARef, (Int, Array[Byte])]
    var removed = 0; var occupied = false; var changedValues = false; var changedFormulas = false;
    var cellCount = 0L
    def dest: OutputStream = active.getOrElse(out)
    def touched(r: Int): Boolean = pending(r) || patch.metadata.clearContents.exists(b =>
      r >= b.rowStart.index0 && r <= b.rowEnd.index0
    )
    def released(range: CellRange): Boolean =
      patch.metadata.clearContents.exists(b => b.contains(range.start) && b.contains(range.end))
    def bounds(data: Array[Byte]): CellRange =
      if data.length < 16 then fail("truncated formula group")
      val r0 = number(data, 0); val r1 = number(data, 4); val c0 = number(data, 8);
      val c1 = number(data, 12)
      if r0 < 0 || r0 > r1 || r1 > Row.MaxIndex0 || c0 < 0 || c0 > c1 || c1 > Column.MaxIndex0 then
        fail("invalid group range")
      CellRange(ARef.from0(c0, r0), ARef.from0(c1, r1))
    def checkGroup(area: CellRange): Boolean =
      val r0 = area.rowStart.index0; val r1 = area.rowEnd.index0
      val c0 = area.colStart.index0; val c1 = area.colEnd.index0
      val clear = released(area)
      if !clear && (valueRows
          .rangeFrom(r0)
          .takeWhile(_._1 <= r1)
          .exists(_._2.exists(c => c >= c0 && c <= c1)) ||
          patch.metadata.clearContents.exists(_.intersects(area)))
      then
        throw XLException(
          XLError.UnsupportedCapability(
            "stream XLSB edit",
            s"partial edit of formula group ${area.toA1}",
            "Release its complete range before replacing a member"
          )
        )
      clear

    def remainingBefore(r: Int): Unit =
      while pending.headOption.exists(_ < r) do
        val next = pending.headOption.getOrElse(fail("missing pending row"))
        pending.remove(next)
        val default = shell.rowProperties.get(Row.from0(next)).flatMap(_.styleId).fold(0)(_.value)
        val ids = byRow
          .getOrElse(next, Vector.empty)
          .map(_._2 match
            case CellPatch.SetStyle(id) => xf(id)
            case CellPatch.SetStyleAndValue(id, _) => xf(id)
            case _ => default)
        metrics.forRow(ids, styles).foreach(n => out.write(XlsbStreamDescent.envelope(n)))
        emitRow(next, Array.emptyByteArray)
    final case class Old(r: Biff12.Record, col: Int, prefix: Int, metadata: Vector[(Int, Int, Int)])
    def emitRow(index: Int, raw: Array[Byte]): Unit =
      val originals = mutable.ArrayBuffer.empty[Old]
      var rowHeader = Option.empty[Biff12.Record]; var prefix = Option.empty[Int]
      var metadata = Vector.empty[(Int, Int, Int)]
      var ext = List.empty[Int]
      var prev = -1
      val releasedAnchors = mutable.Set.empty[Int]
      val drop = mutable.ArrayBuffer.empty[(Int, Int)]
      ok(Biff12.foldFrames(path, raw, ()) { (_, r) =>
        r.kind match
          case 35 | 37 => ext = (r.kind + 1) :: ext
          case 36 | 38 => ext = ext.drop(1)
          case _ if ext.nonEmpty => ()
          case 0 => rowHeader = Some(r)
          case 49 | 50 =>
            if prefix.isEmpty then prefix = Some(r.frameOffset)
            metadata :+= ((r.kind, r.frameOffset, r.endOffset))
          case k if Biff12.cell(k) =>
            val actual = if Biff12.shortCell(k) then prev + 1 else ok(r.int(0))
            if actual <= prev || actual > Column.MaxIndex0 then fail(s"invalid cell column $actual")
            prev = actual
            originals += Old(r, actual, prefix.getOrElse(r.frameOffset), metadata);
            prefix = None; metadata = Vector.empty
          case 427 =>
            val fields = r.payloadBytes
            val area = bounds(fields)
            val master = ARef.from0(prev, index)
            if !area.contains(master) || !originals.lastOption.exists(v =>
                v.r.kind >= 8 && v.r.kind <= 11 && ok(XlsbSourceGroups.pointer(v.r))
                  .contains(master)
              )
            then fail("invalid shared formula master")
            val replaceMaster =
              valueRows.get(index).exists(_.contains(prev)) || patch.metadata.clearContents.exists(
                _.contains(master)
              )
            if replaceMaster then
              dissolved.update(master, area.rowEnd.index0 -> fields.drop(16))
              drop += r.frameOffset -> r.endOffset
              changedFormulas = true
          case 426 | 428 =>
            if checkGroup(bounds(r.payloadBytes)) then
              releasedAnchors += ok(r.int(8))
              drop += r.frameOffset -> r.endOffset
              changedFormulas = true
          case _ => ()
        Right(())
      })
      val changes = mutable.Map.from(byRow.getOrElse(index, Vector.empty))
      val existing = originals.iterator.map(_.col).toSet
      if existing.size != originals.size then fail("duplicate cell in edited row")
      originals.foreach { v =>
        val ref = ARef.from0(v.col, index)
        if !changes.contains(v.col) && patch.metadata.clearContents.exists(_.contains(ref)) then
          changes.update(v.col, CellPatch.SetValue(CellValue.Empty))
      }
      val cols = (existing ++ changes.keySet).toVector.sorted
      val additions = changes.keysIterator.filterNot(existing).toVector.sorted.iterator.buffered
      val occupancy = cols.size != existing.size
      occupied ||= occupancy
      val rowProps = patch.metadata.rowProps.get(Row.from0(index))
      val records = Vector.newBuilder[(Int, Int, Array[Byte])]
      def edit(from: Int, until: Int, bytes: Array[Byte]): Unit = records += ((from, until, bytes))
      drop.foreach((a, b) => edit(a, b, Array.emptyByteArray))
      if occupancy || rowHeader.isEmpty || rowProps.isDefined then
        val spans =
          cols.groupBy(_ / 1024).toVector.sortBy(_._1).map((_, v) => v(0) -> v(v.size - 1))
        val canonical = ok(XlsbSheetLayout.rowHeader(shell, index, spans, identityStyles))
        val payload = rowHeader match
          case Some(r) =>
            if r.payloadSize < 17 then fail("short row header")
            val original = r.payloadBytes
            val base = if rowProps.isDefined then
              val result = canonical.take(13)
              val c = ByteBuffer.wrap(result).order(ByteOrder.LITTLE_ENDIAN)
              val o = ByteBuffer.wrap(original).order(ByteOrder.LITTLE_ENDIAN)
              val mask = 0x7f00
              c.putShort(10, ((o.getShort(10) & ~mask) | (c.getShort(10) & mask)).toShort)
              result(12) = original(12)
              result
            else original.take(13)
            base ++ (if occupancy then canonical.drop(13) else original.drop(13))
          case None => canonical
        edit(0, rowHeader.fold(0)(_.endOffset), encoded(0, payload))
      def independent(v: Old): Option[Array[Byte]] =
        if dissolved.isEmpty || v.r.kind < 8 || v.r.kind > 11 then None
        else
          ok(XlsbSourceGroups.pointer(v.r)).flatMap(dissolved.get).map { (_, definition) =>
            val at = ok(XlsbSourceGroups.formulaStart(v.r))
            v.r.payloadBytes.take(at) ++ ok(
              XlsbSourceGroups.unshare(definition, ARef.from0(v.col, index))
            )
          }
      def emit(col: Int, old: Option[Old], action: CellPatch, where: Int): Unit =
        val logical = old.map(v => ok(v.r.explicitCell(col)))
        val h =
          logical.fold(Biff12Out.encode(p => { p.int(col); p.int(0) }))(_.payloadBytes.take(8))
        if h.length < 8 then fail("short cell header")
        val prior = number(h, 4) & 0xffffff
        val (sid, value, styleOnly) = action match
          case CellPatch.SetStyle(id) => (xf(id), CellValue.Empty, true)
          case CellPatch.SetValue(v, keep) => (if keep then prior else 0, v, false)
          case CellPatch.SetStyleAndValue(id, v) => (xf(id), v, false)
        val ref = ARef.from0(col, index)
        val c = Cell(ref, value, Option.when(sid != 0)(StyleId(sid)))
        val materialized = old
          .filter(_ => styleOnly)
          .flatMap(v =>
            independent(v).map { bytes =>
              bytes(4) = sid.toByte; bytes(5) = (sid >>> 8).toByte; bytes(6) = (sid >>> 16).toByte
              encoded(v.r.kind, bytes)
            }
          )
        val frame = materialized
          .orElse(
            old
              .filter(v => styleOnly && Biff12.shortCell(v.r.kind))
              .map { v =>
                val payload = v.r.payloadBytes
                payload(0) = sid.toByte; payload(1) = (sid >>> 8).toByte;
                payload(2) = (sid >>> 16).toByte
                encoded(v.r.kind, payload)
              }
          )
          .getOrElse(
            ok(
              XlsbEditedCell.encode(
                c,
                Option.when(styleOnly)(c),
                logical,
                h,
                sid,
                styles.fonts,
                styles.styleAt(sid).map(_.font),
                context,
                epoch
              )
            )
          )
        if !styleOnly then
          changedValues = true
          if old.exists(v => v.r.kind >= 8 && v.r.kind <= 11) || value
              .isInstanceOf[CellValue.Formula]
          then changedFormulas = true
        if old.exists(v => v.r.kind == 7 || v.r.kind == 18) && frame(0) != 7.toByte && frame(
            0
          ) != 18.toByte
        then removed += 1
        if !styleOnly then
          old.foreach(_.metadata.foreach { (id, a, b) =>
            if id == 50 || releasedAnchors(col) then edit(a, b, Array.emptyByteArray)
          })
        edit(old.fold(where)(_.r.frameOffset), old.fold(where)(_.r.endOffset), frame)
      var lastEmitted = -1
      def insert(to: Int, where: Int): Unit =
        while additions.hasNext && additions.head < to do
          val col = additions.next(); emit(col, None, changes(col), where); lastEmitted = col
      originals.foreach { v =>
        insert(v.col, v.prefix);
        changes.get(v.col) match
          case Some(p) => emit(v.col, Some(v), p, v.r.frameOffset)
          case None if Biff12.shortCell(v.r.kind) && lastEmitted + 1 != v.col =>
            val full = ok(v.r.explicitCell(v.col))
            edit(v.r.frameOffset, v.r.endOffset, encoded(full.kind, full.payloadBytes))
          case None =>
            independent(v).foreach(bytes =>
              edit(v.r.frameOffset, v.r.endOffset, encoded(v.r.kind, bytes))
            )
        lastEmitted = v.col
      }
      insert(Int.MaxValue, raw.length)
      var cursor = 0
      records.result().sortBy(r => (r._1, r._2)).foreach { (from, until, bytes) =>
        if from < cursor then fail("overlapping row edits")
        out.write(raw, cursor, from - cursor); out.write(bytes); cursor = until
      }
      out.write(raw, cursor, raw.length - cursor)

    def flush(): Unit = { active.foreach(a => emitRow(row, a.toByteArray)); active = None }
    val source = new XlsbRawRecords(path, in, config)
    val columns = new XlsbStreamLayouts.Columns(shell, identityStyles, patch.metadata)
    val merges = new XlsbStreamLayouts.Merges(mergePlan)
    val descent = new XlsbStreamDescent.Prefix
    source.foreach { f =>
      if ended then fail("bytes after worksheet end")
      if f.start == 0 && (!f.semantic || f.kind != 129) then fail("missing worksheet start")
      if descent.consume(f, grid, dest) then ()
      else if !grid && columns.consume(f, out) then ()
      else if !grid && merges.consume(f, out) then ()
      else if !f.semantic then f.copy(dest)
      else
        f.kind match
          case 145 if !seenData =>
            columns.finish(out); grid = true; seenData = true; f.copy(out)
          case 146 if grid =>
            flush(); remainingBefore(Int.MaxValue); grid = false; row = -1; f.copy(out);
            merges.afterData()
          case 0 if grid =>
            flush()
            val coordinate = f.prefix(4); val next = number(coordinate, 0)
            if next <= row || next < 0 || next > Row.MaxIndex0 then fail("out-of-order row")
            remainingBefore(next)
            descent.flush(out)
            dissolved.filterInPlace((_, entry) => entry._1 >= next)
            row = next;
            active = Option.when(touched(row) || dissolved.nonEmpty)(new ByteArrayOutputStream())
            pending.remove(row)
            f.writeHeader(dest); dest.write(coordinate); f.rest(dest)
          case k if grid && Biff12.cell(k) =>
            cellCount += 1
            if config.maxCellCount > 0 && cellCount > config.maxCellCount then
              throw XLException(XLError.SecurityError(s"$path exceeds cell count limit"))
            if row < 0 then fail("cell without row")
            f.copy(dest)
          case 426 | 427 | 428 if grid && active.isEmpty =>
            val data = f.prefix(16)
            val area = bounds(data)
            if f.kind != 427 && checkGroup(area) then fail("release has no matching row")
            f.writeHeader(out); out.write(data); f.rest(out)
          case 130 if !grid && seenData => merges.finish(out); f.copy(out); ended = true
          case 145 | 146 | 130 => fail("unexpected worksheet boundary")
          case _ => f.copy(dest)
    }
    if !ended then fail("incomplete worksheet")
    Result(removed, occupied, changedValues, changedFormulas)
