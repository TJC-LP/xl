package com.tjclp.xl.io.streaming

import java.io.{InputStream, OutputStream}
import java.nio.{ByteBuffer, ByteOrder}
import scala.collection.mutable
import com.tjclp.xl.addressing.{ARef, CellRange, Column}
import com.tjclp.xl.error.{XLError, XLException}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.{Biff12Out, XlsbSheetLayout}
import com.tjclp.xl.sheets.Sheet

private[io] object XlsbStreamLayouts:
  private def order(b: Array[Byte]) = ByteBuffer.wrap(b).order(ByteOrder.LITTLE_ENDIAN)
  private def frame(kind: Int, b: Array[Byte] = Array.emptyByteArray) =
    Biff12Out.encode(_.record(kind, b))
  private def fail(reason: String): Nothing = throw XLException(XLError.InvalidWorkbook(reason))
  final class Columns(
    sheet: Sheet,
    styles: Map[Int, Int],
    metadata: StreamingTransform.WorksheetMetadata
  ):
    private val pending = mutable.TreeSet.from(sheet.columnProperties.keysIterator.map(_.index0))
    private var open = false
    private var emitted = false
    private def write(out: OutputStream, first: Int, last: Int, bytes: Array[Byte]): Unit =
      val v = bytes.clone(); order(v).putInt(0, first).putInt(4, last); out.write(frame(60, v))
    private val canonical =
      XlsbSheetLayout
        .columnRecords(sheet, styles)
        .fold(e => throw XLException(e), identity)
        .flatMap { bytes =>
          val b = order(bytes); (b.getInt(0) to b.getInt(4)).map(_ -> bytes)
        }
        .toMap
    private def until(limit: Int, out: OutputStream): Unit =
      while pending.headOption.exists(_ < limit) do
        val i = pending.headOption.getOrElse(fail("missing column"))
        val bytes = canonical(i); var j = i
        pending.remove(i)
        while j + 1 < limit && pending(j + 1) && (canonical(j + 1) eq bytes) do
          j += 1; pending.remove(j)
        write(out, i, j, bytes)
    def consume(r: XlsbRawRecords#Frame, out: OutputStream): Boolean =
      if metadata.columns.isEmpty || !r.semantic then false
      else
        r.kind match
          case 390 => open = true; emitted = true; r.copy(out); true
          case 391 if open => until(Int.MaxValue, out); r.copy(out); open = false; true
          case 60 if open =>
            val raw = r.data()
            if raw.length < 18 then fail("truncated column properties")
            val b = order(raw); val first = b.getInt(0); val last = b.getInt(4)
            if first < 0 || last < first || last > Column.MaxIndex0 then
              fail("off-grid column properties")
            until(first, out)
            val changes = pending.rangeFrom(first).takeWhile(_ <= last).toVector
            if changes.isEmpty then { r.writeHeader(out); out.write(raw) }
            else
              var at = first; var i = 0
              while i < changes.size do
                val c = changes(i)
                if at < c then write(out, at, c - 1, raw)
                val newer = canonical(c)
                var j = i
                while j + 1 < changes.size && changes(j + 1) == changes(j) + 1 && (canonical(
                    changes(j + 1)
                  ) eq newer)
                do j += 1
                val v = raw.clone()
                System.arraycopy(newer, 8, v, 8, 8)
                val mask = 0x1703
                order(v).putShort(
                  16,
                  ((b.getShort(16) & ~mask) | (order(newer).getShort(16) & mask)).toShort
                )
                write(out, c, changes(j), v)
                (i to j).foreach(k => pending.remove(changes(k)))
                at = changes(j) + 1; i = j + 1
              if at <= last then write(out, at, last, raw)
            true
          case _ => false
    def finish(out: OutputStream): Unit =
      if !emitted && pending.nonEmpty then {
        out.write(frame(390)); until(Int.MaxValue, out); out.write(frame(391))
      }

  final case class MergePlan(
    enabled: Boolean,
    existing: Int,
    remove: Set[CellRange],
    add: Vector[CellRange]
  ):
    def count: Int = existing - remove.size + add.size
  val noMerges = MergePlan(false, 0, Set.empty, Vector.empty)
  private def range(bytes: Array[Byte]): CellRange =
    if bytes.length < 16 then fail("short merged range")
    val b = order(bytes);
    CellRange(ARef.from0(b.getInt(8), b.getInt(0)), ARef.from0(b.getInt(12), b.getInt(4)))
  def planMerges(
    path: String,
    in: InputStream,
    metadata: StreamingTransform.WorksheetMetadata,
    config: ReaderConfig
  ): MergePlan =
    var n = 0; var removed = Set.empty[CellRange]
    var missing = metadata.addMerges
    new XlsbRawRecords(path, in, config).foreach { r =>
      if r.kind == 176 && r.semantic then
        val old = range(r.data()); n += 1
        if metadata.removeMerges(old) && !metadata.addMerges(old) then removed += old
        else
          if missing.exists(a => a != old && a.intersects(old)) then
            fail(s"overlapping merged ranges at ${old.toA1}")
          missing -= old
      else r.skip()
    }
    val ordered = missing.toVector.sortBy(r =>
      (r.rowStart.index0, r.colStart.index0, r.rowEnd.index0, r.colEnd.index0)
    )
    ordered.indices.foreach(i =>
      if ordered.iterator.drop(i + 1).exists(_.intersects(ordered(i))) then
        fail("overlapping new merged ranges")
    )
    MergePlan(true, n, removed, ordered)

  final class Merges(plan: MergePlan):
    private var post = false
    private var inside = false
    private var emitted = false
    private val following = Set(537, 461, 573, 494, 477, 476, 478, 479, 392, 394, 625, 605, 648,
      594, 550, 551, 552, 562, 638, 643, 554, 660, 130)
    def afterData(): Unit = { post = true }
    private def start(out: OutputStream): Unit =
      out.write(frame(177, Biff12Out.encode(_.int(plan.count))))
    private def additions(out: OutputStream): Unit = plan.add.foreach { r =>
      out.write(
        frame(
          176,
          Biff12Out.encode(p => {
            p.int(r.rowStart.index0); p.int(r.rowEnd.index0); p.int(r.colStart.index0);
            p.int(r.colEnd.index0)
          })
        )
      )
    }
    def finish(out: OutputStream): Unit =
      if plan.enabled && !emitted && plan.count > 0 then {
        start(out); additions(out); out.write(frame(178)); emitted = true
      }
    def consume(r: XlsbRawRecords#Frame, out: OutputStream): Boolean =
      if !plan.enabled || !post || !r.semantic then false
      else
        r.kind match
          case 177 =>
            r.skip(); inside = true; emitted = true
            if plan.count > 0 then start(out)
            true
          case 176 if inside =>
            val raw = r.data();
            if !plan.remove(range(raw)) then { r.writeHeader(out); out.write(raw) }
            true
          case 178 if inside =>
            inside = false; r.skip()
            if plan.count > 0 then { additions(out); out.write(frame(178)) }
            true
          case k if following(k) => finish(out); false
          case _ => false
