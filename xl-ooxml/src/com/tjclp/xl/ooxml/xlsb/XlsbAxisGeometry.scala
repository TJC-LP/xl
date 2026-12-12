package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import java.util.Arrays
import scala.collection.mutable
import scala.util.boundary
import scala.util.boundary.break

import com.tjclp.xl.addressing.{ARef, CellRange, Column, GridAxisShift, Row}
import com.tjclp.xl.error.{XLError, XLResult}

/** Worksheet records carrying coordinates outside the cell table and source overlays. */
private[xlsb] object XlsbAxisGeometry:
  import XlsbRecordEdits.Replacement

  def apply(
    path: String,
    source: Array[Byte],
    edit: XlsbFormulaGridEdit.Edit,
    table: Boolean = false
  ): XLResult[Array[Byte]] = boundary:
    def ok[A](res: XLResult[A]): A = res.fold(e => break(Left(e)), identity)
    def bad(message: String): Nothing = break(Left(XLError.ParseError(path, message)))
    val rows = edit.axis == XlsbFormulaGridEdit.Axis.Rows
    val max = if rows then Row.MaxIndex0 else Column.MaxIndex0
    def interval(first: Int, last: Int): Option[(Int, Int)] =
      if first == 0 && last == max then Some((first, last))
      else GridAxisShift.interval(first, last, edit.first, edit.delta, max)
    def moved(r: CellRange): Option[CellRange] =
      if rows then
        interval(r.rowStart.index0, r.rowEnd.index0).map((s, e) =>
          CellRange(ARef.from0(r.colStart.index0, s), ARef.from0(r.colEnd.index0, e))
        )
      else
        interval(r.colStart.index0, r.colEnd.index0).map((s, e) =>
          CellRange(ARef.from0(s, r.rowStart.index0), ARef.from0(e, r.rowEnd.index0))
        )
    def frame(kind: Int, payload: Array[Byte]): Array[Byte] =
      Biff12Out.encode(_.record(kind, payload))
    def replaceField(r: Biff12.Record, at: Int, n: CellRange): Array[Byte] =
      val b = r.payloadBytes
      ByteBuffer
        .wrap(b)
        .order(ByteOrder.LITTLE_ENDIAN)
        .putInt(at, n.rowStart.index0)
        .putInt(at + 4, n.rowEnd.index0)
        .putInt(at + 8, n.colStart.index0)
        .putInt(at + 12, n.colEnd.index0)
      frame(r.kind, b)

    val records = Vector.newBuilder[Biff12.Record]
    var past = table
    var scope = List.empty[Int]
    var insertAt = 0
    ok(Biff12.foldFrames(path, source, ()) { (_, r) =>
      if scope.isEmpty && r.kind == 146 then { past = true; insertAt = r.endOffset }
      else if past then
        records += r
        if scope.isEmpty && Set(663, 535, 678, 536, 680).contains(r.kind) then
          insertAt = r.endOffset
      if r.kind == 35 || r.kind == 37 then scope = (r.kind + 1) :: scope
      else if r.kind == 36 || r.kind == 38 then scope = scope.drop(1)
      Right(())
    })
    val rs = records.result()
    val cuts = mutable.ArrayBuffer.empty[Replacement]
    val promoted = Biff12Out.encode { ordinary =>
      def change(r: Biff12.Record, updated: Array[Byte]): Unit =
        if !Arrays.equals(source, r.frameOffset, r.endOffset, updated, 0, updated.length) then
          cuts += Replacement(r.frameOffset, r.endOffset, updated)
      def groupEnd(i: Int, end: Int): Int =
        val begin = rs(i).kind
        var cursor = i + 1
        var depth = 1
        while cursor < rs.size && depth > 0 do
          val k = rs(cursor).kind
          if k == begin then depth += 1 else if k == end then depth -= 1
          cursor += 1
        if depth != 0 then bad(s"unterminated record group $begin")
        cursor - 1
      def sqref(r: Biff12.Record, start: Int): (Vector[CellRange], Int) =
        val count = ok(r.int(start))
        if count < 1 || count > (r.payloadSize - start - 4) / 16 then
          bad("invalid range-protection count")
        (
          Vector.tabulate(count)(i => ok(XlsbSheetObjects.range(r, start + 4 + 16 * i))),
          start + 4 + 16 * count
        )
      def protectedRange(r: Biff12.Record, extended: Boolean): Boolean =
        val modern = r.kind == 680 || r.kind == 1104
        val prefix = if modern then 4 else 2
        if extended && ((ok(r.int(0)) & 15) != 2 || ok(r.int(4)) != 1) then
          bad("invalid extended range-protection header")
        val start = if extended then 12 else prefix
        val (before, end) = sqref(r, start)
        val after = before.flatMap(moved)
        if after == before then true
        else if after.isEmpty then { change(r, Array.emptyByteArray); false }
        else
          val b = r.payloadBytes
          val ranges = Biff12Out.encode(o => XlsbRuleFields.sqref(o, after))
          if extended && after.size < 8192 then
            if b.length < end + prefix then bad("truncated extended range protection")
            ordinary.record(
              if modern then 680 else 536,
              b.slice(end, end + prefix) ++ ranges ++ b.drop(end + prefix)
            )
            change(r, Array.emptyByteArray); false
          else
            change(r, frame(r.kind, b.take(start) ++ ranges ++ b.drop(end)))
            true

      var i = 0
      while i < rs.size do
        val r = rs(i)
        r.kind match
          case 35 | 37 =>
            val end = groupEnd(i, r.kind + 1)
            if !table && r.kind == 35 && ok(Biff12.readExtension(r)).includesExcel &&
              rs.lift(i + 1).exists(x => x.kind == 1103 || x.kind == 1104)
            then
              val checkpoint = cuts.size
              var keep = false
              (i + 1 until end).foreach { j =>
                if rs(j).kind != 1103 && rs(j).kind != 1104 then
                  bad("unexpected record in range-protection extension")
                val kept = protectedRange(rs(j), true)
                keep ||= kept
              }
              if !keep then
                cuts.dropRightInPlace(cuts.size - checkpoint)
                cuts += Replacement(r.frameOffset, rs(end).endOffset, Array.emptyByteArray)
            i = end
          case 536 | 680 => protectedRange(r, false)
          case 392 | 394 =>
            val end = groupEnd(i, r.kind + 1)
            val breaks = rs.slice(i + 1, end)
            if breaks.exists(_.kind != 396) || ok(r.int(0)) != breaks.size then
              bad("invalid page-break collection")
            val before = cuts.size
            var remaining = 0
            breaks.foreach { br =>
              val axis = ok(br.int(0)); val lo = ok(br.int(4)); val hi = ok(br.int(8))
              val horizontal = r.kind == 392
              // Some Excel-converted BIFF workbooks retain a vertical break at 65535, outside
              // XFD but inside its unsigned Rw_Col wire domain. Existing extended break positions
              // continue to move on the source grid; ordinary vertical breaks keep the XFD limit.
              val extended = !horizontal && axis > Column.MaxIndex0
              val targetMax = if horizontal || extended then Row.MaxIndex0 else Column.MaxIndex0
              // Older Excel producers use the wider Rw_Col wire range for a horizontal
              // break's extent. A row edit preserves both endpoints verbatim.
              val crossMax = Row.MaxIndex0
              if axis < 0 || axis > targetMax || lo < 0 || hi < lo || hi > crossMax then
                bad("page break outside sheet grid")
              val n =
                if rows == horizontal then
                  val shifted = GridAxisShift.point(axis, edit.first, edit.delta, targetMax)
                  if extended && edit.delta > 0 && shifted.isEmpty then
                    bad("vertical page break would exceed its stored coordinate range")
                  shifted.map(p => (p, lo, hi))
                else if horizontal && hi > Column.MaxIndex0 then
                  GridAxisShift
                    .interval(lo, hi, edit.first, edit.delta, crossMax)
                    .map((s, e) => (axis, s, e))
                else interval(lo, hi).map((s, e) => (axis, s, e))
              n match
                case None => change(br, Array.emptyByteArray)
                case Some((p, s, e)) =>
                  remaining += 1
                  if p != axis || s != lo || e != hi then
                    val b = br.payloadBytes
                    ByteBuffer
                      .wrap(b)
                      .order(ByteOrder.LITTLE_ENDIAN)
                      .putInt(0, p)
                      .putInt(4, s)
                      .putInt(8, e)
                    change(br, frame(396, b))
            }
            if remaining == 0 then
              cuts.dropRightInPlace(cuts.size - before)
              cuts += Replacement(r.frameOffset, rs(end).endOffset, Array.emptyByteArray)
            else if remaining != breaks.size then
              val b = r.payloadBytes
              ByteBuffer
                .wrap(b)
                .order(ByteOrder.LITTLE_ENDIAN)
                .putInt(0, remaining)
                .putInt(4, remaining)
              change(r, frame(r.kind, b))
            i = end
          case 530 =>
            val end = groupEnd(i, 531)
            val previous = ok(XlsbSheetObjects.range(r, 2)); val target = moved(previous)
            val checkpoint = cuts.size
            var kept = 0; var found = 0
            if target.nonEmpty then
              target.filter(_ != previous).foreach(n => change(r, replaceField(r, 2, n)))
              var j = i + 1
              while j < end do
                val cond = rs(j)
                if cond.kind == 532 || cond.kind == 1152 then
                  found += 1
                  val last = groupEnd(j, cond.kind + 1)
                  if last > end then bad("sort condition exceeds sort state")
                  val old = ok(XlsbSheetObjects.range(cond, 2))
                  moved(old) match
                    case Some(n) =>
                      kept += 1
                      if n != old then change(cond, replaceField(cond, 2, n))
                    case None =>
                      // A modern sort key may be the only content of an AC envelope.
                      val wrapped = rs(j - 1).kind == 37 && rs.lift(last + 1).exists(_.kind == 38)
                      cuts += Replacement(
                        if wrapped then rs(j - 1).frameOffset else cond.frameOffset,
                        if wrapped then rs(last + 1).endOffset else rs(last).endOffset,
                        Array.emptyByteArray
                      )
                  j = last
                j += 1
            if target.isEmpty || (found > 0 && kept == 0) then
              cuts.dropRightInPlace(cuts.size - checkpoint)
              cuts += Replacement(r.frameOffset, rs(end).endOffset, Array.emptyByteArray)
            i = end
          case _ => ()
        i += 1
    }
    if promoted.nonEmpty then cuts += Replacement(insertAt, insertAt, promoted)
    if cuts.isEmpty then Right(source)
    else Right(XlsbRecordEdits.replace(source, cuts.toVector.sortBy(r => (r.from, r.until))))
