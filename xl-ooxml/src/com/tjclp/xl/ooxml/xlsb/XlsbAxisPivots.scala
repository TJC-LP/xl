package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import scala.util.boundary
import scala.util.boundary.break
import com.tjclp.xl.addressing.{ARef, CellRange, Column, GridAxisShift, Row}
import com.tjclp.xl.error.{XLError, XLResult}

/** Coordinates in the worksheet source of a PivotCache and in the actual report on its sheet. */
private[xl] object XlsbAxisPivots:
  type Edit = XlsbFormulaGridEdit.Edit
  private def range(r: CellRange, e: Edit): Option[CellRange] = e.axis match
    case XlsbFormulaGridEdit.Axis.Rows =>
      GridAxisShift
        .interval(r.rowStart.index0, r.rowEnd.index0, e.first, e.delta, Row.MaxIndex0)
        .map((s, t) => CellRange(ARef.from0(r.colStart.index0, s), ARef.from0(r.colEnd.index0, t)))
    case XlsbFormulaGridEdit.Axis.Columns =>
      GridAxisShift
        .interval(r.colStart.index0, r.colEnd.index0, e.first, e.delta, Column.MaxIndex0)
        .map((s, t) => CellRange(ARef.from0(s, r.rowStart.index0), ARef.from0(t, r.rowEnd.index0)))
  private def replace(r: Biff12.Record, payload: Array[Byte]) =
    XlsbRecordEdits.Replacement(
      r.frameOffset,
      r.endOffset,
      Biff12Out.encode(_.record(r.kind, payload))
    )
  private def putRange(b: ByteBuffer, at: Int, target: CellRange): Unit =
    b.putInt(at, target.rowStart.index0); b.putInt(at + 4, target.rowEnd.index0)
    b.putInt(at + 8, target.colStart.index0); b.putInt(at + 12, target.colEnd.index0); ()

  def cache(
    path: String,
    bytes: Array[Byte],
    edits: Vector[Edit],
    named: (Option[String], String) => Option[(String, CellRange)]
  ): XLResult[Array[Byte]] = boundary:
    def ok[A](result: XLResult[A]): A = result.fold(e => break(Left(e)), identity)
    def blocked(reason: String): Nothing =
      break(Left(XLError.UnsupportedCapability("edit PivotCache source", path, reason)))
    val cuts = Vector.newBuilder[XlsbRecordEdits.Replacement]
    var header = Option.empty[Biff12.Record]
    var refresh = false
    ok(Biff12.fold(path, bytes, 179, 180, ()) { (_, r) =>
      if r.kind == 179 then header = Some(r)
      if r.kind == 187 then
        val byName = (ok(r.byte(0)) & 1) != 0
        val flags = ok(r.byte(2))
        if (flags & 1) == 0
        then // External workbook sources have their own grid.
          val scope = Option.when((flags & 2) != 0)(ok(r.string(3, 31)))
          val at = 3 + scope.fold(0)(s => 4 + 2 * s.length)
          val source =
            if byName then named(scope, ok(r.string(at, 255)))
            else scope.map(_ -> ok(XlsbSheetObjects.range(r, at)))
          source.foreach { (owner, original) =>
            val next =
              edits.filter(_.sheet.equalsIgnoreCase(owner)).foldLeft(original) { (old, e) =>
                val result = range(old, e).getOrElse(
                  blocked("The edit deletes all rows or fields of the PivotCache source.")
                )
                if result.width != old.width then
                  blocked(
                    "Adding or removing PivotCache fields requires rebuilding its field and item indices."
                  )
                if e.axis == XlsbFormulaGridEdit.Axis.Rows && e.delta < 0 &&
                  GridAxisShift.point(old.rowStart.index0, e.first, e.delta, Row.MaxIndex0).isEmpty
                then blocked("The edit deletes the PivotCache source header.")
                refresh ||= result.height != old.height
                result
              }
            if !byName && next != original then
              val data = r.payloadBytes
              putRange(ByteBuffer.wrap(data).order(ByteOrder.LITTLE_ENDIAN), at, next)
              cuts += replace(r, data)
          }
      Right(())
    })
    if refresh then
      header.foreach { r =>
        val flags = ok(r.byte(3))
        if (flags & 16) == 0 then
          blocked("The source row count changed and this PivotCache disables refresh.")
        val data = r.payloadBytes; data(3) = (flags | 6).toByte
        cuts += replace(r, data)
      }
    val changes = cuts.result().sortBy(_.from)
    Right(if changes.isEmpty then bytes else XlsbRecordEdits.replace(bytes, changes))

  def report(path: String, bytes: Array[Byte], edits: Vector[Edit]): XLResult[Array[Byte]] =
    boundary:
      def ok[A](result: XLResult[A]): A = result.fold(e => break(Left(e)), identity)
      val cuts = Vector.newBuilder[XlsbRecordEdits.Replacement]
      var newZones = true
      ok(Biff12.fold(path, bytes, 280, 315, ()) { (_, r) =>
        if r.kind == 280 then newZones = (ok(r.byte(8)) & 16) != 0
        if r.kind == 314 then
          val from = ok(XlsbSheetObjects.range(r, 0)); var body = from
          val pageRows = ok(r.int(28)); val pageCols = ok(r.int(32))
          val data = r.payloadBytes; val b = ByteBuffer.wrap(data).order(ByteOrder.LITTLE_ENDIAN)
          edits.foreach { e =>
            val rows = e.axis == XlsbFormulaGridEdit.Axis.Rows
            val first = if rows then body.rowStart.index0 else body.colStart.index0
            val last = if rows then body.rowEnd.index0 else body.colEnd.index0
            val lo =
              if rows && (pageRows > 0 || !newZones) then (first - pageRows.max(1) - 1).max(0)
              else first
            // A page field occupies a caption/value pair; adjacent pairs have one
            // spacer column. colPageCount=2 at A5 therefore reaches E on the page row.
            val pageEnd = first.toLong + 3L * pageCols - 2
            val hi = if !rows && pageRows > 0 && pageCols > 0 then
              if pageEnd > Column.MaxIndex0 then
                break(Left(r.invalid("pivot page fields extend beyond the worksheet")))
              last.max(pageEnd.toInt)
            else last
            val max = if rows then Row.MaxIndex0 else Column.MaxIndex0
            val extent = GridAxisShift.interval(lo, hi, e.first, e.delta, max)
            if !extent.exists((start, end) => end - start == hi - lo) then
              break(
                Left(
                  XLError.InvalidRange(
                    body.toA1,
                    "The structural edit would change part of a PivotTable report."
                  )
                )
              )
            val next = range(body, e).getOrElse(body)
            val delta = if rows then next.rowStart.index0 - first else next.colStart.index0 - first
            if delta != 0 then
              if rows then {
                b.putInt(16, b.getInt(16) + delta); b.putInt(20, b.getInt(20) + delta)
              } else b.putInt(24, b.getInt(24) + delta)
              body = next
          }
          if body != from then { putRange(b, 0, body); cuts += replace(r, data) }
        Right(())
      })
      val changes = cuts.result()
      Right(if changes.isEmpty then bytes else XlsbRecordEdits.replace(bytes, changes))
