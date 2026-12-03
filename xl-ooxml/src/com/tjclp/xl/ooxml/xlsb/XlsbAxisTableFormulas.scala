package com.tjclp.xl.ooxml.xlsb

import java.util.Arrays
import java.nio.{ByteBuffer, ByteOrder}
import scala.util.boundary
import scala.util.boundary.break
import com.tjclp.xl.addressing.{ARef, CellRange, Column, GridAxisShift, Row}
import com.tjclp.xl.error.{XLError, XLResult}

/**
 * Table column formulas are keyed by their stable column ID. A calculated column's origin is its
 * first data cell, and a totals formula uses the cell in its totals row.
 */
private[xl] object XlsbAxisTableFormulas:
  final case class Step(edit: XlsbFormulaGridEdit.Edit, tables: Map[Int, XlsbFormula.Table])
  private final case class Definition(
    at: ARef,
    record: Biff12.Record,
    range: CellRange,
    headers: Int
  )
  private def definitions(
    path: String,
    source: Array[Byte]
  ): XLResult[Map[(Int, Int), Definition]] = boundary:
    def ok[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    var scope = List.empty[Int]; var range = Option.empty[CellRange]; var headers = 0; var col = -1;
    var id = Option.empty[Int]
    val out = Map.newBuilder[(Int, Int), Definition]
    ok(Biff12.foldFrames(path, source, ()) { (_, r) =>
      r.kind match
        case 35 | 37 => scope = (r.kind + 1) :: scope
        case 36 | 38 =>
          if !scope.headOption.contains(r.kind) then
            break(Left(r.invalid("unmatched table extension")))
          else scope = scope.drop(1)
        case _ if scope.nonEmpty => ()
        case 343 => range = Some(ok(XlsbSheetObjects.range(r, 0))); headers = ok(r.int(24))
        case 347 => col += 1; id = Some(ok(r.int(0)))
        case 348 => id = None
        case 351 | 352 =>
          val area = range.getOrElse(break(Left(r.invalid("table formula outside table"))))
          val i = id.getOrElse(break(Left(r.invalid("table formula outside column"))))
          val anchor = ARef.from0(
            area.colStart.index0 + col,
            if r.kind == 351 then (area.rowStart.index0 + headers).min(area.rowEnd.index0)
            else area.rowEnd.index0
          )
          ok(r.byte(0))
          out += ((i, r.kind) -> Definition(anchor, r, area, headers))
        case _ => ()
      Right(())
    })
    Right(out.result())

  /**
   * Represent the same calculated column at a different data row. Normal references retain absolute
   * coordinates; a relative row flag means Excel fills that coordinate down, even when the token is
   * PtgRef rather than PtgRefN.
   */
  private def fillRows(frame: Array[Byte], by: Int): XLResult[Array[Byte]] = boundary:
    if by == 0 then break(Right(frame))
    def bad(pos: Int, reason: String): Nothing =
      break(Left(XLError.ParseError(s"table formula byte $pos", reason)))
    def unknown(pos: Int, reason: String): Nothing = break(
      Left(XLError.UnsupportedCapability("fill calculated column", reason, s"binary token at $pos"))
    )
    if frame.length < 8 then bad(0, "truncated table formula")
    val data = ByteBuffer.wrap(frame).order(ByteOrder.LITTLE_ENDIAN)
    val n = data.getInt(0)
    if n < 1 || n > XlsbFormula.maxTokens || n > frame.length - 8 || data.getInt(
        4 + n
      ) != frame.length - 8 - n
    then bad(0, "invalid table formula length")
    val limit = 4 + n
    def u8(i: Int) = if i < limit then frame(i) & 255 else bad(i, "truncated token")
    def u16(i: Int) = if i <= limit - 2 then data.getShort(i) & 65535 else bad(i, "truncated token")
    val result = frame.clone(); val out = ByteBuffer.wrap(result).order(ByteOrder.LITTLE_ENDIAN)
    var pos = 4
    while pos < limit do
      val t = XlsbTokenLayout.at(pos, limit, u8, u16, bad, unknown)
      t.kind match
        case 0x24 | 0x25 | 0x3a | 0x3b =>
          val three = t.kind >= 0x3a
          val area = (t.kind & 1) == 1
          val off = pos + (if three then 3 else 1)
          def update(rowAt: Int, colAt: Int): Boolean =
            if (u16(colAt) & 0x8000) == 0 then true
            else
              val v = data.getInt(rowAt).toLong + by
              if v < 0 || v > Row.MaxIndex0 then false
              else { out.putInt(rowAt, v.toInt); true }
          val valid =
            update(off, off + (if area then 8 else 4)) && (!area || update(off + 4, off + 10))
          if !valid then
            val code =
              if three then (if area then 0x3d else 0x3c) else (if area then 0x2b else 0x2a)
            result(pos) = ((t.tag & 0x60) | (code & 0x1f)).toByte
            Arrays.fill(result, off, t.end, 0.toByte)
        case 0x26 if frame.length > limit + 4 => unknown(pos, "calculated-column memory-area cache")
        case _ => ()
      pos = t.end
    Right(result)

  def apply(
    path: String,
    original: Array[Byte],
    staged: Array[Byte],
    sheet: String,
    steps: Vector[Step],
    context: XlsbFormula.Context,
    external: Set[Int]
  ): XLResult[Array[Byte]] = boundary:
    def ok[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    val before = ok(definitions(path, original))
    if before.isEmpty then Right(staged)
    else
      val after = if original eq staged then before else ok(definitions(path, staged))
      val writes = Vector.newBuilder[XlsbRecordEdits.Replacement]
      before.foreach { (key, first) =>
        after.get(key).foreach { last =>
          val old = first.record.payloadBytes; val current = last.record.payloadBytes
          if Arrays.equals(old, current)
          then // authored/replaced formulas already have their final coordinates
            var at = first.at
            var wire = old.drop(1)
            var lo = first.range.rowStart.index0; var hi = first.range.rowEnd.index0
            var live = true
            steps.foreach { step =>
              if live then
                val e = step.edit; val local = sheet.equalsIgnoreCase(e.sheet)
                val row = local && e.axis == XlsbFormulaGridEdit.Axis.Rows
                val rows =
                  if row then GridAxisShift.interval(lo, hi, e.first, e.delta, Row.MaxIndex0)
                  else Some((lo, hi))
                val col =
                  if local && !row then
                    GridAxisShift.point(at.col.index0, e.first, e.delta, Column.MaxIndex0)
                  else Some(at.col.index0)
                (rows, col) match
                  case (Some((a, b)), Some(c)) =>
                    val wanted =
                      ARef.from0(c, if key._2 == 351 then (a + first.headers).min(b) else b)
                    val physical =
                      if row then
                        GridAxisShift.point(at.row.index0, e.first, e.delta, Row.MaxIndex0)
                      else Some(at.row.index0)
                    val oldOrigin =
                      if physical.isEmpty && key._2 == 351 then
                        ARef.from0(
                          at.col.index0,
                          (e.first.toLong - e.delta).min(Row.MaxIndex0.toLong).toInt
                        )
                      else at
                    val newOrigin =
                      if physical.isEmpty then ARef.from0(c, e.first)
                      else ARef.from0(c, physical.getOrElse(at.row.index0))
                    val filled = ok(fillRows(wire, oldOrigin.row.index0 - at.row.index0))
                    val moved = ok(
                      XlsbFormulaGridEdit.rewrite(
                        filled,
                        oldOrigin,
                        newOrigin,
                        sheet,
                        e,
                        context.copy(tables = step.tables),
                        unaffectedXtis = external
                      )
                    )
                    wire = ok(fillRows(moved, wanted.row.index0 - newOrigin.row.index0))
                    at = wanted; lo = a; hi = b
                  case _ => live = false
            }
            if live && !Arrays.equals(wire, old.drop(1)) then
              val r = last.record
              writes += XlsbRecordEdits.Replacement(
                r.frameOffset,
                r.endOffset,
                Biff12Out.encode(_.record(r.kind, old.take(1) ++ wire))
              )
        }
      }
      val changes = writes.result().sortBy(_.from)
      Right(if changes.isEmpty then staged else XlsbRecordEdits.replace(staged, changes))
