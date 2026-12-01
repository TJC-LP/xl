package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import java.util.Arrays
import scala.util.boundary
import scala.util.boundary.break
import com.tjclp.xl.addressing.{ARef, Column, GridAxisShift, Row}
import com.tjclp.xl.error.{XLError, XLResult}

/**
 * Surgical coordinate translation of CellParsedFormula/SharedParsedFormula tokens for an edit on
 * ONE worksheet. In a shared definition the caller supplies the particular member being moved; a
 * group crossing the edit can require splitting into several definitions.
 */
private[xl] object XlsbFormulaGridEdit:
  enum Axis:
    case Rows, Columns
  final case class Edit(sheet: String, axis: Axis, first: Int, delta: Int)

  /**
   * `before` and `after` are the formula's old/new origins. `shared` selects origin-relative 3-D
   * tokens (2-D N tokens always store offsets). Unknown XTI IDs can only pass when the edit would
   * leave the operand untouched whichever sheet it names; known unloaded external links can be
   * supplied via `unaffectedXtis`. Multi-sheet 3-D ranges keep their address for a single-sheet
   * edit, as does an external sheet. A deleted point/area becomes the corresponding error token
   * with its operand class intact. The source frame is never mutated.
   */
  def rewrite(
    frame: Array[Byte],
    before: ARef,
    after: ARef,
    owner: String,
    edit: Edit,
    context: XlsbFormula.Context,
    shared: Boolean = false,
    unaffectedXtis: Set[Int] = Set.empty
  ): XLResult[Array[Byte]] = boundary:
    def bad(pos: Int, reason: String): Nothing =
      break(Left(XLError.ParseError(s"binary formula byte $pos", reason)))
    def unavailable(pos: Int, reason: String): Nothing = break(
      Left(
        XLError.UnsupportedCapability(
          "translate binary formula coordinates",
          reason,
          s"source token at byte $pos requires preservation"
        )
      )
    )
    val rowAxis = edit.axis == Axis.Rows
    val max = if rowAxis then Row.MaxIndex0 else Column.MaxIndex0
    if edit.first < 0 || edit.first > max || edit.delta.toLong.abs > max.toLong + 1 ||
      (edit.delta < 0 && edit.first.toLong - edit.delta > max.toLong + 1)
    then bad(0, "invalid grid edit interval")
    if edit.delta == 0 && before == after then break(Right(frame.clone()))
    if frame.length < 8 then bad(0, "truncated parsed formula")
    val data = ByteBuffer.wrap(frame).order(ByteOrder.LITTLE_ENDIAN)
    val cce = data.getInt(0)
    if cce < 0 || cce > XlsbFormula.maxTokens || cce > frame.length - 8 then
      bad(0, "invalid token length")
    val limit = 4 + cce
    if data.getInt(limit) != frame.length - limit - 4 then bad(limit, "invalid ancillary length")
    val result = frame.clone()
    val out = ByteBuffer.wrap(result).order(ByteOrder.LITTLE_ENDIAN)
    var pos = 4
    var extra = limit + 4
    var written = extra
    def u8(i: Int): Int = if i < limit then frame(i) & 255 else bad(i, "truncated token")
    def u16(i: Int): Int =
      if i <= limit - 2 then data.getShort(i) & 65535 else bad(i, "truncated token")
    def take(n: Int): Int =
      if n < 0 || n > frame.length - extra then bad(extra, "truncated ancillary payload")
      val start = extra; extra += n; start
    def copyExtra(start: Int, n: Int): Unit =
      if start != written then System.arraycopy(frame, start, result, written, n)
      written += n
    def consume(n: Int): Unit = { val start = take(n); copyExtra(start, n) }
    def extraInt(): Int = data.getInt(take(4))
    def extraByte(): Int = frame(take(1)) & 255
    def extraShort(): Int = data.getShort(take(2)) & 65535
    val local = owner.equalsIgnoreCase(edit.sheet)
    val oldAxis = if rowAxis then before.row.index0 else before.col.index0
    val newAxis = if rowAxis then after.row.index0 else after.col.index0
    val otherMoved = if rowAxis then before.col != after.col else before.row != after.row
    if otherMoved then bad(0, "formula origins differ on the unedited grid axis")
    def sheetOf(id: Int): Option[Boolean] = context.sheets
      .get(id)
      .map(_.equalsIgnoreCase(edit.sheet))
      .orElse(Option.when(unaffectedXtis(id) || context.deletedXtis(id))(false))
    def shiftPoint(p: Int) = GridAxisShift.point(p, edit.first, edit.delta, max)
    def shiftInterval(a: Int, b: Int): Option[(Int, Int)] =
      if a <= b then GridAxisShift.interval(a, b, edit.first, edit.delta, max)
      else GridAxisShift.interval(b, a, edit.first, edit.delta, max).map(_.swap)
    def scoped[A](target: Option[Boolean], original: A, shifted: () => Option[A]): Option[A] =
      target match
        case Some(false) => Some(original)
        case Some(true) => shifted()
        case None =>
          val moved = shifted()
          if !moved.contains(original) then
            unavailable(pos, "unresolved sheet link could target the edited worksheet")
          moved

    final case class Coordinate(rowAt: Int, colAt: Int, offset: Boolean):
      val rawRow = data.getInt(rowAt)
      val rawCol = u16(colAt)
      val relative = offset && (rawCol & (if rowAxis then 0x8000 else 0x4000)) != 0
      val raw = if rowAxis then rawRow else rawCol & 0x3fff
      if raw < (if relative then -max else 0) || raw > max then bad(pos, "reference outside grid")
      val actual = if relative then (oldAxis + raw) & max else raw
      def update(value: Int): Unit =
        if value != actual || (relative && oldAxis != newAxis) then
          val next = if relative then value - newAxis else value
          if rowAxis then out.putInt(rowAt, next)
          else out.putShort(colAt, ((rawCol & 0xc000) | (next & 0x3fff)).toShort)
      def axisAnchored: Boolean = (rawCol & (if rowAxis then 0x8000 else 0x4000)) == 0

    def ref(tag: Int, kind: Int): Unit =
      val three = kind == 0x3a || kind == 0x3b
      val area = (kind & 1) == 1
      val at = pos + (if three then 3 else 1)
      val offset = kind == 0x2c || kind == 0x2d || (three && shared)
      val target = if three then sheetOf(u16(pos + 1)) else Some(local)
      val first = Coordinate(at, at + (if area then 8 else 4), offset)
      def deleted(): Unit =
        val err = if three then (if area then 0x1d else 0x1c) else (if area then 0x0b else 0x0a)
        result(pos) = ((tag & 0x60) | err).toByte
        Arrays.fill(result, at, at + (if area then 12 else 6), 0.toByte)
      if !area then
        scoped(target, first.actual, () => shiftPoint(first.actual)).fold(deleted())(first.update)
      else
        val second = Coordinate(at + 4, at + 10, offset)
        val whole =
          first.actual == 0 && second.actual == max && first.axisAnchored && second.axisAnchored
        val original = first.actual -> second.actual
        val moved =
          if whole then Some(original)
          else scoped(target, original, () => shiftInterval(original._1, original._2))
        moved match
          case Some((a, b)) => first.update(a); second.update(b)
          case None => deleted()

    def arrayExtras(): Unit =
      val start = extra
      val rows = extraInt(); val cols = extraInt()
      val n = rows.toLong * cols
      if rows <= 0 || cols <= 0 || n > (frame.length - extra) / 2 then
        bad(start, "invalid array dimensions")
      var i = 0L
      while i < n do
        extraByte() match
          case 0 => take(8)
          case 1 => take(2 * extraShort())
          case 2 => take(1)
          case 4 => take(4)
          case other => unavailable(extra, s"unmodeled array element $other")
        i += 1
      copyExtra(start, extra - start)

    def memoryExtras(): Unit =
      val at = extra; val n = extraInt()
      if n < 0 || n > (frame.length - extra) / 16 then bad(at, "invalid memory-area count")
      val countAt = written; written += 4
      var count = 0; var i = 0
      while i < n do
        val start = take(16)
        val pick = start + (if rowAxis then 0 else 8)
        val a = data.getInt(pick); val b = data.getInt(pick + 4)
        if a < 0 || b < a || b > max then bad(start, "invalid memory area")
        val moved = if !local || (a == 0 && b == max) then Some(a -> b) else shiftInterval(a, b)
        moved.foreach { (x, y) =>
          val dst = written
          copyExtra(start, 16)
          out.putInt(dst + pick - start, x); out.putInt(dst + pick - start + 4, y)
          count += 1
        }
        i += 1
      out.putInt(countAt, count)

    def externalList(): Unit =
      val start = extra; val hasColumns = extraByte()
      take(2); take(2 * extraShort())
      if hasColumns == 1 then
        take(2)
        val n = extraByte()
        if n != 1 && n != 2 then bad(extra, "invalid external table column count")
        (0 until n).foreach { _ => take(3); take(2 * extraShort()) }
      else if hasColumns != 0 then bad(start, "invalid external table column flag")
      copyExtra(start, extra - start)

    def table(): Unit =
      val flags = u16(pos + 4)
      if (flags & 0x1000) != 0 then ()
      else if (flags & 0x2000) != 0 then externalList()
      else if context.deletedXtis(u16(pos + 2)) then ()
      else
        val id = data.getInt(pos + 6)
        context.tables.get(id) match
          case None if !sheetOf(u16(pos + 2)).contains(false) =>
            unavailable(pos, s"unresolved table $id could be affected")
          case Some(t) if t.sheet.equalsIgnoreCase(edit.sheet) =>
            val (a, b) =
              if rowAxis then (t.range.rowStart.index0, t.range.rowEnd.index0)
              else (t.range.colStart.index0, t.range.colEnd.index0)
            def invalidate(): Unit = { out.putShort(pos + 4, (flags | 0x1000).toShort); () }
            shiftInterval(a, b) match
              case None => invalidate()
              case Some((first, _)) if !rowAxis && (flags & 3) != 0 =>
                val x = u16(pos + 10); val y = if (flags & 3) == 1 then x else u16(pos + 12)
                if (flags & 3) == 3 || x > y || y > b - a then
                  bad(pos, "invalid table column ordinal")
                shiftInterval(a + x, a + y) match
                  case Some((lo, hi)) =>
                    out.putShort(pos + 10, (lo - first).toShort);
                    out.putShort(pos + 12, (hi - first).toShort)
                  case None => invalidate()
              case _ => ()
          case _ => ()

    while pos < limit do
      val XlsbTokenLayout.Span(tag, kind, end) =
        XlsbTokenLayout.at(pos, limit, u8, u16, bad, unavailable)
      kind match
        case 0x3a | 0x3b if context.deletedXtis(u16(pos + 1)) => ()
        case 0x24 | 0x25 | 0x2c | 0x2d | 0x3a | 0x3b => ref(tag, kind)
        case 0x20 => arrayExtras()
        case 0x26 => memoryExtras()
        case 0x18 if u8(pos + 1) == 0x19 => table()
        case 1 =>
          val col = extraInt(); val row = data.getInt(pos + 1)
          if cce != 5 || extra != frame.length || row < 0 || row > Row.MaxIndex0 || col < 0 || col > Column.MaxIndex0
          then bad(pos, "invalid shared anchor")
          val axis = if rowAxis then row else col
          val next = if local then shiftPoint(axis) else Some(axis)
          next match
            case None => break(Right(Array[Byte](2, 0, 0, 0, 0x1c, 0x17, 0, 0, 0, 0)))
            case Some(i) =>
              out.putInt(pos + 1, if rowAxis then i else row)
              out.putInt(written, if rowAxis then col else i); written += 4
        case _ => ()
      pos = end
    if extra != frame.length then unavailable(extra, "unmodeled formula ancillary bytes")
    out.putInt(limit, written - limit - 4)
    Right(if written == frame.length then result else Arrays.copyOf(result, written))
