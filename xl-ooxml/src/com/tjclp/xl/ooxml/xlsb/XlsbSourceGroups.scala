package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import scala.collection.mutable
import scala.util.boundary
import scala.util.boundary.break
import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.cells.{Cell, CellValue, FormulaKind}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.ooxml.xlsb.XlsbRecordEdits.Replacement

/**
 * Materialize ordinary formula records for members of a changed shared group. Dropping an entire
 * array group restores ordinary scalar records for its previously cached interiors. Unaffected
 * groups and cache-only/format-only edits retain their original binary records.
 */
private[xl] object XlsbSourceGroups:
  final case class Plan(
    bytes: Array[Byte],
    after: Sheet,
    writes: Map[ARef, Option[Cell]],
    generated: Map[ARef, XlsbFormulaGroups.Group],
    rewritten: Boolean
  )

  private def isFormula(k: Int) = k >= 8 && k <= 11
  private[xl] def formulaStart(r: Biff12.Record): XLResult[Int] = r.kind match
    case 8 =>
      r.int(8)
        .flatMap(n =>
          Either.cond(
            n >= 0 && n <= (r.payloadSize - 14) / 2,
            14 + 2 * n,
            r.invalid("invalid cached formula string")
          )
        )
    case 9 => Right(18)
    case 10 | 11 => Right(11)
    case _ => Left(r.invalid("not a formula record"))

  private[xl] def pointer(r: Biff12.Record): XLResult[Option[ARef]] =
    formulaStart(r).flatMap { start =>
      if r.payloadSize - start != 17 then Right(None)
      else
        for
          n <- r.int(start)
          token <- r.byte(start + 4)
          aux <- r.int(start + 9)
          master <-
            if n != 5 || token != 1 || aux != 4 then Right(None)
            else
              for
                row <- r.int(start + 5)
                col <- r.int(start + 13)
                _ <- Either.cond(
                  row >= 0 && row <= Row.MaxIndex0 && col >= 0 && col <= Column.MaxIndex0,
                  (),
                  r.invalid("invalid shared/array master")
                )
              yield Some(ARef.from0(col, row))
        yield master
    }

  /**
   * Convert shared RefN/AreaN to ordinary Ref/Area while preserving absolute/mixed flags, token
   * classes, compiler attributes, unknown functions and ancillary data byte-for-byte.
   */
  def unshare(frame: Array[Byte], member: ARef): XLResult[Array[Byte]] = boundary:
    def bad(at: Int, msg: String): Nothing =
      break(Left(XLError.ParseError(s"shared formula byte $at", msg)))
    def no(at: Int, msg: String): Nothing = break(
      Left(
        XLError.UnsupportedCapability("split shared formula", msg, s"unmodeled token at byte $at")
      )
    )
    if frame.length < 8 then bad(0, "truncated shared formula")
    val src = ByteBuffer.wrap(frame).order(ByteOrder.LITTLE_ENDIAN); val n = src.getInt(0)
    if n < 1 || n > XlsbFormula.maxTokens || n > frame.length - 8 || src.getInt(
        4 + n
      ) != frame.length - 8 - n
    then bad(0, "invalid formula lengths")
    val result = frame.clone(); val dest = ByteBuffer.wrap(result).order(ByteOrder.LITTLE_ENDIAN);
    val limit = 4 + n
    def u8(i: Int) = if i < limit then frame(i) & 255 else bad(i, "truncated token")
    def u16(i: Int) = if i <= limit - 2 then src.getShort(i) & 65535 else bad(i, "truncated token")
    def point(rowAt: Int, colAt: Int): Unit =
      val row = src.getInt(rowAt); val col = u16(colAt)
      if (col & 0x8000) != 0 then dest.putInt(rowAt, (member.row.index0 + row) & Row.MaxIndex0)
      if (col & 0x4000) != 0 then
        dest.putShort(
          colAt,
          ((col & 0xc000) | ((member.col.index0 + col) & Column.MaxIndex0)).toShort
        )
    var pos = 4
    while pos < limit do
      val token = XlsbTokenLayout.at(pos, limit, u8, u16, bad, no)
      token.kind match
        case 0x2c => result(pos) = ((token.tag & 0x60) | 4).toByte; point(pos + 1, pos + 5)
        case 0x2d =>
          result(pos) = ((token.tag & 0x60) | 5).toByte; point(pos + 1, pos + 9);
          point(pos + 5, pos + 11)
        case 0x3a => point(pos + 3, pos + 7)
        case 0x3b => point(pos + 3, pos + 11); point(pos + 7, pos + 13)
        case 1 => bad(pos, "nested PtgExp in shared definition")
        case _ => ()
      pos = token.end
    Right(result)

  def prepare(
    path: String,
    source: Array[Byte],
    before: Sheet,
    after: Sheet,
    edits: Map[ARef, Option[Cell]],
    context: XlsbFormula.Context
  ): XLResult[Plan] = boundary:
    def get[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    val changed = edits.filter { (ref, v) =>
      val old = before.cells.get(ref).map(_.value); val next = v.map(_.value)
      old != next && !XlsbEditedCell.cacheOnly(old, next)
    }
    if changed.isEmpty then break(Right(Plan(source, after, edits, Map.empty, false)))
    final case class Native(
      kind: Int,
      range: CellRange,
      definition: Array[Byte],
      record: Biff12.Record
    )
    val drop = mutable.Map.empty[ARef, Native]
    val changes = Vector.newBuilder[Replacement]
    val changedRows = scala.collection.immutable.SortedMap
      .from(changed.keys.toVector.groupMap(_.row.index0)(_.col.index0))
    val shared = mutable.Map.empty[ARef, Native]
    val affected = mutable.Set.empty[ARef]
    var sourceRow = -1
    var sourceCol = -1
    get(Biff12.fold(path, source, 129, 130, ()) { (_, r) =>
      if r.kind == 0 then
        sourceRow = get(r.int(0))
        sourceCol = -1
      else if Biff12.cell(r.kind) then
        sourceCol = if Biff12.shortCell(r.kind) then sourceCol + 1 else get(r.int(0))
        if isFormula(r.kind) && changed.contains(ARef.from0(sourceCol, sourceRow)) then
          get(pointer(r)).foreach(affected.add)
      else if r.kind >= 426 && r.kind <= 428 then
        val area = get(XlsbSheetObjects.range(r, 0))
        val master = if r.kind == 427 then ARef.from0(sourceCol, sourceRow) else area.start
        def definition =
          Native(r.kind, area, r.payloadBytes.drop(if r.kind == 426 then 17 else 16), r)
        if r.kind == 427 then
          val intersects = changedRows
            .rangeFrom(area.rowStart.index0)
            .takeWhile(_._1 <= area.rowEnd.index0)
            .exists(_._2.exists(c => c >= area.colStart.index0 && c <= area.colEnd.index0))
          if intersects then shared.update(master, definition)
        else if changed.contains(master) then drop.update(master, definition)
      Right(())
    })
    affected.foreach(a => shared.get(a).foreach(g => drop.update(a, g)))
    drop.values.foreach(g =>
      changes += Replacement(g.record.frameOffset, g.record.endOffset, Array.emptyByteArray)
    )
    if drop.nonEmpty then
      var row = -1; var metadata = Option.empty[Biff12.Record]
      get(Biff12.fold(path, source, 129, 130, ()) { (_, r) =>
        if r.kind == 0 then { row = get(r.int(0)); metadata = None }
        else if r.kind == 49 then metadata = Some(r)
        else if Biff12.cell(r.kind) then
          if isFormula(r.kind) then
            val col = get(r.int(0)); val ref = ARef.from0(col, row)
            val offset = get(formulaStart(r)); val fields = r.payloadBytes
            if r.payloadSize - offset == 17 && get(r.int(offset)) == 5 && get(
                r.byte(offset + 4)
              ) == 1 && get(r.int(offset + 9)) == 4
            then
              val anchor = ARef.from0(get(r.int(offset + 13)), get(r.int(offset + 5)))
              drop.get(anchor).foreach { g =>
                val newFrame = if g.kind == 427 then
                  val tokens = get(unshare(g.definition, ref))
                  Biff12Out.encode(_.record(r.kind, fields.take(offset) ++ tokens))
                else
                  val saved = get(
                    XlsbParts.cachedCellValue(
                      r,
                      _ => None,
                      _ => Left(r.invalid("unexpected rich formula cache")),
                      0
                    )
                  )
                  get(XlsbWriter.cachedScalarRecord(saved, fields.take(8), date1904 = false))
                changes += Replacement(r.frameOffset, r.endOffset, newFrame)
                if g.kind == 426 && ref == anchor then
                  metadata.foreach(m =>
                    changes += Replacement(m.frameOffset, m.endOffset, Array.emptyByteArray)
                  )
              }
          metadata = None
        Right(())
      })
    val newGroups = changed.toVector.sortBy((ref, _) => (ref.row.index0, ref.col.index0)).flatMap {
      case (ref, Some(Cell(_, f: CellValue.Formula, _, _))) =>
        get(XlsbFormulaGroups.forCell(ref, f, context)).toList
      case _ => Nil
    }
    var extended = after.cells
    var writes = edits
    val generated = Map.newBuilder[ARef, XlsbFormulaGroups.Group]
    val rows = new XlsbFormulaGroups.Rows(newGroups)
    while rows.nextRow.isDefined do
      rows.nextRow.foreach { r =>
        val rowRange = CellRange(ARef.from0(0, r), ARef.from0(Column.MaxIndex0, r))
        val existing = after.cells.inRange(rowRange).toVector
        get(rows.cells(r, existing)).foreach { (cell, opt) =>
          opt.foreach { group =>
            generated += cell.ref -> group
            if !extended.contains(cell.ref) then extended = extended.updated(cell)
            writes = writes.updated(cell.ref, Some(cell))
          }
        }
      }
    val cuts = changes.result().sortBy(r => (r.from, r.until))
    Right(
      Plan(
        if cuts.isEmpty then source else XlsbRecordEdits.replace(source, cuts),
        after.copy(cells = extended),
        writes,
        generated.result(),
        cuts.nonEmpty
      )
    )

  def encode(
    group: XlsbFormulaGroups.Group,
    cell: Cell,
    header: Array[Byte],
    xf: Int,
    date1904: Boolean,
    dynamicIndex: Int
  ): XLResult[Array[Byte]] =
    val h = header.clone()
    h(4) = xf.toByte; h(5) = (xf >>> 8).toByte; h(6) = (xf >>> 16).toByte
    val master = cell.ref == group.range.start
    val cache = cell.value match
      case f: CellValue.Formula => f.cachedValue
      case v => Some(v)
    val encoded =
      if group.array then
        XlsbCalculation.cachedRecord(
          cache,
          h,
          group.pointer,
          group.calculate || cache.isEmpty,
          date1904
        )
      else XlsbWriter.cachedScalarRecord(cache.getOrElse(CellValue.Empty), h, date1904)
    encoded.map(b =>
      Biff12Out.encode { out =>
        if master && group.dynamic then out.record(49, Biff12Out.encode(_.int(dynamicIndex)))
        out.bytes(b)
        if master then out.bytes(group.master)
      }
    )
