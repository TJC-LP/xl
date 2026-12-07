package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import java.util.Arrays
import scala.collection.mutable
import scala.util.boundary
import scala.util.boundary.break

import com.tjclp.xl.addressing.{ARef, CellRange, Column, GridAxisShift, Row, SheetName}
import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.xlsb.XlsbRecordEdits.Replacement
import com.tjclp.xl.sheets.{CellStore, Sheet}

/**
 * Move the actual BIFF12 grid: headers, metadata prefixes, compact columns, formula groups, stored
 * coordinates/auxiliary payloads, and declared bounds. Layout/object records are kept for the
 * ordinary sheet overlay to reconcile against its model after this pass.
 */
private[xl] object XlsbAxisWorksheet:
  final case class Result(bytes: Array[Byte], removedSharedStrings: Int)
  def apply(
    path: String,
    source: Array[Byte],
    owner: SheetName,
    edit: XlsbFormulaGridEdit.Edit,
    context: XlsbFormula.Context,
    unaffectedXtis: Set[Int] = Set.empty
  ): XLResult[Result] = boundary:
    def ok[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    def bad(msg: String): Nothing = break(Left(XLError.ParseError(path, msg)))
    val rowAxis = edit.axis == XlsbFormulaGridEdit.Axis.Rows
    val max = if rowAxis then Row.MaxIndex0 else Column.MaxIndex0
    val local = owner.value.equalsIgnoreCase(edit.sheet)
    def point(i: Int): Option[Int] =
      if !local then Some(i) else GridAxisShift.point(i, edit.first, edit.delta, max)
    def move(ref: ARef): Option[ARef] =
      val dest = point(if rowAxis then ref.row.index0 else ref.col.index0)
      if dest.isEmpty && edit.delta > 0 then
        bad(s"structural edit moves ${ref.toA1} outside the worksheet")
      dest.map(i =>
        if rowAxis then ARef.from0(ref.col.index0, i) else ARef.from0(i, ref.row.index0)
      )
    def area(r: CellRange): Option[CellRange] =
      if !local then Some(r)
      else if rowAxis then
        GridAxisShift
          .interval(r.rowStart.index0, r.rowEnd.index0, edit.first, edit.delta, max)
          .map((a, b) =>
            CellRange(ARef.from0(r.colStart.index0, a), ARef.from0(r.colEnd.index0, b))
          )
      else
        GridAxisShift
          .interval(r.colStart.index0, r.colEnd.index0, edit.first, edit.delta, max)
          .map((a, b) =>
            CellRange(ARef.from0(a, r.rowStart.index0), ARef.from0(b, r.rowEnd.index0))
          )
    def translate(b: Array[Byte], old: ARef, to: ARef, shared: Boolean = false) = ok(
      XlsbFormulaGridEdit.rewrite(b, old, to, owner.value, edit, context, shared, unaffectedXtis)
    )
    def oldColumn(r: Biff12.Record, prev: Int): Int =
      val n = if Biff12.shortCell(r.kind) then prev + 1 else ok(r.int(0))
      if n <= prev || n > Column.MaxIndex0 then bad(s"invalid physical column $n")
      n
    val anchored =
      if local then ok(XlsbSparklineGrid.removeDestinations(path, source, edit)) else source
    val withIgnoredTargets =
      if local then ok(XlsbSheetSettings.moveIgnoredTargets(path, anchored, area)) else anchored
    val future = ok(
      XlsbFutureHeaders(
        path,
        withIgnoredTargets,
        Some(owner.value),
        edit,
        context,
        unaffectedXtis,
        worksheet = true
      )
    )
    val members = mutable.Map.empty[ARef, mutable.ArrayBuffer[ARef]]
    val groups = mutable.Map.empty[ARef, (Biff12.Record, CellRange)]
    var row = -1; var col = -1; var inside = false
    ok(Biff12.fold(path, future, 129, 130, ()) { (_, r) =>
      r.kind match
        case 145 => inside = true
        case 146 => inside = false
        case 0 if inside => row = ok(r.int(0)); col = -1
        case k if inside && Biff12.cell(k) =>
          col = oldColumn(r, col)
          if k >= 8 && k <= 11 then
            ok(XlsbSourceGroups.pointer(r)).foreach { anchor =>
              members.getOrElseUpdate(anchor, mutable.ArrayBuffer.empty) += ARef.from0(col, row)
            }
        case 426 | 427 | 428 if inside =>
          val range = ok(XlsbSheetObjects.range(r, 0))
          val anchor = if r.kind == 427 then ARef.from0(col, row) else range.start
          if !range.contains(anchor) || groups.contains(anchor) then
            bad("invalid formula group master")
          groups.update(anchor, r -> range)
        case _ => ()
      Right(())
    })
    val dissolve = mutable.Set.empty[ARef]
    val sharedDefinitions = mutable.Map.empty[ARef, Array[Byte]]
    groups.foreach { (anchor, entry) =>
      val (r, range) = entry
      val nextRange = area(range)
      if nextRange.isDefined then
        val dest = move(anchor)
        val touchedShape = nextRange.exists(x => x.height != range.height || x.width != range.width)
        if dest.isEmpty || touchedShape then dissolve += anchor
        else if r.kind == 427 then
          val defn = r.payloadBytes.drop(16)
          var first: Option[Array[Byte]] = None
          members
            .get(anchor)
            .foreach(_.iterator.takeWhile(_ => !dissolve(anchor)).foreach { cell =>
              move(cell).foreach { to =>
                val next = translate(defn, cell, to, true)
                if first.exists(b => !Arrays.equals(b, next)) then dissolve += anchor
                else if first.isEmpty then first = Some(next)
              }
            })
          first.foreach(a => sharedDefinitions.update(anchor, a))
    }
    val resolved =
      if dissolve.isEmpty then future
      else
        val before =
          Sheet(owner, CellStore.from(dissolve.iterator.map(a => Cell(a, CellValue.Number(0)))))
        ok(
          XlsbSourceGroups.prepare(
            path,
            future,
            before,
            before,
            dissolve.iterator.map(a => a -> None).toMap,
            context
          )
        ).bytes
    // BrtRwDescent is an AC envelope immediately *before* its owning BrtRowHdr.
    // Dropping a row must not leave its envelope or consume the following row's envelope.
    val rowPrefixes = mutable.Map.empty[Int, Int]
    if local && rowAxis && edit.delta < 0 then
      var stage = 0; var at = 0
      ok(Biff12.foldFrames(path, resolved, ()) { (_, r) =>
        if r.kind == 37 then {
          stage = if ok(Biff12.readExtension(r)).includesExcel then 1 else 0; at = r.frameOffset
        } else if stage == 1 && r.kind == 1024 then stage = 2
        else if stage == 2 && r.kind == 38 then stage = 3
        else
          if stage == 3 && r.kind == 0 then rowPrefixes.update(r.frameOffset, at)
          stage = 0
        Right(())
      })
    val cuts = mutable.ArrayBuffer.empty[Replacement]
    var header = Option.empty[Biff12.Record]
    var nextRow = Option.empty[Int]; var oldRow = -1; var previous = -1; var emitted = -1
    var spans = mutable.LinkedHashMap.empty[Int, (Int, Int)]
    var colChanged = false; var removedStrings = 0
    var metadata = Vector.empty[Biff12.Record]
    var dimension = Option.empty[Biff12.Record]
    inside = false
    def patch(r: Biff12.Record, kind: Int, payload: Array[Byte]): Unit =
      if kind != r.kind || !Arrays.equals(payload, r.payloadBytes) then
        cuts += Replacement(r.frameOffset, r.endOffset, Biff12Out.encode(_.record(kind, payload)))
    def finish(at: Int): Unit = header.foreach { h =>
      nextRow match
        case None =>
          cuts += Replacement(
            rowPrefixes.getOrElse(h.frameOffset, h.frameOffset),
            at,
            Array.emptyByteArray
          )
        case Some(n) if n != oldRow || colChanged =>
          val fields = h.payloadBytes
          if fields.length < 17 then bad("truncated physical row header")
          ByteBuffer.wrap(fields).order(ByteOrder.LITTLE_ENDIAN).putInt(0, n)
          val payload =
            if !colChanged then fields
            else
              Biff12Out.encode { out =>
                out.bytes(fields.take(13)); out.int(spans.size);
                spans.valuesIterator.foreach((a, b) => { out.int(a); out.int(b) })
              }
          patch(h, 0, payload)
        case _ => ()
    }
    ok(Biff12.fold(path, resolved, 129, 130, ()) { (_, r) =>
      r.kind match
        case 148 => dimension = Some(r)
        case 145 => inside = true
        case 0 if inside =>
          finish(rowPrefixes.getOrElse(r.frameOffset, r.frameOffset)); header = Some(r);
          oldRow = ok(r.int(0)); previous = -1;
          emitted = -1; spans.clear(); colChanged = false; metadata = Vector.empty
          nextRow = if rowAxis then point(oldRow) else Some(oldRow)
          if nextRow.isEmpty && edit.delta > 0 then bad("row header displaced beyond last row")
        case 49 | 50 if inside => metadata :+= r
        case k if inside && Biff12.cell(k) =>
          val col = oldColumn(r, previous); previous = col
          val src = ARef.from0(col, oldRow)
          val to = move(src)
          if nextRow.isEmpty || to.isEmpty then
            if k == 7 || k == 18 then removedStrings += 1
            if nextRow.isDefined then
              colChanged = true
              (metadata :+ r).foreach(x =>
                cuts += Replacement(x.frameOffset, x.endOffset, Array.emptyByteArray)
              )
          else
            to.foreach { dest =>
              val newCol = dest.col.index0
              spans.updateWith(newCol / 1024)(old =>
                Some(old.fold(newCol -> newCol)((a, _) => a -> newCol))
              )
              colChanged ||= newCol != col
              if k >= 8 && k <= 11 then
                val from = ok(XlsbSourceGroups.formulaStart(r))
                val old = r.payloadBytes
                val newFormula = translate(old.drop(from), src, dest)
                val h = old.take(from)
                ByteBuffer.wrap(h).order(ByteOrder.LITTLE_ENDIAN).putInt(0, newCol)
                patch(r, k, h ++ newFormula)
              else if Biff12.shortCell(k) then
                if emitted + 1 != newCol then
                  val explicit = ok(r.explicitCell(newCol));
                  patch(r, explicit.kind, explicit.payloadBytes)
              else if newCol != col then
                val b = r.payloadBytes;
                ByteBuffer.wrap(b).order(ByteOrder.LITTLE_ENDIAN).putInt(0, newCol); patch(r, k, b)
              emitted = newCol
            }
          metadata = Vector.empty
        case 426 | 427 | 428 if inside && nextRow.nonEmpty =>
          val old = ok(XlsbSheetObjects.range(r, 0))
          val master = if r.kind == 427 then ARef.from0(previous, oldRow) else old.start
          if move(master).isEmpty || area(old).isEmpty then
            cuts += Replacement(r.frameOffset, r.endOffset, Array.emptyByteArray)
          else
            for range <- area(old); dest <- move(master) do
              val fields = r.payloadBytes
              val b = ByteBuffer.wrap(fields).order(ByteOrder.LITTLE_ENDIAN)
              b.putInt(0, range.rowStart.index0); b.putInt(4, range.rowEnd.index0);
              b.putInt(8, range.colStart.index0); b.putInt(12, range.colEnd.index0)
              val payload = r.kind match
                case 427 =>
                  fields.take(16) ++ sharedDefinitions.getOrElse(master, fields.drop(16))
                case 426 => fields.take(17) ++ translate(fields.drop(17), old.start, dest)
                case _ =>
                  val flags = ok(r.byte(32))
                  for
                    (off, bit) <- List(16 -> 4, 24 -> 8)
                    if (flags & bit) == 0 && (off == 16 || (flags & 2) != 0)
                  do
                    val input = ARef.from0(ok(r.int(off + 4)), ok(r.int(off)))
                    move(input) match
                      case Some(a) => b.putInt(off, a.row.index0); b.putInt(off + 4, a.col.index0)
                      case None => fields(32) = (fields(32) | bit).toByte
                  fields
              patch(r, r.kind, payload)
        case 146 if inside => finish(r.frameOffset); header = None; inside = false
        case _ => ()
      Right(())
    })
    if local then
      dimension.foreach { r =>
        val old = ok(XlsbParts.dimension(r))
        val n = area(old).getOrElse(CellRange(ARef.from0(0, 0), ARef.from0(0, 0)))
        if n != old then patch(r, 148, Biff12Out.encode(p => XlsbWriter.writeRange(p, n)))
      }
    val sorted = cuts.toVector.sortBy(c => (c.from, c.until))
    if sorted.zip(sorted.drop(1)).exists((a, b) => a.until > b.from) then
      bad("overlapping axis record replacements")
    val grid = if sorted.isEmpty then resolved else XlsbRecordEdits.replace(resolved, sorted)
    if local then XlsbAxisGeometry(path, grid, edit).map(Result(_, removedStrings))
    else Right(Result(grid, removedStrings))
