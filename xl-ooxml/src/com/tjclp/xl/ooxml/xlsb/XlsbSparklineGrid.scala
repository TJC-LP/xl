package com.tjclp.xl.ooxml.xlsb

import scala.collection.mutable
import scala.util.boundary
import scala.util.boundary.break
import com.tjclp.xl.addressing.{Column, GridAxisShift, Row}
import com.tjclp.xl.error.{XLError, XLResult}

/**
 * Excel's sparkline collections require at least one item. Remove the known record owning a deleted
 * destination, and remove an empty group and its creation ID as a unit. Other producers can use the
 * same IDs and retain their generic FRT reference semantics.
 */
private[xlsb] object XlsbSparklineGrid:
  import XlsbRecordEdits.Replacement
  final private class Open(val begin: Biff12.Record, val checkpoint: Int):
    var kept = 0
  def removeDestinations(
    path: String,
    source: Array[Byte],
    edit: XlsbFormulaGridEdit.Edit
  ): XLResult[Array[Byte]] = boundary:
    if edit.delta >= 0 then break(Right(source))
    def ok[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    val cuts = mutable.ArrayBuffer.empty[Replacement]
    val possibleEmptyEnvelopes = mutable.Map.empty[Int, Int]
    var outer = Option.empty[Open]; var group = Option.empty[Open]
    def discard(state: Open, end: Biff12.Record): Unit =
      cuts.dropRightInPlace(cuts.size - state.checkpoint)
      cuts += Replacement(state.begin.frameOffset, end.endOffset, Array.emptyByteArray)
    ok(Biff12.foldWithContext(path, source, ()) { (_, r, blocks) =>
      if Biff12.excelBlock(blocks, 35) then
        r.kind match
          case 1058 => outer = Some(new Open(r, cuts.size))
          case 1041 if outer.isDefined => group = Some(new Open(r, cuts.size))
          case 1043 if group.isDefined =>
            val h = ok(XlsbFRTHeader.read(r))
            val ref = h.sqrefs match
              case Vector(field) if field.count == 1 => ok(field.ranges(r))(0).start
              case _ => break(Left(r.invalid("sparkline must have one destination")))
            val rows = edit.axis == XlsbFormulaGridEdit.Axis.Rows
            val point = if rows then ref.row.index0 else ref.col.index0
            if GridAxisShift
                .point(
                  point,
                  edit.first,
                  edit.delta,
                  if rows then Row.MaxIndex0 else Column.MaxIndex0
                )
                .isEmpty
            then cuts += Replacement(r.frameOffset, r.endOffset, Array.emptyByteArray)
            else group.foreach(_.kept += 1)
          case 1042 =>
            group.foreach(g =>
              if g.kept == 0 && cuts.size > g.checkpoint then discard(g, r)
              else outer.foreach(_.kept += 1)
            );
            group = None
          case 1059 =>
            outer.foreach { g =>
              if g.kept == 0 && cuts.size > g.checkpoint then
                discard(g, r);
                blocks.headOption.foreach(b =>
                  possibleEmptyEnvelopes.update(b.offset, cuts.size - 1)
                )
            };
            outer = None
          case _ => ()
      Right(())
    })
    if possibleEmptyEnvelopes.nonEmpty then
      // Only drop the FRT envelope itself if the last group was its entire content.
      var opens = List.empty[Biff12.Record]
      ok(Biff12.foldFrames(path, source, ()) { (_, r) =>
        if r.kind == 35 || r.kind == 37 then opens = r :: opens
        else if r.kind == 36 || r.kind == 38 then
          opens match
            case a :: rest if a.kind + 1 == r.kind =>
              possibleEmptyEnvelopes.get(a.frameOffset).foreach { i =>
                val c = cuts(i)
                if a.endOffset == c.from && r.frameOffset == c.until then
                  cuts(i) = Replacement(a.frameOffset, r.endOffset, Array.emptyByteArray)
              }
              opens = rest
            case _ => break(Left(r.invalid("mismatched extension block")))
        Right(())
      })
    Right(if cuts.isEmpty then source else XlsbRecordEdits.replace(source, cuts.toVector))
