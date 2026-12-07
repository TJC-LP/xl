package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import scala.util.boundary, boundary.break
import com.tjclp.xl.addressing.{ARef, Column, GridAxisShift, Row}
import com.tjclp.xl.error.{XLError, XLResult}

/** Move the worksheet destinations of XML maps without rewriting their XPath, field or map IDs. */
private[xl] object XlsbSingleCellMappings:
  def move(
    path: String,
    bytes: Array[Byte],
    sheet: String,
    edits: Vector[XlsbFormulaGridEdit.Edit]
  ): XLResult[Array[Byte]] = boundary:
    val relevant = edits.filter(_.sheet.equalsIgnoreCase(sheet))
    if relevant.isEmpty then break(Right(bytes))
    def take[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    val records =
      take(Biff12.fold(path, bytes, 341, 342, Vector.empty[Biff12.Record])((v, r) => Right(v :+ r)))
    val spans = new XlsbWorksheetSpans.SheetRecords(records, bytes.length, bytes)
    val changes = Vector.newBuilder[XlsbRecordEdits.Replacement]
    var removed = Option.empty[Int]
    var inList = false
    records.foreach { record =>
      record.kind match
        case 343 =>
          val area = take(XlsbSheetObjects.range(record, 0))
          if inList || area.start != area.end || take(record.int(16)) != 2 || (take(
              record.int(32)
            ) & 2) == 0
          then break(Left(record.invalid("invalid XML single-cell mapping")))
          val target = relevant.foldLeft(Option(area.start)) { (current, step) =>
            current.flatMap { at =>
              val row = step.axis == XlsbFormulaGridEdit.Axis.Rows
              val next =
                if row then
                  GridAxisShift
                    .point(at.row.index0, step.first, step.delta, Row.MaxIndex0)
                    .map(r => ARef.from0(at.col.index0, r))
                else
                  GridAxisShift
                    .point(at.col.index0, step.first, step.delta, Column.MaxIndex0)
                    .map(c => ARef.from0(c, at.row.index0))
              if next.isEmpty && step.delta > 0 then
                break(
                  Left(
                    XLError.InvalidRange(
                      at.toA1,
                      "The structural edit would move an XML-mapped cell outside the worksheet."
                    )
                  )
                )
              next
            }
          }
          target match
            case None => removed = Some(spans.startIncludingUid(record))
            case Some(at) if at != area.start =>
              val b = record.payloadBytes
              val p = ByteBuffer.wrap(b).order(ByteOrder.LITTLE_ENDIAN)
              p.putInt(0, at.row.index0); p.putInt(4, at.row.index0)
              p.putInt(8, at.col.index0); p.putInt(12, at.col.index0)
              changes += XlsbRecordEdits.Replacement(
                record.frameOffset,
                record.endOffset,
                Biff12Out.encode(_.record(record.kind, b))
              )
            case _ => ()
          inList = true
        case 344 =>
          if !inList then break(Left(record.invalid("unmatched XML single-cell table end")))
          removed.foreach(start =>
            changes += XlsbRecordEdits.Replacement(start, record.endOffset, Array.emptyByteArray)
          )
          removed = None; inList = false
        case 342 if inList => break(Left(record.invalid("unterminated XML single-cell table")))
        case _ => ()
    }
    val updates = changes.result()
    Right(if updates.isEmpty then bytes else XlsbRecordEdits.replace(bytes, updates))
