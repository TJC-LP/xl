package com.tjclp.xl.ooxml.xlsb

import java.io.ByteArrayOutputStream
import java.nio.{ByteBuffer, ByteOrder}

import scala.util.boundary, boundary.break

import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.error.{XLError, XLResult}

/** Changes to a worksheet keep the original record stream everywhere outside the edited fields. */
private[xl] object XlsbRecordEdits:
  private final case class Replacement(from: Int, until: Int, bytes: Array[Byte])

  final class Worksheet private[XlsbRecordEdits] (
    val bytes: Array[Byte],
    val removedSharedRefs: Int,
    changes: Vector[Replacement],
    oldLength: Int
  ):
    private val shifts =
      changes.scanLeft(0L)((shift, r) => shift + r.bytes.length - (r.until - r.from))

    /** Translate a boundary in the old sheet to the corresponding boundary in the new sheet. */
    private def offset(old: Long): XLResult[Long] =
      @scala.annotation.tailrec
      def search(lo: Int, hi: Int): Int =
        if lo >= hi then lo
        else
          val mid = lo + (hi - lo) / 2
          if changes(mid).until <= old then search(mid + 1, hi) else search(lo, mid)
      val i = search(0, changes.size)
      if old < 0 || old > oldLength || changes.lift(i).exists(r => r.from < old && old < r.until)
      then Left(XLError.InvalidWorkbook(s"invalid worksheet index offset $old"))
      else Right(old + shifts(i))

    /**
     * BrtIndexRowBlock stores an absolute base and a relative byte offset for each populated
     * 1024-column segment. A value edit retains row/column occupancy but can move every later cell.
     */
    def relocateIndex(path: String, original: Array[Byte]): XLResult[Array[Byte]] =
      val output = original.clone()
      val patched = ByteBuffer.wrap(output).order(ByteOrder.LITTLE_ENDIAN)
      Biff12
        .foldFrames(path, original, ()) { (_, r) =>
          if r.kind != 40 then Right(())
          else
            boundary:
              val mask = r.int(0).fold(e => break(Left(e)), identity)
              val rows = Integer.bitCount(mask)
              val payload = ByteBuffer.wrap(r.payloadBytes).order(ByteOrder.LITTLE_ENDIAN)
              val offsetsAt = 12 + 2 * rows
              if r.payloadSize < offsetsAt then break(Left(r.invalid("truncated index row masks")))
              val groups =
                (0 until rows).map(i => Integer.bitCount(payload.getShort(12 + 2 * i) & 0xffff)).sum
              if offsetsAt + 4 * groups != r.payloadSize then
                break(Left(r.invalid("invalid index offset count")))
              val oldBase = payload.getLong(4)
              val newBase = offset(oldBase).fold(e => break(Left(e)), identity)
              patched.putLong(r.payloadOffset + 4, newBase)
              (0 until groups).foreach { group =>
                val at = offsetsAt + 4 * group
                val oldCell = oldBase + Integer.toUnsignedLong(payload.getInt(at))
                val newCell = offset(oldCell).fold(e => break(Left(e)), identity)
                patched.putInt(r.payloadOffset + at, (newCell - newBase).toInt)
              }
              Right(())
        }
        .map(_ => output)

  private def replace(bytes: Array[Byte], changes: Vector[Replacement]): Array[Byte] =
    val out = new ByteArrayOutputStream(bytes.length)
    val next = changes.foldLeft(0) { (cursor, change) =>
      out.write(bytes, cursor, change.from - cursor)
      out.write(change.bytes)
      change.until
    }
    out.write(bytes, next, bytes.length - next)
    out.toByteArray

  def cells(
    path: String,
    original: Array[Byte],
    edits: Map[ARef, Cell],
    date1904: Boolean
  ): XLResult[Worksheet] =
    val replacements = Vector.newBuilder[Replacement]
    final case class Scan(
      row: Int = -1,
      inData: Boolean = false,
      visited: Int = 0,
      removed: Int = 0
    )
    Biff12
      .fold(path, original, 129, 130, Scan()) { (s, r) =>
        r.kind match
          case 145 => Right(s.copy(inData = true))
          case 146 => Right(s.copy(inData = false))
          case 0 if s.inData => r.int(0).map(i => s.copy(row = i))
          case k if s.inData && ((k >= 1 && k <= 11) || k == 62) =>
            r.int(0).flatMap { col =>
              edits.get(ARef.from0(col, s.row)) match
                case None => Right(s)
                case Some(cell) if k >= 8 && k <= 11 =>
                  Left(
                    XLError.UnsupportedCapability(
                      "replace XLSB formula",
                      cell.toA1,
                      "formula groups and calculation chain require reconciliation"
                    )
                  )
                case Some(cell) =>
                  val header = r.payloadBytes.take(8)
                  XlsbWriter.literalRecord(cell.value, header, date1904).map { frame =>
                    replacements += Replacement(r.frameOffset, r.endOffset, frame)
                    s.copy(visited = s.visited + 1, removed = s.removed + (if k == 7 then 1 else 0))
                  }
            }
          case 426 | 427 | 428 =>
            for
              firstRow <- r.int(0)
              lastRow <- r.int(4)
              firstCol <- r.int(8)
              lastCol <- r.int(12)
              touches = edits.keysIterator.exists(ref =>
                ref.row.index0 >= firstRow && ref.row.index0 <= lastRow &&
                  ref.col.index0 >= firstCol && ref.col.index0 <= lastCol
              )
              _ <- Either.cond(
                !touches,
                (),
                XLError.UnsupportedCapability(
                  "edit XLSB formula group",
                  "shared, array or data-table range",
                  "Replace the formula group as a unit"
                )
              )
            yield s
          case _ => Right(s)
      }
      .flatMap { s =>
        if s.visited != edits.size then
          Left(XLError.InvalidWorkbook(s"unresolved cell edits in $path"))
        else
          val changes = replacements.result()
          Right(new Worksheet(replace(original, changes), s.removed, changes, original.length))
      }

  /**
   * Request a full recalculation when Excel next opens a modified workbook. Preserve the user's
   * calculation mode and iteration settings. For a missing record, use its workbook ABNF position.
   */
  def recalculate(path: String, bytes: Array[Byte]): XLResult[Array[Byte]] =
    final case class Calc(existing: Option[Biff12.Record] = None, afterNames: Int = 0)
    Biff12
      .fold(path, bytes, 131, 132, Calc()) { (c, r) =>
        r.kind match
          case 157 => r.byte(25).map(_ => c.copy(existing = Some(r)))
          case 144 | 666 | 354 | 39 => Right(c.copy(afterNames = r.endOffset))
          case _ => Right(c)
      }
      .flatMap { c =>
        c.existing match
          case Some(r) =>
            val out = bytes.clone()
            val data = ByteBuffer.wrap(out).order(ByteOrder.LITTLE_ENDIAN)
            data.putInt(r.payloadOffset, 0)
            out(r.payloadOffset + 24) = (out(r.payloadOffset + 24) | 0x11).toByte
            Right(out)
          case None if c.afterNames > 0 =>
            val payload = Biff12Out.encode { p =>
              p.int(0); p.int(1); p.int(100); p.double(0.001); p.int(1); p.short(0x79)
            }
            val rec = Biff12Out.encode(_.record(157, payload))
            Right(replace(bytes, Vector(Replacement(c.afterNames, c.afterNames, rec))))
          case _ => Left(XLError.ParseError(path, "missing position for calculation properties"))
      }

  def decrementSst(path: String, original: Array[Byte], count: Int): XLResult[Array[Byte]] =
    Biff12.fold(path, original, 159, 160, original) { (data, r) =>
      if r.kind != 159 then Right(data)
      else
        for
          total <- r.int(0)
          unique <- r.int(4)
          _ <- Either.cond(
            total.toLong - count >= unique && unique >= 0,
            (),
            XLError.UnsupportedCapability(
              "replace XLSB shared text",
              "shared-string compaction",
              "renumbering entries requires updating every source sheet"
            )
          )
        yield
          val out = data.clone()
          ByteBuffer.wrap(out).order(ByteOrder.LITTLE_ENDIAN).putInt(r.payloadOffset, total - count)
          out
    }
