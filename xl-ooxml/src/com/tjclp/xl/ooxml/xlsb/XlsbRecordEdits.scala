package com.tjclp.xl.ooxml.xlsb

import java.io.ByteArrayOutputStream
import java.nio.{ByteBuffer, ByteOrder}

import scala.util.boundary, boundary.break

import com.tjclp.xl.error.{XLError, XLResult}

/** Changes to a worksheet keep the original record stream everywhere outside the edited fields. */
private[xl] object XlsbRecordEdits:
  private[xlsb] final case class Replacement(from: Int, until: Int, bytes: Array[Byte])

  final class Worksheet private[xlsb] (
    val bytes: Array[Byte],
    val removedSharedRefs: Int,
    changes: Vector[Replacement],
    oldLength: Int,
    occupancyChanged: Boolean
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
    def index(path: String, original: Array[Byte]): XLResult[Array[Byte]] =
      if occupancyChanged then XlsbCellTable.index(path, bytes)
      else if changes.forall(r => r.bytes.length == r.until - r.from) then Right(original)
      else relocateIndex(path, original)

    /**
     * Suffix features such as protection, merges and conditional formatting do not move the indexed
     * cell records. Retain vendor index frames when the indexed prefix still matches.
     */
    def indexAfterFeatures(
      sheetPath: String,
      indexPath: String,
      original: Array[Byte],
      withFeatures: Array[Byte]
    ): XLResult[Array[Byte]] =
      val changedAt = java.util.Arrays.mismatch(bytes, withFeatures)
      if changedAt < 0 then index(indexPath, original)
      else
        Biff12
          .fold(sheetPath, bytes, 129, 130, Option.empty[Int]) { (end, r) =>
            Right(if r.kind == 146 then Some(r.endOffset) else end)
          }
          .flatMap { end =>
            if end.exists(_ <= changedAt) then index(indexPath, original)
            else XlsbCellTable.index(sheetPath, withFeatures)
          }

    private def relocateIndex(path: String, original: Array[Byte]): XLResult[Array[Byte]] =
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

  private[xlsb] def replace(bytes: Array[Byte], changes: Vector[Replacement]): Array[Byte] =
    val out = new ByteArrayOutputStream(bytes.length)
    val next = changes.foldLeft(0) { (cursor, change) =>
      out.write(bytes, cursor, change.from - cursor)
      out.write(change.bytes)
      change.until
    }
    out.write(bytes, next, bytes.length - next)
    out.toByteArray

  /**
   * Request a full recalculation when Excel next opens a modified workbook. Preserve the user's
   * calculation mode and iteration settings. For a missing record, use its workbook ABNF position.
   */
  def recalculate(path: String, bytes: Array[Byte]): XLResult[Array[Byte]] =
    final case class Calc(
      existing: Option[Biff12.Record] = None,
      afterNames: Int = 0,
      beta2: Boolean = false
    )
    Biff12
      .fold(path, bytes, 131, 132, Calc()) { (c, r) =>
        r.kind match
          case 128 => Right(c.copy(beta2 = XlsbParts.isBeta2Version(r)))
          case 157 => XlsbParts.calculationFlags(r, c.beta2).map(_ => c.copy(existing = Some(r)))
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
              p.int(0); p.int(1); p.int(100); p.double(0.001); p.int(1)
              if c.beta2 then p.byte(0x79) else p.short(0x79)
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
