package com.tjclp.xl.io.streaming

import java.nio.{ByteBuffer, ByteOrder}
import java.nio.file.Path

import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.cells.ArrayMode
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.xlsb.{Biff12, XlsbSheetFormulas}
import com.tjclp.xl.ooxml.xlsb.XlsbSheetFormulas.Group

/** BIFF12 shared rectangles can overlap. A dependent identifies its master by address. */
private[streaming] final class XlsbFormulaIndex(
  dir: Option[Path],
  maxGroups: Int = 1024
) extends AutoCloseable:
  private val groups = new FormulaGroupIndex[XLResult[Group]](dir, decode, maxGroups)

  // A valid worksheet address takes 34 bits. No truncation through Int.
  private def key(ref: ARef): Long = (ref.row.index0.toLong << 14) | ref.col.index0.toLong

  def advance(row: Int): Unit = groups.advance(row.toLong)

  def contains(master: ARef): Boolean = groups.contains(key(master))

  def get(master: ARef): XLResult[Option[Group]] =
    groups.get(key(master)) match
      case Some(group) => group.map(Some(_))
      case None => Right(None)

  // Persist the original validated BrtArrFmla, BrtShrFmla or BrtTable payload. Replaying
  // the existing decoder retains opaque tokens, flags, ancillary data and array mode.
  def insert(master: ARef, group: Group, record: Biff12.Record): Unit =
    groups.insert(key(master), group.range.rowEnd.index0.toLong, record.payloadSize, Right(group)) {
      val mode = group match
        case Group.ArrayGroup(_, _, _, ArrayMode.Dynamic(collapsed)) => if collapsed then 2 else 1
        case _ => 0
      ByteBuffer
        .allocate(2 + record.payloadSize)
        .put((record.kind - 426).toByte)
        .put(mode.toByte)
        .put(record.payloadBytes)
        .array()
    }

  private def decode(bytes: Array[Byte]): XLResult[Group] =
    val mode = bytes(1) match
      case 0 => ArrayMode.Legacy
      case n => ArrayMode.Dynamic(collapsed = n == 2)
    val payload = ByteBuffer.wrap(bytes).order(ByteOrder.LITTLE_ENDIAN)
    val record = new Biff12.Record(426 + bytes(0), "formula spill", 0, payload, 2, bytes.length - 2)
    XlsbSheetFormulas.readGroup(record, mode)

  def close(): Unit = groups.close()
