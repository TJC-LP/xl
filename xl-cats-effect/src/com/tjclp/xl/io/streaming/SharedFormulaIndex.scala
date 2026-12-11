package com.tjclp.xl.io.streaming

import java.nio.ByteBuffer
import java.nio.file.Path

import com.tjclp.xl.addressing.{ARef, Anchor, CellRange}
import com.tjclp.xl.ooxml.SharedFormula.{Index, Master}

/**
 * Shared formulas keyed by unsigned OOXML si. The row stream expires groups on cell boundaries.
 * Single-cell reads only store groups whose ranges contain the target and never expire them.
 */
private[io] final class SharedFormulaIndex(
  dir: Option[Path],
  maxGroups: Int = 1024,
  maxCharacters: Int = 512 * 1024
) extends AutoCloseable:
  private val groups = new FormulaGroupIndex[Master](dir, decode, maxGroups, maxCharacters * 2)

  private def position(ref: ARef): Long =
    (ref.row.index0.toLong << 32) | ref.col.index0.toLong

  private def decode(bytes: Array[Byte]): Master =
    val fields = ByteBuffer.wrap(bytes)
    def reference(): ARef =
      val p = fields.getLong()
      ARef.from0(p.toInt, (p >>> 32).toInt)
    val origin = reference()
    val range = CellRange(
      reference(),
      reference(),
      Anchor.fromOrdinal(fields.get()),
      Anchor.fromOrdinal(fields.get())
    )
    Master(origin, fields.asCharBuffer().toString, Some(range))

  def nonEmpty: Boolean = groups.nonEmpty

  def advance(ref: ARef): Unit = groups.advance(position(ref))

  def get(index: Index): Option[Master] = groups.get(index)

  /** For a malformed duplicate index, the first active master wins. Reuse after expiry is valid. */
  def remember(index: Index, origin: ARef, expression: String, range: CellRange): Unit =
    if !groups.contains(index) then
      val master = Master(origin, expression, Some(range))
      val end = position(range.end)
      groups.insert(index, end, 2 * expression.length, master) {
        val bytes = ByteBuffer.allocate(3 * 8 + 2 + 2 * expression.length)
        bytes.putLong(position(origin)).putLong(position(range.start)).putLong(end)
        bytes.put(range.startAnchor.ordinal.toByte).put(range.endAnchor.ordinal.toByte)
        bytes.asCharBuffer().put(expression)
        bytes.array()
      }

  def close(): Unit = groups.close()
