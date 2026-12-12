package com.tjclp.xl.cli.commands

import java.io.RandomAccessFile
import java.nio.ByteBuffer
import java.nio.file.{Files, Path}

import com.tjclp.xl.addressing.{ARef, CellRange}

/**
 * Reverse dependencies for a streamed merge (#1069). Each record links one sheet-qualified
 * precedent rectangle to a formula. Store the rectangle once, even for a whole-column reference.
 * Hash it by the smallest aligned power-of-two rectangle that contains it. Each axis has its own
 * level so a whole-column reader keeps its column. Probing a point visits one bucket per occupied
 * level and checks exact sheet and coordinates, including on collisions.
 *
 * The first records and the bucket heads have fixed budgets. Further records go to a scratch file.
 * Once a link matches, unlink it and reuse its next pointer for the pending work list. Every link
 * can fire at most once, including for cycles and chains in reverse sheet order. Build before
 * searching. A search consumes the reachable links, which are then known safe if the search
 * finished without encountering a cache.
 */
@SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
private[cli] final class MergeCacheIndex(dir: Option[Path]) extends AutoCloseable:
  private val heads = Array.fill[Long](65536)(-1L)
  // The two five-bit shifts identify at most 21 x 15 shapes for Excel's grid.
  private val levels = scala.collection.mutable.BitSet.empty
  private var size = 0L
  // Next pointer (8), source sheet (4), top/bottom/left/right (16), target sheet/row/col (12).
  private val recordSize = 40
  private val record = ByteBuffer.allocate(recordSize)
  private val prefix = new Array[Byte](8192 * recordSize)
  private var spill = Option.empty[(Path, RandomAccessFile)]

  private def file: RandomAccessFile = spill match
    case Some((_, f)) => f
    case None =>
      val path = dir.fold(Files.createTempFile("xl-merge-", ".idx"))(d =>
        Files.createTempFile(d, "xl-merge-", ".idx")
      )
      val f =
        try new RandomAccessFile(path.toFile, "rw")
        catch
          case e: Throwable =>
            Files.deleteIfExists(path)
            throw e
      spill = Some(path -> f)
      f

  def close(): Unit = spill.foreach { (p, f) =>
    try f.close()
    finally Files.deleteIfExists(p)
  }

  private def bucket(sheet: Int, row: Int, col: Int, level: Int): Int =
    import scala.util.hashing.MurmurHash3.mix
    mix(mix(mix(sheet, level), row >>> (level >>> 5)), col >>> (level & 31)) & (heads.length - 1)

  private def load(at: Long): Unit =
    if at < prefix.length then System.arraycopy(prefix, at.toInt, record.array(), 0, recordSize)
    else
      val f = file
      f.seek(at - prefix.length)
      f.readFully(record.array())

  private def link(at: Long, next: Long): Unit =
    if at < prefix.length then ByteBuffer.wrap(prefix).putLong(at.toInt, next)
    else
      val f = file
      f.seek(at - prefix.length)
      f.writeLong(next)

  def add(source: Int, range: CellRange, sheet: Int, ref: ARef, cached: Boolean): Unit =
    val left = range.colStart.index0
    val right = range.colEnd.index0
    val top = range.rowStart.index0
    val bottom = range.rowEnd.index0
    val rowShift = 32 - Integer.numberOfLeadingZeros(top ^ bottom)
    val colShift = 32 - Integer.numberOfLeadingZeros(left ^ right)
    val level = (rowShift << 5) | colShift
    levels += level
    val slot = bucket(source, top, left, level)
    record.clear()
    record.putLong(heads(slot)).putInt(source)
    record.putInt(top).putInt(bottom).putInt(left).putInt(right)
    // Complement the nonnegative sheet index for a cached reader (a terminal link).
    record.putInt(if cached then ~sheet else sheet).putInt(ref.row.index0).putInt(ref.col.index0)
    if size < prefix.length then System.arraycopy(record.array(), 0, prefix, size.toInt, recordSize)
    else
      val f = file
      f.seek(size - prefix.length)
      f.write(record.array())
    heads(slot) = size
    size += recordSize

  def cachedReader(sheet: Int, cleared: ARef): Option[(Int, ARef)] =
    var pending = -1L
    var found = Option.empty[(Int, ARef)]
    def visit(source: Int, row: Int, col: Int): Unit =
      val remaining = levels.iterator
      while remaining.hasNext && found.isEmpty do
        val slot = bucket(source, row, col, remaining.next())
        var at = heads(slot)
        var previous = -1L
        while at >= 0 && found.isEmpty do
          load(at)
          val next = record.getLong(0)
          if record.getInt(8) == source && record.getInt(12) <= row && row <= record.getInt(16)
            && record.getInt(20) <= col && col <= record.getInt(24)
          then
            val target = record.getInt(28)
            if target < 0 then
              found = Some((~target, ARef.from0(record.getInt(36), record.getInt(32))))
            else
              if previous < 0 then heads(slot) = next else link(previous, next)
              link(at, pending)
              pending = at
          else previous = at
          at = next

    visit(sheet, cleared.row.index0, cleared.col.index0)
    while pending >= 0 && found.isEmpty do
      load(pending)
      pending = record.getLong(0)
      visit(record.getInt(28), record.getInt(32), record.getInt(36))
    found
