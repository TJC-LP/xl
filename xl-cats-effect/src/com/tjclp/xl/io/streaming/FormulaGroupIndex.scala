package com.tjclp.xl.io.streaming

import java.nio.ByteBuffer
import java.nio.file.Path

import scala.collection.mutable

/**
 * Parser-local registry for XLSX and XLSB formula groups. Both a group count and a payload budget
 * bound the resident map and expiry heap. Excess groups spill on demand. A sheet with many
 * short-lived groups needs no file so long as they fit while active.
 */
@SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
private[streaming] final class FormulaGroupIndex[A](
  dir: Option[Path],
  decode: Array[Byte] => A,
  maxGroups: Int = 1024,
  maxBytes: Int = 1024 * 1024
) extends AutoCloseable:
  private val active = mutable.Map.empty[Long, A]
  private val expirations = mutable.PriorityQueue.empty[(Long, Long, Int)](using
    Ordering.by[(Long, Long, Int), Long](_._1).reverse
  )
  private var remaining = maxBytes
  private var spill = Option.empty[Overflow]

  def nonEmpty: Boolean = active.nonEmpty || spill.exists(_.nonEmpty)

  def advance(here: Long): Unit =
    while expirations.headOption.exists(_._1 < here) do
      val (_, key, size) = expirations.dequeue()
      active.remove(key)
      remaining += size
    spill.foreach(_.advance(here))

  def get(index: Long): Option[A] = active.get(index).orElse(spill.flatMap(_.get(index)))

  def contains(index: Long): Boolean = active.contains(index) || spill.exists(_.contains(index))

  /** Callers check for duplicates first. XLSX ignores them while XLSB rejects them. */
  def insert(index: Long, end: Long, size: Int, group: A)(encode: => Array[Byte]): Unit =
    if active.size < maxGroups && size <= remaining then
      active(index) = group
      expirations.enqueue((end, index, size))
      remaining -= size
    else
      val store = spill.getOrElse {
        val created = new Overflow
        spill = Some(created)
        created
      }
      store.append(index, end, encode)

  def close(): Unit = spill.foreach(_.close())

  /**
   * Append-only hash chains. A master expires permanently when a position beyond its inclusive end
   * has been seen since insertion. In row order a single high-water mark answers this without
   * touching disk per cell or keeping an unbounded second expiry heap.
   *
   * Out-of-order XML can introduce a new, valid range below that mark. In that rare case save the
   * mark on all existing chains before resetting it. Each new link carries its predecessor's saved
   * mark. Looking up an older entry accumulates exactly the marks that apply to it.
   */
  private final class Overflow extends AutoCloseable:
    private val heads = Array.fill[Long](16384)(-1L)
    private val marks = Array.fill[Long](heads.length)(-1L)
    private val ends = Array.fill[Long](heads.length)(-1L)
    private var high = -1L
    private var furthest = -1L
    private var offset = 0L
    // index, previous offset, previous mark, inclusive end, payload length
    private val header = ByteBuffer.allocate(5 * 8)
    private val scratch = ScratchFile.create(dir, "xl-masters-", ".tmp")
    private val file = scratch.file

    // Appends only extend the immutable prefix. The window records the number of
    // bytes actually read, so a lookup past the old EOF always refills it.
    private val window = new SpillWindow(file)

    private def bucket(index: Long): Int = ((index ^ (index >>> 32)).toInt * 0x9e3779b9) >>> 18

    def nonEmpty: Boolean = high <= furthest

    def advance(here: Long): Unit = high = high.max(here)

    def append(index: Long, end: Long, bytes: Array[Byte]): Unit =
      if end < high then
        var i = 0
        while i < marks.length do
          marks(i) = marks(i).max(high)
          i += 1
        high = -1L
      val b = bucket(index)
      // Once a complete chain has expired, the next link starts afresh.
      val expired = ends(b) < high.max(marks(b))
      header.clear()
      header.putLong(index).putLong(if expired then -1L else heads(b)).putLong(marks(b))
      header.putLong(end).putLong(bytes.length.toLong)
      file.seek(offset)
      file.write(header.array())
      file.write(bytes)
      heads(b) = offset
      marks(b) = -1L
      ends(b) = if expired then end else ends(b).max(end)
      furthest = furthest.max(end)
      offset += header.capacity() + bytes.length.toLong

    private def locate(index: Long): Long =
      val b = bucket(index)
      var seen = high.max(marks(b))
      var at = heads(b)
      var found = -1L
      while at >= 0 && seen <= ends(b) do
        if window.long(at) == index then
          if seen <= window.long(at + 24) then found = at
          at = -1L
        else
          seen = seen.max(window.long(at + 16))
          at = window.long(at + 8)
      found

    def contains(index: Long): Boolean = locate(index) >= 0

    def get(index: Long): Option[A] =
      val at = locate(index)
      Option.when(at >= 0) {
        val length = window.long(at + 32).toInt
        decode(window.copy(at + header.capacity(), length))
      }

    def close(): Unit = scratch.close()
