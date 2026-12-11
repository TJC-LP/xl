package com.tjclp.xl.io.streaming

import java.io.{BufferedInputStream, BufferedOutputStream, DataInputStream, DataOutputStream}
import java.nio.channels.Channels
import java.nio.file.Path

import scala.collection.mutable
import scala.util.Using

import com.tjclp.xl.cells.ArrayMode

/**
 * Shared XML / BIFF12 metadata directory. Types and future blocks can follow the cell directory, so
 * defer the join until the entire part is valid. Keep one page per column of the join and a bounded
 * prefix of the pending records. Only parser-generated ordinals grow the byte tables. Untrusted t,
 * v and cm references are probes and cannot extend a file.
 */
@SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
private[xl] final class DynamicCellIndex(dir: Option[Path])
    extends AutoCloseable,
      com.tjclp.xl.ooxml.CellMetadataLookup:
  private val types = new Codes
  private val variants = new Codes
  private val cells = new Codes
  private val pending = mutable.ArrayBuffer.empty[(Int, Int, Int)]
  private var records = Option.empty[Journal]
  private var published = false

  def markType(index1: Int): Unit = types.put(index1, 1)
  def markDynamic(index0: Int, mode: ArrayMode.Dynamic): Unit =
    variants.put(index0, if mode.collapsed then 2 else 1)

  // Records arrive in cell order. A block with multiple matching records uses the first.
  def addCellRecord(cm: Int, t: Int, v: Int): Unit =
    if cm > 0 && t > 0 && v >= 0 then
      if pending.size < 2048 then pending += ((cm, t, v))
      else
        val journal = records.getOrElse {
          val j = new Journal
          records = Some(j)
          j
        }
        journal.append(cm, t, v)

  def finish(): Unit =
    var previous = 0
    def resolve(cm: Int, t: Int, v: Int): Unit =
      if cm != previous && types.get(t) != 0 then
        val mode = variants.get(v)
        if mode != 0 then
          cells.put(cm, mode)
          previous = cm
    pending.foreach(resolve.tupled)
    pending.clear()
    records.foreach(_.replay(resolve))
    published = true

  def isEmpty: Boolean = !published || cells.last < 0

  def get(cm: Int): Option[ArrayMode.Dynamic] =
    if !published then None
    else
      cells.get(cm) match
        case 1 => Some(ArrayMode.Dynamic())
        case 2 => Some(ArrayMode.Dynamic(collapsed = true))
        case _ => None

  private[io] def entries: Iterator[(Int, ArrayMode.Dynamic)] =
    Iterator.range(1, cells.last + 1).flatMap(i => get(i).map(i -> _))

  def close(): Unit =
    try records.foreach(_.close())
    finally Using.resources(types, variants, cells)((_, _, _) => ())

  private def scratch() = ScratchFile.create(dir, "xl-cm-", ".bin")

  private final class Journal extends AutoCloseable:
    private val store = scratch()
    private val file = store.file
    def close(): Unit = store.close()
    private val out = new DataOutputStream(
      new BufferedOutputStream(Channels.newOutputStream(file.getChannel))
    )
    private var count = 0L
    def append(cm: Int, t: Int, v: Int): Unit =
      out.writeInt(cm)
      out.writeInt(t)
      out.writeInt(v)
      count += 1
    def replay(visit: (Int, Int, Int) => Unit): Unit =
      out.flush()
      file.seek(0L)
      val in = new DataInputStream(
        new BufferedInputStream(Channels.newInputStream(file.getChannel))
      )
      var i = 0L
      while i < count do
        visit(in.readInt(), in.readInt(), in.readInt())
        i += 1

  /** Sparse marks use a single fixed page. Sequential probes hit RAM; holes read as zero. */
  private final class Codes extends AutoCloseable:
    private lazy val page = new Array[Byte](16384)
    private var base = 0
    private var dirty = false
    private var backing = Option.empty[ScratchFile]
    var last = -1

    def put(i: Int, code: Byte): Unit =
      if i >= 0 then
        select(i)
        page(i - base) = code
        dirty = true
        last = last.max(i)

    def get(i: Int): Byte =
      if i < 0 || i > last then 0
      else
        select(i)
        page(i - base)

    private def select(i: Int): Unit =
      if i < base || i - base >= page.length then
        val data = backing.getOrElse {
          val store = scratch()
          backing = Some(store)
          store
        }.file
        if dirty then
          data.seek(base.toLong)
          data.write(page)
        base = i - i % page.length
        dirty = false
        if base.toLong >= data.length() then java.util.Arrays.fill(page, 0.toByte)
        else
          data.seek(base.toLong)
          data.readFully(page)

    def close(): Unit = backing.foreach(_.close())
