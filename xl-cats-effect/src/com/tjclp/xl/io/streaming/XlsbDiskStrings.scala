package com.tjclp.xl.io.streaming

import java.io.{OutputStream, RandomAccessFile}
import java.util.Arrays

import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.xlsb.Biff12Out

/**
 * An on-disk hash table for the BIFF12 SST. One fixed bucket-head array plus one string in memory.
 * Entries are appended in first-occurrence order, which also defines the XF-independent string IDs.
 * Hash collisions compare the complete RichStr payload, including all font runs.
 */
private[streaming] final class XlsbDiskStrings(file: RandomAccessFile):
  private val buckets = Array.fill[Long](65536)(-1L)
  private var end = 0L
  private var count = 0
  private var unique = 0
  private var recent: Option[(Array[Byte], Int)] = None

  def nonEmpty: Boolean = unique > 0

  def intern(payload: Array[Byte]): XLResult[Int] =
    if count == Int.MaxValue then
      Left(XLError.InvalidWorkbook("too many XLSB shared-string references"))
    else
      count += 1
      recent match
        case Some((previous, id)) if Arrays.equals(payload, previous) => Right(id)
        case _ =>
          val id = lookup(payload)
          recent = Some(payload -> id)
          Right(id)

  private def lookup(payload: Array[Byte]): Int =
    val hash = Arrays.hashCode(payload)
    val bucket = (hash ^ (hash >>> 16)) & (buckets.length - 1)
    var at = buckets(bucket)
    var found = -1
    while at >= 0 && found < 0 do
      file.seek(at)
      at = file.readLong()
      val otherHash = file.readInt()
      val id = file.readInt()
      val length = file.readInt()
      if otherHash == hash && length == payload.length then
        val other = new Array[Byte](length)
        file.readFully(other)
        if Arrays.equals(payload, other) then found = id
    if found >= 0 then found
    else
      val id = unique
      file.seek(end)
      file.writeLong(buckets(bucket))
      file.writeInt(hash)
      file.writeInt(id)
      file.writeInt(payload.length)
      file.write(payload)
      buckets(bucket) = end
      end = file.getFilePointer
      unique += 1
      id

  def emit(out: OutputStream): Unit =
    file.seek(0L)
    out.write(
      Biff12Out.encode(_.record(159, Biff12Out.encode(p => { p.int(count); p.int(unique) })))
    )
    var i = 0
    while i < unique do
      file.seek(file.getFilePointer + 16)
      val bytes = new Array[Byte](file.readInt())
      file.readFully(bytes)
      out.write(Biff12Out.encode(_.record(19, bytes)))
      i += 1
    out.write(Biff12Out.encode(_.record(160)))
