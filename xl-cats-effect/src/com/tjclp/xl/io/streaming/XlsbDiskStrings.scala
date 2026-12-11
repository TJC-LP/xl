package com.tjclp.xl.io.streaming

import java.io.{BufferedInputStream, DataInputStream, OutputStream, RandomAccessFile}
import java.nio.ByteBuffer
import java.nio.channels.Channels
import java.util.Arrays

import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.xlsb.Biff12Out

/**
 * Single-writer, append-only BIFF12 SST. Entries are appended in first-occurrence order, which also
 * defines the XF-independent string IDs. All caches have fixed bounds. Neither a hash nor a bucket
 * fingerprint is sufficient for equality: always compare the entire RichStr including runs.
 */
private[streaming] final class XlsbDiskStrings(file: RandomAccessFile):
  private val buckets = Array.fill[Long](65536)(-1L)
  private val fingerprints = new Array[Int](buckets.length)
  private val smallSlots = 1024
  // Keep a single extra slot for long runs of the same large string.
  private val recent = Array.fill[Option[(Array[Byte], Int)]](smallSlots + 1)(None)
  private val header = ByteBuffer.allocate(20) // previous offset, hash, id, length
  private val pending = ByteBuffer.allocate(64 * 1024)
  private var flushed = 0L
  private var count = 0
  private var unique = 0

  def nonEmpty: Boolean = unique > 0

  def intern(payload: Array[Byte]): XLResult[Int] =
    if count == Int.MaxValue then
      Left(XLError.InvalidWorkbook("too many XLSB shared-string references"))
    else
      count += 1
      val hash = Arrays.hashCode(payload)
      val mixed = hash * 0x9e3779b9
      val bucket = mixed >>> 16
      val slot = if payload.length <= 256 then bucket & (smallSlots - 1) else smallSlots
      recent(slot) match
        case Some((previous, id)) if Arrays.equals(payload, previous) => Right(id)
        case _ =>
          // One bit per hash prefix within this bucket. A clear bit avoids a random disk read
          // for most unique strings, even when the bucket already has a chain.
          val bit = 1 << ((mixed >>> 11) & 31)
          val found =
            if (fingerprints(bucket) & bit) == 0 then -1
            else lookup(payload, hash, buckets(bucket))
          val id =
            if found >= 0 then found
            else
              fingerprints(bucket) |= bit
              append(payload, hash, bucket)
          if payload.length <= 128 * 1024 then recent(slot) = Some(payload -> id)
          Right(id)

  private def lookup(payload: Array[Byte], hash: Int, first: Long): Int =
    var at = first
    var found = -1
    while at >= 0 && found < 0 do
      // An entry never straddles the file and the pending buffer.
      val buffered = at >= flushed
      val offset = if buffered then (at - flushed).toInt else 0
      val data =
        if buffered then pending
        else
          file.seek(at)
          file.readFully(header.array())
          header
      if data.getInt(offset + 8) == hash && data.getInt(offset + 16) == payload.length then
        val matches =
          if buffered then
            val start = offset + header.capacity()
            Arrays.equals(
              pending.array(),
              start,
              start + payload.length,
              payload,
              0,
              payload.length
            )
          else
            val other = new Array[Byte](payload.length)
            file.readFully(other)
            Arrays.equals(payload, other)
        if matches then found = data.getInt(offset + 12)
      at = data.getLong(offset)
    found

  private def flush(): Unit =
    val n = pending.position()
    if n > 0 then
      file.seek(flushed)
      file.write(pending.array(), 0, n)
      flushed += n
      pending.clear()
      ()

  private def append(payload: Array[Byte], hash: Int, bucket: Int): Int =
    val id = unique
    val size = header.capacity() + payload.length
    if size > pending.remaining() then flush()
    val start = flushed + pending.position()
    pending.putLong(buckets(bucket)).putInt(hash).putInt(id).putInt(payload.length)
    if size <= pending.capacity() then pending.put(payload)
    else
      flush()
      file.write(payload)
      flushed += payload.length
    buckets(bucket) = start
    unique += 1
    id

  def emit(out: OutputStream): Unit =
    flush()
    file.seek(0L)
    // The caller owns the file and its channel. Replay sequentially without per-entry seeks.
    val in = new DataInputStream(new BufferedInputStream(Channels.newInputStream(file.getChannel)))
    out.write(
      Biff12Out.encode(_.record(159, Biff12Out.encode(p => { p.int(count); p.int(unique) })))
    )
    var i = 0
    while i < unique do
      in.readFully(header.array())
      val bytes = new Array[Byte](header.getInt(16))
      in.readFully(bytes)
      out.write(Biff12Out.encode(_.record(19, bytes)))
      i += 1
    out.write(Biff12Out.encode(_.record(160)))
