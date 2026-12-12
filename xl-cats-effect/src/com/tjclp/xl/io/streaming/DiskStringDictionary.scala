package com.tjclp.xl.io.streaming

import java.io.{BufferedInputStream, DataInputStream, RandomAccessFile}
import java.nio.ByteBuffer
import java.nio.channels.Channels
import java.security.{MessageDigest, SecureRandom}
import java.util.{Arrays, LinkedHashMap}

import com.tjclp.xl.error.{XLError, XLException}

/**
 * Small dictionaries stay in a bounded insertion-order map. Once either budget is exhausted,
 * migrate in order to preserve previously issued IDs and switch permanently to disk lookups. The
 * caller supplies a reversible key encoding and owns the file's lifetime.
 */
@SuppressWarnings(Array("org.wartremover.warts.Var"))
private[io] abstract class SpillableStrings[K](maxBytes: Int):
  protected def open(): RandomAccessFile
  protected def length(k: K): Long
  protected def encode(k: K): Array[Byte]
  protected def decode(bytes: Array[Byte]): K

  private val memory = new LinkedHashMap[K, Integer]
  private var retained = 0L
  private var disk = Option.empty[DiskStringDictionary]

  final def uniqueCount: Int = disk.fold(memory.size())(_.uniqueCount)

  final def intern(key: K): Int =
    disk match
      case Some(table) => table.intern(encode(key))
      case None =>
        val next = memory.size()
        Option(memory.putIfAbsent(key, Integer.valueOf(next))) match
          case Some(existing) => existing.intValue()
          case None =>
            retained += length(key)
            if memory.size() > 4096 || retained > maxBytes then
              val table = new DiskStringDictionary(open())
              memory.keySet().forEach(k => { table.intern(encode(k)); () })
              memory.clear()
              disk = Some(table)
            next

  final def foreach(f: K => Unit): Unit =
    disk match
      case Some(table) => table.foreach(bytes => f(decode(bytes)))
      case None => memory.keySet().forEach(k => f(k))

/**
 * Single-writer, append-only dictionary for the streamed XLSX and XLSB shared-string tables. A key
 * is an entire encoded string (including runs for BIFF12), in an array owned by the dictionary. IDs
 * follow first occurrence. All caches have fixed bounds. A hash or bucket fingerprint alone never
 * establishes equality. Callers check the format's count limit.
 */
@SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
private[io] final class DiskStringDictionary(file: RandomAccessFile):
  private val buckets = Array.fill[Long](1 << 18)(-1L)
  // Randomize the spill chains so families of colliding string hashes do not force quadratic
  // disk scans. Only the scratch file layout depends on the salt, never IDs or output bytes.
  private val salt = new Array[Byte](16)
  new SecureRandom().nextBytes(salt)
  private val sha = MessageDigest.getInstance("SHA-256")
  private val digest = ByteBuffer.allocate(32)
  private val bloom = new Array[Long](1 << 17) // 1 MiB
  private val smallSlots = 1024
  // Keep a single extra slot for long runs of the same large string.
  private val recent = Array.fill[Option[(Array[Byte], Int)]](smallSlots + 1)(None)
  private val header = ByteBuffer.allocate(20) // previous offset, hash, id, length
  private val pending = ByteBuffer.allocate(64 * 1024)
  private var flushed = 0L
  private var unique = 0

  def uniqueCount: Int = unique

  def intern(payload: Array[Byte]): Int =
    // The cheap, unkeyed hash selects only a direct-mapped cache slot.
    val slot =
      if payload.length <= 256 then
        ((Arrays.hashCode(payload) * 0x9e3779b9) >>> 16) & (smallSlots - 1)
      else smallSlots
    recent(slot) match
      case Some((previous, id)) if Arrays.equals(payload, previous) => id
      case _ =>
        sha.update(salt)
        sha.update(payload)
        sha.digest(digest.array(), 0, digest.capacity())
        val bucket = digest.getInt(0) >>> 14
        val hash = digest.getInt(4)
        val found = if mightExist() then lookup(payload, hash, buckets(bucket)) else -1
        val id = if found >= 0 then found else append(payload, hash, bucket)
        if payload.length <= 128 * 1024 then recent(slot) = Some(payload -> id)
        id

  // Test and set five independent bits. Any clear bit proves the key was absent, avoiding
  // a random disk lookup even for a nonempty bucket. A hit still requires exact byte equality.
  private def mightExist(): Boolean =
    var present = true
    var i = 8
    while i < 28 do
      val bits = digest.getInt(i)
      val word = bits >>> 15
      val mask = 1L << (bits & 63)
      if (bloom(word) & mask) == 0 then
        present = false
        bloom(word) |= mask
      i += 4
    present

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
    if unique == Int.MaxValue then
      throw XLException(XLError.InvalidWorkbook("too many distinct shared strings"))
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

  /** Replay the dictionary in ID order. Repeatable for STORED ZIP entries needing a CRC pass. */
  def foreach(f: Array[Byte] => Unit): Unit =
    flush()
    file.seek(0L)
    // The caller owns the file and its channel. Replay sequentially without per-entry seeks.
    val in = new DataInputStream(new BufferedInputStream(Channels.newInputStream(file.getChannel)))
    var i = 0
    while i < unique do
      in.readFully(header.array())
      val bytes = new Array[Byte](header.getInt(16))
      in.readFully(bytes)
      f(bytes)
      i += 1
