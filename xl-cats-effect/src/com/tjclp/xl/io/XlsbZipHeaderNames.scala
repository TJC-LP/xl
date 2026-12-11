package com.tjclp.xl.io

import java.io.IOException
import java.nio.{ByteBuffer, ByteOrder}
import java.nio.channels.FileChannel
import java.nio.charset.StandardCharsets
import java.nio.file.{Path, StandardOpenOption}
import java.time.ZoneOffset
import java.util.zip.{ZipEntry, ZipFile}
import scala.collection.mutable
import scala.jdk.CollectionConverters.*
import scala.util.Using
import scala.util.boundary
import scala.util.boundary.break

/**
 * Source reads use the ZIP central directory. ZipFS normally copies an untouched local header
 * verbatim. On the staged copy, reconcile the name fields so sequential and indexed readers see the
 * same entry after an edit. Compressed data, CRCs, timestamps and extra fields are untouched for
 * equal-length corrections. Let ZipFS lay out headers whose size must change.
 */
private[io] object XlsbZipHeaderNames:
  private val local = 0x04034b50
  private val central = 0x02014b50
  private val end = 0x06054b50
  private val zip64End = 0x06064b50
  private val locator = 0x07064b50
  private val uintMax = 0xffffffffL
  private final case class Patch(at: Long, name: Array[Byte], sameLength: Boolean)

  private final case class SourceTime(dos: Int, modified: Long, access: Long, created: Long)
  final class Source private[XlsbZipHeaderNames] (
    val regenerate: Vector[String],
    times: Map[String, SourceTime]
  ):
    /**
     * ZipFS adds a UTC timestamp to the directory even for untouched DOS-only entries. Reconcile
     * the generated directory with the original wall clock without touching compressed data.
     */
    def restoreTimes(path: Path, changed: Set[String]): Unit =
      Using.resource(new ZipFile(path.toFile)) { zip =>
        Using.resource(FileChannel.open(path, StandardOpenOption.READ, StandardOpenOption.WRITE)) {
          ch =>
            val patches = Vector.newBuilder[(Long, Array[Byte])]
            val scanned = inspect(
              ch,
              zip.size,
              zip.entries().asScala,
              (e, at, dos) =>
                times.get(e.getName).filterNot(_ => changed(e.getName)).foreach { t =>
                  def le(n: Int) = ByteBuffer.allocate(n).order(ByteOrder.LITTLE_ENDIAN)
                  if dos != t.dos then patches += (at + 12) -> le(4).putInt(t.dos).array()
                  val extras = Option(e.getExtra).getOrElse(Array.emptyByteArray)
                  val fields = ByteBuffer.wrap(extras).order(ByteOrder.LITTLE_ENDIAN)
                  val start = at + 46 + e.getName.getBytes(StandardCharsets.UTF_8).length
                  foreachExtra(fields) { (kind, offset, size) =>
                    if kind == 0x5455 && size >= 5 && (fields.get(offset) & 1) != 0 then
                      val seconds = (t.modified / 1000).toInt
                      if fields.getInt(offset + 1) != seconds then
                        patches += (start + offset + 1) -> le(4).putInt(seconds).array()
                    else if kind == 10 && size == 32 && fields.getShort(offset + 4) == 1 && fields
                        .getShort(offset + 6) == 24
                    then
                      val b = le(24)
                      Vector(t.modified, t.access, t.created)
                        .foreach(ms => b.putLong((ms + 11644473600000L) * 10000L))
                      patches += (start + offset + 8) -> b.array()
                  }
                }
            )
            if scanned.isEmpty then
              throw new IOException("Unable to locate staged XLSB ZIP timestamps")
            patches.result().foreach((at, data) => write(ch, at, data))
        }
      }

  private def foreachExtra(fields: ByteBuffer)(visit: (Int, Int, Int) => Unit): Unit =
    var i = 0
    while i <= fields.limit() - 4 do
      val size = fields.getShort(i + 2) & 0xffff
      if size <= fields.limit() - i - 4 then visit(fields.getShort(i) & 0xffff, i + 4, size)
      i += size + 4

  private def write(ch: FileChannel, at: Long, bytes: Array[Byte]): Unit =
    val data = ByteBuffer.wrap(bytes)
    while data.hasRemaining do
      if ch.write(data, at + data.position()) <= 0 then
        throw new IOException("Unable to update the staged ZIP header")

  /** Called only on the verified scratch archive used by the source-edit transaction. */
  def reconcile(path: Path): Source =
    Using.resource(new ZipFile(path.toFile)) { zip =>
      Using.resource(FileChannel.open(path, StandardOpenOption.READ, StandardOpenOption.WRITE)) {
        ch =>
          val times = Map.newBuilder[String, SourceTime]
          val entries = inspect(
            ch,
            zip.size,
            zip.entries().asScala,
            (e, _, dos) => {
              var absolute = false
              foreachExtra(
                ByteBuffer
                  .wrap(Option(e.getExtra).getOrElse(Array.emptyByteArray))
                  .order(ByteOrder.LITTLE_ENDIAN)
              ) { (kind, _, size) =>
                if (kind == 0x5455 && size >= 5) || (kind == 10 && size >= 32) then absolute = true
              }
              val modified =
                if absolute then e.getLastModifiedTime.toMillis
                else
                  // Some Excel-compatible producers leave the DOS month/day fields zero.
                  // Keep those source bits and use the epoch for the synthesized UTC field.
                  scala.util
                    .Try(e.getTimeLocal.toInstant(ZoneOffset.UTC).toEpochMilli)
                    .getOrElse(0L)
              times += e.getName -> SourceTime(
                dos,
                modified,
                Option(e.getLastAccessTime).fold(modified)(_.toMillis),
                Option(e.getCreationTime).fold(modified)(_.toMillis)
              )
              ()
            }
          )
          val regenerate = entries match
            case None =>
              // The JDK has already accepted this directory. On an unfamiliar layout its own
              // ZIP writer can regenerate the local headers from the central entries.
              zip.entries().asScala.map(_.getName).toVector
            case Some(patches) =>
              patches.flatMap { p =>
                if p.sameLength then
                  write(ch, p.at, p.name)
                  None
                else Some(new String(p.name, StandardCharsets.UTF_8))
              }
          new Source(regenerate, times.result())
      }
    }

  private def inspect(
    ch: FileChannel,
    expected: Int,
    entries: Iterator[? <: ZipEntry],
    visit: (ZipEntry, Long, Int) => Unit
  ): Option[Vector[Patch]] = boundary:
    val length = ch.size()
    def unknown(): Nothing = break(None)
    def bytes(offset: Long, n: Int): ByteBuffer =
      if offset < 0 || offset > length - n then unknown()
      val b = ByteBuffer.allocate(n).order(ByteOrder.LITTLE_ENDIAN)
      while b.hasRemaining do if ch.read(b, offset + b.position()) <= 0 then unknown()
      b.flip()
    def u16(b: ByteBuffer, i: Int) = b.getShort(i) & 0xffff
    def u32(b: ByteBuffer, i: Int) = b.getInt(i) & uintMax
    def signature(offset: Long, id: Int) =
      offset >= 0 && offset <= length - 4 && bytes(offset, 4).getInt(0) == id

    val tail = bytes(length - (length.min(65557L)), length.min(65557L).toInt)
    var i = tail.limit() - 22
    while i >= 0 && (tail.getInt(i) != end || i + 22 + u16(tail, i + 20) != tail.limit()) do i -= 1
    if i < 0 || u16(tail, i + 4) != 0 || u16(tail, i + 6) != 0 then unknown()
    val endAt = length - tail.limit() + i
    val (endOfDirectory, size, offset, count) =
      if signature(endAt - 20, locator) then
        val loc = bytes(endAt - 20, 20)
        if loc.getInt(4) != 0 || loc.getInt(16) != 1 then unknown()
        val declared = loc.getLong(8)
        val at = if signature(declared, zip64End) then declared else endAt - 20 - 56
        val entry = bytes(at, 56)
        if entry.getInt(0) != zip64End || entry.getInt(16) != 0 || entry.getInt(20) != 0 then
          unknown()
        (at, entry.getLong(40), entry.getLong(48), entry.getLong(32))
      else (endAt, u32(tail, i + 12), u32(tail, i + 16), u16(tail, i + 10).toLong)
    if count != expected || size < 0 || size > endOfDirectory || offset < 0 then unknown()
    if count == 0 then break(Some(Vector.empty))
    val start = if signature(offset, central) then offset else endOfDirectory - size
    val prefix = start - offset
    if prefix < 0 || start > length - size then unknown()
    val limit = start + size
    val result = Vector.newBuilder[Patch]
    val ranges = mutable.ArrayBuffer.empty[(Long, Long)]
    var cursor = start; var scanned = 0
    while scanned < expected do
      if cursor > limit - 46 then unknown()
      val cen = bytes(cursor, 46)
      if cen.getInt(0) != central then unknown()
      val cn = u16(cen, 28); val extraSize = u16(cen, 30);
      val next = cursor + 46 + cn + extraSize + u16(cen, 32)
      if next > limit then unknown()
      val name = bytes(cursor + 46, cn).array()
      if !entries.hasNext then unknown()
      val expectedEntry = entries.next()
      if !java.util.Arrays.equals(
          name,
          expectedEntry.getName.getBytes(StandardCharsets.UTF_8)
        ) || expectedEntry.getMethod != u16(cen, 10)
      then unknown()
      val rawOffset = u32(cen, 42)
      val relative =
        if rawOffset != uintMax then rawOffset
        else
          val extra = bytes(cursor + 46 + cn, extraSize)
          var at = 0
          while at + 4 <= extraSize && u16(extra, at) != 1 do at += 4 + u16(extra, at + 2)
          if at + 4 > extraSize then unknown()
          val stop = at + 4 + u16(extra, at + 2)
          at += 4 + (if u32(cen, 24) == uintMax then 8 else 0) + (if u32(cen, 20) == uintMax then 8
                                                                  else 0)
          if stop > extraSize || at > stop - 8 then unknown()
          extra.getLong(at)
      if relative < 0 || relative > start - prefix - 30 then unknown()
      val address = prefix + relative
      val loc = bytes(address, 30)
      if loc.getInt(0) != local || loc.getShort(8) != cen.getShort(10) then unknown()
      val ln = u16(loc, 26)
      val dataAt = address + 30 + ln + u16(loc, 28)
      val compressed = expectedEntry.getCompressedSize
      if compressed < 0 || dataAt > start || compressed > start - dataAt then unknown()
      ranges += ((address, dataAt + compressed))
      if ln != cn || !java.util.Arrays.equals(name, bytes(address + 30, ln).array()) then
        result += Patch(address + 30, name, ln == cn)
      visit(expectedEntry, cursor, cen.getInt(12))
      scanned += 1; cursor = next
    val patches = result.result()
    if patches.exists(_.sameLength) then
      // A header inside another entry's compressed data cannot safely be patched in place.
      // Let ZipFS materialize those entries from its central directory.
      ranges.sortInPlaceBy(_._1)
      var previousEnd = 0L
      ranges.foreach { (from, until) =>
        if from < previousEnd then unknown()
        previousEnd = until
      }
    Some(patches)
