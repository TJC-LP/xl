package com.tjclp.xl.io.streaming

import java.io.{BufferedOutputStream, ByteArrayOutputStream, DataOutputStream, IOException}
import java.nio.ByteBuffer
import java.nio.channels.Channels
import java.nio.file.Path

import scala.collection.mutable
import scala.util.Using

import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.ooxml.{PhoneticXml, SharedStrings, SSTEntry, XmlSecurity, XmlUtil}
import com.tjclp.xl.ooxml.style.WorkbookStyles
import com.tjclp.xl.richtext.{
  PhoneticAlignment,
  PhoneticRun,
  PhoneticStyle,
  PhoneticText,
  PhoneticType,
  RichText,
  TextRun
}

/**
 * A positional lookup. An absent or out-of-range index denotes a blank, just as with SharedStrings.
 */
private[xl] trait StringLookup:
  def apply(i: Int): CellValue

private[xl] object StringLookup:
  def loaded(table: Option[SharedStrings]): StringLookup = i =>
    table.flatMap(t => t(i).map(t.toCellValue)).getOrElse(CellValue.Empty)

/**
 * Built once in SST document order, then read by worksheet parsers. Retain a small table in RAM,
 * migrating to a pair of seekable files when either budget is reached. Offsets live on disk too.
 * Never deduplicate: a workbook may use separate positions for identical text.
 *
 * Only unresolved SAX entries are serialized. Ruby font references bind once to the workbook's
 * styles at lookup, exactly as on the materialized table path.
 */
@SuppressWarnings(Array("org.wartremover.warts.Var"))
private[io] final class XlsxSharedStringIndex(dir: Option[Path])
    extends StringLookup,
      AutoCloseable:
  import XlsxSharedStringIndex.*
  private val small = mutable.ArrayBuffer.empty[SSTEntry]
  private var remaining = 256L * 1024
  private var disk = Option.empty[Disk]
  private var fonts = Option.empty[WorkbookStyles]
  private var ruby = false
  private var size = 0

  def hasPhonetics: Boolean = ruby

  def append(entry: SSTEntry): Unit =
    if size == Int.MaxValue then throw new IOException("too many shared-string entries")
    entry match
      case Right(t) if t.phonetics.isDefined => ruby = true
      case _ => ()
    disk match
      case Some(d) => d.append(entry)
      case None =>
        remaining -= weight(entry)
        if size < 4096 && remaining >= 0 then small += entry
        else
          val d = new Disk(dir)
          disk = Some(d)
          small.foreach(d.append)
          small.clear()
          d.append(entry)
    size += 1

  def finish(styles: Option[WorkbookStyles]): Unit =
    fonts = styles
    disk.foreach(_.finish())

  def apply(i: Int): CellValue =
    if i < 0 || i >= size then CellValue.Empty
    else
      val entry = disk match
        case Some(d) => d.read(i)
        case None => small(i)
      entry match
        case Left(s) => CellValue.Text(s)
        case Right(rt) => CellValue.RichText(fonts.fold(rt)(PhoneticXml.resolve(rt, _)))

  def close(): Unit = disk.foreach(_.close())

private object XlsxSharedStringIndex:
  private def weight(entry: SSTEntry): Long = entry match
    case Left(s) => s.length.toLong
    case Right(rt) =>
      val ruby = rt.phonetics.fold(0L)(p => p.reading.length + p.runs.size * 32L)
      rt.runs.foldLeft(ruby)((n, r) => n + 128L + r.text.length + r.rawRPrXml.fold(0)(_.length))

  // A spill owns its open file and path together. No finalizer relies on JVM exit or GC.
  private final class Spill(dir: Option[Path], suffix: String) extends AutoCloseable:
    private val scratch = ScratchFile.create(dir, "xl-sst-", suffix)
    private val file = scratch.file
    val out = new DataOutputStream(
      new BufferedOutputStream(Channels.newOutputStream(file.getChannel), 65536)
    )
    val window = new SpillWindow(file)
    def close(): Unit = scratch.close()

  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private final class Disk(dir: Option[Path]) extends AutoCloseable:
    private val offsets = new Spill(dir, ".idx")
    private val payload =
      try new Spill(dir, ".bin")
      catch
        case e: Throwable =>
          offsets.close()
          throw e
    private val bytes = new ByteArrayOutputStream
    private val out = new DataOutputStream(bytes)
    private val cache = Array.fill[Option[(Int, SSTEntry)]](256)(None)
    private var offset = 0L

    def append(e: SSTEntry): Unit =
      offsets.out.writeLong(offset)
      bytes.reset()
      encode(e, out)
      bytes.writeTo(payload.out)
      offset += bytes.size()

    def finish(): Unit =
      offsets.out.writeLong(offset)
      offsets.out.flush()
      payload.out.flush()

    def read(i: Int): SSTEntry = synchronized {
      val slot = i & (cache.length - 1)
      cache(slot) match
        case Some((key, e)) if key == i => e
        case _ =>
          val start = offsets.window.long(i * 8L)
          val end = offsets.window.long(i * 8L + 8L)
          if start < 0L || end <= start || end > offset || end - start > Int.MaxValue then
            throw new IOException(s"invalid shared-string spill offset at $i")
          val n = (end - start).toInt
          val e = decode(ByteBuffer.wrap(payload.window.copy(start, n)))
          if n <= 4096 && weight(e) <= 2048 then cache(slot) = Some(i -> e)
          e
    }

    def close(): Unit = synchronized {
      Using.resources(offsets, payload)((_, _) => ())
    }

  // Private scratch format, written only by the SAX reader. Length-prefixed UTF-16 code units
  // preserve even isolated surrogates produced by _xHHHH_ escapes, without writeUTF's 64 KiB cap.
  private def encode(e: SSTEntry, out: DataOutputStream): Unit =
    def text(s: String): Unit =
      out.writeInt(s.length)
      out.writeChars(s)
    e match
      case Left(s) =>
        out.writeInt(-1)
        text(s)
      case Right(rt) =>
        out.writeInt(rt.runs.size)
        rt.runs.foreach { run =>
          text(run.text)
          out.writeBoolean(run.rawRPrXml.isDefined)
          run.rawRPrXml.foreach(text)
        }
        // OOXML ruby has one optional common style and no per-run font overrides.
        rt.phonetics.foreach { p =>
          text(p.reading)
          out.writeInt(p.runs.size)
          p.runs.foreach { run =>
            out.writeInt(run.readingStart)
            out.writeInt(run.baseStart)
            out.writeInt(run.baseLength)
          }
          p.style.foreach { s =>
            out.writeInt(s.fontId)
            out.writeInt(s.kind.ordinal)
            out.writeInt(s.alignment.ordinal)
          }
        }

  private def decode(in: ByteBuffer): SSTEntry =
    def text(): String =
      val length = in.getInt()
      val result = in.asCharBuffer().limit(length).toString
      in.position(in.position() + length * 2)
      result
    val count = in.getInt()
    if count == -1 then Left(text())
    else
      val runs = Vector.fill(count) {
        val t = text()
        if in.get() == 0 then TextRun(t)
        else
          val raw = text()
          val font = XmlSecurity
            .parseSafe(raw, "SST run properties")
            .toOption
            .map(XmlUtil.parseRunProperties)
          TextRun(t, font, Some(raw))
      }
      val rt = RichText(runs)
      if !in.hasRemaining then Right(rt)
      else
        val reading = text()
        val segments = Vector.fill(in.getInt())(PhoneticRun(in.getInt(), in.getInt(), in.getInt()))
        val style = Option.when(in.hasRemaining)(
          PhoneticStyle(
            in.getInt(),
            PhoneticType.fromOrdinal(in.getInt()),
            PhoneticAlignment.fromOrdinal(in.getInt())
          )
        )
        Right(rt.withPhonetics(PhoneticText(reading, segments, style)))
