package com.tjclp.xl.io.streaming

import java.io.{BufferedInputStream, InputStream, OutputStream}
import java.nio.{ByteBuffer, ByteOrder}
import scala.annotation.tailrec
import com.tjclp.xl.error.{XLError, XLException}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.Biff12

/**
 * An effect-boundary cursor for package-preserving edits. Each callback consumes its record exactly
 * once. Copying a frame preserves the *original header encoding* and drains large unmodeled
 * payloads through the guarded stream in fixed-size chunks.
 */
private[io] final class XlsbRawRecords(path: String, source: InputStream, config: ReaderConfig):
  private val in = new BufferedInputStream(source)
  private val scratch = new Array[Byte](8192)
  private val header = new Array[Byte](6)
  private var headerSize = 0
  private var offset = 0L
  private var remaining = 0
  private var blocks = List.empty[Biff12.Extension]

  private def bad(why: String): Nothing = throw XLException(
    XLError.ParseError(s"$path byte $offset", why)
  )
  private def octet(): Int =
    val b = in.read()
    if b >= 0 then
      offset += 1
      header(headerSize) = b.toByte
      headerSize += 1
    b

  @tailrec private def variable(b: Int, left: Int, shift: Int = 0, acc: Int = 0): Int =
    if b < 0 then bad("truncated record header")
    val n = acc | ((b & 127) << shift)
    if b < 128 then n
    else if left == 1 then bad("overlong record header")
    else variable(octet(), left - 1, shift + 7, n)

  final class Frame(
    val kind: Int,
    val size: Int,
    val start: Long,
    val semantic: Boolean,
    val enclosing: List[Biff12.Extension],
    val opening: Option[Biff12.Extension]
  ):
    def position: Long = offset
    def left: Int = remaining

    /**
     * Resolve the implicit column of a compact record. For a regular record this consumes four
     * payload bytes, leaving the XF/flags word at the beginning in either dialect.
     */
    def column(previous: Int): Int =
      val col =
        if Biff12.shortCell(kind) then previous + 1
        else ByteBuffer.wrap(prefix(4)).order(ByteOrder.LITTLE_ENDIAN).getInt()
      if col <= previous || col < 0 || col > com.tjclp.xl.addressing.Column.MaxIndex0 then
        bad(s"invalid or out-of-order cell column $col")
      col
    def writeHeader(out: OutputStream): Unit = out.write(header, 0, headerSize)
    def prefix(n: Int): Array[Byte] =
      if n < 0 || n > remaining then bad("truncated field")
      val b = in.readNBytes(n)
      if b.length != n then bad("truncated payload")
      offset += n; remaining -= n; b
    def data(): Array[Byte] = prefix(remaining)
    def record(): Biff12.Record =
      val b = data()
      new Biff12.Record(
        kind,
        path,
        0,
        ByteBuffer.wrap(b).order(ByteOrder.LITTLE_ENDIAN),
        0,
        b.length,
        start
      )
    def rest(out: OutputStream): Unit =
      while remaining > 0 do
        val n = in.read(scratch, 0, remaining.min(scratch.length))
        if n <= 0 then bad("truncated payload")
        out.write(scratch, 0, n); offset += n; remaining -= n
    def copy(out: OutputStream): Unit = { writeHeader(out); rest(out) }
    def skip(): Unit = rest(OutputStream.nullOutputStream())

  def foreach(f: Frame => Unit): Unit =
    var done = false
    while !done do
      val start = offset
      headerSize = 0
      val b = octet()
      if b < 0 then done = true
      else
        val k = variable(b, 2)
        val size = variable(octet(), 4)
        if config.maxUncompressedSize > 0 && offset + size > config.maxUncompressedSize then
          throw XLException(
            XLError.SecurityError(
              s"$path exceeds uncompressed size limit ${config.maxUncompressedSize}"
            )
          )
        remaining = size
        val enclosing = blocks
        val opening = Option.when(k == 35 || k == 37) {
          // Peek only valid-sized producer selectors, bounded by the 16-bit AC count.
          // Resetting the buffered stream leaves the original frame available to the copier.
          if (k == 35 && size == 4) || (k == 37 && size >= 2 && size <= 2 + 4 * 65535) then
            in.mark(size)
            val payload = in.readNBytes(size)
            if payload.length != size then bad("truncated extension selector")
            in.reset()
            val record = new Biff12.Record(
              k,
              path,
              0,
              ByteBuffer.wrap(payload).order(ByteOrder.LITTLE_ENDIAN),
              0,
              size,
              start
            )
            Biff12.readExtension(record).fold(e => throw XLException(e), identity)
          else Biff12.Extension(k, 0, Vector.empty)
        }
        val semantic = k match
          case 35 | 37 => blocks = opening.toList ++ blocks; false
          case 36 | 38 =>
            blocks match
              case x :: xs if x.kind + 1 == k => blocks = xs
              case _ => bad("unexpected extension end")
            false
          case _ => blocks.isEmpty
        f(new Frame(k, size, start, semantic, enclosing, opening))
        if remaining != 0 then bad("record not fully consumed")
    if blocks.nonEmpty then bad("unterminated extension block")
