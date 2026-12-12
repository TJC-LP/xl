package com.tjclp.xl.io.streaming

import java.io.InputStream
import java.nio.{ByteBuffer, ByteOrder}
import scala.annotation.tailrec
import scala.util.boundary
import scala.util.boundary.break

import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.Biff12

/**
 * Reads one BIFF12 framing header at a time. Skipped records are drained through the bounded stream
 * as well, so ignoring an extension or an out-of-range row still enforces inflation limits.
 */
private[streaming] final class XlsbRecordInput(
  path: String,
  in: InputStream,
  config: ReaderConfig,
  beginKind: Int = 129,
  repeatedBegin: Boolean = false,
  allowLeadingExtensions: Boolean = false
):
  import XlsbRecordInput.Header

  private val scratch = new Array[Byte](8192)
  private val view = ByteBuffer.wrap(scratch).order(ByteOrder.LITTLE_ENDIAN)
  private var offset = 0L
  def position: Long = offset
  private var extensionEnds = List.empty[Int]
  private var first = true

  def invalid(at: Long, msg: String): XLError = XLError.ParseError(s"$path byte $at", msg)

  private def header(): XLResult[Option[Header]] = boundary:
    def octet(): Int =
      val b = in.read()
      if b >= 0 then offset += 1
      b
    @tailrec
    def variable(b: Int, max: Int, shift: Int = 0, acc: Int = 0): Int =
      if b < 0 then break(Left(invalid(offset, "truncated record header")))
      val value = acc | ((b & 127) << shift)
      if b < 128 then value
      else if max == 1 then break(Left(invalid(offset - 1, "overlong record header")))
      else variable(octet(), max - 1, shift + 7, value)
    val at = offset
    val b = octet()
    if b < 0 then Right(None)
    else
      val kind = variable(b, 2)
      val size = variable(octet(), 4)
      if config.maxUncompressedSize > 0 && (offset > config.maxUncompressedSize || size.toLong > config.maxUncompressedSize - offset)
      then
        Left(
          XLError.SecurityError(
            s"$path exceeds uncompressed size limit ${config.maxUncompressedSize}"
          )
        )
      else Right(Some(Header(kind, size, at)))

  def discard(h: Header): XLResult[Unit] = boundary:
    var remaining = h.size
    while remaining > 0 do
      val n = in.read(scratch, 0, remaining.min(scratch.length))
      if n <= 0 then break(Left(invalid(offset, "truncated record payload")))
      remaining -= n
      offset += n
    Right(())

  /**
   * The row scanner uses a buffered stream. Look at the column without allocating the remainder of
   * a cell that lies outside the requested column window.
   */
  def peekColumn(h: Header): XLResult[Int] =
    if h.size < 8 then Left(invalid(h.offset, "truncated cell header"))
    else
      in.mark(4)
      val n = in.readNBytes(scratch, 0, 4)
      in.reset()
      if n != 4 then Left(invalid(h.offset, "truncated cell column"))
      else Right(view.getInt(0))

  def fitsScratch(h: Header): Boolean = h.size <= scratch.length

  /**
   * The row scanner decodes each record before the next read. Borrow the discard buffer for small
   * records, including row headers with column spans. The result is invalidated by the next input
   * operation. Large payloads retain the incremental allocation of readNBytes.
   */
  def readTransient(h: Header, max: Int = Int.MaxValue): XLResult[Biff12.Record] =
    if !fitsScratch(h) then if h.size > max then prefix(h, max) else read(h)
    else
      val n = in.readNBytes(scratch, 0, h.size)
      offset += n
      if n < h.size then Left(invalid(h.offset, "truncated record payload"))
      else Right(new Biff12.Record(h.kind, path, 0, view, 0, n.min(max), h.offset))

  def atEnd: Boolean = in.read() < 0

  /** Read only fixed leading fields of row headers; their column-span list can be skipped. */
  def prefix(h: Header, max: Int): XLResult[Biff12.Record] =
    val length = h.size.min(max)
    read(h.copy(size = length)).flatMap { r =>
      if h.size == length then Right(r)
      else discard(h.copy(size = h.size - length)).map(_ => r)
    }

  def read(h: Header): XLResult[Biff12.Record] =
    val bytes = in.readNBytes(h.size)
    offset += bytes.length
    Either.cond(
      bytes.length == h.size,
      new Biff12.Record(
        h.kind,
        path,
        0,
        ByteBuffer.wrap(bytes).order(ByteOrder.LITTLE_ENDIAN),
        0,
        bytes.length,
        h.offset
      ),
      invalid(h.offset, "truncated record payload")
    )

  /**
   * Yields semantic records outside FRT/alternate-content blocks. The caller consumes each payload
   * before requesting the next header.
   */
  def next(): XLResult[Option[Header]] = boundary:
    while true do
      header() match
        case Left(e) => break(Left(e))
        case Right(None) =>
          if extensionEnds.nonEmpty then
            break(Left(invalid(offset, "unterminated extension block")))
          break(Right(None))
        case Right(Some(h)) =>
          val preamble = allowLeadingExtensions && first &&
            (extensionEnds.nonEmpty || h.kind == 35 || h.kind == 37)
          if first && h.kind != beginKind && !preamble then
            break(Left(invalid(h.offset, s"expected start record $beginKind")))
          if !first && !repeatedBegin && extensionEnds.isEmpty && h.kind == beginKind then
            break(Left(invalid(h.offset, s"duplicate start record $beginKind")))
          if !preamble then first = false
          h.kind match
            case 35 | 37 => extensionEnds = (h.kind + 1) :: extensionEnds
            case 36 | 38 =>
              extensionEnds match
                case expected :: rest if h.kind == expected => extensionEnds = rest
                case _ => break(Left(invalid(h.offset, "unexpected extension end record")))
            case _ if extensionEnds.isEmpty => break(Right(Some(h)))
            case _ => ()
          discard(h) match
            case Left(e) => break(Left(e))
            case _ => ()
    Right(None)

private[streaming] object XlsbRecordInput:
  final case class Header(kind: Int, size: Int, offset: Long)
