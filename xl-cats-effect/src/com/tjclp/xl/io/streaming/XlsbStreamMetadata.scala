package com.tjclp.xl.io.streaming

import java.io.InputStream
import java.nio.{ByteBuffer, ByteOrder}
import java.nio.file.Path

import scala.util.control.NonFatal

import cats.effect.{Resource, Sync}
import cats.syntax.all.*

import com.tjclp.xl.cells.ArrayMode
import com.tjclp.xl.error.{XLError, XLException}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.{Biff12, XlsbDynamicMetadata}

/** Read XLDAPR into the same bounded, order-independent directory as the XML row reader. */
private[io] object XlsbStreamMetadata:
  def load[F[_]: Sync](
    path: String,
    input: Resource[F, InputStream],
    config: ReaderConfig,
    spillDir: Option[Path],
    expectedSize: Option[Long]
  ): Resource[F, DynamicCellIndex] =
    Resource.fromAutoCloseable(Sync[F].delay(new DynamicCellIndex(spillDir))).evalTap { index =>
      input
        .use { in =>
          Sync[F].interruptibleMany(build(path, in, config, index, expectedSize))
        }
        .adaptError {
          case limit: ZipEntryGuard.LimitExceeded => XLException(limit.error)
          case e: XLException => e
          case NonFatal(e) =>
            XLException(XLError.IOError(Option(e.getMessage).getOrElse(e.toString)))
        }
    }

  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  def build(
    path: String,
    in: InputStream,
    config: ReaderConfig,
    index: DynamicCellIndex,
    expectedSize: Option[Long]
  ): Unit =
    import XlsbDynamicMetadata.Event
    val decoder = new XlsbDynamicMetadata.Decoder
    var ended = false
    var consumed = 0L
    def fail(at: Long, reason: String): Nothing =
      throw XLException(XLError.ParseError(s"$path byte $at", reason))

    new XlsbRawRecords(path, in, config).foreach { frame =>
      if ended then fail(frame.start, "data after end record")
      if frame.start == 0 && frame.kind != 332 then
        fail(frame.start, "expected XLSB part starting with record 332")
      if frame.semantic && frame.kind == 332 && frame.start != 0 then
        fail(frame.start, "duplicate start record 332")
      if frame.semantic && frame.kind == 333 then ended = true

      val bytes = frame.prefix(frame.size.min(decoder.prefixLength(frame.kind)))
      val record = new Biff12.Record(
        frame.kind,
        path,
        0,
        ByteBuffer.wrap(bytes).order(ByteOrder.LITTLE_ENDIAN),
        0,
        bytes.length,
        frame.start
      )
      decoder
        .consume(record, frame.enclosing, frame.size)
        .fold(e => throw XLException(e), identity) match
        case Event.DynamicType(t) => index.markType(t)
        case Event.DynamicVariant(v) => index.markDynamic(v, ArrayMode.Dynamic())
        case Event.Cell(cm, count) =>
          var left = count
          while left > 0 do
            val n = left.min(1024)
            val pairs = ByteBuffer.wrap(frame.prefix(n * 8)).order(ByteOrder.LITTLE_ENDIAN)
            while pairs.hasRemaining do index.addCellRecord(cm, pairs.getInt(), pairs.getInt())
            left -= n
        case Event.Ignore => ()
      frame.skip()
      consumed = frame.position
    }
    if !ended then fail(consumed, "missing end record 333")
    if expectedSize.exists(_ != consumed) then fail(consumed, "ZIP size mismatch")
    index.finish()
