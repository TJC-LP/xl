package com.tjclp.xl.io.streaming

import java.io.{
  BufferedInputStream,
  BufferedOutputStream,
  DataOutputStream,
  InputStream,
  OutputStream,
  RandomAccessFile
}
import java.nio.{ByteBuffer, ByteOrder}
import java.nio.file.{Files, Path}
import java.util.concurrent.atomic.AtomicReferenceArray
import scala.util.boundary
import scala.util.boundary.break
import scala.util.control.NonFatal

import cats.effect.{Async, Resource}
import cats.syntax.all.*

import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.{XLError, XLException, XLResult}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.{Biff12, XlsbRichString}
import com.tjclp.xl.styles.font.Font

/**
 * A random-access BrtSSTItem table backed by two managed spill files. Acquiring its resource
 * validates every item once. A lookup reads one 64-bit offset pair and the corresponding RichStr.
 * The cache retains at most 256 small entries and two fixed-size read buffers.
 */
private[xl] final class XlsbSharedStringIndex private (
  path: String,
  index: RandomAccessFile,
  payload: RandomAccessFile,
  val size: Int,
  fonts: Vector[Font],
  limit: Int,
  runProperties: Vector[Option[String]]
):
  private final case class Cached(key: Int, value: CellValue)
  private val cache = new AtomicReferenceArray[Cached](256)
  private val offsets = new XlsbSharedStringIndex.Window(index)
  private val records = new XlsbSharedStringIndex.Window(payload)

  /**
   * Called in the streaming scanner's blocking region. An invalid SST index is reported by the cell
   * decoder, which can name the source worksheet and original cell record.
   */
  def get(i: Int): Option[CellValue] =
    read(i).fold(e => throw XLException(e), identity)

  def read(i: Int): XLResult[Option[CellValue]] =
    if i < 0 || i >= size then Right(None)
    else
      val slot = i & (cache.length() - 1)
      Option(cache.get(slot)).filter(_.key == i) match
        case Some(hit) => Right(Some(hit.value))
        case None =>
          try
            val data = synchronized {
              val start = offsets.long(8L * i)
              val end = offsets.long(8L * i + 8)
              val n = end - start
              if start < 0 || n < 0 || n >= (1L << 28) then
                Left(XLError.IOError(s"invalid shared-string spill index $i in $path"))
              else Right(records.copy(start, n.toInt))
            }
            data.flatMap { bytes =>
              val name = s"$path string $i"
              val r = new Biff12.Record(
                19,
                name,
                0,
                ByteBuffer.wrap(bytes).order(ByteOrder.LITTLE_ENDIAN),
                0,
                bytes.length
              )
              XlsbRichString.read(r, 0, fonts, limit, runProperties).map { decoded =>
                if bytes.length <= 4096 then cache.set(slot, Cached(i, decoded.value))
                Some(decoded.value)
              }
            }
          catch case NonFatal(e) => Left(XlsbSharedStringIndex.error(e))

private[xl] object XlsbSharedStringIndex:
  /**
   * Read ahead on the immutable spill files, so sequential lookups share a single bulk read. All
   * access is under the index lock and only private copies escape to concurrent decoders.
   */
  private final class Window(file: RandomAccessFile):
    private val bytes = new Array[Byte](16384)
    private val view = ByteBuffer.wrap(bytes)
    private var start = 0L
    private var length = 0

    private def locate(at: Long, n: Int): Int =
      if at < start || at - start > length - n then
        // A distant random seek should not pay for a full buffer until the reads go sequential.
        val request = if at >= start && at - start <= length then bytes.length else n.max(512)
        file.seek(at)
        length = 0
        val got = file.read(bytes, 0, request).max(0)
        if got < n then file.readFully(bytes, got, n - got)
        start = at
        length = got.max(n)
      (at - start).toInt

    def long(at: Long): Long = view.getLong(locate(at, 8))

    def copy(at: Long, n: Int): Array[Byte] =
      if n > bytes.length then
        val result = new Array[Byte](n)
        file.seek(at)
        file.readFully(result)
        result
      else
        val i = locate(at, n)
        java.util.Arrays.copyOfRange(bytes, i, i + n)

  private def error(e: Throwable): XLError = e match
    case e: XLException => e.error
    case e: ZipEntryGuard.LimitExceeded => e.error
    case other => XLError.IOError(Option(other.getMessage).getOrElse(other.toString))

  def load[F[_]: Async](
    path: String,
    input: Resource[F, InputStream],
    fonts: Vector[Font],
    config: ReaderConfig,
    spillDir: Option[Path] = None,
    runProperties: Vector[Option[String]] = Vector.empty
  ): Resource[F, XlsbSharedStringIndex] =
    def temp(suffix: String) = Resource.make(
      Async[F].blocking(
        spillDir.fold(Files.createTempFile("xl-biff-sst-", suffix))(d =>
          Files.createTempFile(d, "xl-biff-sst-", suffix)
        )
      )
    )(p => Async[F].blocking(Files.deleteIfExists(p)).void)
    def write(p: Path) = Resource.fromAutoCloseable(
      Async[F].blocking(new BufferedOutputStream(Files.newOutputStream(p)))
    )
    def open(p: Path) =
      Resource.fromAutoCloseable(Async[F].blocking(new RandomAccessFile(p.toFile, "r")))
    (for
      ix <- temp(".idx")
      data <- temp(".bin")
      n <- Resource.eval((input, write(ix), write(data)).tupled.use { (src, indexOut, dataOut) =>
        Async[F]
          .interruptibleMany(
            build(path, src, new DataOutputStream(indexOut), dataOut, fonts, config)
          )
          .flatMap(r => Async[F].fromEither(r.left.map(XLException(_))))
      })
      positions <- open(ix)
      records <- open(data)
    yield new XlsbSharedStringIndex(
      path,
      positions,
      records,
      n,
      fonts,
      config.maxStringLength,
      runProperties
    ))
      .handleErrorWith { (e: Throwable) =>
        Resource.eval(Async[F].raiseError(XLException(error(e))))
      }

  private def build(
    path: String,
    src: InputStream,
    index: DataOutputStream,
    out: OutputStream,
    fonts: Vector[Font],
    config: ReaderConfig
  ): XLResult[Int] = boundary:
    val in = new XlsbRecordInput(path, new BufferedInputStream(src), config, beginKind = 159)
    var expected = -1
    var count = 0
    var offset = 0L
    def requireRight[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    while true do
      requireRight(in.next()) match
        case None => break(Left(XLError.ParseError(path, "incomplete binary shared-string table")))
        case Some(h) if h.kind == 159 =>
          if h.size != 8 then break(Left(in.invalid(h.offset, "invalid shared-string header size")))
          val r = requireRight(in.readTransient(h))
          val total = requireRight(r.int(0))
          expected = requireRight(r.int(4))
          if total < 0 || expected < 0 then break(Left(r.invalid("invalid shared-string count")))
        case Some(h) if h.kind == 160 =>
          if h.size != 0 || !in.atEnd then
            break(Left(in.invalid(h.offset, "data after shared-string table")))
          if count != expected then
            break(Left(in.invalid(h.offset, s"expected $expected SST items, found $count")))
          index.writeLong(offset)
          break(Right(count))
        case Some(h) if h.kind == 19 =>
          if count >= expected then break(Left(in.invalid(h.offset, "too many SST items")))
          val r = requireRight(in.readTransient(h))
          requireRight(XlsbRichString.read(r, 0, fonts, config.maxStringLength))
          index.writeLong(offset)
          out.write(r.payloadBytes)
          count += 1
          offset += h.size
        case Some(h) => requireRight(in.discard(h))
    Right(count)
