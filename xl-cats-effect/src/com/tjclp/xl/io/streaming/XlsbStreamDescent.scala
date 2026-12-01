package com.tjclp.xl.io.streaming

import java.io.{ByteArrayOutputStream, InputStream, OutputStream}
import java.nio.{ByteBuffer, ByteOrder}
import scala.collection.mutable
import scala.util.boundary
import scala.util.boundary.break
import com.tjclp.xl.error.{XLError, XLException}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.style.WorkbookStyles
import com.tjclp.xl.ooxml.xlsb.{Biff12, Biff12Out}
import com.tjclp.xl.styles.font.Font

/** Excel's KnownFonts worksheet policy attaches each AC row-descent envelope *before* its row. */
private[io] object XlsbStreamDescent:
  final case class Metrics(known: Boolean, default: Option[Int], byFont: Map[Font, Int]):
    def forRow(ids: Iterable[Int], styles: WorkbookStyles): Option[Int] =
      Option.when(known) {
        val fallback =
          default.orElse(styles.styleAt(0).flatMap(s => byFont.get(s.font))).getOrElse(0)
        ids.iterator
          .map(id => styles.styleAt(id).flatMap(s => byFont.get(s.font)).getOrElse(fallback))
          .maxOption
          .getOrElse(fallback)
      }
  val none = Metrics(false, None, Map.empty)
  def envelope(pixels: Int): Array[Byte] =
    if pixels < 0 || pixels > 255 then
      throw XLException(XLError.InvalidWorkbook("invalid binary row descent"))
    Biff12Out.encode { out =>
      out.record(37, Array[Byte](1, 0, 2, 14, 0, -128));
      out.record(1024, Biff12Out.encode(_.short(pixels))); out.record(38)
    }

  def known(path: String, in: InputStream, config: ReaderConfig): Boolean = boundary:
    new XlsbRawRecords(path, in, config).foreach { r =>
      if r.kind == 1025 && Biff12.excelBlock(r.enclosing, 37) then break(true)
      r.skip()
    }
    false

  /** An observed descent is attributable to a font when the row contains one effective font. */
  def scan(path: String, in: InputStream, styles: WorkbookStyles, config: ReaderConfig): Metrics =
    var grid = false; var pending = Option.empty[Int]; var row = Option.empty[Int]
    var sheet = Option.empty[Int]; var rowFont = Option.empty[Font]; var mixed = false
    val fonts = mutable.Map.empty[Font, Int]
    def finish(): Unit = if !mixed then
      for { px <- row; f <- rowFont } do fonts.update(f, fonts.get(f).fold(px)(_.max(px)))
    def value(r: XlsbRawRecords#Frame): Int =
      if r.size != 2 then throw XLException(XLError.ParseError(path, "invalid descent record size"))
      val n = ByteBuffer.wrap(r.data()).order(ByteOrder.LITTLE_ENDIAN).getShort(0) & 65535
      if n > 255 then throw XLException(XLError.ParseError(path, "invalid font descent"))
      n
    new XlsbRawRecords(path, in, config).foreach { r =>
      if Biff12.excelBlock(r.enclosing, 37) && r.kind == 1045 && !grid then sheet = Some(value(r))
      else if Biff12.excelBlock(r.enclosing, 37) && r.kind == 1024 && grid then
        pending = Some(value(r))
      else
        if r.semantic then
          r.kind match
            case 145 => grid = true
            case 146 => finish(); grid = false; row = None
            case 0 if grid => finish(); row = pending; pending = None; rowFont = None; mixed = false
            case k if grid && row.isDefined && !mixed && Biff12.cell(k) =>
              if !Biff12.shortCell(k) then r.prefix(4)
              val id =
                ByteBuffer.wrap(r.prefix(4)).order(ByteOrder.LITTLE_ENDIAN).getInt(0) & 0xffffff
              styles
                .styleAt(id)
                .foreach(s =>
                  if rowFont.exists(_ != s.font) then mixed = true else rowFont = Some(s.font)
                )
            case _ => ()
        r.skip()
    }
    Metrics(true, sheet, fonts.toMap)

  /**
   * Hold at most one small potential [ACBegin, RwDescent, ACEnd] prefix. All other extension
   * records go back to their original output position.
   */
  final class Prefix:
    private val bytes = new ByteArrayOutputStream(32)
    private var state = 0
    private def capture(r: XlsbRawRecords#Frame, n: Int): Boolean = {
      r.copy(bytes); state = n; true
    }
    def consume(r: XlsbRawRecords#Frame, grid: Boolean, out: OutputStream): Boolean =
      if state == 1 && r.kind == 1024 && Biff12.excelBlock(r.enclosing, 37) && r.size == 2 then
        capture(r, 2)
      else if state == 2 && r.kind == 38 && Biff12.excelBlock(r.enclosing, 37) && r.size == 0 then
        capture(r, 3)
      else if state == 3 && r.kind == 0 && r.semantic && grid then false
      else
        flush(out)
        if grid && r.kind == 37 && r.enclosing.isEmpty && r.opening.exists(
            _.includesExcel
          ) && r.size <= 64
        then capture(r, 1)
        else false
    def flush(out: OutputStream): Unit =
      if state != 0 then { bytes.writeTo(out); bytes.reset(); state = 0 }
