package com.tjclp.xl.io.streaming

import java.io.{BufferedInputStream, InputStream}

import scala.annotation.tailrec
import scala.collection.immutable.BitSet
import scala.util.boundary
import scala.util.boundary.break

import org.xml.sax.Attributes
import org.xml.sax.helpers.DefaultHandler

import com.tjclp.xl.addressing.CellRange
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.{XmlSecurity, XmlUtil}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig

/**
 * JSON reports hidden lines before the first row. Probe just the row and column headers through the
 * end of the clipped window, without decoding cells or looking up any strings. Even a sheet with
 * every row hidden needs only one bit per possible row.
 */
private[io] object HiddenLines:
  private final class Window(range: CellRange):
    private val rows = BitSet.newBuilder
    private val cols = BitSet.newBuilder
    val lastRow = range.end.row.index0
    def row(index: Int): Unit =
      if index >= range.start.row.index0 && index <= lastRow then rows += index
    def columns(first: Int, last: Int): Unit =
      val lo = first.max(range.start.col.index0)
      val hi = last.min(range.end.col.index0)
      if hi >= lo then cols ++= (lo to hi)
    def result: (Set[Int], Set[Int]) = (rows.result(), cols.result())

  @SuppressWarnings(Array("org.wartremover.warts.Var")) // SAX cursor for rows without r
  def xml(input: InputStream, range: CellRange): (Set[Int], Set[Int]) = boundary:
    val window = new Window(range)
    val handler = new DefaultHandler:
      private var row = 0
      override def startElement(uri: String, local: String, qName: String, a: Attributes): Unit =
        def number(key: String) = Option(a.getValue(key)).flatMap(_.toIntOption)
        def hidden = XmlUtil.isXsdTrue(Option(a.getValue("hidden")))
        local match
          case "col" if hidden =>
            for
              min <- number("min") if min >= 1
              max <- number("max") if max >= min
            do window.columns(min - 1, max - 1)
          case "row" =>
            row = number("r").getOrElse(row + 1)
            if row > 0 && hidden then window.row(row - 1)
            if row >= window.lastRow + 1 then break(window.result)
          case _ => ()
      override def endElement(uri: String, local: String, qName: String): Unit =
        if local == "sheetData" then break(window.result)
    val parser = XmlSecurity.secureSaxParserFactory().newSAXParser()
    parser.parse(XmlSecurity.stripLeadingDoctypeStream(input), handler)
    window.result

  def binary(
    path: String,
    input: InputStream,
    range: CellRange,
    config: ReaderConfig
  ): XLResult[(Set[Int], Set[Int])] =
    val window = new Window(range)
    val records = new XlsbRecordInput(path, new BufferedInputStream(input), config)

    // BrtColInfo and BrtRowHdr use the same masks as XlsbLayoutReader. Never materialize the
    // row's column-span list or the payload of an unrelated BIFF record.
    def visit(h: XlsbRecordInput.Header): XLResult[Boolean] = h.kind match
      case 60 =>
        for
          r <- records.readTransient(h, 18)
          first <- r.int(0)
          last <- r.int(4)
          flags <- r.byte(16)
        yield
          if (flags & 1) != 0 then window.columns(first, last)
          true
      case 0 =>
        for
          r <- records.readTransient(h, 12)
          row <- r.int(0)
          flags <- r.byte(11)
        yield
          if (flags & 0x10) != 0 then window.row(row)
          row < window.lastRow
      case 146 | 130 => Right(false)
      case _ => records.discard(h).map(_ => true)

    @tailrec def loop(): XLResult[(Set[Int], Set[Int])] =
      records.next().flatMap(_.fold[XLResult[Boolean]](Right(false))(visit)) match
        case Right(true) => loop()
        case Right(false) => Right(window.result)
        case Left(error) => Left(error)
    loop()
