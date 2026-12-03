package com.tjclp.xl.io.streaming

import java.io.InputStream
import java.util.Locale
import scala.util.boundary
import scala.util.boundary.break
import scala.util.control.NonFatal
import cats.effect.{Resource, Sync}
import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLException, XLResult}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.{XlsbFormula, XlsbTableReader}

/**
 * Reads a binary table's identity and column captions without materializing its filter, column
 * formulas or style records. The stream is left immediately after the last column's header.
 */
private[xl] object XlsbTableCatalog:
  type Entry = (Int, XlsbFormula.Table)
  private def error(e: Throwable): XLError = e match
    case e: XLException => e.error
    case e: ZipEntryGuard.LimitExceeded => e.error
    case _ => XLError.IOError(Option(e.getMessage).getOrElse(e.toString))

  def readHeader[F[_]: Sync](
    path: String,
    sheet: String,
    input: Resource[F, InputStream],
    config: ReaderConfig
  ): F[XLResult[Entry]] =
    input
      .use(in => Sync[F].interruptibleMany(readHeaderOf(path, sheet, in, config)))
      .attempt
      .map(_.left.map(error).flatten)

  def readHeaderOf(
    path: String,
    sheet: String,
    in: InputStream,
    config: ReaderConfig
  ): XLResult[Entry] =
    try
      scan(
        path,
        sheet,
        new XlsbRecordInput(path, in, config, beginKind = 343, allowLeadingExtensions = true)
      )
    catch case NonFatal(e) => Left(error(e))

  def index(entries: Vector[Entry]): XLResult[Map[Int, XlsbFormula.Table]] =
    if entries.distinctBy(_._1).size != entries.size then
      Left(XLError.InvalidWorkbook("duplicate binary table ID"))
    else
      val spellings = entries.flatMap { (id, t) =>
        Vector(t.name, t.displayName)
          .distinctBy(_.toUpperCase(Locale.ROOT))
          .map(n => n.toUpperCase(Locale.ROOT) -> id)
      }
      if spellings.distinctBy(_._1).size != spellings.size then
        Left(XLError.InvalidWorkbook("duplicate binary table name"))
      else Right(entries.toMap)

  private def scan(path: String, sheet: String, frames: XlsbRecordInput): XLResult[Entry] =
    boundary:
      def checked[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
      var base: Option[XlsbTableReader.Header] = None
      var expected = 0
      var columns = Vector.empty[String]
      var folded = Set.empty[String]
      while true do
        checked(frames.next()) match
          case None => break(Left(XLError.ParseError(path, "missing table columns")))
          case Some(h) if h.kind == 343 =>
            // Two nullable XLWideStrings of up to 255 UTF-16 units start at byte 64.
            base =
              Some(checked(XlsbTableReader.header(checked(frames.prefix(h, 64 + 2 * (4 + 510))))))
          case Some(h) if h.kind == 345 =>
            val r = checked(frames.prefix(h, 4))
            expected = checked(r.int(0))
            if expected <= 0 || !base.exists(_.range.width == expected) then
              break(Left(r.invalid("table column count disagrees with its range")))
          case Some(h) if h.kind == 347 =>
            val r = checked(frames.prefix(h, 24 + 2 * (4 + 510)))
            if expected <= 0 then break(Left(r.invalid("column before table column collection")))
            val (title, _) = checked(XlsbTableReader.columnHeader(r))
            val key = title.toUpperCase(Locale.ROOT)
            if folded(key) then break(Left(r.invalid(s"duplicate column '$title'")))
            folded += key
            columns :+= title
            if columns.size == expected then
              val h = base.getOrElse(break(Left(r.invalid("missing table header"))))
              break(
                Right(h.id.toInt -> XlsbFormula.Table(sheet, h.name, h.display, h.range, columns))
              )
          case Some(h) if h.kind == 344 || h.kind == 346 =>
            break(Left(frames.invalid(h.offset, "table column collection ended early")))
          case Some(h) => checked(frames.discard(h))
      Left(XLError.ParseError(path, "incomplete table header"))
