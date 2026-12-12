package com.tjclp.xl.io.streaming

import java.io.{BufferedOutputStream, OutputStream, RandomAccessFile}
import java.nio.file.{Files, Path, StandardCopyOption, AtomicMoveNotSupportedException}
import java.time.LocalDateTime
import java.util.zip.{CheckedOutputStream, CRC32, ZipEntry, ZipOutputStream}
import scala.collection.mutable
import scala.util.Using
import scala.util.boundary
import scala.util.boundary.break

import cats.effect.{Async, Resource}
import cats.syntax.all.*
import fs2.Stream

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row, SheetName}
import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.error.{XLError, XLException, XLResult}
import com.tjclp.xl.io.{RowData, StreamingXmlWriter}
import com.tjclp.xl.ooxml.{
  Compression,
  FormulaInjectionPolicy,
  OutputFileMode,
  SstPolicy,
  WriterConfig
}
import com.tjclp.xl.ooxml.xlsb.{
  Biff12Out,
  XlsbCalculation,
  XlsbFormula,
  XlsbFormulaGroups,
  XlsbRichString,
  XlsbRunFonts,
  XlsbSheetLayout,
  XlsbWriter
}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.numfmt.NumFmt
import com.tjclp.xl.styles.units.StyleId
import com.tjclp.xl.workbooks.Workbook

/**
 * Consume each input sheet once, staging row bodies on disk. The sibling ZIP replaces the
 * destination only after all rows encode and the ZIP central directory is written.
 */
private[xl] object XlsbRowWriter:
  final case class Input[F[_]](
    name: String,
    partIndex: Int,
    rows: Stream[F, RowData],
    dimension: Option[Option[CellRange]]
  )
  private final case class Part(
    name: String,
    prefix: Array[Byte],
    file: Option[Path],
    suffix: Array[Byte]
  ):
    def copyTo(out: OutputStream): Unit =
      out.write(prefix)
      file.foreach(p => Files.copy(p, out))
      out.write(suffix)

  private def temp[F[_]: Async](dir: Option[Path], prefix: String): Resource[F, Path] =
    Resource.make(
      Async[F].blocking(
        dir.fold(Files.createTempFile(prefix, ".tmp"))(d => Files.createTempFile(d, prefix, ".tmp"))
      )
    )(p => Async[F].blocking(Files.deleteIfExists(p)).void)
  private def checked[F[_]: Async, A](result: XLResult[A]): F[A] =
    Async[F].fromEither(result.left.map(XLException(_)))

  def write[F[_]: Async](
    path: Path,
    sheets: Vector[Input[F]],
    styles: Vector[CellStyle],
    config: WriterConfig,
    spillDir: Option[Path] = None
  ): F[Unit] =
    val planned = for
      names <- sheets.traverse(s => SheetName(s.name).left.map(XLError.InvalidSheetName(s.name, _)))
      _ <- Either.cond(
        names.nonEmpty && names.distinctBy(_.folded).size == names.size,
        (),
        XLError.InvalidWorkbook("XLSB stream requires distinct sheet names")
      )
      _ <- Either.cond(
        sheets.forall(_.partIndex >= 1) && sheets.distinctBy(_.partIndex).size == sheets.size,
        (),
        XLError.InvalidWorkbook("invalid or duplicate worksheet part index")
      )
      _ <- Either.cond(
        sheets.forall(
          _.dimension.flatten.forall(r =>
            r.colStart.index0 >= 0 && r.rowStart.index0 >= 0 &&
              r.colEnd.index0 <= Column.MaxIndex0 && r.rowEnd.index0 <= Row.MaxIndex0
          )
        ),
        (),
        XLError.InvalidWorkbook("off-grid dimension in streamed worksheet")
      )
    yield Workbook(names.map(n => Sheet(n)))
    checked(planned).flatMap { wb =>
      val temps = for
        bodies <- sheets.traverse(_ => temp[F](spillDir, "xl-biff-row-"))
        dictionary <-
          if config.sstPolicy == SstPolicy.Never then
            Resource.pure[F, Option[XlsbDiskStrings]](None)
          else
            temp[F](spillDir, "xl-biff-sst-")
              .flatMap(p =>
                Resource.fromAutoCloseable(Async[F].blocking(new RandomAccessFile(p.toFile, "rw")))
              )
              .map(f => Some(new XlsbDiskStrings(f)))
        archive <- temp[F](Some(path.toAbsolutePath.getParent), ".xl-biff-archive-")
      yield (bodies, dictionary, archive)
      temps.use { (bodies, dictionary, archive) =>
        val plan = new Rows(wb, styles, dictionary, config)
        sheets.zipWithIndex
          .traverse { (input, index) =>
            val file = bodies(index)
            val writer = plan.sheet(index)
            Resource
              .fromAutoCloseable(
                Async[F].blocking(new BufferedOutputStream(Files.newOutputStream(file)))
              )
              .use { out =>
                input.rows.chunks
                  .evalMap { chunk =>
                    Async[F].blocking {
                      chunk.foreach(row => writer.accept(row, out))
                    }
                  }
                  .compile
                  .drain *> Async[F].blocking(writer.finish(out))
              }
              .map { _ =>
                val prefix = Biff12Out.encode { w =>
                  w.record(129)
                  input.dimension
                    .getOrElse(writer.bounds)
                    .foreach(r =>
                      w.record(
                        148,
                        Biff12Out.encode(p => {
                          p.int(r.rowStart.index0); p.int(r.rowEnd.index0);
                          p.int(r.colStart.index0); p.int(r.colEnd.index0)
                        })
                      )
                    )
                  w.record(145)
                }
                val suffix = Biff12Out.encode(w => { w.record(146); w.record(130) })
                Part(s"xl/worksheets/sheet${input.partIndex}.bin", prefix, Some(file), suffix)
              }
          }
          .flatMap { worksheetParts =>
            val shared = dictionary.filter(_.nonEmpty)
            val stagedStrings = shared.traverse(_ => temp[F](spillDir, "xl-biff-strings-"))
            stagedStrings.use { sstFile =>
              Async[F].blocking {
                sstFile.zip(shared).foreach { (p, sst) =>
                  Using.resource(new BufferedOutputStream(Files.newOutputStream(p)))(sst.emit)
                }
                val desc = XlsbWriter.StreamParts(
                  sheets.map(_.partIndex),
                  plan.index,
                  shared.nonEmpty,
                  plan.hasFormulas,
                  plan.hasDynamic,
                  plan.names,
                  plan.extraFonts
                )
                val shell =
                  XlsbWriter.parts(wb, Some(desc)).fold(e => throw XLException(e), identity)
                val replacements = worksheetParts.map(p => p.name -> p).toMap
                val contents = shell.map { (n, bytes) =>
                  replacements.getOrElse(n, Part(n, bytes, None, Array.emptyByteArray))
                } ++
                  sstFile.map(p =>
                    Part(
                      "xl/sharedStrings.bin",
                      Array.emptyByteArray,
                      Some(p),
                      Array.emptyByteArray
                    )
                  )
                Using.resource(
                  new ZipOutputStream(new BufferedOutputStream(Files.newOutputStream(archive)))
                ) { zip =>
                  contents.foreach { part =>
                    val entry = new ZipEntry(part.name)
                    entry.setTimeLocal(LocalDateTime.of(1980, 1, 2, 0, 0))
                    entry.setMethod(config.compression.zipMethod)
                    if config.compression == Compression.Stored then
                      val crc = new CRC32
                      part.copyTo(new CheckedOutputStream(OutputStream.nullOutputStream(), crc))
                      entry.setSize(
                        part.prefix.length.toLong + part.file
                          .fold(0L)(Files.size) + part.suffix.length.toLong
                      )
                      entry.setCrc(crc.getValue)
                    zip.putNextEntry(entry)
                    part.copyTo(zip)
                    zip.closeEntry()
                  }
                }
              } *> Async[F].cede *> Async[F].blocking {
                OutputFileMode.prepare(archive, path)
                try
                  Files.move(
                    archive,
                    path,
                    StandardCopyOption.REPLACE_EXISTING,
                    StandardCopyOption.ATOMIC_MOVE
                  )
                catch
                  case _: AtomicMoveNotSupportedException =>
                    Files.move(archive, path, StandardCopyOption.REPLACE_EXISTING)
                ()
              }
            }
          }
      }
    }

  private def writeResult(out: OutputStream, result: XLResult[Array[Byte]]): Unit =
    result.fold(e => throw XLException(e), out.write)

  private final class Rows(
    wb: Workbook,
    styles: Vector[CellStyle],
    sst: Option[XlsbDiskStrings],
    config: WriterConfig
  ):
    private val dateStyle = CellStyle.default.withNumFmt(NumFmt.DateTime)
    private val (styleTable, xfIds) = StreamingXmlWriter.buildStyleTable(styles :+ dateStyle)
    private val base = styleTable.index
    private val registry = new XlsbRunFonts.StreamRegistry(base.fonts)
    private val calc = new XlsbCalculation(wb)
    var hasFormulas = false
    var hasDynamic = false
    def index = base
    def extraFonts = registry.appended
    def names: Vector[String] = calc.generatedNames
    def sheet(i: Int): SheetRows = new SheetRows(wb.sheets(i), i)

    private def richPayload(v: CellValue, xf: Int): XLResult[Array[Byte]] =
      val register = v match
        case CellValue.RichText(rt) => registry.register(rt)
        case _ => Right(())
      register.flatMap(_ =>
        XlsbRichString.write(
          v,
          registry.fontIds,
          registry.fontIds.getOrElse(base.cellStyles(xf).font, 0),
          registry.count,
          None,
          registry.rawIds
        )
      )

    final class SheetRows(sheet: Sheet, sheetIndex: Int):
      private var context = calc.context(Some(sheetIndex))
      private var symbols = calc.symbolCount
      private var lastRow = -1
      private var minRow = Int.MaxValue
      private var maxRow = -1
      private var minCol = Int.MaxValue
      private var maxCol = -1
      def bounds: Option[CellRange] =
        Option.when(maxRow >= 0)(CellRange(ARef.from0(minCol, minRow), ARef.from0(maxCol, maxRow)))

      private val groups = new XlsbFormulaGroups.Rows(Vector.empty)

      def accept(row: RowData, out: OutputStream): Unit =
        val row0 = row.rowIndex - 1
        if row.rowIndex <= 0 || row0 > Row.MaxIndex0 || row0 <= lastRow then
          throw XLException(XLError.InvalidRow(row0, "out-of-order or off-grid streamed row"))
        drainBefore(row0, out)
        lastRow = row0
        val cols =
          if styles.isEmpty || row.cellStyles.isEmpty then row.cells.keysIterator.toArray
          else
            (row.cells.keysIterator ++ row.cellStyles.iterator.collect {
              case (col, id) if styles.indices.contains(id) && !row.cells.contains(col) => col
            }).toArray
        java.util.Arrays.sort(cols)
        val stored = Vector.tabulate(cols.length) { i =>
          val col = cols(i)
          if col < 0 || col > Column.MaxIndex0 then
            throw XLException(
              XLError.InvalidWorkbook(s"off-grid column in streamed row ${row.rowIndex}")
            )
          val ref = ARef.from0(col, row0)
          val value = row.cells.getOrElse(col, CellValue.Empty) match
            case CellValue.Text(s)
                if config.formulaInjectionPolicy == FormulaInjectionPolicy.Escape =>
              CellValue.Text(CellValue.escape(s))
            case other => other
          value match
            case f: CellValue.Formula =>
              hasFormulas = true
              calc.discover(f.expression, Some(sheetIndex))
              if symbols != calc.symbolCount then
                context = calc.context(Some(sheetIndex))
                symbols = calc.symbolCount
              XlsbFormulaGroups
                .forCell(ref, f, context)
                .fold(e => throw XLException(e), identity)
                .foreach { g =>
                  groups.add(g)
                  if g.dynamic then hasDynamic = true
                }
            case _ => ()
          Cell(
            ref,
            value,
            row.cellStyles
              .get(col)
              .filter(styles.indices.contains)
              .flatMap(xfIds.get)
              .map(StyleId(_))
          )
        }
        writeResult(out, rowBytes(row0, stored))

      def finish(out: OutputStream): Unit = drainBefore(Row.MaxIndex0 + 1, out)

      private def drainBefore(row0: Int, out: OutputStream): Unit =
        var next = groups.nextRow.filter(_ < row0)
        while next.nonEmpty do
          next.foreach(n => writeResult(out, rowBytes(n, Vector.empty)))
          next = groups.nextRow.filter(_ < row0)

      private def rowBytes(row0: Int, stored: Vector[Cell]): XLResult[Array[Byte]] = boundary:
        val batch = groups.cells(row0, stored).fold(e => break(Left(e)), identity)
        val spans = XlsbWriter.rowSpans(batch)
        if spans.nonEmpty then
          minRow = minRow.min(row0); maxRow = row0
          minCol = minCol.min(spans(0)._1)
          maxCol = maxCol.max(spans(spans.size - 1)._2)
        val header = XlsbSheetLayout
          .rowHeader(sheet, row0, spans, Map.empty)
          .fold(e => break(Left(e)), identity)
        Right(Biff12Out.encode { out =>
          out.record(0, header)
          batch.foreach { (c, group) =>
            val xf = c.styleId
              .map(_.value)
              .getOrElse(c.value match
                case _: CellValue.DateTime => xfIds(styles.size)
                case _ => 0)
            def cellHeader = Biff12Out.encode(p => { p.int(c.col.index0); p.int(xf) })
            group match
              case Some(g) =>
                val master = c.ref == g.range.start
                val cache = c.value match
                  case f: CellValue.Formula => f.cachedValue
                  case other => Some(other)
                if master && g.dynamic then out.record(49, Biff12Out.encode(_.int(1)))
                val record =
                  if g.array then
                    XlsbCalculation.cachedRecord(
                      cache,
                      cellHeader,
                      g.pointer,
                      g.calculate || cache.isEmpty,
                      false
                    )
                  else
                    XlsbWriter.cachedScalarRecord(
                      cache.getOrElse(CellValue.Empty),
                      cellHeader,
                      false
                    )
                out.bytes(record.fold(e => break(Left(e)), identity))
                if master then out.bytes(g.master)
              case None =>
                c.value match
                  case t @ (_: CellValue.Text | _: CellValue.RichText)
                      if sst.nonEmpty || t.isInstanceOf[CellValue.RichText] =>
                    val payload = richPayload(t, xf).fold(e => break(Left(e)), identity)
                    sst match
                      case Some(dict) =>
                        val id = dict.intern(payload).fold(e => break(Left(e)), identity)
                        out.cellHeader(7, c.col.index0, xf, 4)
                        out.int(id)
                      case None =>
                        out.cellHeader(62, c.col.index0, xf, payload.length)
                        out.bytes(payload)
                  case f: CellValue.Formula =>
                    out.bytes(
                      XlsbCalculation
                        .formulaRecord(f, c.ref, cellHeader, context, false)
                        .fold(e => break(Left(e)), identity)
                    )
                  case _ =>
                    XlsbWriter
                      .writeLiteral(out, c.value, c.col.index0, xf, date1904 = false)
                      .left
                      .foreach(e => break(Left(e)))
          }
        })
