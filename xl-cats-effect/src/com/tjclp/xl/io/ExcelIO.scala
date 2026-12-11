package com.tjclp.xl.io

import cats.effect.{Async, Sync, Resource}
import cats.syntax.all.*
import fs2.{Stream, Pipe}
import java.nio.file.{Files as JFiles, Path}
import java.io.{BufferedOutputStream, BufferedWriter, FileOutputStream, OutputStreamWriter, Writer}
import java.util.zip.{ZipOutputStream, ZipEntry, CRC32, ZipFile}
import java.nio.charset.StandardCharsets
import com.tjclp.xl.addressing.CellRange
import com.tjclp.xl.api.Workbook
import com.tjclp.xl.error.{XLError, XLException, XLResult}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.Comment
import com.tjclp.xl.ooxml.{
  CellMetadataIndex,
  OoxmlComments,
  OoxmlStyles,
  Relationships,
  SheetKinds,
  SheetMetadataPart,
  SSTEntry,
  SstPolicy,
  XlsxReader,
  XlsxWriter,
  SharedStrings,
  XmlSecurity,
  XmlUtil
}
import com.tjclp.xl.ooxml.metadata.{LightMetadata, WorkbookMetadataReader}
import com.tjclp.xl.ooxml.style.WorkbookStyles
import com.tjclp.xl.io.streaming.XlsbRowWriter
import com.tjclp.xl.io.streaming.{
  SaxSharedStringsReader,
  SaxSingleCellReader,
  StreamingCellDetails,
  ZipEntryGuard
}
import com.tjclp.xl.io.StreamingXmlWriter.RowEncoder

/**
 * Cats Effect interpreter for Excel operations.
 *
 * Implements both Excel[F] (error-raising) and ExcelR[F] (explicit error channel). Wraps pure
 * XlsxReader/Writer with effect type F[_].
 */
class ExcelIO[F[_]: Async](warningHandler: XlsxReader.Warning => F[Unit])
    extends Excel[F]
    with ExcelR[F]:

  /**
   * Where the row streaming writers put their phase-1 scratch file.
   *
   * `None` uses the JVM's `java.io.tmpdir`. Point it elsewhere when that directory is small,
   * read-only, or slower than the output volume — a container's tmpfs, say. All row writers spill
   * their worksheet bodies before assembling the ZIP.
   *
   * A member rather than a constructor parameter so that adding the setting did not change this
   * class's constructor signature, which consumers compiled against an earlier release link to.
   * Consulted exactly once per spilled sheet, so an override that varies between reads decides one
   * sheet at a time rather than being sampled twice for the same file.
   */
  def spillDir: Option[Path] = None

  /**
   * An interpreter identical to this one but spilling into `dir`, which must already exist.
   *
   * {{{
   * val excel = ExcelIO.instance[IO].withSpillDir(fastVolume)
   * rows.through(excel.writeStreamWithAutoDetect(out, "Data")).compile.drain
   * }}}
   *
   * Instances are cheap, so this doubles as the per-call form: build one at the call site that
   * needs a different directory and leave the rest of the program on the default.
   *
   * Carries the warning handler and [[streamLimits]] over, but nothing else: the result is a plain
   * `ExcelIO`, so a subclass calling this would silently lose its own overrides. Subclasses should
   * override [[spillDir]] directly instead — hence `final`, so that trap cannot be widened by
   * overriding this method too.
   */
  final def withSpillDir(dir: Path): ExcelIO[F] =
    val limits = streamLimits
    new ExcelIO[F](warningHandler):
      override def spillDir: Option[Path] = Some(dir)
      override def streamLimits: XlsxReader.ReaderConfig = limits

  /**
   * GH-714: the ZIP inflation-size and compression-ratio limits the streaming reads (`readStream`,
   * `readSheetStream`, `streamCellDetails` and their variants) apply to the two small parts they
   * read whole besides the shared-string table: `xl/_rels/workbook.xml.rels` and the cell-metadata
   * part it names. The default limits (a metadata part is a few KB); the shared-string table keeps
   * its own policy, set by [[loadSharedStrings]]'s config. A member, like [[spillDir]], so the
   * constructor's signature is unchanged.
   */
  def streamLimits: XlsxReader.ReaderConfig = XlsxReader.ReaderConfig.default

  /**
   * An interpreter identical to this one but reading those parts under `config`'s limits — the same
   * config a caller hands [[loadSharedStrings]], so a lifted limit (`--max-size 0`) reaches every
   * part a streaming read holds. Carries the warning handler and [[spillDir]] over.
   */
  final def withStreamLimits(config: XlsxReader.ReaderConfig): ExcelIO[F] =
    val dir = spillDir
    new ExcelIO[F](warningHandler):
      override def spillDir: Option[Path] = dir
      override def streamLimits: XlsxReader.ReaderConfig = config

  /**
   * Create a scratch file for a two-pass write, honoring [[spillDir]].
   *
   * A missing or unwritable directory fails here rather than mid-stream, and names the setting so
   * the cause is not mistaken for a problem with the workbook being written.
   */
  private def createSpillFile(prefix: String): Path =
    // Read the setting once: it is overridable, so a second read could report a directory other
    // than the one that actually failed — exactly the confusion this message exists to prevent.
    val target = spillDir
    try
      target match
        case Some(dir) => JFiles.createTempFile(dir, prefix, ".xml")
        case None => JFiles.createTempFile(prefix, ".xml")
    catch
      case e: java.io.IOException =>
        val where = target.fold("the default temp directory (java.io.tmpdir)")(d =>
          s"the configured spill directory ($d)"
        )
        throw new java.io.IOException(
          s"Could not create a streaming scratch file in $where: ${e.getMessage}",
          e
        )

  /** Read workbook from XLSX file */
  def read(path: Path): F[Workbook] =
    readWith(path, XlsxReader.ReaderConfig.default)

  /**
   * Experimental in-memory import of worksheet values from an unencrypted XLSB file. Formula cells
   * become their stored results, rich text becomes plain text, and dates remain serials.
   * Formatting, formula expressions, and source parts are discarded.
   */
  def readXlsbValues(
    path: Path,
    config: XlsxReader.ReaderConfig = XlsxReader.ReaderConfig.default
  ): F[XLResult[Workbook]] =
    Sync[F].blocking(XlsbImport.read(path, config))

  /**
   * Read ordinary worksheets and retain the original binary package for fidelity-preserving saves.
   */
  def readXlsb(
    path: Path,
    config: XlsxReader.ReaderConfig = XlsxReader.ReaderConfig.default
  ): F[XLResult[Workbook]] =
    Sync[F].blocking(XlsbImport.readPreserving(path, config))

  /** Save the binary package atomically, checking its source fingerprint before publishing. */
  def writeXlsb(workbook: Workbook, path: Path): F[XLResult[Unit]] =
    Sync[F].blocking(XlsbFiles.write(workbook, path))

  /** Read workbook from XLSX file with custom configuration */
  def readWith(path: Path, config: XlsxReader.ReaderConfig): F[Workbook] =
    Sync[F].blocking(WorkbookFile.read(path, config)).flatMap {
      case Right(result) =>
        result.warnings.traverse_(warningHandler) *> Async[F].pure(result.workbook)
      case Left(err) => Async[F].raiseError(XLException(err))
    }

  /** Write workbook to XLSX file */
  def write(wb: Workbook, path: Path): F[Unit] =
    writeWith(wb, path, com.tjclp.xl.ooxml.WriterConfig.default)

  /** Write workbook to XLSX file with custom configuration */
  def writeWith(wb: Workbook, path: Path, config: com.tjclp.xl.ooxml.WriterConfig): F[Unit] =
    writeWithR(wb, path, config).flatMap {
      case Right(_) => Async[F].unit
      case Left(err) if WorkbookFile.binaryOutput(wb, path) => Async[F].raiseError(XLException(err))
      case Left(err) => Async[F].raiseError(new Exception(s"Failed to write XLSX: ${err.message}"))
    }

  /**
   * Stream rows from first sheet with constant memory.
   *
   * Uses SAX parser (javax.xml.parsers.SAXParser) for 3-4x speedup vs fs2-data-xml.
   *
   * Shared formulas are expanded when their master appears first. A dependent with no active master
   * is emitted as a `#REF!` formula with its cached value preserved. Use `read` when shared formula
   * cells may appear in arbitrary physical order.
   *
   * GH-714: besides the worksheet it reads `xl/_rels/workbook.xml.rels` and the cell-metadata part
   * whole, under [[streamLimits]] (the default ZIP size and 100:1 ratio limits): a part over them
   * fails the whole read with a `SecurityError`, even when only the dynamic-array index is at
   * stake. [[withStreamLimits]] sets other limits.
   */
  def readStream(path: Path): Stream[F, RowData] =
    Stream
      .bracket(
        Sync[F].delay(new ZipFile(path.toFile))
      )(zipFile => Sync[F].delay(zipFile.close()))
      .flatMap { zipFile =>
        readStreamByIndex(zipFile, 1)
      }

  /**
   * Stream rows from first sheet within a bounded range (rows/cols).
   *
   * The shared-formula ordering constraint documented on `readStream` also applies.
   */
  def readStreamRange(path: Path, range: CellRange): Stream[F, RowData] =
    Stream
      .bracket(
        Sync[F].delay(new ZipFile(path.toFile))
      )(zipFile => Sync[F].delay(zipFile.close()))
      .flatMap { zipFile =>
        readStreamByIndex(zipFile, 1, Some(range))
      }

  /**
   * Stream rows from sheet by name with constant memory.
   *
   * Uses SAX parser (javax.xml.parsers.SAXParser) for 3-4x speedup vs fs2-data-xml. The
   * shared-formula ordering constraint documented on `readStream` also applies.
   *
   * GH-714: besides the worksheet it reads `xl/_rels/workbook.xml.rels` and the cell-metadata part
   * whole, under [[streamLimits]] (the default ZIP size and 100:1 ratio limits): a part over them
   * fails the whole read with a `SecurityError`, even when only the dynamic-array index is at
   * stake. [[withStreamLimits]] sets other limits.
   */
  def readSheetStream(path: Path, sheetName: String): Stream[F, RowData] =
    Stream
      .bracket(
        Sync[F].delay(new ZipFile(path.toFile))
      )(zipFile => Sync[F].delay(zipFile.close()))
      .flatMap { zipFile =>
        readStreamByName(zipFile, sheetName, None)
      }

  /**
   * Stream rows from sheet by name within a bounded range (rows/cols).
   *
   * The shared-formula ordering constraint documented on `readStream` also applies.
   */
  def readSheetStreamRange(path: Path, sheetName: String, range: CellRange): Stream[F, RowData] =
    Stream
      .bracket(
        Sync[F].delay(new ZipFile(path.toFile))
      )(zipFile => Sync[F].delay(zipFile.close()))
      .flatMap { zipFile =>
        readStreamByName(zipFile, sheetName, Some(range))
      }

  /**
   * [[readSheetStream]] with the shared-string table already loaded ([[loadSharedStrings]]; `None`
   * for a file without one), so several reads of one file parse the table once (GH-640).
   */
  def readSheetStream(
    path: Path,
    sheetName: String,
    sst: Option[SharedStrings]
  ): Stream[F, RowData] =
    Stream
      .bracket(Sync[F].delay(new ZipFile(path.toFile)))(zipFile => Sync[F].delay(zipFile.close()))
      .flatMap(zipFile => readStreamByName(zipFile, sheetName, None, Sync[F].pure(sst)))

  /**
   * [[readSheetStreamRange]] with the shared-string table already loaded (see [[readSheetStream]]).
   */
  def readSheetStreamRange(
    path: Path,
    sheetName: String,
    range: CellRange,
    sst: Option[SharedStrings]
  ): Stream[F, RowData] =
    Stream
      .bracket(Sync[F].delay(new ZipFile(path.toFile)))(zipFile => Sync[F].delay(zipFile.close()))
      .flatMap(zipFile => readStreamByName(zipFile, sheetName, Some(range), Sync[F].pure(sst)))

  /**
   * Stream rows from sheet by index (1-based) with constant memory.
   *
   * The shared-formula ordering constraint documented on `readStream` also applies.
   */
  def readStreamByIndex(path: Path, sheetIndex: Int): Stream[F, RowData] =
    Stream
      .bracket(
        Sync[F].delay(new ZipFile(path.toFile))
      )(zipFile => Sync[F].delay(zipFile.close()))
      .flatMap { zipFile =>
        readStreamByIndex(zipFile, sheetIndex)
      }

  /**
   * Stream rows from sheet by index within a bounded range (rows/cols).
   *
   * The shared-formula ordering constraint documented on `readStream` also applies.
   */
  def readStreamByIndexRange(
    path: Path,
    sheetIndex: Int,
    range: CellRange
  ): Stream[F, RowData] =
    Stream
      .bracket(
        Sync[F].delay(new ZipFile(path.toFile))
      )(zipFile => Sync[F].delay(zipFile.close()))
      .flatMap { zipFile =>
        readStreamByIndex(zipFile, sheetIndex, Some(range))
      }

  // ===== Lightweight Metadata Operations =====

  /**
   * Read workbook metadata only (no cell data). Instant for any file size.
   *
   * Uses pure WorkbookMetadataReader from xl-ooxml module.
   */
  def readMetadata(path: Path): F[LightMetadata] =
    Sync[F]
      .blocking {
        if WorkbookFile.binary(path, streamLimits) then
          scala.util.Using.resource(new ZipFile(path.toFile))(XlsbReads.metadata(_, streamLimits))
        else WorkbookMetadataReader.read(path)
      }
      .flatMap(r => Sync[F].fromEither(r.leftMap(XLException(_))))

  /**
   * Read dimension from specific worksheet (1-based index). Instant for any file size.
   */
  def readDimension(path: Path, sheetIndex: Int): F[Option[CellRange]] =
    Sync[F]
      .blocking {
        if WorkbookFile.binary(path, streamLimits) then
          scala.util.Using.resource(new ZipFile(path.toFile))(
            XlsbReads.dimension(_, sheetIndex, streamLimits)
          )
        else WorkbookMetadataReader.readDimension(path, sheetIndex)
      }
      .flatMap(r => Sync[F].fromEither(r.leftMap(XLException(_))))

  private def binaryEntry(zip: ZipFile, config: XlsxReader.ReaderConfig): F[Boolean] =
    Sync[F].blocking(
      WorkbookFile
        .binary(zip, config)
        .getOrElse(zip.getName.toLowerCase(java.util.Locale.ROOT).endsWith(".xlsb"))
    )

  private def binaryTable[A](zip: ZipFile, config: XlsxReader.ReaderConfig)(
    f: (XlsbImport.Package, XlsbImport.Catalog) => XLResult[A]
  ): F[A] =
    Sync[F]
      .blocking(for
        pkg <- XlsbImport.forStream(zip, config)
        c <- pkg.catalog(model = false)
        value <- f(pkg, c)
      yield value)
      .flatMap(v => Sync[F].fromEither(v.leftMap(XLException(_))))

  /** Load workbook styles for number format resolution in streaming mode. */
  def loadStyles(path: Path): F[WorkbookStyles] =
    Resource
      .make(Sync[F].blocking(new ZipFile(path.toFile)))(zf => Sync[F].blocking(zf.close()))
      .use { zipFile =>
        binaryEntry(zipFile, streamLimits).flatMap {
          case true => binaryTable(zipFile, streamLimits)((pkg, c) => pkg.styles(c))
          case false =>
            Sync[F].fromEither(
              loadStylesSync(zipFile).leftMap(msg => new Exception(s"Failed to load styles: $msg"))
            )
        }
      }

  /**
   * The workbook's shared-string table, parsed once through the streaming reader's SAX parser and
   * held to the reader's ZIP-bomb limits (GH-640) — `None` when the file has none. Inflation stops
   * one byte past `config.maxUncompressedSize` and the inflated/compressed ratio is held to
   * `config.maxCompressionRatio` (0 disables either, as in [[XlsxReader.ReaderConfig]]); a breach
   * fails with an [[XLException]] carrying `XLError.SecurityError`. The table is the one part a
   * streaming read holds in memory and its parse is most of a small read's cost, so load it once
   * and hand it to [[readSheetStreamRange]], [[readSheetStream]] and [[streamCellDetails]] when
   * several reads share one file.
   */
  def loadSharedStrings(
    path: Path,
    config: XlsxReader.ReaderConfig
  ): F[Option[SharedStrings]] =
    Resource
      .make(Sync[F].blocking(new ZipFile(path.toFile)))(zf => Sync[F].blocking(zf.close()))
      .use(zipFile =>
        binaryEntry(zipFile, config).flatMap {
          case true =>
            binaryTable(zipFile, config)((pkg, c) => pkg.styles(c).flatMap(pkg.sharedStrings(c, _)))
          case false => Sync[F].blocking(loadSharedStringsSaxSync(zipFile, config)).rethrow
        }
      )

  /**
   * Read single cell details using streaming with O(1) worksheet memory.
   *
   * Pre-loads styles.xml (~200KB-1.5MB), sharedStrings.xml (through the same SAX parser as the row
   * streams — a million-string table is tens of MB, GH-640) and comments (~10-100KB), then streams
   * the worksheet until the target cell is found (early-abort optimization).
   *
   * Time: O(position of cell in file). Memory: the table plus the styles, whatever the worksheet's
   * size.
   *
   * GH-714: besides the worksheet it reads `xl/_rels/workbook.xml.rels` and the cell-metadata part
   * whole, under [[streamLimits]] (the default ZIP size and 100:1 ratio limits): a part over them
   * fails the whole read with a `SecurityError`, even when only the dynamic-array index is at
   * stake. [[withStreamLimits]] sets other limits.
   *
   * @param path
   *   Path to XLSX file
   * @param sheetName
   *   Name of worksheet to read from
   * @param targetRef
   *   Cell reference to find (e.g., A1, B5)
   * @return
   *   StreamingCellDetails with cell value, style, comment, and dependencies
   */
  def streamCellDetails(
    path: Path,
    sheetName: String,
    targetRef: ARef
  ): F[StreamingCellDetails] =
    streamCellDetailsWith(path, sheetName, targetRef, None)

  /**
   * [[streamCellDetails]] with the shared-string table ([[loadSharedStrings]]) and the styles
   * ([[loadStyles]]) already loaded, so a caller reading several cells of one file parses them once
   * (GH-640).
   */
  def streamCellDetails(
    path: Path,
    sheetName: String,
    targetRef: ARef,
    sst: Option[SharedStrings],
    styles: WorkbookStyles
  ): F[StreamingCellDetails] =
    streamCellDetailsWith(path, sheetName, targetRef, Some((sst, styles)))

  private def streamCellDetailsWith(
    path: Path,
    sheetName: String,
    targetRef: ARef,
    preloaded: Option[(Option[SharedStrings], WorkbookStyles)]
  ): F[StreamingCellDetails] =
    Resource.fromAutoCloseable(Sync[F].blocking(new ZipFile(path.toFile))).use { zip =>
      binaryEntry(zip, streamLimits).flatMap {
        case true =>
          XlsbReads.details(
            zip,
            sheetName,
            targetRef,
            preloaded,
            streamLimits,
            parseFormulaDependencies
          )
        case false =>
          Sync[F].blocking(streamCellDetailsSync(zip, sheetName, targetRef, preloaded)).rethrow
      }
    }

  private def streamCellDetailsSync(
    zipFile: ZipFile,
    sheetName: String,
    targetRef: ARef,
    preloaded: Option[(Option[SharedStrings], WorkbookStyles)]
  ): Either[Throwable, StreamingCellDetails] =
    for
      // Validate the relationship part and its metadata before any worksheet lookup reads them.
      cellMetadata <- loadCellMetadataIndexSync(zipFile, streamLimits)
      // 1. Resolve worksheet path from workbook metadata
      worksheetPath <- resolveWorksheetPathByNameSync(zipFile, sheetName).leftMap(new Exception(_))

      // 2. Load styles.xml (0.2-1.5MB), unless the caller holds them
      styles <- preloaded.fold(loadStylesSync(zipFile))(p => Right(p._2)).leftMap(new Exception(_))

      // 3. Load sharedStrings.xml through the SAX reader, unless the caller holds it. The
      // library's own entry point applies no limit, like the row streams; a caller with a limit to
      // enforce loads the table through `loadSharedStrings` and passes it in
      sst <- preloaded.fold(
        loadSharedStringsSaxSync(zipFile, XlsxReader.ReaderConfig.permissive)
      )(p => Right(p._1))

      // 4. Load comments for this sheet (10-100KB)
      comments <- loadCommentsSync(zipFile, worksheetPath).leftMap(new Exception(_))

      // 5. Stream worksheet with early-abort to find target cell
      cellResult <- extractCellSync(zipFile, worksheetPath, targetRef, sst, cellMetadata)
        .leftMap(new Exception(_))

      // 6. Resolve style from styleId
      resolvedStyle = cellResult.flatMap(_.styleId).flatMap(styles.styleAt)

      // 7. Get comment for this cell
      comment = comments.get(targetRef)

      // 8. Parse formula dependencies if cell has a formula
      dependencies = cellResult.flatMap(_.formulaText) match
        case Some(formula) => parseFormulaDependencies(formula)
        case None => Vector.empty

      // 9. Build result
      value = cellResult
        .map(_.value)
        .getOrElse(
          com.tjclp.xl.cells.CellValue.Empty
        )
    yield StreamingCellDetails(
      ref = targetRef,
      value = value,
      style = resolvedStyle,
      comment = comment,
      dependencies = dependencies,
      dependentsUnavailable = true
    )

  // Helper: Load styles.xml and parse into WorkbookStyles
  private def loadStylesSync(zipFile: ZipFile): Either[String, WorkbookStyles] =
    loadStylesSync(zipFile, XlsxReader.ReaderConfig.permissive)
  private def loadStylesSync(
    zipFile: ZipFile,
    config: XlsxReader.ReaderConfig
  ): Either[String, WorkbookStyles] =
    val stylesEntry = Option(zipFile.getEntry("xl/styles.xml"))
    stylesEntry match
      case None => Right(WorkbookStyles.default)
      case Some(entry) =>
        val xml = scala.util.Using.resource(ZipEntryGuard.open(zipFile, entry, config))(in =>
          new String(in.readAllBytes(), "UTF-8")
        )
        XmlSecurity.parseSafe(xml, "xl/styles.xml") match
          case Left(err) => Left(s"Failed to parse styles.xml: ${err.message}")
          case Right(elem) => WorkbookStyles.fromXml(elem)

  /**
   * `xl/sharedStrings.xml` through the SAX table reader under `config`'s entry limits
   * ([[ZipEntryGuard]]): the one parse every streaming read shares (GH-640 — the single-cell read
   * used to parse the part as a DOM, three times the memory of the table itself). A limit breach is
   * an [[XLException]] carrying the `SecurityError`; a malformed table keeps the row streams' text.
   */
  private def loadSharedStringsSaxSync(
    zipFile: ZipFile,
    config: XlsxReader.ReaderConfig
  ): Either[Throwable, Option[SharedStrings]] =
    loadStringEntries(zipFile, config).map(_.map { entries =>
      if entries.strings.exists(_.toOption.exists(_.phonetics.isDefined)) then
        SharedStrings.fromDedupedEntries(entries.strings, entries.totalCount)
      else entries.indexed
    })

  private def loadStringEntries(
    zipFile: ZipFile,
    config: XlsxReader.ReaderConfig
  ): Either[Throwable, Option[SaxSharedStringsReader.Entries]] =
    Option(zipFile.getEntry("xl/sharedStrings.xml")) match
      case None => Right(None)
      case Some(entry) =>
        val stream = ZipEntryGuard.open(zipFile, entry, config)
        try
          SaxSharedStringsReader.parseEntries(stream) match
            case Right(sst) if sst.strings.exists(_.toOption.exists(_.phonetics.isDefined)) =>
              loadStylesSync(zipFile, config).left.map(new Exception(_)).map { styles =>
                Some(
                  SaxSharedStringsReader.Entries(
                    sst.strings.map(_.map(t => com.tjclp.xl.ooxml.PhoneticXml.resolve(t, styles))),
                    sst.totalCount
                  )
                )
              }
            case Right(sst) => Right(Some(sst))
            case Left(err) => Left(new Exception(s"Failed to parse shared strings: $err"))
        catch case limit: ZipEntryGuard.LimitExceeded => Left(new XLException(limit.error))
        finally stream.close()

  // Helper: Load comments for specific sheet
  private def loadCommentsSync(
    zipFile: ZipFile,
    worksheetPath: String
  ): Either[String, Map[ARef, Comment]] =
    // Parse worksheet relationships to find comment path
    val relsPath = relatedRelsPath(worksheetPath)
    val relsEntry = Option(zipFile.getEntry(relsPath))

    val commentPathOpt: Option[String] = relsEntry.flatMap { entry =>
      val xml = new String(zipFile.getInputStream(entry).readAllBytes(), "UTF-8")
      XmlSecurity.parseSafe(xml, relsPath).toOption.flatMap { elem =>
        Relationships.fromXml(elem).toOption.flatMap { rels =>
          rels.relationships.find(_.`type` == XmlUtil.relTypeComments).map { rel =>
            resolveRelatedPartPath(worksheetPath, rel.target)
          }
        }
      }
    }

    commentPathOpt match
      case None => Right(Map.empty) // No comments for this sheet
      case Some(commentPath) =>
        val commentsEntry = Option(zipFile.getEntry(commentPath))
        commentsEntry match
          case None => Right(Map.empty) // Comment file not found (graceful)
          case Some(entry) =>
            val xml = new String(zipFile.getInputStream(entry).readAllBytes(), "UTF-8")
            XmlSecurity.parseSafe(xml, commentPath) match
              case Left(err) => Left(s"Failed to parse comments: ${err.message}")
              case Right(elem) =>
                OoxmlComments.fromXml(elem) match
                  case Left(err) => Left(s"Failed to parse comments: $err")
                  case Right(ooxmlComments) =>
                    // The in-memory reader's conversion, so the two paths agree on the text: the
                    // author prefix XL writes is stripped and an empty author is unauthored
                    XlsxReader
                      .convertToDomainComments(ooxmlComments, commentPath)
                      .left
                      .map(err => s"Failed to parse comments: ${err.message}")

  // Helper: Extract single cell using SAX parser with early-abort
  private def extractCellSync(
    zipFile: ZipFile,
    worksheetPath: String,
    targetRef: ARef,
    sst: Option[SharedStrings],
    cellMetadata: CellMetadataIndex
  ): Either[String, Option[SaxSingleCellReader.CellResult]] =
    val sheetEntry = Option(zipFile.getEntry(worksheetPath))
    sheetEntry match
      case None => Left(s"Worksheet not found: $worksheetPath")
      case Some(entry) =>
        val stream = zipFile.getInputStream(entry)
        try
          Right(
            SaxSingleCellReader
              .extractCell(stream, targetRef, sst, cellMetadata)
          )
        finally stream.close()

  /**
   * GH-714: the package's dynamic-array `cm` indices, following its sheetMetadata relationship.
   * Both parts use the same inflation-size and compression-ratio guard as the SST. Validate them
   * before worksheet resolution, which also reads workbook.xml.rels. Missing or malformed XML, and
   * an entry that cannot be inflated (a `ZipException` from a damaged entry, a truncated stream),
   * keep the existing empty-index fallback: the index is optional, and these reads never failed on
   * it before. Exceeding a ZIP limit is a typed security failure. Also shared by the CLI's
   * streaming spill preflight so patch writers resolve exactly the same dynamic anchors.
   */
  private[xl] def loadCellMetadataIndexSync(
    zipFile: ZipFile,
    config: XlsxReader.ReaderConfig = XlsxReader.ReaderConfig.default
  ): Either[Throwable, CellMetadataIndex] =
    def text(path: String): Either[Throwable, Option[String]] =
      Option(zipFile.getEntry(path)) match
        case None => Right(None)
        case Some(entry) =>
          try
            val in = ZipEntryGuard.open(zipFile, entry, config)
            try Right(Some(new String(in.readAllBytes(), StandardCharsets.UTF_8)))
            finally in.close()
          catch
            case limit: ZipEntryGuard.LimitExceeded => Left(new XLException(limit.error))
            // a damaged optional part reads as absent, like unparseable XML
            case _: java.io.IOException => Right(None)
    for
      rels <- text("xl/_rels/workbook.xml.rels")
      path = rels
        .flatMap(xml => XmlSecurity.parseSafe(xml, "xl/_rels/workbook.xml.rels").toOption)
        .flatMap(elem => Relationships.fromXml(elem).toOption)
        .flatMap(SheetMetadataPart.locate)
      metadata <- path.fold[Either[Throwable, Option[(String, String)]]](Right(None))(p =>
        text(p).map(_.map(p -> _))
      )
    yield metadata
      .map((p, xml) => SheetMetadataPart.parse(xml, p))
      .getOrElse(CellMetadataIndex.empty)

  // Helper: Parse formula dependencies (referenced cells)
  private def parseFormulaDependencies(formula: String): Vector[String] =
    // Simple regex to extract cell references (handles A1, $A$1, Sheet1!A1)
    val cellRefPattern = """(\$?[A-Z]+\$?[1-9][0-9]*)""".r
    val rangePattern = """([A-Za-z0-9_!'\$]+[:!][A-Za-z0-9_'\$:]+)""".r

    // Extract all cell references and ranges
    val refs = cellRefPattern.findAllIn(formula).toVector ++
      rangePattern.findAllIn(formula).toVector

    refs.distinct.sorted

  // Helper: Stream rows from specific sheet index using open ZipFile
  private def readStreamByIndex(zipFile: ZipFile, sheetIndex: Int): Stream[F, RowData] =
    readStreamByIndex(zipFile, sheetIndex, None)

  private def readStreamByIndex(
    zipFile: ZipFile,
    sheetIndex: Int,
    range: Option[CellRange]
  ): Stream[F, RowData] =
    Stream.eval(binaryEntry(zipFile, streamLimits)).flatMap {
      case true =>
        XlsbReads.rows(zipFile, Left(sheetIndex), range, streamLimits, spillDir = spillDir)
      case false => readXmlStreamByIndex(zipFile, sheetIndex, range)
    }

  private def readXmlStreamByIndex(
    zipFile: ZipFile,
    sheetIndex: Int,
    range: Option[CellRange]
  ): Stream[F, RowData] =
    Stream
      .eval(Sync[F].blocking(loadCellMetadataIndexSync(zipFile, streamLimits)).rethrow)
      .flatMap { metadata =>
        Stream
          .eval(
            Sync[F]
              .blocking(
                resolveWorksheetPathByOrderSync(zipFile, sheetIndex).leftMap(new Exception(_))
              )
              .rethrow
          )
          .flatMap { worksheetPath =>
            readWorksheetStream(
              zipFile,
              worksheetPath,
              range,
              loadSharedStringsForStream(zipFile),
              metadata
            )
          }
      }

  private def readStreamByName(
    zipFile: ZipFile,
    sheetName: String,
    range: Option[CellRange]
  ): Stream[F, RowData] =
    Stream.eval(binaryEntry(zipFile, streamLimits)).flatMap {
      case true =>
        XlsbReads.rows(zipFile, Right(sheetName), range, streamLimits, spillDir = spillDir)
      case false =>
        readXmlStreamByName(zipFile, sheetName, range, loadSharedStringsForStream(zipFile))
    }

  /** The row stream of a named sheet, its shared-string table supplied by `sst`. */
  private def readStreamByName(
    zipFile: ZipFile,
    sheetName: String,
    range: Option[CellRange],
    sst: F[Option[SharedStrings]]
  ): Stream[F, RowData] =
    Stream.eval(binaryEntry(zipFile, streamLimits)).flatMap {
      case true =>
        Stream
          .eval(sst)
          .flatMap(t =>
            XlsbReads.rows(zipFile, Right(sheetName), range, streamLimits, Some(t), spillDir)
          )
      case false =>
        readXmlStreamByName(
          zipFile,
          sheetName,
          range,
          sst.map(_.fold(Vector.empty[SSTEntry])(_.strings))
        )
    }

  private def readXmlStreamByName(
    zipFile: ZipFile,
    sheetName: String,
    range: Option[CellRange],
    sst: F[Vector[SSTEntry]]
  ): Stream[F, RowData] =
    Stream
      .eval(Sync[F].blocking(loadCellMetadataIndexSync(zipFile, streamLimits)).rethrow)
      .flatMap { metadata =>
        Stream
          .eval(
            Sync[F]
              .blocking(
                resolveWorksheetPathByNameSync(zipFile, sheetName).leftMap(new Exception(_))
              )
              .rethrow
          )
          .flatMap { worksheetPath =>
            readWorksheetStream(zipFile, worksheetPath, range, sst, metadata)
          }
      }

  private def readWorksheetStream(
    zipFile: ZipFile,
    worksheetPath: String,
    range: Option[CellRange],
    sst: F[Vector[SSTEntry]],
    cellMetadata: CellMetadataIndex
  ): Stream[F, RowData] =
    Stream
      .eval(sst)
      .flatMap { sst =>
        // Stream specified worksheet
        val wsEntry = Option(zipFile.getEntry(worksheetPath))
        wsEntry match
          case Some(entry) =>
            Stream
              .bracket(Sync[F].delay(zipFile.getInputStream(entry)))(stream =>
                Sync[F].delay(stream.close())
              )
              .flatMap { stream =>
                val rowBounds = range.map(r => (r.start.row.index1, r.end.row.index1))
                val colBounds = range.map(r => (r.start.col.index0, r.end.col.index0))
                lazy val phoneticFonts = loadStylesSync(zipFile, XlsxReader.ReaderConfig.permissive)
                  .fold(e => throw new Exception(e), identity)
                SaxStreamingReader.parseWorksheetWithRuby[F](
                  stream,
                  sst,
                  rowBounds,
                  colBounds,
                  cellMetadata,
                  t => com.tjclp.xl.ooxml.PhoneticXml.resolve(t, phoneticFonts)
                )
              }
          case None =>
            Stream.raiseError[F](
              new Exception(s"Worksheet not found: $worksheetPath")
            )
      }

  /** The table for a row stream that loads its own: the SAX parse, no entry limit (as always). */
  private def loadSharedStringsForStream(zipFile: ZipFile): F[Vector[SSTEntry]] =
    Sync[F]
      .blocking(loadStringEntries(zipFile, XlsxReader.ReaderConfig.permissive))
      .rethrow
      .map(_.fold(Vector.empty[SSTEntry])(_.strings))

  private final case class WorksheetRef(
    name: String,
    sheetId: Int,
    path: String
  )

  private final case class WorkbookRelationshipTarget(
    relType: String,
    target: String
  )

  private val relsNamespace =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

  private def resolveWorksheetPathByOrderSync(
    zipFile: ZipFile,
    sheetIndex: Int
  ): Either[String, String] =
    loadWorksheetRefsSync(zipFile).flatMap { refs =>
      refs.lift(sheetIndex - 1) match
        case Some(ref) => Right(ref.path)
        case None =>
          Left(
            s"Worksheet not found for sheet index $sheetIndex (workbook has ${refs.size} worksheets)"
          )
    }

  private def resolveWorksheetPathByNameSync(
    zipFile: ZipFile,
    sheetName: String
  ): Either[String, String] =
    loadWorksheetRefsSync(zipFile).flatMap { refs =>
      // The same rule as every other sheet-name lookup (#752): exact spelling first, else the one
      // tab equal ignoring case; a name folding onto case-only twins is refused, not guessed.
      SheetName.indexIn(refs.map(r => SheetName.unsafe(r.name)), SheetName.unsafe(sheetName)) match
        case Right(i) => Right(refs(i).path)
        case Left(_: XLError.SheetNotFound) =>
          val available = refs.map(_.name).mkString(", ")
          Left(s"Sheet not found: $sheetName. Available: $available")
        case Left(err) => Left(err.message)
    }

  private def loadWorksheetRefsSync(zipFile: ZipFile): Either[String, Vector[WorksheetRef]] =
    val wbEntry = Option(zipFile.getEntry("xl/workbook.xml"))
    wbEntry match
      case None => Left("Missing xl/workbook.xml")
      case Some(entry) =>
        val xml = new String(zipFile.getInputStream(entry).readAllBytes(), "UTF-8")
        XmlSecurity.parseSafe(xml, "xl/workbook.xml") match
          case Left(err) => Left(s"Failed to parse workbook.xml: ${err.message}")
          case Right(wbXml) =>
            val sheets = (wbXml \ "sheets" \ "sheet").toVector
            if sheets.isEmpty then Left("Workbook has no sheets")
            else
              loadWorkbookRelationshipTargetsSync(zipFile).flatMap { relTargets =>
                val builder = Vector.newBuilder[WorksheetRef]
                sheets
                  .foldLeft[Either[String, Unit]](Right(())) { (acc, sheetElem) =>
                    for
                      _ <- acc
                      sheetIdStr = sheetElem \@ "sheetId"
                      sheetId <- sheetIdStr.toIntOption.toRight(s"Invalid sheetId: $sheetIdStr")
                      name = sheetElem \@ "name"
                      rId = sheetElem.attribute(relsNamespace, "id").map(_.text).getOrElse("")
                      relationship = relTargets.get(rId)
                      maybeWorksheetPath = relationship match
                        // GH-785: the full reader's rule, so stream indices match the model's
                        case Some(rel) if !SheetKinds.isWorksheet(Some(rel.relType)) => None
                        case Some(rel) =>
                          Some(resolveRelatedPartPath("xl/workbook.xml", rel.target))
                        case None =>
                          Some(s"xl/worksheets/sheet$sheetId.xml")
                      _ <- maybeWorksheetPath match
                        case None => Right(())
                        case Some(targetPath) =>
                          Either.cond(
                            zipFile.getEntry(targetPath) != null,
                            (),
                            s"Worksheet not found: $targetPath"
                          )
                    yield
                      maybeWorksheetPath
                        .foreach(path => builder += WorksheetRef(name, sheetId, path))
                      ()
                  }
                  .map(_ => builder.result())
              }

  private def loadWorkbookRelationshipTargetsSync(
    zipFile: ZipFile
  ): Either[String, Map[String, WorkbookRelationshipTarget]] =
    Option(zipFile.getEntry("xl/_rels/workbook.xml.rels")) match
      case None => Right(Map.empty)
      case Some(entry) =>
        val xml = new String(zipFile.getInputStream(entry).readAllBytes(), "UTF-8")
        XmlSecurity.parseSafe(xml, "xl/_rels/workbook.xml.rels") match
          case Left(err) => Left(s"Failed to parse workbook.xml.rels: ${err.message}")
          case Right(relsElem) =>
            Right(
              (relsElem \ "Relationship").map { relElem =>
                (relElem \@ "Id") -> WorkbookRelationshipTarget(
                  relType = relElem \@ "Type",
                  target = relElem \@ "Target"
                )
              }.toMap
            )

  private def resolveRelatedPartPath(basePartPath: String, target: String): String =
    if target.startsWith("/") then target.drop(1) // absolute package path
    else
      val baseDir = Option(java.nio.file.Paths.get(basePartPath).getParent)
        .getOrElse(java.nio.file.Paths.get(""))
      baseDir.resolve(target).normalize().toString.replace('\\', '/')

  private def relatedRelsPath(partPath: String): String =
    val path = java.nio.file.Paths.get(partPath)
    val parent = Option(path.getParent).map(_.toString).filter(_.nonEmpty)
    val fileName = path.getFileName.toString
    parent match
      case Some(dir) => s"$dir/_rels/$fileName.rels"
      case None => s"_rels/$fileName.rels"

  /**
   * Streaming write with constant O(1) memory.
   *
   * Consumes the rows once into a temporary worksheet body, then assembles the ZIP with the
   * metadata its dynamic-array anchors need (GH-749). Temporary disk use is proportional to the
   * worksheet XML; [[spillDir]] selects the directory. If `dimension` is provided, it is emitted
   * verbatim; otherwise it is omitted (use [[writeStreamWithAutoDetect]] to derive it).
   *
   * Shared strings (GH-223): unless `config.sstPolicy` is `SstPolicy.Never`, plain-text cells are
   * deduplicated through a shared strings table — indices are assigned in first-occurrence order
   * while rows stream, and xl/sharedStrings.xml is emitted after the worksheet. Memory cost is
   * O(distinct strings). `SstPolicy.Never` keeps the previous inline-string dialect.
   *
   * `RowData.cellStyles` is ignored (it holds source-workbook xf indices); to style cells use
   * [[writeStreamStyled]] / [[writeStreamStyledWithAutoDetect]] with [[StyledRowData]].
   *
   * @param path
   *   Output file path
   * @param sheetName
   *   Name of the worksheet
   * @param sheetIndex
   *   Sheet index (1-based, default 1)
   * @param config
   *   Writer configuration
   * @param dimension
   *   Optional dimension hint. When provided, enables instant bounds queries. Use
   *   `CellRange(ARef.from0(0, 0), ARef.from0(maxCol, maxRow))` to specify bounds.
   */
  def writeStream(
    path: Path,
    sheetName: String,
    sheetIndex: Int = 1,
    config: com.tjclp.xl.ooxml.WriterConfig = com.tjclp.xl.ooxml.WriterConfig.default,
    dimension: Option[CellRange] = None
  ): Pipe[F, RowData, Unit] =
    if WorkbookFile.binaryDestination(path) then
      rows =>
        Stream.eval(
          XlsbRowWriter.write(
            path,
            Vector(XlsbRowWriter.Input(sheetName, sheetIndex, rows, Some(dimension))),
            Vector.empty,
            config,
            spillDir
          )
        )
    else
      rows =>
        writeStreamImpl[RowData](
          rows,
          path,
          sheetName,
          sheetIndex,
          config,
          OoxmlStyles.minimal,
          (encoder, row, out) => encoder.write(row, out),
          Some(dimension)
        )

  /**
   * Streaming write with cell styles AND shared strings (GH-223).
   *
   * `styles(i)` is the CellStyle that a `StyledRowData.cellStyles` value `i` refers to. The style
   * table is deduplicated (by canonical key) into xl/styles.xml up front — cellXf 0 is always the
   * default style — and each row's style indices are remapped to the emitted indices before the
   * `s="N"` attribute is written. Indices outside the table fall back to the default style.
   *
   * Strings follow the same SST policy as [[writeStream]] (Auto/Always dedup, Never inline).
   */
  def writeStreamStyled(
    path: Path,
    sheetName: String,
    styles: Vector[com.tjclp.xl.styles.CellStyle],
    sheetIndex: Int = 1,
    config: com.tjclp.xl.ooxml.WriterConfig = com.tjclp.xl.ooxml.WriterConfig.default,
    dimension: Option[CellRange] = None
  ): Pipe[F, StyledRowData, Unit] =
    if WorkbookFile.binaryDestination(path) then
      rows =>
        Stream.eval(
          XlsbRowWriter.write(
            path,
            Vector(
              XlsbRowWriter.Input(sheetName, sheetIndex, rows.map(_.toRowData), Some(dimension))
            ),
            styles,
            config,
            spillDir
          )
        )
    else
      rows =>
        val (ooxmlStyles, remap) = StreamingXmlWriter.buildStyleTable(styles)
        writeStreamImpl[StyledRowData](
          rows,
          path,
          sheetName,
          sheetIndex,
          config,
          ooxmlStyles,
          (encoder, row, out) => encoder.writeStyled(row, remap, out),
          Some(dimension)
        )

  /** GH-223: SST accumulation policy for streaming writes — Auto/Always dedup, Never inline. */
  private def sstAccumulatorFor(config: com.tjclp.xl.ooxml.WriterConfig): Option[SstAccumulator] =
    config.sstPolicy match
      case SstPolicy.Never => None
      case _ => Some(new SstAccumulator)

  /** Emit xl/sharedStrings.xml from the accumulated table (pass 2 of GH-223). */
  private def writeSharedStringsSync(
    zip: ZipOutputStream,
    sst: SstAccumulator,
    config: com.tjclp.xl.ooxml.WriterConfig
  ): Unit =
    // Stored entries need a size and CRC up front. Retain the generic renderer for them
    // and for pretty-printing. In the usual case avoid copying the dictionary into a second
    // index, a DOM, a document-sized String and then a UTF-8 array just to feed the ZIP.
    val name = "xl/sharedStrings.xml"
    if config.prettyPrint || config.compression == com.tjclp.xl.ooxml.Compression.Stored || sst.uniqueCount == 0
    then writePartSync(zip, name, sst.toSharedStrings.toXml, config)
    else
      val entry = new ZipEntry(name)
      entry.setTime(0L)
      zip.putNextEntry(entry)
      val out = new BufferedWriter(new OutputStreamWriter(zip, StandardCharsets.UTF_8), 65536)
      out.write("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>""")
      out.write("\n")
      out.write(
        s"""<sst xmlns="${XmlUtil.nsSpreadsheetML}" uniqueCount="${sst.uniqueCount}" count="${sst.referenceCount}">"""
      )
      val buffer = new StringBuilder
      sst.strings.foreach { text =>
        val escaped = XmlUtil.escapeXstring(text)
        buffer.clear()
        if XmlUtil.needsXmlSpacePreserve(escaped) then
          buffer.append("""<si><t xml:space="preserve">""")
        else buffer.append("<si><t>")
        XmlUtil.escapeText(escaped, buffer).append("</t></si>")
        out.write(buffer.toString)
      }
      out.write("</sst>")
      out.flush()
      zip.closeEntry()

  /**
   * Streaming write with automatic dimension detection.
   *
   * Uses two-phase approach: streams to temp file while tracking bounds, then assembles final ZIP
   * with accurate dimension element. Like [[writeStream]], consumes the input only once and uses
   * temporary disk proportional to the worksheet XML. `RowData.cellStyles` is ignored (it holds
   * source-workbook xf indices); to style cells use [[writeStreamStyled]] /
   * [[writeStreamStyledWithAutoDetect]] with [[StyledRowData]].
   */
  def writeStreamWithAutoDetect(
    path: Path,
    sheetName: String,
    sheetIndex: Int = 1,
    config: com.tjclp.xl.ooxml.WriterConfig = com.tjclp.xl.ooxml.WriterConfig.default
  ): Pipe[F, RowData, Unit] =
    if WorkbookFile.binaryDestination(path) then
      rows =>
        Stream.eval(
          XlsbRowWriter.write(
            path,
            Vector(XlsbRowWriter.Input(sheetName, sheetIndex, rows, None)),
            Vector.empty,
            config,
            spillDir
          )
        )
    else
      rows =>
        writeStreamImpl[RowData](
          rows,
          path,
          sheetName,
          sheetIndex,
          config,
          OoxmlStyles.minimal,
          (encoder, row, out) => encoder.write(row, out)
        )

  /**
   * [[writeStreamStyled]] with automatic dimension detection (GH-675): the two-phase write of
   * [[writeStreamWithAutoDetect]] — body to a spill file while the bounds are tracked, then the
   * archive with an accurate `<dimension>` — carrying a style table.
   *
   * The table semantics are [[writeStreamStyled]]'s: `styles(i)` is the CellStyle a
   * `StyledRowData.cellStyles` value `i` refers to; the table is declared up front in xl/styles.xml
   * (cellXf 0 is always `CellStyle.default`, duplicates collapse by canonical key, emitted order is
   * the default then first occurrence) and each row's indices are remapped before `s="N"` is
   * written. An index that is negative, past the table, or resolves to the default emits no `s`
   * attribute (the cell takes the default style). Every declared style is emitted whether or not a
   * row uses it — valid OOXML (a streamed CSV with no dates carries one unused Date xf). Memory
   * stays O(1) in the row count plus O(distinct strings) for the shared strings table.
   */
  def writeStreamStyledWithAutoDetect(
    path: Path,
    sheetName: String,
    styles: Vector[com.tjclp.xl.styles.CellStyle],
    sheetIndex: Int = 1,
    config: com.tjclp.xl.ooxml.WriterConfig = com.tjclp.xl.ooxml.WriterConfig.default
  ): Pipe[F, StyledRowData, Unit] =
    if WorkbookFile.binaryDestination(path) then
      rows =>
        Stream.eval(
          XlsbRowWriter.write(
            path,
            Vector(XlsbRowWriter.Input(sheetName, sheetIndex, rows.map(_.toRowData), None)),
            styles,
            config,
            spillDir
          )
        )
    else
      rows =>
        val (ooxmlStyles, remap) = StreamingXmlWriter.buildStyleTable(styles)
        writeStreamImpl[StyledRowData](
          rows,
          path,
          sheetName,
          sheetIndex,
          config,
          ooxmlStyles,
          (encoder, row, out) => encoder.writeStyled(row, remap, out)
        )

  /**
   * Shared temporary-body assembly for the four single-sheet row writers. They never call each
   * other: the CLI's MemoryGuard overrides and classifies each entry point. Phase 1 streams rows to
   * disk while planning metadata and tracking bounds; phase 2 assembles the archive. None for
   * `dimensionOverride` derives bounds, Some(None) omits dimension, and Some(Some(range)) keeps the
   * explicit hint verbatim.
   */
  private def writeStreamImpl[A](
    rows: Stream[F, A],
    path: Path,
    sheetName: String,
    sheetIndex: Int,
    config: com.tjclp.xl.ooxml.WriterConfig,
    styles: OoxmlStyles,
    writeRow: (RowEncoder, A, Writer) => Unit,
    dimensionOverride: Option[Option[CellRange]] = None
  ): Stream[F, Unit] =
    if sheetIndex < 1 then
      Stream.raiseError[F](
        new IllegalArgumentException(s"Sheet index must be >= 1, got: $sheetIndex")
      )
    else
      Stream
        .bracket(
          Sync[F].delay {
            val tempFile = createSpillFile("xl-stream-")
            val bounds = new BoundsAccumulator()
            (tempFile, bounds)
          }
        ) { case (tempFile, _) =>
          Sync[F].delay(JFiles.deleteIfExists(tempFile)).void
        }
        .flatMap { case (tempFile, bounds) =>
          // GH-223: SST indices are assigned during phase 1 (first occurrence), so the temp-file
          // body already carries final t="s" references; phase 2 just emits the table.
          val sst = sstAccumulatorFor(config)
          val metadata = new StreamingCellMetadata

          // Phase 1: Stream rows to temp file, track bounds
          val encoder = new RowEncoder(
            config.formulaInjectionPolicy,
            sst,
            metadata,
            Option.when(dimensionOverride.isEmpty)(bounds)
          )
          val writeTemp = rowsToTempXml(tempFile, rows) { (row, out) =>
            writeRow(encoder, row, out)
          }

          // Phase 2: Assemble final ZIP with dimension
          val assembleZip = Stream.eval(
            Sync[F].defer(
              assembleWorksheetZip(
                path,
                tempFile,
                dimensionOverride.getOrElse(bounds.dimension),
                sheetName,
                sheetIndex,
                config,
                sst,
                styles,
                metadata.part
              )
            )
          )

          writeTemp ++ assembleZip
        }
        .drain

  // Keep the upstream chunks (including backpressure), but bound time between cancellation
  // points for producers like Stream.emits. Encoding, SST indices and bounds stay on one fiber.
  private def rowsToTempXml[A](
    tempFile: Path,
    rows: Stream[F, A]
  )(writeRow: (A, Writer) => Unit): Stream[F, Unit] =
    Stream
      .bracket(
        Sync[F].blocking {
          new BufferedWriter(
            new OutputStreamWriter(JFiles.newOutputStream(tempFile), StandardCharsets.UTF_8),
            65536
          )
        }
      )(out => Sync[F].blocking(out.close()))
      .flatMap { out =>
        rows.chunkLimit(256).evalMap { chunk =>
          Sync[F].blocking(chunk.foreach(row => writeRow(row, out)))
        }
      }

  // Helper: Assemble final ZIP with dimension element
  private def assembleWorksheetZip(
    path: Path,
    tempBodyFile: Path,
    dimension: Option[CellRange],
    sheetName: String,
    sheetIndex: Int,
    config: com.tjclp.xl.ooxml.WriterConfig,
    sst: Option[SstAccumulator],
    styles: OoxmlStyles,
    metadata: Option[String]
  ): F[Unit] =
    Sync[F].blocking {
      val zip =
        new ZipOutputStream(new BufferedOutputStream(new FileOutputStream(path.toFile), 65536))
      try
        // 1. Write static parts
        writeStaticPartsSync(
          zip,
          sheetName,
          sheetIndex,
          config,
          sst.isDefined,
          styles,
          metadata.isDefined
        )

        // 2. Write worksheet with dimension
        val wsEntry = new ZipEntry(s"xl/worksheets/sheet$sheetIndex.xml")
        wsEntry.setMethod(ZipEntry.DEFLATED)
        wsEntry.setTime(0L) // deterministic archive (XlsxWriter's convention)
        zip.putNextEntry(wsEntry)

        // Header with dimension (from tracked bounds)
        writeWorksheetHeader(zip, dimension)

        // Body from temp file
        JFiles.copy(tempBodyFile, zip)

        // Footer
        writeWorksheetFooter(zip)

        zip.closeEntry()

        // 3. Emit the SST accumulated during phase 1 (GH-223)
        sst.foreach(writeSharedStringsSync(zip, _, config))
        writeCellMetadataSync(zip, metadata, config)
      finally zip.close()
    }

  // Helper: Write worksheet header XML to output stream
  private def writeWorksheetHeader(
    out: java.io.OutputStream,
    dimension: Option[CellRange]
  ): Unit =
    val sb = new StringBuilder
    sb.append("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>""")
    sb.append("""<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" """)
    sb.append("""xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">""")
    dimension.foreach { range =>
      sb.append(s"""<dimension ref="${range.toA1}"/>""")
    }
    sb.append("<sheetData>")
    out.write(sb.toString.getBytes(StandardCharsets.UTF_8))

  // Helper: Write worksheet footer XML to output stream
  private def writeWorksheetFooter(out: java.io.OutputStream): Unit =
    out.write("</sheetData></worksheet>".getBytes(StandardCharsets.UTF_8))

  // Helper: Write static OOXML parts (single sheet) for streaming writes.
  // hasSharedStrings declares the SST up front (the part itself is emitted after the worksheets);
  // styles carries the GH-223 style table (OoxmlStyles.minimal when unstyled).
  private def writeStaticPartsSync(
    zip: ZipOutputStream,
    sheetName: String,
    sheetIndex: Int,
    config: com.tjclp.xl.ooxml.WriterConfig,
    hasSharedStrings: Boolean,
    styles: OoxmlStyles,
    hasCellMetadata: Boolean
  ): Unit =
    import com.tjclp.xl.ooxml.*
    import com.tjclp.xl.addressing.SheetName

    val contentTypes =
      ContentTypes
        .forSheetIndices(
          Seq(sheetIndex),
          hasStyles = true,
          hasSharedStrings = hasSharedStrings
        )
        .withSheetMetadataOverride(Option.when(hasCellMetadata)(SheetMetadataPart.defaultPath))
    val rootRels = Relationships.root()
    val workbookRels =
      Relationships.workbookWithIndices(
        Seq(sheetIndex),
        hasStyles = true,
        hasSharedStrings = hasSharedStrings
      )
    val registeredRels = withCellMetadataRelationship(workbookRels, hasCellMetadata)

    val ooxmlWb = OoxmlWorkbook(
      sheets = Vector(SheetRef(SheetName.unsafe(sheetName), sheetIndex, "rId1"))
    )

    writePartSync(zip, "[Content_Types].xml", contentTypes.toXml, config)
    writePartSync(zip, "_rels/.rels", rootRels.toXml, config)
    writePartSync(zip, "xl/workbook.xml", ooxmlWb.toXml, config)
    writePartSync(zip, "xl/_rels/workbook.xml.rels", registeredRels.toXml, config)
    writePartSync(zip, "xl/styles.xml", styles.toXml, config)

  private def withCellMetadataRelationship(rels: Relationships, present: Boolean): Relationships =
    if !present then rels
    else
      rels.copy(relationships =
        rels.relationships :+ com.tjclp.xl.ooxml.Relationship(
          s"rId${rels.relationships.size + 1}",
          SheetMetadataPart.relType,
          "metadata.xml"
        )
      )

  private def writeCellMetadataSync(
    zip: ZipOutputStream,
    metadata: Option[String],
    config: com.tjclp.xl.ooxml.WriterConfig
  ): Unit =
    metadata.foreach { text =>
      // The planner generates compact XML; compression and deterministic ZIP metadata are shared.
      writePartBytesSync(
        zip,
        SheetMetadataPart.defaultPath,
        text.getBytes(StandardCharsets.UTF_8),
        config
      )
    }

  // Helper: Write a single XML part to ZIP (sync version)
  private def writePartSync(
    zip: ZipOutputStream,
    entryName: String,
    xml: scala.xml.Elem,
    config: com.tjclp.xl.ooxml.WriterConfig
  ): Unit =
    import com.tjclp.xl.ooxml.{XmlUtil, Compression}

    val xmlString = if config.prettyPrint then XmlUtil.prettyPrint(xml) else XmlUtil.compact(xml)
    writePartBytesSync(zip, entryName, xmlString.getBytes(StandardCharsets.UTF_8), config)

  private def writePartBytesSync(
    zip: ZipOutputStream,
    entryName: String,
    bytes: Array[Byte],
    config: com.tjclp.xl.ooxml.WriterConfig
  ): Unit =
    import com.tjclp.xl.ooxml.Compression
    val entry = new ZipEntry(entryName)
    entry.setMethod(config.compression.zipMethod)
    entry.setTime(0L) // deterministic archive (XlsxWriter's convention)

    config.compression match
      case Compression.Stored =>
        entry.setSize(bytes.length)
        entry.setCompressedSize(bytes.length)
        val crc = new CRC32()
        crc.update(bytes)
        entry.setCrc(crc.getValue)
      case Compression.Deflated =>
        ()

    zip.putNextEntry(entry)
    zip.write(bytes)
    zip.closeEntry()

  /**
   * Write multiple sheets sequentially with constant memory.
   *
   * Consumes each sheet once into a temporary worksheet body before ZIP assembly. Dimensions can be
   * provided per-sheet for instant metadata queries.
   *
   * @param path
   *   Output file path
   * @param sheets
   *   Sequence of (name, rows, optional dimension) tuples
   * @param config
   *   Writer configuration
   */
  def writeStreamsSeq(
    path: Path,
    sheets: Seq[(String, Stream[F, RowData])],
    config: com.tjclp.xl.ooxml.WriterConfig = com.tjclp.xl.ooxml.WriterConfig.default
  ): F[Unit] =
    writeStreamsSeqWithDimensions(
      path,
      sheets.map { case (name, rows) => (name, rows, None) },
      config
    )

  /**
   * Write multiple sheets with explicit dimension hints.
   *
   * Uses temporary worksheet bodies to plan dynamic metadata before ZIP assembly. Dimensions are
   * emitted verbatim when provided, enabling instant bounds queries.
   */
  def writeStreamsSeqWithDimensions(
    path: Path,
    sheets: Seq[(String, Stream[F, RowData], Option[CellRange])],
    config: com.tjclp.xl.ooxml.WriterConfig = com.tjclp.xl.ooxml.WriterConfig.default
  ): F[Unit] =
    writeStreamsSpilled(
      path,
      sheets.map((name, rows, _) => (name, rows)),
      config,
      Some(sheets.map(_._3))
    )

  /**
   * Write multiple sheets with automatic dimension detection.
   *
   * Uses the same temporary-body assembly as [[writeStreamsSeqWithDimensions]], deriving bounds
   * while it consumes each input once.
   */
  def writeStreamsSeqWithAutoDetect(
    path: Path,
    sheets: Seq[(String, Stream[F, RowData])],
    config: com.tjclp.xl.ooxml.WriterConfig = com.tjclp.xl.ooxml.WriterConfig.default
  ): F[Unit] =
    writeStreamsSpilled(path, sheets, config, None)

  private def writeStreamsSpilled(
    path: Path,
    sheets: Seq[(String, Stream[F, RowData])],
    config: com.tjclp.xl.ooxml.WriterConfig,
    dimensions: Option[Seq[Option[CellRange]]]
  ): F[Unit] =
    if WorkbookFile.binaryDestination(path) then
      val inputs = sheets.toVector.zipWithIndex.map { case ((name, rows), i) =>
        XlsbRowWriter.Input(name, i + 1, rows, dimensions.flatMap(_.lift(i)))
      }
      XlsbRowWriter.write(path, inputs, Vector.empty, config, spillDir)
    else
      // Validate inputs
      if sheets.isEmpty then
        Async[F].raiseError(new IllegalArgumentException("Must provide at least one sheet"))
      else if sheets.map(_._1).distinct.size != sheets.size then
        Async[F].raiseError(
          new IllegalArgumentException(s"Duplicate sheet names: ${sheets.map(_._1).mkString(", ")}")
        )
      else
        // Auto-assign sheet indices 1, 2, 3...
        val sheetsWithIndices = sheets.zipWithIndex.map { case ((name, rows), idx) =>
          (name, idx + 1, rows)
        }

        // Create temp file + bounds tracker for each sheet.
        //
        // Acquire is all-or-nothing: bracket's release never runs for a failed acquire, so a spill
        // that cannot be created partway through — a full or quota-bound volume, a directory the
        // process may traverse but not write — would strand the sheets already spilled. Unwind them
        // here before rethrowing. Only reachable once the directory is the caller's choice; a broken
        // java.io.tmpdir fails on the first sheet, with nothing yet to clean up.
        Stream
          .bracket(
            Sync[F].delay {
              sheetsWithIndices.foldLeft(Seq.empty[(String, Int, Path, BoundsAccumulator)]) {
                case (acquired, (name, sheetIndex, _)) =>
                  try
                    acquired :+ ((
                      name,
                      sheetIndex,
                      createSpillFile(s"xl-stream-$sheetIndex-"),
                      new BoundsAccumulator()
                    ))
                  catch
                    case e: Throwable =>
                      // Best-effort: the pathological filesystem that failed the acquire is the one
                      // most likely to fail these deletes too, and the cause must survive that.
                      acquired.foreach { case (_, _, tempFile, _) =>
                        try JFiles.deleteIfExists(tempFile)
                        catch case d: Throwable => e.addSuppressed(d)
                      }
                      throw e
              }
            }
          ) { resources =>
            // Cleanup: delete all temp files
            Sync[F].delay {
              resources.foreach { case (_, _, tempFile, _) =>
                JFiles.deleteIfExists(tempFile)
              }
            }.void
          }
          .flatMap { resources =>
            // GH-223: ONE workbook-global SST; indices assigned during phase 1 are final
            val sst = sstAccumulatorFor(config)
            val metadata = new StreamingCellMetadata

            // Phase 1: Stream each sheet's rows to its temp file
            val writePhase = Stream
              .emits(sheetsWithIndices.zip(resources))
              .flatMap { case ((_, _, rows), (_, _, tempFile, bounds)) =>
                val encoder = new RowEncoder(
                  config.formulaInjectionPolicy,
                  sst,
                  metadata,
                  Option.when(dimensions.isEmpty)(bounds)
                )
                rowsToTempXml(tempFile, rows) { (row, out) =>
                  encoder.write(row, out)
                }
              }

            // Phase 2: Assemble final ZIP with all worksheets
            val assemblePhase = Stream.eval(
              Sync[F].defer(
                assembleMultiSheetZip(path, resources, config, sst, metadata.part, dimensions)
              )
            )

            writePhase ++ assemblePhase
          }
          .compile
          .drain

  /**
   * Write an in-memory workbook using the SAX/StAX OOXML writer.
   *
   * This path is intended for CLI `--stream` operations that already materialize a Workbook for
   * command semantics but want the lower-allocation writer. It delegates to the full OOXML writer
   * so workbook metadata such as merges, comments, tables, row/column properties, and freeze panes
   * is preserved.
   *
   * For true O(1) row input, use `writeStream`, `writeStreamsSeq`, or
   * `writeStreamsSeqWithAutoDetect`.
   */
  def writeWorkbookStream(
    wb: Workbook,
    path: Path,
    config: com.tjclp.xl.ooxml.WriterConfig = com.tjclp.xl.ooxml.WriterConfig.default
  ): F[Unit] =
    ExcelIO
      .workbookStreamConfig(wb, config)
      .fold(refused => Async[F].raiseError[Unit](refused), writeWith(wb, path, _))

  // Helper: Assemble multi-sheet ZIP with dimension elements
  private def assembleMultiSheetZip(
    path: Path,
    resources: Seq[(String, Int, Path, BoundsAccumulator)],
    config: com.tjclp.xl.ooxml.WriterConfig,
    sst: Option[SstAccumulator],
    metadata: Option[String],
    dimensions: Option[Seq[Option[CellRange]]]
  ): F[Unit] =
    Sync[F].blocking {
      val zip =
        new ZipOutputStream(new BufferedOutputStream(new FileOutputStream(path.toFile), 65536))
      try
        // 1. Write static parts with all sheet metadata
        writeStaticPartsMultiSync(
          zip,
          resources.map { case (name, idx, _, _) => (name, idx) },
          config,
          hasSharedStrings = sst.isDefined,
          hasCellMetadata = metadata.isDefined
        )

        // 2. Write each worksheet with its dimension
        resources.foreach { case (_, sheetIndex, tempBodyFile, bounds) =>
          val wsEntry = new ZipEntry(s"xl/worksheets/sheet$sheetIndex.xml")
          wsEntry.setMethod(ZipEntry.DEFLATED)
          wsEntry.setTime(0L) // deterministic archive (XlsxWriter's convention)
          zip.putNextEntry(wsEntry)

          // Header with dimension
          writeWorksheetHeader(
            zip,
            dimensions.flatMap(_.lift(sheetIndex - 1)).getOrElse(bounds.dimension)
          )

          // Body from temp file
          JFiles.copy(tempBodyFile, zip)

          // Footer
          writeWorksheetFooter(zip)

          zip.closeEntry()
        }

        // 3. Emit the SST accumulated during phase 1 (GH-223)
        sst.foreach(writeSharedStringsSync(zip, _, config))
        writeCellMetadataSync(zip, metadata, config)
      finally zip.close()
    }

  // Helper: Write static OOXML parts (multiple sheets) for streaming writes
  private def writeStaticPartsMultiSync(
    zip: ZipOutputStream,
    sheets: Seq[(String, Int)],
    config: com.tjclp.xl.ooxml.WriterConfig,
    hasSharedStrings: Boolean,
    hasCellMetadata: Boolean
  ): Unit =
    import com.tjclp.xl.ooxml.*
    import com.tjclp.xl.addressing.SheetName

    val contentTypes = ContentTypes
      .forSheetIndices(
        sheetIndices = sheets.map(_._2),
        hasStyles = true,
        hasSharedStrings = hasSharedStrings
      )
      .withSheetMetadataOverride(Option.when(hasCellMetadata)(SheetMetadataPart.defaultPath))
    val rootRels = Relationships.root()
    val workbookRels = Relationships.workbook(
      sheetCount = sheets.size,
      hasStyles = true,
      hasSharedStrings = hasSharedStrings
    )
    val registeredRels = withCellMetadataRelationship(workbookRels, hasCellMetadata)

    val sheetRefs = sheets.map { case (name, idx) =>
      SheetRef(SheetName.unsafe(name), idx, s"rId$idx")
    }
    val ooxmlWb = OoxmlWorkbook(sheets = sheetRefs)
    val styles = OoxmlStyles.minimal

    writePartSync(zip, "[Content_Types].xml", contentTypes.toXml, config)
    writePartSync(zip, "_rels/.rels", rootRels.toXml, config)
    writePartSync(zip, "xl/workbook.xml", ooxmlWb.toXml, config)
    writePartSync(zip, "xl/_rels/workbook.xml.rels", registeredRels.toXml, config)
    writePartSync(zip, "xl/styles.xml", styles.toXml, config)

  // ========== ExcelR Implementation (Explicit Error Channel) ==========

  /** Read workbook with explicit error result */
  def readR(path: Path): F[XLResult[Workbook]] =
    Sync[F].blocking(WorkbookFile.read(path, XlsxReader.ReaderConfig.default).map(_.workbook))

  /** Write workbook with explicit error result */
  def writeR(wb: Workbook, path: Path): F[XLResult[Unit]] =
    writeWithR(wb, path, com.tjclp.xl.ooxml.WriterConfig.default)

  /** Write workbook with explicit error result and custom configuration */
  def writeWithR(
    wb: Workbook,
    path: Path,
    config: com.tjclp.xl.ooxml.WriterConfig
  ): F[XLResult[Unit]] =
    Sync[F].blocking(WorkbookFile.write(wb, path, config).map(_ => ()))

  /** Stream rows with explicit error channel */
  def readStreamR(path: Path): Stream[F, Either[XLError, RowData]] =
    readStream(path)
      .map(Right(_))
      .handleErrorWith(e => Stream.emit(Left(XLError.IOError(e.getMessage))))

  /** Stream rows from specific sheet by name with explicit error channel */
  def readSheetStreamR(path: Path, sheetName: String): Stream[F, Either[XLError, RowData]] =
    readSheetStream(path, sheetName)
      .map(Right(_))
      .handleErrorWith(e => Stream.emit(Left(XLError.IOError(e.getMessage))))

  /** Stream rows from specific sheet by index with explicit error channel */
  def readStreamByIndexR(path: Path, sheetIndex: Int): Stream[F, Either[XLError, RowData]] =
    readStreamByIndex(path, sheetIndex)
      .map(Right(_))
      .handleErrorWith(e => Stream.emit(Left(XLError.IOError(e.getMessage))))

  /** Streaming write with explicit error channel */
  def writeStreamR(
    path: Path,
    sheetName: String,
    sheetIndex: Int = 1,
    config: com.tjclp.xl.ooxml.WriterConfig = com.tjclp.xl.ooxml.WriterConfig.default,
    dimension: Option[CellRange] = None
  ): Pipe[F, RowData, Either[XLError, Unit]] =
    rows =>
      writeStream(path, sheetName, sheetIndex, config, dimension)(rows)
        .map(_ => Right(()))
        .handleErrorWith(e => Stream.emit(Left(XLError.IOError(e.getMessage))))

  /** Write multiple sheets with explicit error channel */
  def writeStreamsSeqR(
    path: Path,
    sheets: Seq[(String, Stream[F, RowData])],
    config: com.tjclp.xl.ooxml.WriterConfig = com.tjclp.xl.ooxml.WriterConfig.default
  ): F[XLResult[Unit]] =
    writeStreamsSeq(path, sheets, config)
      .map(Right(_))
      .handleErrorWith(e => Async[F].pure(Left(XLError.IOError(e.getMessage))))

  // ========== Private Helpers ==========

  // Helper: Convert Sheet to RowData stream
  private def streamSheet(sheet: Sheet): Stream[F, RowData] =
    val rowMap = sheet.cells.iterator.toVector
      .groupBy(_.ref.row.index1) // Group by 1-based row
      .view
      .mapValues { cells =>
        cells.map(c => c.ref.col.index0 -> c.value).toMap
      }
      .toMap

    Stream.emits(rowMap.toSeq.sortBy(_._1)).map { case (rowIdx, cellMap) =>
      RowData(rowIdx, cellMap)
    }

object ExcelIO:

  /**
   * The config [[ExcelIO.writeWorkbookStream]] writes `wb` with — the SAX/StAX backend forced — or
   * the refusal of a workbook without a sheet. Shared with a caller that serialises the same way
   * under its own guard (the CLI's reporting write), so the two cannot drift.
   */
  private[xl] def workbookStreamConfig(
    wb: Workbook,
    config: com.tjclp.xl.ooxml.WriterConfig
  ): Either[IllegalArgumentException, com.tjclp.xl.ooxml.WriterConfig] =
    if wb.sheets.isEmpty then
      Left(new IllegalArgumentException("Workbook must have at least one sheet"))
    else Right(config.copy(backend = com.tjclp.xl.ooxml.XmlBackend.SaxStax))

  /** Create default ExcelIO instance */
  def instance[F[_]: Async]: ExcelIO[F] = new ExcelIO[F](_ => Async[F].unit)

  /** Create ExcelIO with custom warning handler */
  def withWarnings[F[_]: Async](handler: XlsxReader.Warning => F[Unit]): ExcelIO[F] =
    new ExcelIO[F](handler)

  /**
   * Create ExcelIO whose streaming writers spill into `dir` instead of `java.io.tmpdir`.
   *
   * Shorthand for `instance[F].withSpillDir(dir)`; chain [[ExcelIO.withSpillDir]] off
   * [[withWarnings]] to combine it with a warning handler.
   */
  def withSpillDir[F[_]: Async](dir: Path): ExcelIO[F] =
    instance[F].withSpillDir(dir)
