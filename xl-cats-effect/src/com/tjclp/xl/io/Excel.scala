package com.tjclp.xl.io

import cats.effect.Async
import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.api.Workbook
import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.OutputFileMode
import com.tjclp.xl.ooxml.metadata.LightMetadata
import com.tjclp.xl.ooxml.style.WorkbookStyles
import fs2.Stream
import java.nio.file.Path

/**
 * Row-level streaming data for efficient processing.
 *
 * @param rowIndex
 *   1-based row number
 * @param cells
 *   0-based column index → value
 * @param cellStyles
 *   0-based column index → index into the SOURCE workbook's cellXfs, as readers produce it; ignored
 *   by the unstyled writers (`writeStream`, `writeStreamWithAutoDetect`), which emit no style table
 *   it could index. To style cells, write [[StyledRowData]] through `writeStreamStyled` /
 *   `writeStreamStyledWithAutoDetect`.
 */
case class RowData(
  rowIndex: Int,
  cells: Map[Int, CellValue],
  cellStyles: Map[Int, Int] = Map.empty
)

/**
 * Row data with style information for the styled streaming writers (`writeStreamStyled`,
 * `writeStreamStyledWithAutoDetect`), which emit `s="N"` attributes on cells.
 *
 * @param rowIndex
 *   1-based row number
 * @param cells
 *   0-based column index → value
 * @param cellStyles
 *   0-based column index → index into the `styles` table passed to the Styled writer; the writer
 *   remaps it to the emitted cellXf, and an index outside the table leaves the cell unstyled
 */
case class StyledRowData(
  rowIndex: Int,
  cells: Map[Int, CellValue],
  cellStyles: Map[Int, Int] = Map.empty
):
  /** Convert to RowData (preserves style info) */
  def toRowData: RowData = RowData(rowIndex, cells, cellStyles)

object StyledRowData:
  /**
   * Create from RowData, copying its `cellStyles` as they are. A reader's RowData carries SOURCE
   * cellXf indices, not indices into a Styled writer's `styles` table: remap them (or clear them)
   * before writing, or the cells take whatever table entry the numbers happen to name.
   */
  def fromRowData(row: RowData): StyledRowData =
    StyledRowData(row.rowIndex, row.cells, row.cellStyles)

/**
 * Excel algebra for pure functional XLSX operations.
 *
 * Provides both in-memory and streaming APIs:
 *   - read/write: Load entire workbook into memory (good for <10k rows)
 *   - readStream/writeStream: Constant-memory streaming (good for 100k+ rows)
 *
 * Type parameter F[_] is the effect type (typically cats.effect.IO).
 */
trait Excel[F[_]]:

  /**
   * Read entire workbook into memory.
   *
   * Good for: Small files (<10k rows), random access, complex transformations Memory: O(n) where n =
   * total cells
   */
  def read(path: Path): F[Workbook]

  /**
   * Read workbook from XLSX file with custom configuration.
   *
   * Allows control over security limits (max size, compression ratio, etc).
   *
   * @param config
   *   Reader configuration. Use ReaderConfig.permissive to disable all limits.
   */
  def readWith(path: Path, config: com.tjclp.xl.ooxml.XlsxReader.ReaderConfig): F[Workbook]

  /**
   * Write workbook to XLSX file.
   *
   * Good for: Small workbooks, complete data available Memory: O(n) where n = total cells
   */
  def write(wb: Workbook, path: Path): F[Unit]

  /**
   * Write workbook to XLSX file with custom configuration.
   *
   * Allows control over compression (DEFLATED/STORED), SST policy, and XML formatting.
   *
   * Example:
   * {{{
   * // Debug mode (uncompressed, readable)
   * excel.writeWith(workbook, path, WriterConfig.debug)
   *
   * // Custom compression
   * excel.writeWith(workbook, path, WriterConfig(
   *   compression = Compression.Stored,
   *   sstPolicy = SstPolicy.Always
   * ))
   * }}}
   */
  def writeWith(wb: Workbook, path: Path, config: com.tjclp.xl.ooxml.WriterConfig): F[Unit]

  /**
   * Stream rows from first sheet.
   *
   * Good for: Large files (>10k rows), sequential processing, aggregations. Memory is independent
   * of emitted row count, apart from shared strings and active shared-formula groups.
   *
   * Shared formulas are expanded in one pass when the master appears before its dependents. A
   * dependent with no active master remains formula-shaped as `#REF!` with its cached value
   * preserved. This includes the spec-legal case where a dependent physically precedes its master;
   * use `read` for order-independent two-pass handling.
   *
   * Example:
   * {{{
   * excel.readStream(path)
   *   .filter(_.rowIndex > 1)  // Skip header
   *   .map(transformRow)
   *   .compile
   *   .toList
   * }}}
   */
  def readStream(path: Path): Stream[F, RowData]

  /**
   * Stream rows from specific sheet by name.
   *
   * Good for: Processing a specific sheet in a multi-sheet workbook. The shared-formula ordering
   * constraint documented on `readStream` also applies.
   */
  def readSheetStream(path: Path, sheetName: String): Stream[F, RowData]

  /**
   * Stream rows from specific sheet by index (1-based).
   *
   * Good for: Processing sheets by position rather than name. The shared-formula ordering
   * constraint documented on `readStream` also applies.
   *
   * Example:
   * {{{
   * // Read second sheet
   * excel.readStreamByIndex(path, 2).compile.toList
   * }}}
   */
  def readStreamByIndex(path: Path, sheetIndex: Int): Stream[F, RowData]

  /**
   * Streaming write with constant O(1) memory using fs2-data-xml.
   *
   * Uses XML event streaming - never materializes full dataset. Can write unlimited rows with ~50MB
   * memory overhead.
   *
   * Dynamic-array anchors retain their kind through generated XLDAPR metadata. Input is consumed
   * once into temporary worksheet XML before ZIP assembly; temporary disk use grows with worksheet
   * size (configurable via `ExcelIO.withSpillDir`). No source-package metadata travels in RowData.
   *
   * Good for: Very large files (100k+ rows), memory-constrained environments Memory: O(1) constant
   * (~50MB regardless of file size)
   *
   * @param path
   *   Output file path
   * @param sheetName
   *   Display name for the sheet (shown in Excel tab)
   * @param sheetIndex
   *   1-based sheet index (determines internal filename: sheet1.xml, sheet2.xml, etc.)
   *
   * Example:
   * {{{
   * Stream.range(0, 1000000)
   *   .map(i => RowData(i, Map(0 -> CellValue.Number(i))))
   *   .through(excel.writeStream(path, "BigData", sheetIndex = 1))
   *   .compile
   *   .drain
   * }}}
   */
  def writeStream(
    path: Path,
    sheetName: String,
    sheetIndex: Int = 1,
    config: com.tjclp.xl.ooxml.WriterConfig = com.tjclp.xl.ooxml.WriterConfig.default,
    dimension: Option[CellRange] = None
  ): fs2.Pipe[F, RowData, Unit]

  /**
   * Write multiple sheets sequentially with constant memory.
   *
   * Streams each sheet in order - never materializes full datasets. Memory usage is constant
   * regardless of total row count across all sheets.
   *
   * @param path
   *   Output file path
   * @param sheets
   *   Sequence of (sheet name, rows) tuples. Sheets are auto-indexed 1, 2, 3...
   * @param config
   *   Writer configuration (compression, prettyPrint). Defaults to production settings.
   *
   * Example:
   * {{{
   * excel.writeStreamsSeq(
   *   path,
   *   Seq(
   *     "Sales" -> salesRows,      // 100k rows
   *     "Inventory" -> invRows,    // 100k rows
   *     "Summary" -> summaryRows   // 1k rows
   *   )
   * ).void
   * // Memory: O(1) constant (~50MB for 201k total rows)
   * }}}
   */
  def writeStreamsSeq(
    path: Path,
    sheets: Seq[(String, Stream[F, RowData])],
    config: com.tjclp.xl.ooxml.WriterConfig = com.tjclp.xl.ooxml.WriterConfig.default
  ): F[Unit]

  // ===== Lightweight Metadata Operations =====

  /**
   * Load workbook styles for number format resolution in streaming mode.
   *
   * Parses only xl/styles.xml (~0.2-1.5MB). O(1) time regardless of worksheet size. Use with
   * streaming reads to resolve number formats per cell:
   * {{{
   * excel.loadStyles(path).flatMap { styles =>
   *   excel.readStream(path).map { row =>
   *     row.cellStyles.view.mapValues(sid =>
   *       styles.styleAt(sid).map(_.numFmt).getOrElse(NumFmt.General)
   *     )
   *   }.compile.toVector
   * }
   * }}}
   */
  def loadStyles(path: Path): F[WorkbookStyles]

  /**
   * Read workbook metadata only (no cell data). Instant for any file size.
   *
   * Parses workbook.xml for sheet names and defined names, and extracts dimension elements from
   * worksheets without loading cell data. Typically completes in <100ms regardless of file size.
   *
   * Good for: Sheet listing, defined names, dimension queries Memory: O(sheets) - constant per
   * sheet, no cell data
   *
   * Example:
   * {{{
   * excel.readMetadata(path).map { meta =>
   *   meta.sheets.foreach(s => println(s"${s.name}: ${s.dimension}"))
   * }
   * }}}
   */
  def readMetadata(path: Path): F[LightMetadata]

  /**
   * Read dimension from specific worksheet (1-based index). Instant for any file size.
   *
   * Parses only the <dimension ref="..."> element from the worksheet XML using SAX, stopping at
   * <sheetData>. Typically completes in <10ms per sheet.
   *
   * Note: Dimension element may be inaccurate in some Excel files. Use streaming scan for accurate
   * bounds when needed.
   *
   * @param sheetIndex
   *   1-based sheet index
   * @return
   *   CellRange if dimension element exists, None otherwise
   */
  def readDimension(path: Path, sheetIndex: Int): F[Option[CellRange]]

/**
 * Excel algebra with explicit error channels (pure error handling).
 *
 * Similar to Excel[F] but returns XLResult[A] explicitly instead of raising errors. Enables pure
 * functional error handling without exceptions in the effect type.
 *
 * Usage:
 * {{{
 *   val excel: ExcelR[IO] = ExcelIO.instance
 *   excel.readR(path).flatMap {
 *     case Right(wb) => // Success
 *     case Left(err) => // Handle error
 *   }
 * }}}
 */
trait ExcelR[F[_]]:

  /** Read workbook with explicit error result */
  def readR(path: Path): F[XLResult[Workbook]]

  /** Write workbook with explicit error result */
  def writeR(wb: Workbook, path: Path): F[XLResult[Unit]]

  /** Write workbook with explicit error result and custom configuration */
  def writeWithR(
    wb: Workbook,
    path: Path,
    config: com.tjclp.xl.ooxml.WriterConfig
  ): F[XLResult[Unit]]

  /**
   * Stream rows with explicit error channel.
   *
   * Each row is wrapped in Either[XLError, RowData]. On structural parse failure, emits Left
   * followed by stream termination.
   */
  def readStreamR(path: Path): Stream[F, Either[XLError, RowData]]

  /** Stream rows from specific sheet by name with explicit error channel */
  def readSheetStreamR(path: Path, sheetName: String): Stream[F, Either[XLError, RowData]]

  /** Stream rows from specific sheet by index with explicit error channel */
  def readStreamByIndexR(path: Path, sheetIndex: Int): Stream[F, Either[XLError, RowData]]

  /** Streaming write with explicit error channel */
  def writeStreamR(
    path: Path,
    sheetName: String,
    sheetIndex: Int = 1,
    config: com.tjclp.xl.ooxml.WriterConfig = com.tjclp.xl.ooxml.WriterConfig.default,
    dimension: Option[CellRange] = None
  ): fs2.Pipe[F, RowData, Either[XLError, Unit]]

  /** Write multiple sheets with explicit error channel */
  def writeStreamsSeqR(
    path: Path,
    sheets: Seq[(String, Stream[F, RowData])],
    config: com.tjclp.xl.ooxml.WriterConfig = com.tjclp.xl.ooxml.WriterConfig.default
  ): F[XLResult[Unit]]

object Excel:
  /** Summon Excel instance from implicit scope */
  def apply[F[_]](using excel: Excel[F]): Excel[F] = excel

  /** Create ExcelIO interpreter for cats-effect IO */
  def forIO: Excel[cats.effect.IO] = ExcelIO.instance

  // ===== Easy Mode API (synchronous, for scripts/REPL) =====

  import cats.effect.{IO, Sync}
  import cats.effect.unsafe.implicits.global
  import com.tjclp.xl.error.XLException
  import com.tjclp.xl.ooxml.metadata.WorkbookMetadataReader
  import com.tjclp.xl.sheets.Sheet
  import java.nio.file.{Files, Paths, StandardCopyOption}

  private lazy val excel = ExcelIO.instance[IO]

  /**
   * Read workbook from file path (Easy Mode).
   *
   * @param path
   *   File path (string)
   * @return
   *   Workbook
   * @throws XLException
   *   if workbook cannot be parsed
   * @throws java.io.IOException
   *   if file cannot be read
   */
  def read(path: String): Workbook =
    excel.read(Paths.get(path)).unsafeRunSync()

  /** Experimental values-only XLSB import. See [[ExcelIO.readXlsbValues]]. */
  def readXlsbValues(path: String): XLResult[Workbook] =
    excel.readXlsbValues(Paths.get(path)).unsafeRunSync()

  /** Read a binary workbook with its source package for editing. */
  def readXlsb(path: String): XLResult[Workbook] =
    excel.readXlsb(Paths.get(path)).unsafeRunSync()

  /** Save a binary workbook, publishing the result after validation. */
  def writeXlsb(workbook: Workbook, path: String): XLResult[Unit] =
    excel.writeXlsb(workbook, Paths.get(path)).unsafeRunSync()

  /**
   * Read one sheet by name (Easy Mode, GH-589): `Excel.read(path)` followed by the lookup a script
   * would otherwise spell as `wb(name)` — the WHOLE workbook is loaded, then one sheet is selected
   * (for a large file, `ExcelIO.readSheetStream` reads one sheet in constant memory). Returns the
   * `XLResult` the rest of the sync surface returns (GH-615), so `orExit(Excel.readSheet(path,
   * name))` is the script shape: a `Left(SheetNotFound(sheet, available))` carries every available
   * sheet — its message lists them and its `candidates` ("did you mean") name the nearest, which
   * `orExit` prints the way `xl -s` does — and a read that fails with a domain error (`IOError`,
   * `ParseError`, `SecurityError`: a missing, corrupt or over-limit file) is `Left` of that error
   * rather than the exception `read` throws. The name is matched as `Workbook.apply(SheetName)` and
   * the CLI's `-s` match it (#752): the exact spelling first, else the one sheet equal to it
   * ignoring case, so `"data"` reads the tab `Data`. The returned sheet is detached from its
   * workbook: a cross-sheet formula needs `read` and `wb.evaluateFormula`.
   *
   * @param path
   *   File path (string)
   * @param sheet
   *   Sheet name, in any case
   * @return
   *   the sheet, or `SheetNotFound(sheet, available)` (code `SHEET_NOT_FOUND`), or the read's own
   *   domain error
   * @throws java.io.IOException
   *   if the file cannot be read for a reason the reader did not classify
   */
  def readSheet(path: String, sheet: String): XLResult[Sheet] =
    val loaded: XLResult[Workbook] =
      try Right(read(path))
      catch case e: XLException => Left(e.error)
    loaded.flatMap { wb =>
      // A string no tab could carry names no sheet: the same SheetNotFound as a missing tab
      SheetName(sheet).toOption
        .toRight(XLError.SheetNotFound(sheet, wb.sheets.map(_.name.value)))
        .flatMap(wb(_))
    }

  /**
   * Read workbook metadata only — sheet names, visibility and dimensions, defined names, the date
   * system — without loading a single cell (Easy Mode, GH-589). Parses `workbook.xml` and each
   * worksheet's `<dimension>` element; instant on files of any size, so a script can decide what to
   * read (or stream) before it reads anything. The parts it inflates are held to the same ZIP-bomb
   * limits as `Excel.read` (`XlsxReader.ReaderConfig.default`: 100 MB, 100:1).
   *
   * @param path
   *   File path (string)
   * @throws XLException
   *   if the package cannot be opened, its workbook part parsed, or a part exceeds the limits
   *   (`IOError`, `ParseError`, `SecurityError`)
   */
  def readMetadata(path: String): LightMetadata =
    WorkbookMetadataReader.read(Paths.get(path)).fold(e => throw XLException(e), identity)

  /**
   * Write workbook to file path (Easy Mode).
   *
   * @param workbook
   *   Workbook to write
   * @param path
   *   File path (string)
   * @throws java.io.IOException
   *   if file cannot be written
   */
  def write(workbook: Workbook, path: String): Unit =
    excel.write(workbook, Paths.get(path)).unsafeRunSync()

  /**
   * Write workbook result to file path (Easy Mode).
   *
   * Convenience overload that handles XLResult[Workbook] directly.
   *
   * @param result
   *   XLResult[Workbook] to write (calls .unsafe internally)
   * @param path
   *   File path (string)
   * @throws XLException
   *   if result is Left (contains error)
   * @throws java.io.IOException
   *   if file cannot be written
   */
  def write(result: XLResult[Workbook], path: String): Unit =
    write(result.fold(e => throw XLException(e), identity), path)

  /**
   * Modify workbook in-place (Easy Mode: read → transform → write).
   *
   * Uses atomic file replacement to avoid ZIP corruption.
   *
   * @param path
   *   File path (string)
   * @param f
   *   Transformation function
   * @throws XLException
   *   if workbook cannot be parsed
   * @throws java.io.IOException
   *   if file cannot be read/written
   */
  def modify(path: String)(f: Workbook => Workbook): Unit =
    replaceAtomically(Paths.get(path))(wb => IO(f(wb)))

  /**
   * Modify workbook in-place with a fallible transform (Easy Mode, GH-589): the `XLResult` twin of
   * [[modify]], for the common script shape `wb.update(name, …)` whose result would otherwise need
   * an `.unsafe` inside the lambda. A `Left` throws [[com.tjclp.xl.error.XLException]] BEFORE any
   * scratch file exists, so the target is untouched (byte-identical) and nothing is left behind.
   *
   * Uses the same atomic file replacement as [[modify]].
   *
   * @param path
   *   File path (string)
   * @param f
   *   Transformation returning `XLResult[Workbook]`
   * @throws XLException
   *   if `f` returns `Left`, or if the workbook cannot be parsed
   * @throws java.io.IOException
   *   if file cannot be read/written
   */
  def modifyR(path: String)(f: Workbook => XLResult[Workbook]): Unit =
    replaceAtomically(Paths.get(path))(wb => IO.fromEither(f(wb).left.map(XLException(_))))

  /** read → transform → write to a sibling temp file → atomic move; the transform runs first. */
  private def replaceAtomically(targetPath: Path)(transform: Workbook => IO[Workbook]): Unit =
    val result = for
      wb <- excel.read(targetPath)
      modified <- transform(wb)
      parent = Option(targetPath.getParent).getOrElse(Paths.get("."))
      tempFile <- Sync[IO].delay(Files.createTempFile(parent, ".xl-modify-", ".tmp"))
      writeResult <- excel.write(modified, tempFile).attempt
      _ <- writeResult match
        case scala.util.Right(_) =>
          Sync[IO].delay {
            OutputFileMode.prepare(tempFile, targetPath) // GH-868: keep the file's mode
            Files.move(
              tempFile,
              targetPath,
              StandardCopyOption.REPLACE_EXISTING,
              StandardCopyOption.ATOMIC_MOVE
            )
          }
        case scala.util.Left(err) =>
          Sync[IO].delay(Files.deleteIfExists(tempFile)) >>
            IO.raiseError(err)
    yield ()
    result.unsafeRunSync()
