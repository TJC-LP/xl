package com.tjclp.xl.ooxml

import scala.xml.*
import java.io.{
  ByteArrayInputStream,
  ByteArrayOutputStream,
  FileOutputStream,
  InputStream,
  OutputStream
}
import java.util.zip.{ZipEntry, ZipFile, ZipInputStream, ZipOutputStream}
import java.nio.file.{Files, Path, Paths, StandardCopyOption}
import java.nio.charset.StandardCharsets
import scala.collection.immutable.{ArraySeq, BitSet}
import scala.collection.mutable
import scala.util.{Failure, Success, Try, Using}
import com.tjclp.xl.api.{CellStore, Sheet, Workbook, CellValue}
import com.tjclp.xl.cells.{ArrayMode, FormulaKind}
import com.tjclp.xl.drawings.ImageFormat
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.context.{ModificationTracker, SourceContent, SourceContext}
import com.tjclp.xl.platform.Sha256
import com.tjclp.xl.richtext.RichText
import com.tjclp.xl.styles.{Border, Color, Fill}
import com.tjclp.xl.tables.TableSpec
import com.tjclp.xl.ooxml.chart.{ChartCaches, OoxmlChart}
import com.tjclp.xl.ooxml.drawing.{DrawingReader, OoxmlDrawing}
import com.tjclp.xl.ooxml.worksheet.{
  buildHyperlinksElem,
  collectHyperlinks,
  sourceRangeHyperlinks,
  hyperlinkRelIds,
  hyperlinkTargets,
  unmodeledHyperlinksElem
}

// Re-export writer config types for backward compatibility
export writer.{
  SstPolicy,
  Compression,
  FormulaInjectionPolicy,
  XmlBackend,
  WriterConfig,
  OutputTarget,
  OutputPath,
  OutputStreamTarget
}

// Import for internal use
import writer.*

/**
 * Unified XLSX writer with intelligent surgical modification.
 *
 * Single code path that automatically optimizes based on context:
 *   - **With source** (read → modify → write): Surgical mode
 *     - Clean → verbatim copy (11x faster)
 *     - Partially modified → regenerate changed, copy unchanged (2-5x faster)
 *     - Fully modified → regenerate all with style preservation
 *   - **Without source** (create → write): Full regeneration (standard path)
 *
 * The writer transparently chooses the optimal strategy - users don't need to decide.
 *
 * **Key Features**:
 *   - Preserves unknown parts (charts, comments, drawings)
 *   - Preserves differential formats (dxfs) for conditional formatting
 *   - Byte-identical copies for unmodified sheets
 *   - RichText in SharedStrings (not inlined)
 *   - Row-level style preservation
 *   - Excel compression level matching (defS = level 1)
 */
object XlsxWriter:

  /** Write workbook to XLSX file with default configuration */
  def write(workbook: Workbook, outputPath: Path): XLResult[Unit] =
    writeWith(workbook, outputPath, WriterConfig())

  /**
   * Write workbook to XLSX file with custom configuration.
   *
   * **Surgical Modification**: Automatically uses hybrid strategy when workbook has SourceContext:
   *   - Clean workbook → verbatim copy (11x faster)
   *   - Partially modified → regenerate changed parts, preserve rest (2-5x faster)
   *   - No SourceContext → full regeneration (current behavior)
   */
  def writeWith(
    workbook: Workbook,
    outputPath: Path,
    config: WriterConfig = WriterConfig()
  ): XLResult[Unit] =
    writeToTarget(workbook, OutputPath(outputPath), config).map(_ => ())

  /**
   * Internal dispatch: Choose write strategy based on SourceContext.
   *
   * Strategy selection:
   *   1. SourceContext + clean → verbatim copy (fastest), whatever the target
   *   2. File target with source → atomic temp file + rename (prevents corruption)
   *   3. All other cases → unified write (surgical if source available, else full regeneration)
   *
   * Unified write automatically optimizes:
   *   - With source: regenerate modified, copy unmodified (surgical)
   *   - Without source: regenerate all (graceful degradation)
   *
   * **Atomic Write Safety**: When writing to a file with SourceContext (surgical mode), we always
   * write to a temp file first, then atomically rename. This prevents:
   *   - Corruption when source == destination (chained writes)
   *   - Partial writes on failure leaving broken files
   */
  private def writeToTarget(
    workbook: Workbook,
    target: OutputTarget,
    config: WriterConfig
  ): XLResult[WriteReport] =
    if workbook.sourceContext.exists(_.xlsb.nonEmpty) then
      Left(
        XLError.UnsupportedCapability(
          "write XLSX",
          "conversion from XLSB",
          "Use the binary writer to preserve the package or readXlsbValues for a values-only export"
        )
      )
    else if workbook.sheets.exists(_.cells.hasOpaqueBinaryFormulas) then
      Left(XmlFormulaOutput.unsupported)
    else
      workbook.sheets
        .foldLeft[XLResult[Unit]](Right(())) { (result, sheet) =>
          result.flatMap(_ => com.tjclp.xl.charts.SparklineGroup.validate(sheet.sparklineGroups))
        }
        .flatMap(_ => writeXmlWorkbook(workbook, target, config))

  private def writeXmlWorkbook(
    workbook: Workbook,
    target: OutputTarget,
    config: WriterConfig
  ): XLResult[WriteReport] =
    try
      val escapeFormulas = formulaEscapingRequested(config)
      // GH-243: serialize DateTime cells with the workbook's date system before any write path.
      val dated = withDates1904Normalized(workbook)
      // GH-470: reconcile untracked structural edits (copy(sheets = ...) reductions/additions,
      // copy(metadata = ...) defined-name drift) into the context BEFORE strategy dispatch — a
      // clean-looking context would otherwise verbatim-copy the SOURCE structure, shipping
      // sheets the caller removed and dropping sheets the caller appended.
      val normalized = dated.sourceContext match
        case Some(ctx) => dated.copy(sourceContext = Some(ctx.reconciledWith(dated)))
        case None => dated

      normalized.sourceContext match
        case Some(ctx)
            if ctx.isClean && !escapeFormulas &&
              !(config.compactSharedStrings && sourceHasSharedStringOrphans(ctx)) =>
          // Clean workbook → verbatim copy (ultra-fast), to a file or a stream alike (GH-516)
          copyVerbatim(ctx, target)
          Right(WriteReport.empty)

        case Some(ctx) =>
          // GH-785: refused before any byte is written
          PhoneticXml.check(normalized).flatMap(_ => keptSheetNameClash(normalized, ctx)).map { _ =>
            // Surgical mode with source: use atomic temp file to prevent corruption
            target match
              case OutputPath(destPath) =>
                writeAtomically(normalized, Some(ctx), destPath, config)
              case _ =>
                unifiedWrite(normalized, normalized.sourceContext, target, config)
          }

        case None =>
          // No source context: safe to write directly (no surgical preservation)
          PhoneticXml.check(normalized).map(_ => unifiedWrite(normalized, None, target, config))

    catch
      case e: com.tjclp.xl.error.XLException => Left(e.error)
      case e: Exception => Left(XLError.IOError(s"Failed to write XLSX: ${e.getMessage}"))

  /**
   * GH-785: sheet names are unique across `<sheets>`, compared case-insensitively (ECMA-376 Part 1,
   * §18.2.19). The model does not hold the source's chartsheet, dialog sheet and macro sheet
   * entries the write keeps, so a model sheet named like one is [[XLError.DuplicateSheet]].
   */
  private def keptSheetNameClash(workbook: Workbook, ctx: SourceContext): XLResult[Unit] =
    val (_, _, rels, preserved) = parsePreservedStructure(ctx.content)
    preserved
      .flatMap { wb =>
        val mask = SheetKinds.worksheetMask(wb.sheets, rels.getOrElse(Relationships.empty))
        wb.sheets.zip(mask).collectFirst {
          case (ref, false)
              if workbook.sheets.exists(_.name.value.equalsIgnoreCase(ref.name.value)) =>
            ref
        }
      }
      .fold[XLResult[Unit]](Right(()))(ref => Left(XLError.DuplicateSheet(ref.name.value)))

  /**
   * Re-express DateTime cells as raw serial Numbers using the workbook's date system (GH-243).
   *
   * The cell emitters (OoxmlCell/OoxmlWorksheet/DirectSaxEmitter) convert any remaining DateTime
   * values with the default 1900 epoch, so for 1904-system workbooks the conversion must happen
   * here, once, before dispatching to any write path. No-op for 1900-system workbooks (the
   * emitters' inline conversion is identical) and for workbooks without DateTime cells — in
   * particular, freshly read workbooks store date serials as Numbers, so surgical-write
   * modification tracking is unaffected.
   */
  private def withDates1904Normalized(workbook: Workbook): Workbook =
    if !workbook.metadata.date1904 then workbook
    else
      // the store visits only the rows holding a DateTime and returns the sheet's own store when
      // there is none (#891)
      val dateTimes = CellStore.tagBit(CellStore.TagDateTime)
      val normalizedSheets = workbook.sheets.map { sheet =>
        val cells = sheet.cells.transformValues(dateTimes) {
          case CellValue.DateTime(dt) =>
            CellValue.Number(BigDecimal(CellValue.dateTimeToExcelSerial(dt, date1904 = true)))
          case other => other
        }
        if cells eq sheet.cells then sheet else sheet.copy(cells = cells)
      }
      workbook.copy(sheets = normalizedSheets)

  /**
   * Write to file atomically via temp file + rename.
   *
   * This prevents corruption when:
   *   - Source and destination are the same file (chained writes)
   *   - Write fails partway through (partial file corruption)
   *
   * Process:
   *   1. Create temp file in same directory as destination
   *   2. Write complete XLSX to temp file
   *   3. Atomically rename temp → destination
   *   4. Clean up temp file on failure — in `finally`, so an `Error` (an `OutOfMemoryError` while
   *      serialising, which the CLI reports as a typed failure) leaves no `.xl-*.tmp` beside the
   *      destination either; a no-op after the successful move
   */
  private def writeAtomically(
    workbook: Workbook,
    sourceContext: Option[SourceContext],
    destPath: Path,
    config: WriterConfig
  ): WriteReport =
    val parent = Option(destPath.getParent).getOrElse(Path.of("."))
    val tempPath = Files.createTempFile(parent, ".xl-", ".tmp")

    try
      val report = unifiedWrite(workbook, sourceContext, OutputPath(tempPath), config)
      OutputFileMode.prepare(tempPath, destPath) // GH-868: umask mode, or the replaced file's
      try
        Files.move(
          tempPath,
          destPath,
          StandardCopyOption.REPLACE_EXISTING,
          StandardCopyOption.ATOMIC_MOVE
        )
      catch
        case e: java.nio.file.AtomicMoveNotSupportedException =>
          // Fallback for filesystems that don't support atomic move
          Files.move(tempPath, destPath, StandardCopyOption.REPLACE_EXISTING)
      report
    catch
      case e: Exception =>
        Files.deleteIfExists(tempPath)
        throw e
    finally Files.deleteIfExists(tempPath)

  private def formulaEscapingRequested(config: WriterConfig): Boolean =
    config.formulaInjectionPolicy == FormulaInjectionPolicy.Escape

  /**
   * The sheets a write regenerates (the rest ride verbatim). Escaping must be applied to every
   * text-bearing worksheet part — preserved sheets can contain dangerous inline strings or
   * shared-string references that would bypass WriterConfig.secure — and a metadata change or a
   * reorder regenerates them all.
   */
  private def regeneratedSheets(
    workbook: Workbook,
    tracker: ModificationTracker,
    config: WriterConfig
  ): Set[Int] =
    if formulaEscapingRequested(config) || tracker.modifiedMetadata || tracker.reorderedSheets then
      workbook.sheets.indices.toSet
    else tracker.modifiedSheets

  /** GH-714: the dynamic-array variants `sheets` hold (stops once every variant is found). */
  private def dynamicVariants(workbook: Workbook, sheets: Set[Int]): Set[ArrayMode.Dynamic] =
    sheets.iterator
      .flatMap(workbook.sheets.lift)
      .flatMap(_.cells.iterator)
      .map(_.value)
      .collect {
        case CellValue.Formula(_, _, FormulaKind.ArrayFormula(_, _, _, d: ArrayMode.Dynamic)) => d
      }
      .distinct
      .take(SheetMetadataPart.variantCount)
      .toSet

  /**
   * How a write ships xl/sharedStrings.xml: the table the regenerated sheets encode against,
   * whether it is written (false copies the source part verbatim), and the untouched sheets that
   * must be regenerated before the table can drop an entry (GH-768, compactSharedStrings).
   */
  private final case class SstPlan(
    sst: Option[SharedStrings],
    regenerate: Boolean,
    extraRegenerated: Set[Int] = Set.empty
  )

  /**
   * What a write decided that its caller may need to report — taken from the plan the write
   * actually used, so a report can never disagree with the bytes written.
   *
   * `cellMetadataDowngrade` (GH-714): the cell-metadata part the write could not extend, when the
   * sheets it regenerated hold dynamic arrays the plan allocated no `cm` for. That happens when the
   * source part is present but not readable XML: it is kept as it is (a second part would orphan
   * whatever else it holds, such as images-in-cells data), and those records are written without
   * `cm`, so Excel opens them as legacy CSE arrays (`{=...}`). None when nothing was lost —
   * including a relationship naming a missing part, whose part is generated at that target.
   */
  private[xl] final case class WriteReport(cellMetadataDowngrade: Option[String]) derives CanEqual

  private[xl] object WriteReport:
    val empty: WriteReport = WriteReport(None)

  /**
   * [[writeWith]], also returning the write's [[WriteReport]] (the CLI's warnings come from it).
   */
  private[xl] def writeWithReport(
    workbook: Workbook,
    outputPath: Path,
    config: WriterConfig
  ): XLResult[WriteReport] =
    writeToTarget(workbook, OutputPath(outputPath), config)

  /** [[writeToBytes]], also returning the write's [[WriteReport]]. */
  private[xl] def writeToBytesWithReport(
    workbook: Workbook,
    config: WriterConfig
  ): XLResult[(Array[Byte], WriteReport)] =
    val out = new SizedByteSink(archiveSizeEstimate(workbook))
    writeToTarget(workbook, OutputStreamTarget(out), config).map(report => (out.result(), report))

  /**
   * Copy the source archive verbatim to the target (for clean workbooks).
   *
   * Fast path optimization: When a workbook has no modifications, just copy the source archive
   * byte-for-byte instead of regenerating all XML. This is 10-11x faster than full regeneration.
   *
   * Handles edge case where source file == dest (no-op). In-memory sources (GH-412) verify the same
   * fingerprint before writing — a defense against contexts built over aliased arrays. A stream
   * target (GH-516: [[writeToBytes]]) receives the same bytes, so a clean read-back workbook
   * serialised to bytes is byte-identical to its source; the stream is the caller's and stays open.
   * On a fingerprint mismatch a file target is deleted; a stream target has already received the
   * bytes and the failure is the caller's signal to discard them.
   */
  private def copyVerbatim(ctx: SourceContext, target: OutputTarget): Unit =
    ctx.content.physical match
      case SourceContent.OnDisk(source) =>
        // #976: the source is recorded by its absolute path, so a target spelled relative to the
        // working directory must still be recognised as it. Decided on the real file when the
        // target exists (a symlink, a case variant or a hard link to the source is the source: the
        // copy would truncate it), else on the normalized absolute paths
        val sameFile = target.asPathOption.exists { t =>
          if Files.exists(t) then Files.isSameFile(t, source)
          else t.toAbsolutePath.normalize == source.toAbsolutePath.normalize
        }
        if !sameFile then
          val fingerprint = ctx.fingerprint
          val currentSize = Files.size(source)
          if currentSize != fingerprint.size then
            throw new IllegalStateException(
              s"Source file changed size since read (expected ${fingerprint.size} bytes, found $currentSize)"
            )

          val digest = Sha256.hasher()

          val bytesCopied = usingOrThrow(Using.Manager { use =>
            val in = use(Files.newInputStream(source))
            val out = target match
              case OutputPath(dest) => use(Files.newOutputStream(dest))
              case OutputStreamTarget(stream) => stream
            val buffer = new Array[Byte](8192)

            def loop(total: Long): Long =
              val read = in.read(buffer)
              if read == -1 then total
              else
                digest.update(buffer, 0, read)
                out.write(buffer, 0, read)
                loop(total + read)

            loop(0L)
          })

          val computedDigest = digest.digest()
          if !fingerprint.matches(bytesCopied, computedDigest) then
            target.asPathOption.foreach(Files.deleteIfExists)
            throw new IllegalStateException(
              "Source file changed since read; refusing to copy verbatim"
            )
      case SourceContent.InMemory(bytes) =>
        val arr = SourceContent.rawArray(bytes)
        if !ctx.fingerprint.matches(arr.length.toLong, Sha256.digest(arr)) then
          throw new IllegalStateException(
            "Source bytes changed since read; refusing to copy verbatim"
          )
        target match
          case OutputPath(dest) => Files.write(dest, arr)
          case OutputStreamTarget(stream) => stream.write(arr)

  /**
   * Canonical comment author: trimmed, whitespace-only → unauthored (GH-290).
   *
   * The trim happens ONCE at write time; the `<authors>` entry and the bold author-prefix run are
   * both built from this value, so `XlsxReader.stripAuthorPrefix` (which matches the stored author
   * against the first run) always strips the prefix and it never leaks into the comment text.
   */
  private def canonicalCommentAuthor(author: Option[String]): Option[String] =
    author.map(_.trim).filter(_.nonEmpty)

  /**
   * True when the comment text already leads with its own author-prefix run: the first run is
   * exactly the author name with an optional colon (any formatting; trailing newline/space
   * tolerated). Excel-authored comments carry such a run inside the text itself — read keeps it
   * because it doesn't match XL's canonical `Author:` + `\n` shape — so synthesizing our prefix on
   * top would duplicate the visible "Author:" line (GH-433).
   */
  private def hasLeadingAuthorPrefix(
    text: com.tjclp.xl.richtext.RichText,
    author: String
  ): Boolean =
    text.runs.headOption.exists { run =>
      val normalized = run.text.replace("\u00A0", " ").trim // Excel can emit nbsp
      normalized == author || normalized == s"$author:"
    }

  /**
   * Build per-sheet comment data for serialization: sheet index (0-based) -> comments to write.
   * Part paths are assigned separately — identity-mapped or freshly allocated above every
   * source-claimed number (GH-315) — never derived from the sheet index.
   */
  private[ooxml] def buildCommentsData(workbook: Workbook): Map[Int, OoxmlComments] =
    workbook.sheets.zipWithIndex.flatMap { case (sheet, idx) =>
      if sheet.comments.isEmpty then None
      else
        // Build author list (canonicalized, deduplicated and sorted for deterministic output)
        // Reserve index 0 for unauthored comments (empty string)
        val (authorSet, hasUnauthored) =
          sheet.comments.values.foldLeft((Set.empty[String], false)) {
            case ((existing, hasNone), comment) =>
              canonicalCommentAuthor(comment.author) match
                case Some(author) => (existing + author, hasNone)
                case None => (existing, true)
          }
        // Sort for deterministic output (Excel preserves insertion order; we choose determinism here)
        // to keep serialized files stable across runs.
        val realAuthors = authorSet.toVector.sorted
        val authors = if hasUnauthored then Vector("") ++ realAuthors else realAuthors

        val authorMap = authors.zipWithIndex.map { case (author, i) => author -> i }.toMap

        // Convert domain Comments to OOXML (sorted by ref for deterministic output)
        val ooxmlComments = sheet.comments.toVector.sortBy(_._1.toA1).map { case (ref, comment) =>
          val canonicalAuthor = canonicalCommentAuthor(comment.author)
          val authorId =
            canonicalAuthor.flatMap(authorMap.get).getOrElse(0) // Index 0 = "" for unauthored
          // Note: xr:uid GUIDs omitted for new comments (deterministic output)
          // GUIDs are optional per OOXML spec and only needed for revision tracking

          // Excel displays author as part of comment text (bold first run)
          val textWithAuthor = canonicalAuthor match
            case Some(author) if !hasLeadingAuthorPrefix(comment.text, author) =>
              // Prepend author name as bold run
              val authorRun = com.tjclp.xl.richtext.TextRun(
                s"$author:",
                Some(com.tjclp.xl.styles.font.Font.default.copy(bold = true))
              )
              // Prepend newline to the first run of comment text
              val textWithNewline = comment.text.runs.headOption match
                case Some(head) =>
                  // Create new TextRun with newline prepended
                  val tail = comment.text.runs.drop(1)
                  val textWithNewline = "\n" + head.text
                  val modifiedFirstRun = com.tjclp.xl.richtext.TextRun(
                    textWithNewline,
                    head.font,
                    head.rawRPrXml
                  )
                  com.tjclp.xl.richtext.RichText(Vector(authorRun, modifiedFirstRun) ++ tail)
                case None =>
                  // Empty comment text - just add author with newline
                  com.tjclp.xl.richtext.RichText(
                    Vector(
                      authorRun,
                      com.tjclp.xl.richtext.TextRun("\n")
                    )
                  )
              textWithNewline.copy(phonetics =
                comment.text.phonetics.map(
                  _.explicit(comment.text.toPlainText.length).shifted(authorRun.text.length + 1)
                )
              )
            case _ =>
              // Unauthored, or the text already leads with its own author-prefix run
              // (file-authored comment) — never synthesize a second prefix (GH-433).
              comment.text

          OoxmlComment(
            ref = ref,
            authorId = authorId,
            text = textWithAuthor,
            guid = None // Omit for deterministic output (GUIDs optional per spec)
          )
        }

        Some(idx -> OoxmlComments(authors, ooxmlComments))
    }.toMap

  /**
   * Build per-sheet table data for serialization.
   *
   * Table part identity is keyed to the SOURCE (GH-557): a table the source file holds keeps the
   * part number its source part had (`sourcePartNumbers`, table name → N of `xl/tables/tableN.xml`,
   * resolved through each sheet's rels), and only a table the source lacks is numbered — past the
   * highest number in use (the source's, a vanished table's included, and the kept ones), in (sheet
   * order, name) order. Renumbering every part by sheet order on each write moved a table an
   * UNTOUCHED sibling sheet's verbatim rels still named by its old number: two sheets resolved to
   * one part and the other table was orphaned (Excel repaired the file). Excel itself numbers table
   * parts in creation order, so source numbering out of sheet order is the common case. A fresh
   * workbook (no source) numbers sequentially, 1-indexed, tables sorted by name per sheet.
   *
   * Returns:
   *   - Map[Int, Seq[(TableSpec, Long)]]: sheet index (0-based) → tables with their part numbers
   *   - Seq[Long]: every part number this write emits, ascending (content types registration)
   *   - Map[String, Long]: table name → part number
   */
  private[ooxml] def buildTablesData(
    workbook: Workbook,
    sourcePartNumbers: Map[String, Long]
  ): (Map[Int, Seq[(TableSpec, Long)]], Seq[Long], Map[String, Long]) =
    // Flatten all tables from all sheets with their sheet indices
    // Sort by name within each sheet for deterministic ordering
    val allTablesWithIndices: Seq[(TableSpec, Int)] = workbook.sheets.zipWithIndex.flatMap {
      case (sheet, sheetIdx) =>
        sheet.tables.values.toSeq.sortBy(_.name).map(table => (table, sheetIdx))
    }

    // A table the source holds keeps its source part number (first claimant wins should two
    // source sheets name one part — a corrupt input); the others are numbered afterwards.
    val (kept, keptNumbers) = allTablesWithIndices
      .foldLeft((Vector.empty[(TableSpec, Int, Option[Long])], Set.empty[Long])) {
        case ((acc, taken), (table, sheetIdx)) =>
          sourcePartNumbers.get(table.name).filterNot(taken.contains) match
            case Some(n) => (acc :+ ((table, sheetIdx, Some(n))), taken + n)
            case None => (acc :+ ((table, sheetIdx, None)), taken)
      }
    val highestInUse = (sourcePartNumbers.values ++ keptNumbers).maxOption.getOrElse(0L)
    val (tablesWithIds, _) = kept
      .foldLeft((Vector.empty[(TableSpec, Int, Long)], highestInUse)) {
        case ((acc, next), (table, sheetIdx, Some(n))) => (acc :+ ((table, sheetIdx, n)), next)
        case ((acc, next), (table, sheetIdx, None)) =>
          (acc :+ ((table, sheetIdx, next + 1)), next + 1)
      }

    // Group by sheet index for per-sheet processing
    val tablesBySheet: Map[Int, Seq[(TableSpec, Long)]] = tablesWithIds
      .groupMap { case (_, sheetIdx, _) => sheetIdx } { case (table, _, tableId) =>
        (table, tableId)
      }

    val tableIds: Seq[Long] = tablesWithIds.map(_._3).sorted

    // Table name → part number mapping for lookups
    val tableIdMap: Map[String, Long] = tablesWithIds.map { case (table, _, tableId) =>
      table.name -> tableId
    }.toMap

    (tablesBySheet, tableIds, tableIdMap)

  private val tablePartPath = """xl/tables/table(\d+)\.xml""".r

  /** The N of a table part path `xl/tables/tableN.xml`; None for any other spelling. */
  private def tablePartNumber(path: String): Option[Long] =
    path match
      case tablePartPath(n) => n.toLongOption
      case _ => None

  /**
   * The sheet-level relationships of a regenerated worksheet, planned BEFORE the worksheet is
   * emitted so that every `r:id` the worksheet carries names a Relationship the emitted `.rels`
   * part actually holds (GH-557). The writer used to number `<tablePart r:id>` positionally while
   * copying foreign (openpyxl / Excel) rels verbatim, so the reference resolved to nothing — or to
   * the comments rel — and Excel repaired the file.
   *
   * @param output
   *   None: copy the preserved rels part verbatim (nothing needed re-numbering — byte-identical).
   *   Some(rels): write these; nothing when empty (an empty `<Relationships/>` serves nothing).
   * @param tableRelIds
   *   table id → the r:id its `<tablePart>` carries
   * @param legacyDrawingRelId
   *   the vmlDrawing rel a GENERATED `<legacyDrawing>` names (a preserved element keeps its own)
   */
  private final case class SheetRelsPlan(
    output: Option[Relationships],
    tableRelIds: Map[Long, String],
    legacyDrawingRelId: Option[String]
  )

  /**
   * Plan a regenerated sheet's rels (GH-557).
   *
   * Without preserved rels: Excel's own sequential numbering — the comment pair (rId1, rId2) first,
   * then the table parts (rId3.., or rId1.. without comments), then authored hyperlink / drawing
   * rels. With preserved rels (`preserved` = Some, parsed from the sheet's identity-resolved source
   * part): each emitted table part `xl/tables/tableN.xml` is matched to a preserved table rel by
   * resolved target — matched → its id is reused; unmatched → a fresh `rId{max numeric + k}` is
   * allocated (the GH-320 workbook-rels precedent); a preserved table rel whose target is NOT one
   * of this sheet's emitted parts is dropped (a vanished table, GH-429; or a part the global
   * renumbering now assigns to another sheet). The verbatim copy (`output = None`) is kept exactly
   * when every table matched, nothing is dropped and none of the merge triggers fire (authored
   * hyperlinks, a first drawing GH-221, first comments GH-315, a full comment removal GH-328, a
   * different output slot GH-315) — so an untouched foreign rels part stays byte-identical.
   */
  private def planSheetRels(
    preserved: Option[Relationships],
    hasComments: Boolean,
    needsCommentRels: Boolean,
    staleCommentRels: Boolean,
    tableIds: Seq[Long],
    hlRels: Seq[Relationship],
    drawingRelAdd: Option[Relationship],
    commentPath: String,
    vmlPath: String,
    sameRelsPath: Boolean,
    keptHyperlinkRelIds: Set[String]
  ): SheetRelsPlan =
    val sortedTableIds = tableIds.sorted
    def tableRel(id: String, tableId: Long): Relationship =
      Relationship(id, XmlUtil.relTypeTable, s"../tables/table$tableId.xml")
    def commentPair(commentId: String, vmlId: String): Seq[Relationship] =
      Seq(
        Relationship(commentId, XmlUtil.relTypeComments, s"../${commentPath.stripPrefix("xl/")}"),
        Relationship(vmlId, XmlUtil.relTypeVmlDrawing, s"../${vmlPath.stripPrefix("xl/")}")
      )
    preserved match
      case None =>
        val commentRels = if hasComments then commentPair("rId1", "rId2") else Seq.empty
        val rIdOffset = if hasComments then 3 else 1
        val tableRels = sortedTableIds.zipWithIndex.map { case (tableId, idx) =>
          tableId -> tableRel(s"rId${rIdOffset + idx}", tableId)
        }
        SheetRelsPlan(
          output = Some(
            Relationships(commentRels ++ tableRels.map(_._2) ++ hlRels ++ drawingRelAdd.toList)
          ),
          tableRelIds = tableRels.map { case (tableId, rel) => tableId -> rel.id }.toMap,
          legacyDrawingRelId = Option.when(hasComments)("rId2")
        )
      case Some(source) =>
        val tableRelByTarget: Map[String, Relationship] = source.relationships.iterator
          .filter(_.`type` == XmlUtil.relTypeTable)
          .flatMap(rel => normalizeSheetRelTarget(rel.target).map(_ -> rel))
          .toMap
        val matched: Seq[(Long, Option[Relationship])] =
          sortedTableIds.map(id => id -> tableRelByTarget.get(s"xl/tables/table$id.xml"))
        val matchedRelIds: Set[String] = matched.flatMap(_._2).map(_.id).toSet
        val matchedTableRelIds: Map[Long, String] =
          matched.collect { case (tableId, Some(rel)) => tableId -> rel.id }.toMap
        val staleTableRels = source.relationships.exists(rel =>
          rel.`type` == XmlUtil.relTypeTable && !matchedRelIds.contains(rel.id)
        )
        val preservedVmlRelId =
          source.relationships.find(_.`type` == XmlUtil.relTypeVmlDrawing).map(_.id)
        // GH-895: with no external links generated, a source hyperlink rel is stale unless a
        // preserved unmodeled link (unmodeledHyperlinksElem) still points at it; stale ones force
        // the merge that drops them, so a removed last link does not ship its rel.
        def isStaleHyperlinkRel(rel: Relationship): Boolean =
          rel.`type` == XmlUtil.relTypeHyperlink && !keptHyperlinkRelIds.contains(rel.id)
        val staleHyperlinkRels = hlRels.isEmpty && source.relationships.exists(isStaleHyperlinkRel)
        val needsMerge = hlRels.nonEmpty || drawingRelAdd.isDefined || needsCommentRels ||
          staleCommentRels || staleHyperlinkRels || !sameRelsPath || staleTableRels ||
          matched.exists(_._2.isEmpty)
        if !needsMerge then SheetRelsPlan(None, matchedTableRelIds, preservedVmlRelId)
        else
          // Drop the source's hyperlink rels (regenerated from the model), the comment/VML rels
          // when this write emits no comments for the sheet (GH-328 — the parts no longer ship)
          // and every table rel not matched by an emitted part; keep everything else
          // (printerSettings, customProperty, drawings, ...).
          val kept = source.relationships.filterNot(rel =>
            isStaleHyperlinkRel(rel) ||
              (rel.`type` == XmlUtil.relTypeTable && !matchedRelIds.contains(rel.id)) ||
              (staleCommentRels &&
                (rel.`type` == XmlUtil.relTypeComments ||
                  rel.`type` == XmlUtil.relTypeVmlDrawing))
          )
          val commentRelAdds =
            if needsCommentRels && !kept.exists(_.`type` == XmlUtil.relTypeComments) then
              commentPair("rIdCmt1", "rIdVml1")
            else Seq.empty
          val (freshTableRels, _) = matched
            .collect { case (tableId, None) => tableId }
            .foldLeft(
              (Vector.empty[(Long, Relationship)], Relationships.maxNumericId(source.relationships))
            ) { case ((acc, maxId), tableId) =>
              (acc :+ (tableId -> tableRel(s"rId${maxId + 1}", tableId)), maxId + 1)
            }
          val vmlRelId = commentRelAdds
            .find(_.`type` == XmlUtil.relTypeVmlDrawing)
            .map(_.id)
            .orElse(kept.find(_.`type` == XmlUtil.relTypeVmlDrawing).map(_.id))
          SheetRelsPlan(
            output = Some(
              Relationships(
                kept ++ hlRels ++ drawingRelAdd.toList ++ commentRelAdds ++ freshTableRels.map(_._2)
              )
            ),
            tableRelIds = matchedTableRelIds ++ freshTableRels.map { case (tableId, rel) =>
              tableId -> rel.id
            },
            legacyDrawingRelId = vmlRelId
          )

  /** Write worksheet directly from domain Sheet using DirectSaxEmitter */
  private def writeWorksheetDirect(
    zip: ZipOutputStream,
    entryName: String,
    sheet: Sheet,
    sst: Option[SharedStrings],
    styleRemapping: Map[Int, Int],
    tablePartsXml: Option[scala.xml.Elem],
    escapeFormulas: Boolean,
    legacyDrawingRelId: String,
    config: WriterConfig,
    cellMetadata: ArrayMode.Dynamic => Option[Int]
  ): Unit =
    val entry = new ZipEntry(entryName)
    entry.setTime(0L)
    entry.setMethod(config.compression.zipMethod)

    config.compression match
      case Compression.Stored =>
        val baos = new ByteArrayOutputStream()
        val saxWriter = StaxSaxWriter.create(baos)
        DirectSaxEmitter.emitWorksheet(
          saxWriter,
          sheet,
          sst,
          styleRemapping,
          tablePartsXml,
          escapeFormulas,
          legacyDrawingRelId,
          cellMetadata
        )
        val bytes = baos.toByteArray

        entry.setSize(bytes.length)
        entry.setCompressedSize(bytes.length)
        entry.setCrc(calculateCrc(bytes))

        zip.putNextEntry(entry)
        zip.write(bytes)
        zip.closeEntry()

      case Compression.Deflated =>
        // Buffer first to avoid many small writes to compressed stream
        // (single bulk write is much more efficient for DEFLATE algorithm)
        val baos = new ByteArrayOutputStream()
        val saxWriter = StaxSaxWriter.create(baos)
        DirectSaxEmitter.emitWorksheet(
          saxWriter,
          sheet,
          sst,
          styleRemapping,
          tablePartsXml,
          escapeFormulas,
          legacyDrawingRelId,
          cellMetadata
        )
        saxWriter.flush()
        val bytes = baos.toByteArray

        zip.putNextEntry(entry)
        zip.write(bytes)
        zip.closeEntry()

  /**
   * Write a pre-serialized text part to ZIP byte-exact (VML — plain text, not standard XML — and
   * the generated default theme, GH-387).
   */
  private def writeRawTextPart(
    zip: ZipOutputStream,
    entryName: String,
    content: String,
    config: WriterConfig
  ): Unit =
    val entry = new ZipEntry(entryName)
    entry.setTime(0L) // Deterministic timestamps
    entry.setMethod(config.compression.zipMethod)

    val bytes = content.getBytes(StandardCharsets.UTF_8)

    config.compression match
      case Compression.Stored =>
        entry.setSize(bytes.length)
        entry.setCompressedSize(bytes.length)
        val crc = new java.util.zip.CRC32()
        crc.update(bytes)
        entry.setCrc(crc.getValue)
      case Compression.Deflated => ()

    zip.putNextEntry(entry)
    zip.write(bytes)
    zip.closeEntry()

  /** Write a single XML part to ZIP */
  private def writePart(
    zip: ZipOutputStream,
    entryName: String,
    xml: Elem,
    config: WriterConfig
  ): Unit =
    val entry = new ZipEntry(entryName)
    entry.setTime(0L) // deterministic ZIP metadata for reproducible output
    entry.setMethod(config.compression.zipMethod)

    // Convert XML to bytes with conditional formatting
    val xmlString = if config.prettyPrint then XmlUtil.prettyPrint(xml) else XmlUtil.compact(xml)
    val bytes = xmlString.getBytes(StandardCharsets.UTF_8)

    // For STORED method, must set size and CRC before writing
    // For DEFLATED, these are computed automatically by ZipOutputStream
    config.compression match
      case Compression.Stored =>
        entry.setSize(bytes.length)
        entry.setCompressedSize(bytes.length)
        entry.setCrc(calculateCrc(bytes))
      case Compression.Deflated =>
        // ZipOutputStream computes these automatically for DEFLATED
        ()

    zip.putNextEntry(entry)
    zip.write(bytes)
    zip.closeEntry()

  /** Write an XML part using configured backend */
  private def writePart(
    zip: ZipOutputStream,
    entryName: String,
    part: SaxSerializable & XmlWritable,
    config: WriterConfig
  ): Unit =
    config.backend match
      case XmlBackend.ScalaXml => writePart(zip, entryName, part.toXml, config)
      case XmlBackend.SaxStax => writeGenericSax(zip, entryName, config)(part.writeSax)

  /** Write worksheet using selected backend */
  private def writeWorksheet(
    zip: ZipOutputStream,
    entryName: String,
    sheet: OoxmlWorksheet,
    config: WriterConfig
  ): Unit =
    config.backend match
      case XmlBackend.ScalaXml =>
        writePart(zip, entryName, sheet.toXml, config)
      case XmlBackend.SaxStax =>
        writeWorksheetSax(zip, entryName, sheet, config)

  private def writeWorksheetSax(
    zip: ZipOutputStream,
    entryName: String,
    sheet: OoxmlWorksheet,
    config: WriterConfig
  ): Unit =
    val entry = new ZipEntry(entryName)
    entry.setTime(0L)
    entry.setMethod(config.compression.zipMethod)

    config.compression match
      case Compression.Stored =>
        val baos = new ByteArrayOutputStream()
        val saxWriter = StaxSaxWriter.create(baos)
        sheet.writeSax(saxWriter)
        saxWriter.flush()
        val bytes = baos.toByteArray

        entry.setSize(bytes.length)
        entry.setCompressedSize(bytes.length)
        entry.setCrc(calculateCrc(bytes))

        zip.putNextEntry(entry)
        zip.write(bytes)
        zip.closeEntry()

      case Compression.Deflated =>
        // Buffer first to avoid many small writes to compressed stream
        val baos = new ByteArrayOutputStream()
        val saxWriter = StaxSaxWriter.create(baos)
        sheet.writeSax(saxWriter)
        saxWriter.flush()
        val bytes = baos.toByteArray

        zip.putNextEntry(entry)
        zip.write(bytes)
        zip.closeEntry()

  private def writeSharedStrings(
    zip: ZipOutputStream,
    entryName: String,
    sst: SharedStrings,
    config: WriterConfig
  ): Unit =
    writePart(zip, entryName, sst, config)

  private def writeStyles(
    zip: ZipOutputStream,
    entryName: String,
    styles: OoxmlStyles,
    config: WriterConfig
  ): Unit =
    writePart(zip, entryName, styles, config)

  private def writeGenericSax(
    zip: ZipOutputStream,
    entryName: String,
    config: WriterConfig
  )(body: SaxWriter => Unit): Unit =
    val entry = new ZipEntry(entryName)
    entry.setTime(0L)
    entry.setMethod(config.compression.zipMethod)

    config.compression match
      case Compression.Stored =>
        val baos = new ByteArrayOutputStream()
        val saxWriter = StaxSaxWriter.create(baos)
        body(saxWriter)
        saxWriter.flush()
        val bytes = baos.toByteArray

        entry.setSize(bytes.length)
        entry.setCompressedSize(bytes.length)
        entry.setCrc(calculateCrc(bytes))

        zip.putNextEntry(entry)
        zip.write(bytes)
        zip.closeEntry()

      case Compression.Deflated =>
        // Buffer first to avoid many small writes to compressed stream
        val baos = new ByteArrayOutputStream()
        val saxWriter = StaxSaxWriter.create(baos)
        body(saxWriter)
        saxWriter.flush()
        val bytes = baos.toByteArray

        zip.putNextEntry(entry)
        zip.write(bytes)
        zip.closeEntry()

  /** Calculate CRC32 checksum for ZIP entry */
  private def calculateCrc(bytes: Array[Byte]): Long =
    val crc = new java.util.zip.CRC32()
    crc.update(bytes)
    crc.getValue

  // ========== Surgical Modification Methods ==========

  /**
   * Determine which parts can be preserved byte-for-byte during surgical write.
   *
   * A part can be preserved if:
   *   1. It's in the unparsed set (XL didn't parse it)
   *   1. It doesn't reference any modified or deleted sheets
   *
   * @return
   *   Set of ZIP entry paths that can be copied verbatim from source
   */
  private def determinePreservableParts(
    wb: Workbook,
    ctx: SourceContext,
    graph: RelationshipGraph
  ): Set[String] =
    val tracker = ctx.modificationTracker
    val unparsed = ctx.partManifest.unparsedParts

    unparsed.filter { path =>
      val dependentSheets = graph.dependenciesFor(path)
      val touchesDeleted = dependentSheets.exists(tracker.deletedSheets.contains)
      val touchesModified = dependentSheets.exists(tracker.modifiedSheets.contains)

      // Preserve only if doesn't touch any modified/deleted sheets
      !touchesDeleted && !touchesModified
    }

  /**
   * Determine which parts must be regenerated during surgical write.
   *
   * Parts that must be regenerated:
   *   - Structural parts (always): workbook.xml, relationships, content types
   *   - Styles/SST if any sheet modified (indices may change)
   *   - Modified sheets
   *   - Relationships for modified/deleted sheets
   *
   * @return
   *   Set of ZIP entry paths that must be regenerated from domain model
   */
  private def determineRegenerateParts(
    wb: Workbook,
    ctx: SourceContext
  ): Set[String] =
    val tracker = ctx.modificationTracker
    val regenerate = mutable.Set[String]()

    // Always regenerate structural parts
    regenerate ++= Set(
      "[Content_Types].xml",
      "_rels/.rels",
      "xl/workbook.xml",
      "xl/_rels/workbook.xml.rels"
    )

    // Regenerate styles if any sheet modified or metadata changed (style indices may change)
    if tracker.modifiedSheets.nonEmpty || tracker.modifiedMetadata then
      regenerate += "xl/styles.xml"

    // Regenerate SST if any sheet modified or metadata changed (string indices may change)
    if tracker.modifiedSheets.nonEmpty || tracker.modifiedMetadata then
      regenerate += "xl/sharedStrings.xml"

    // When metadata is modified or sheets are reordered, regenerate ALL sheets.
    // New sheets don't exist in source ZIP, removed sheets change indices,
    // and reordered sheets must be written to new positions.
    if tracker.modifiedMetadata || tracker.reorderedSheets then
      // Metadata modified → regenerate all sheets and their relationships
      wb.sheets.indices.foreach { idx =>
        regenerate += s"xl/worksheets/sheet${idx + 1}.xml"
        regenerate += s"xl/worksheets/_rels/sheet${idx + 1}.xml.rels"
      }
    else
      // No metadata change → only regenerate modified sheets (surgical)
      tracker.modifiedSheets.foreach { idx =>
        regenerate += s"xl/worksheets/sheet${idx + 1}.xml"
      }

      // Regenerate relationships for modified/deleted sheets
      (tracker.modifiedSheets ++ tracker.deletedSheets).foreach { idx =>
        regenerate += s"xl/worksheets/_rels/sheet${idx + 1}.xml.rels"
      }

    regenerate.toSet

  /**
   * Resolve a relationship target against its owner part's directory to a zip path. Pure segment
   * arithmetic — java.nio.Path would platform-mangle separators. Leading `/` targets are
   * package-absolute; `.`/`..` segments normalize; fragments/queries are stripped; a target
   * escaping the package root resolves to None.
   */
  private def resolveRelTarget(ownerPart: String, target: String): Option[String] =
    val raw = target.takeWhile(c => c != '#' && c != '?')
    if raw.isEmpty then None
    else if raw.startsWith("/") then Some(raw.drop(1)).filter(_.nonEmpty)
    else
      val base = ownerPart.split('/').toVector.dropRight(1)
      raw
        .split('/')
        .foldLeft(Option(base)) {
          case (None, _) => None
          case (Some(acc), "..") => if acc.isEmpty then None else Some(acc.dropRight(1))
          case (Some(acc), "" | ".") => Some(acc)
          case (Some(acc), seg) => Some(acc :+ seg)
        }
        .map(_.mkString("/"))
        .filter(_.nonEmpty)

  /**
   * Parts orphaned by sheet removal (GH-417): everything reachable ONLY through the relationship
   * closure of removed sheets' source parts — the drawing → chart → chart-colors/style chain, their
   * media, and every part's `.rels` sibling. These fall out of the write instead of riding the
   * verbatim copy loop as dead weight forever.
   *
   * Two guarantees bound the prune:
   *   - a part reachable from ANY surviving part survives (a shared image stays — the survivor walk
   *     runs over the SOURCE rels, which same-path drawing regeneration keeps verbatim, so survivor
   *     references cannot be missed);
   *   - only the removed sheets' closure is candidate — parts already unreferenced in the source
   *     ride through untouched (removal-induced orphans only, never a general package GC).
   *
   * Removed sheets' source parts are the manifest worksheet parts no live sheet claims by identity
   * (the GH-315 deleted-SST-refs convention: identity-keyed and rename-stable). The walk never
   * expands THROUGH a removed worksheet part — the source workbook rels still name it, but the
   * regenerated workbook.xml.rels will not.
   */
  private def removalOrphanedParts(
    ctx: SourceContext,
    liveSheetSourcePaths: Set[String]
  ): Set[String] =
    val manifestPaths = ctx.partManifest.entries.keySet
    val deletedRoots = manifestPaths.filter(p =>
      p.startsWith("xl/worksheets/") && !p.startsWith("xl/worksheets/_rels/") &&
        !liveSheetSourcePaths.contains(p)
    )
    if deletedRoots.isEmpty then Set.empty
    else
      val targetsCache = mutable.Map.empty[String, Set[String]]
      def targetsOf(partPath: String): Set[String] =
        targetsCache.getOrElseUpdate(
          partPath, {
            val relsPath = partRelsPathOf(partPath)
            if !manifestPaths.contains(relsPath) then Set.empty
            else
              Try(withSourceZip(ctx.content) { z =>
                parseOptionalEntry(z, relsPath)(Relationships.fromXml)
              }).toOption.flatten
                .map(
                  _.relationships
                    .filterNot(_.targetMode.contains("External"))
                    .flatMap(rel => resolveRelTarget(partPath, rel.target))
                    .toSet
                    .intersect(manifestPaths)
                )
                .getOrElse(Set.empty)
          }
        )

      def closure(roots: Set[String], blocked: Set[String]): Set[String] =
        @annotation.tailrec
        def loop(frontier: Set[String], acc: Set[String]): Set[String] =
          val next = frontier.flatMap(targetsOf).diff(acc).diff(blocked)
          if next.isEmpty then acc else loop(next, acc ++ next)
        loop(roots, roots)

      def withRelsSiblings(parts: Set[String]): Set[String] =
        parts ++ parts.map(partRelsPathOf).filter(manifestPaths.contains)

      val deletedClosure = closure(deletedRoots, blocked = Set.empty)
      val survivorRoots = manifestPaths -- withRelsSiblings(deletedClosure)
      val survivorReachable = closure(survivorRoots, blocked = deletedRoots)
      withRelsSiblings(deletedClosure -- survivorReachable)

  private def usingOrThrow[A](result: Try[A]): A =
    result match
      case Success(value) => value
      case Failure(exception) => throw exception

  // ========== Drawing layer (GH-221) ==========

  /**
   * Everything the drawing layer contributes to one write: regenerated/fresh drawing parts, their
   * rels, new media, source paths superseded by regeneration, first-drawing worksheet wiring, and
   * the ContentTypes raw material. Pure value computed once per write.
   */
  private[ooxml] final case class DrawingWritePlan(
    parts: Vector[(String, OoxmlDrawing)],
    rels: Vector[(String, Relationships)],
    media: Vector[(String, ArraySeq[Byte])],
    skipPaths: Set[String],
    drawingRefs: Map[Int, Elem],
    sheetRelAdditions: Map[Int, Relationship],
    freshPartPaths: Set[String],
    allPartPaths: Set[String],
    imageDefaults: Map[String, String],
    manifestImageDefaults: Map[String, String],
    chartParts: Vector[(String, OoxmlChart)],
    freshChartPaths: Set[String],
    allChartPartPaths: Set[String]
  )

  /**
   * Sibling rels path of any part: xl/worksheets/sheet2.xml -> xl/worksheets/_rels/sheet2.xml.rels
   */
  private def partRelsPathOf(partPath: String): String =
    val slash = partPath.lastIndexOf('/')
    val (dir, name) = partPath.splitAt(slash + 1)
    s"${dir}_rels/$name.rels"

  private def fileNameOf(path: String): String =
    path.split('/').lastOption.getOrElse(path)

  private def extensionOf(path: String): String =
    val name = fileNameOf(path)
    val dot = name.lastIndexOf('.')
    if dot >= 0 && dot < name.length - 1 then name.substring(dot + 1) else ""

  private def sha256Hex(bytes: Array[Byte]): String =
    Sha256.digest(bytes).map("%02x".format(_)).mkString

  /** Generated `<drawing r:id="rIdDr1"/>` element; GH-291 hoisting carries the r binding. */
  private def drawingRefElem: Elem =
    Elem(
      null,
      "drawing",
      new PrefixedAttribute("r", "id", "rIdDr1", Null),
      NamespaceBinding("r", XmlUtil.nsRelationships, TopScope),
      minimizeEmpty = true
    )

  /**
   * Plan all drawing-layer output for this write (GH-221).
   *
   * The hinge is the snapshot-equality dirty test, computed independently of sheetsToRegenerate: a
   * sheet's drawing part is regenerated IFF its `drawings` vector differs from the as-parsed
   * snapshot (reference-equality fast path for untouched sheets). Clean sheets contribute nothing —
   * their parts ride the byte-preservation copy loop, which is what keeps FixturePreservationSpec
   * green by construction.
   *
   * Dirty with a source part: regenerate at the SAME path (worksheet `<drawing r:id>` and sheet
   * rels stay valid), keep ALL source relationships verbatim, sha256-match picture bytes against
   * source image targets (reuse rId), else append `rId{max+1}` and write new media
   * `xl/media/image{M}.{ext}` (M = manifest max + k, ordered by need, sha-deduped per write).
   *
   * First drawings on a sheet (no source part / fresh workbook): a new part `drawing{N}.xml`, a
   * fresh rels file, a `rIdDr1` sheet-rel addition and a generated worksheet `<drawing>` element.
   * Preserved fragments carrying relationship references are dropped on this path (their targets do
   * not exist without the source part's rels — documented in LIMITATIONS).
   *
   * The source mappings are keyed by sheet NAME (stable identity, GH-315), so structural edits in
   * the same write are safe: deleted names drop out of the mappings, reorders move nothing, and
   * renames re-key (`Workbook.rename`). The wave-6a skip-on-delete/reorder guard that existed only
   * because of index instability is gone.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private[ooxml] def planDrawingWrites(
    workbook: Workbook,
    sourceContext: Option[SourceContext],
    sheetsToRegenerate: Set[Int]
  ): DrawingWritePlan =
    import com.tjclp.xl.drawings.Drawing as DomainDrawing

    val manifestPaths: Set[String] =
      sourceContext.map(_.partManifest.entries.keySet).getOrElse(Set.empty)
    val manifestDrawingParts: Set[String] =
      manifestPaths.filter(_.matches("xl/drawings/drawing\\d+\\.xml"))
    val manifestChartParts: Set[String] =
      manifestPaths.filter(_.matches("xl/charts/chart\\d+\\.xml"))
    val manifestImageDefaults: Map[String, String] =
      manifestPaths
        .filter(_.startsWith("xl/media/"))
        .flatMap { p =>
          val ext = extensionOf(p).toLowerCase
          ImageFormat.fromExtension(ext).map(f => ext -> f.contentType)
        }
        .toMap

    val dirtyIndices: Vector[Int] = sourceContext match
      case Some(ctx) =>
        workbook.sheets.indices.toVector.filter { idx =>
          val sheet = workbook.sheets(idx)
          sheet.drawings != ctx.drawingSnapshots.getOrElse(sheet.name, Vector.empty)
        }
      case None =>
        workbook.sheets.indices.toVector.filter(idx => workbook.sheets(idx).drawings.nonEmpty)

    val maxDrawingNum = manifestDrawingParts
      .flatMap("""drawing(\d+)\.xml""".r.findFirstMatchIn(_))
      .map(_.group(1).toInt)
      .maxOption
      .getOrElse(0)
    val maxImageNum = manifestPaths
      .flatMap("""^xl/media/image(\d+)\.""".r.findFirstMatchIn(_))
      .map(_.group(1).toInt)
      .maxOption
      .getOrElse(0)
    val maxChartNum = manifestChartParts
      .flatMap("""chart(\d+)\.xml""".r.findFirstMatchIn(_))
      .map(_.group(1).toInt)
      .maxOption
      .getOrElse(0)

    var nextDrawing = maxDrawingNum + 1
    var nextImage = maxImageNum + 1
    var nextChart = maxChartNum + 1
    val newMediaByKey = mutable.Map.empty[(String, String), String] // (sha, ext) -> media path
    val mediaOut = Vector.newBuilder[(String, ArraySeq[Byte])]
    val partsOut = Vector.newBuilder[(String, OoxmlDrawing)]
    val relsOut = Vector.newBuilder[(String, Relationships)]
    val skip = Set.newBuilder[String]
    val refs = Map.newBuilder[Int, Elem]
    val relAdds = Map.newBuilder[Int, Relationship]
    val fresh = Set.newBuilder[String]
    val usedExts = mutable.Map.empty[String, String]
    val chartPartsOut = Vector.newBuilder[(String, OoxmlChart)]
    val freshCharts = Set.newBuilder[String]

    /**
     * Chart planning for one drawing part (GH-222). Per ChartFrame, in anchor order:
     *   1. EQUALITY MATCH (consume-once) against the sheet's chart snapshots, preferring the same
     *      anchorIdx: reuse the snapshot relId; the chart part is untouched and rides
     *      byte-preservation (the source rels kept verbatim make the rId resolve by construction).
     *      Robust under drawings-vector reorder/insert — the sha256-media analogue.
     *   2. No equality match but an unconsumed snapshot at the SAME anchorIdx → edited chart:
     *      regenerate at the snapshot's partPath with the same relId (no part churn).
     *   3. Otherwise → fresh `xl/charts/chartN.xml` + an appended rel via `allocRel`.
     * Leftover snapshots' parts stay on disk (the never-delete media policy; orphaned rels are
     * legal OOXML).
     */
    def planChartParts(
      drawings: Vector[DomainDrawing],
      snapshots: Vector[com.tjclp.xl.context.ChartSnapshot],
      allocRel: String => String
    ): Map[Int, String] =
      val consumed = mutable.Set.empty[Int]
      def firstUnconsumed(
        p: com.tjclp.xl.context.ChartSnapshot => Boolean
      ): Option[Int] =
        snapshots.indices.find(i => !consumed.contains(i) && p(snapshots(i)))
      val ids = Map.newBuilder[Int, String]
      drawings.zipWithIndex.foreach {
        case (frame: DomainDrawing.ChartFrame, anchorIdx) =>
          firstUnconsumed(s => s.anchorIdx == anchorIdx && s.chart == frame.chart)
            .orElse(firstUnconsumed(_.chart == frame.chart)) match
            case Some(i) =>
              consumed += i
              ids += anchorIdx -> snapshots(i).relId
            case None =>
              firstUnconsumed(_.anchorIdx == anchorIdx) match
                case Some(i) =>
                  consumed += i
                  val snap = snapshots(i)
                  skip += snap.partPath
                  chartPartsOut += snap.partPath ->
                    OoxmlChart(frame.chart, ChartCaches.resolve(workbook, frame.chart))
                  ids += anchorIdx -> snap.relId
                case None =>
                  val partPath = s"xl/charts/chart$nextChart.xml"
                  nextChart += 1
                  chartPartsOut += partPath ->
                    OoxmlChart(frame.chart, ChartCaches.resolve(workbook, frame.chart))
                  freshCharts += partPath
                  ids += anchorIdx -> allocRel(s"../charts/${fileNameOf(partPath)}")
        case _ => ()
      }
      ids.result()

    def allocMedia(image: com.tjclp.xl.drawings.ImageData): String =
      val key = (image.sha256, image.format.extension)
      newMediaByKey.getOrElseUpdate(
        key, {
          val path = s"xl/media/image$nextImage.${image.format.extension}"
          nextImage += 1
          mediaOut += path -> image.bytes
          usedExts.update(image.format.extension, image.format.contentType)
          path
        }
      )

    def emitFreshPart(idx: Int, drawings: Vector[DomainDrawing]): Unit =
      // Rel-referencing Preserved fragments are dropped: no source rels exist to resolve them.
      // Typed ChartFrames are FIRST-CLASS here (GH-222): self-contained, each allocates a fresh
      // chart part + rels entry.
      val keep = drawings.filter {
        case _: DomainDrawing.Picture => true
        case _: DomainDrawing.ChartFrame => true
        case DomainDrawing.Preserved(xml) => !OoxmlDrawing.hasRelationshipRefs(xml)
      }
      if keep.nonEmpty then
        val partPath = s"xl/drawings/drawing$nextDrawing.xml"
        nextDrawing += 1
        var relCounter = 0
        val partRels = Vector.newBuilder[Relationship]
        val targetToRel = mutable.Map.empty[String, String]
        val embeds = Map.newBuilder[Int, String]
        keep.zipWithIndex.foreach {
          case (p: DomainDrawing.Picture, i) =>
            val target = s"../media/${fileNameOf(allocMedia(p.image))}"
            val relId = targetToRel.getOrElseUpdate(
              target, {
                relCounter += 1
                val id = s"rId$relCounter"
                partRels += Relationship(id, XmlUtil.relTypeImage, target)
                id
              }
            )
            embeds += i -> relId
          case _ => ()
        }
        val chartRelIds = planChartParts(
          keep,
          Vector.empty, // fresh part: no snapshots, every chart is fresh
          target => {
            relCounter += 1
            val id = s"rId$relCounter"
            partRels += Relationship(id, XmlUtil.relTypeChart, target)
            id
          }
        )
        partsOut += partPath -> OoxmlDrawing.build(keep, embeds.result(), chartRelIds, None)
        val rels = partRels.result()
        if rels.nonEmpty then relsOut += partRelsPathOf(partPath) -> Relationships(rels)
        fresh += partPath
        refs += idx -> drawingRefElem
        relAdds += idx -> Relationship(
          "rIdDr1",
          XmlUtil.relTypeDrawing,
          s"../drawings/${fileNameOf(partPath)}"
        )

    def emitSamePathPart(ctx: SourceContext, idx: Int, partPath: String): Unit =
      val sheet = workbook.sheets(idx)
      val relsPath = partRelsPathOf(partPath)
      val sourceRelsOpt: Option[Relationships] =
        Try(
          withSourceZip(ctx.content)(z => parseOptionalEntry(z, relsPath)(Relationships.fromXml))
        ).toOption.flatten
      val sourceRels = sourceRelsOpt.getOrElse(Relationships.empty)
      val sourceScope: Option[NamespaceBinding] =
        Try(withSourceZip(ctx.content)(z => readZipEntry(z, partPath))).toOption.flatten
          .flatMap(xml => XmlSecurity.parseSafe(xml, partPath).toOption)
          .map(_.scope)
      // sha256 of each source image-rel target (hashed on demand, only on this dirty path)
      val shaToSourceRel: Map[String, String] =
        sourceRels.relationships
          .filter(_.`type` == XmlUtil.relTypeImage)
          .flatMap { r =>
            DrawingReader.resolveMediaTarget(r.target).flatMap { mediaPath =>
              Try(withSourceZip(ctx.content) { z =>
                z.withEntry(mediaPath)((_, in) => in.readAllBytes())
              }).toOption.flatten.map { bytes =>
                ImageFormat
                  .fromExtension(extensionOf(mediaPath))
                  .foreach(f => usedExts.update(extensionOf(mediaPath).toLowerCase, f.contentType))
                sha256Hex(bytes) -> r.id
              }
            }
          }
          .toMap
      var relCounter =
        sourceRels.relationships.flatMap(_.id.stripPrefix("rId").toIntOption).maxOption.getOrElse(0)
      val appended = Vector.newBuilder[Relationship]
      val targetToRel = mutable.Map.empty[String, String]
      val embeds = Map.newBuilder[Int, String]
      sheet.drawings.zipWithIndex.foreach {
        case (p: DomainDrawing.Picture, anchorIdx) =>
          shaToSourceRel.get(p.image.sha256) match
            case Some(relId) => embeds += anchorIdx -> relId
            case None =>
              val target = s"../media/${fileNameOf(allocMedia(p.image))}"
              val relId = targetToRel.getOrElseUpdate(
                target, {
                  relCounter += 1
                  val id = s"rId$relCounter"
                  appended += Relationship(id, XmlUtil.relTypeImage, target)
                  id
                }
              )
              embeds += anchorIdx -> relId
        case _ => ()
      }
      // GH-222: chart planning (equality-match reuse / same-anchor regen / fresh) appends chart
      // rels through the same counter machinery
      val chartRelIds = planChartParts(
        sheet.drawings,
        ctx.chartSnapshots.getOrElse(sheet.name, Vector.empty),
        target => {
          relCounter += 1
          val id = s"rId$relCounter"
          appended += Relationship(id, XmlUtil.relTypeChart, target)
          id
        }
      )
      // ALL source relationships are kept verbatim: preserved fragments' embedded rIds resolve by
      // construction, and orphaned image/chart rels are legal (their parts are still byte-copied —
      // parts are never deleted, the 6a media policy).
      val finalRels = Relationships(sourceRels.relationships ++ appended.result())
      partsOut += partPath -> OoxmlDrawing.build(
        sheet.drawings,
        embeds.result(),
        chartRelIds,
        sourceScope
      )
      skip += partPath
      if sourceRelsOpt.isDefined then skip += relsPath
      if finalRels.relationships.nonEmpty then relsOut += relsPath -> finalRels

    dirtyIndices.foreach { idx =>
      sourceContext match
        case Some(ctx) =>
          ctx.drawingPathMapping.get(workbook.sheets(idx).name) match
            case Some(partPath) => emitSamePathPart(ctx, idx, partPath)
            case None =>
              // First drawings on this sheet. Only wire when the worksheet is regenerated (it
              // must carry the <drawing> ref); untracked direct-Sheet surgery already loses
              // modification tracking for cells too — same documented caveat.
              if sheetsToRegenerate.contains(idx) then
                emitFreshPart(idx, workbook.sheets(idx).drawings)
        case None =>
          emitFreshPart(idx, workbook.sheets(idx).drawings)
    }

    val freshPaths = fresh.result()
    val freshChartPathSet = freshCharts.result()
    DrawingWritePlan(
      parts = partsOut.result(),
      rels = relsOut.result(),
      media = mediaOut.result(),
      skipPaths = skip.result(),
      drawingRefs = refs.result(),
      sheetRelAdditions = relAdds.result(),
      freshPartPaths = freshPaths,
      allPartPaths = manifestDrawingParts ++ freshPaths,
      imageDefaults = usedExts.toMap,
      manifestImageDefaults = manifestImageDefaults,
      chartParts = chartPartsOut.result(),
      freshChartPaths = freshChartPathSet,
      allChartPartPaths = manifestChartParts ++ freshChartPathSet
    )

  /** Write a raw binary part (media bytes) to the output zip. */
  private def writeBinaryPart(
    zip: ZipOutputStream,
    entryName: String,
    bytes: Array[Byte],
    config: WriterConfig
  ): Unit =
    val entry = new ZipEntry(entryName)
    entry.setTime(0L)
    entry.setMethod(config.compression.zipMethod)
    config.compression match
      case Compression.Stored =>
        entry.setSize(bytes.length)
        entry.setCompressedSize(bytes.length)
        entry.setCrc(calculateCrc(bytes))
      case Compression.Deflated => ()
    zip.putNextEntry(entry)
    zip.write(bytes)
    zip.closeEntry()

  /**
   * Uniform entry access over the source archive (GH-412): ZipFile random access for on-disk
   * sources, ZipInputStream scan for in-memory sources — so every preservation read works
   * identically whether the workbook came from a path or a byte array.
   */
  private trait SourceZip:
    /** Apply f to the named entry's metadata and content stream; None when the entry is absent. */
    def withEntry[A](name: String)(f: (ZipEntry, InputStream) => A): Option[A]

  /** Open the source archive with automatic resource management. */
  private def withSourceZip[A](content: SourceContent)(f: SourceZip => A): A =
    content.physical match
      case SourceContent.OnDisk(path) =>
        usingOrThrow(Using.Manager { use =>
          val zip = use(new ZipFile(path.toFile))
          f(
            new SourceZip:
              def withEntry[B](name: String)(g: (ZipEntry, InputStream) => B): Option[B] =
                Option(zip.getEntry(name)).map { entry =>
                  usingOrThrow(Using.Manager(u => g(entry, u(zip.getInputStream(entry)))))
                }
          )
        })
      case SourceContent.InMemory(bytes) =>
        f(
          new SourceZip:
            def withEntry[B](name: String)(g: (ZipEntry, InputStream) => B): Option[B] =
              findInMemoryEntry(bytes, name).map { case (entry, content) =>
                g(entry, new ByteArrayInputStream(content))
              }
        )

  /**
   * Scan the in-memory archive for one entry. The content is fully read BEFORE the caller sees the
   * ZipEntry, so streamed metadata (size/crc from a data descriptor) is finalized — copy loops that
   * mirror STORED sizes read the same values a ZipFile would report.
   */
  private def findInMemoryEntry(
    bytes: ArraySeq[Byte],
    name: String
  ): Option[(ZipEntry, Array[Byte])] =
    usingOrThrow(Using.Manager { use =>
      val zip = use(new ZipInputStream(new ByteArrayInputStream(SourceContent.rawArray(bytes))))
      @annotation.tailrec
      def loop(): Option[(ZipEntry, Array[Byte])] =
        Option(zip.getNextEntry) match
          case None => None
          case Some(entry) if entry.getName == name =>
            val content = zip.readAllBytes()
            zip.closeEntry()
            Some((entry, content))
          case Some(_) => loop()
      loop()
    })

  /** Excel's comment-part scheme: xl/commentsN.xml pairs with xl/drawings/vmlDrawingN.vml. */
  private val legacyCommentPathPattern = "^xl/comments(\\d+)\\.xml$".r
  private val legacyVmlPathPattern = "^xl/drawings/vmlDrawing(\\d+)\\.vml$".r

  /** Excel's worksheet part scheme — fresh allocations number above every claimed N (GH-327). */
  private val worksheetPathPattern = "^xl/worksheets/sheet(\\d+)\\.xml$".r

  /**
   * VML drawing part path for a sheet's regenerated comments (GH-292). Excel's numbering scheme is
   * derived from the comment path; foreign comment dialects (openpyxl's xl/comments/comment1.xml)
   * carry no number, so the sheet's preserved vmlDrawing RELATIONSHIP target is reused — the
   * regenerated VML then replaces the original part in place instead of orphaning a second copy.
   * The preserved rels are resolved by the sheet's SOURCE rels path (identity-keyed, GH-315); falls
   * back to the sheet-index scheme when nothing usable is preserved.
   */
  private def vmlPathForSheet(
    ctx: Option[SourceContext],
    sourceRelsPath: Option[String],
    sheetIdx: Int,
    commentPath: String
  ): String =
    commentPath match
      case legacyCommentPathPattern(num) => s"xl/drawings/vmlDrawing$num.vml"
      case _ =>
        (for
          c <- ctx
          rels <- sourceRelsPath
          target <- preservedVmlTarget(c, rels)
        yield target).getOrElse(s"xl/drawings/vmlDrawing${sheetIdx + 1}.vml")

  /** Resolve the sheet's preserved vmlDrawing relationship target to a normalized xl/ path. */
  private def preservedVmlTarget(ctx: SourceContext, sourceRelsPath: String): Option[String] =
    if !ctx.partManifest.contains(sourceRelsPath) then None
    else
      withSourceZip(ctx.content)(z => parseOptionalEntry(z, sourceRelsPath)(Relationships.fromXml))
        .flatMap(_.relationships.find(_.`type` == XmlUtil.relTypeVmlDrawing))
        .flatMap(rel => normalizeSheetRelTarget(rel.target))

  /**
   * Normalize a worksheet relationship target (relative "../x", absolute "/xl/x") to an xl/ zip
   * path — the same rules as the reader's comment/drawing target resolution. None when the target
   * escapes xl/.
   */
  private def normalizeSheetRelTarget(target: String): Option[String] =
    val cleaned = if target.startsWith("/") then target.drop(1) else target
    val resolved =
      if cleaned.startsWith("xl/") || cleaned.startsWith("xl\\") then Paths.get(cleaned)
      else Paths.get("xl/worksheets").resolve(cleaned)
    val normalized = resolved.normalize().toString.replace('\\', '/')
    Option.when(normalized.startsWith("xl/"))(normalized)

  /** Read the contents of a source archive entry as UTF-8 string if it exists. */
  private def readZipEntry(zip: SourceZip, entryName: String): Option[String] =
    zip.withEntry(entryName)((_, in) => new String(in.readAllBytes(), StandardCharsets.UTF_8))

  private def parseOptionalEntry[T](
    zip: SourceZip,
    entryName: String
  )(parse: Elem => Either[String, T]): Option[T] =
    readZipEntry(zip, entryName).flatMap { xmlString =>
      XmlSecurity.parseSafe(xmlString, entryName).toOption.flatMap(elem => parse(elem).toOption)
    }

  /**
   * Copy a single preserved part from the source archive to output ZIP.
   *
   * Streams bytes in 8KB chunks (constant memory for on-disk sources). Preserves compression method
   * and metadata.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def copyPreservedPart(
    source: SourceContent,
    partPath: String,
    outputZip: ZipOutputStream
  ): Unit =
    withSourceZip(source) { sourceZip =>
      sourceZip
        .withEntry(partPath) { (entry, in) =>
          val newEntry = new ZipEntry(partPath)
          newEntry.setTime(0L)
          newEntry.setMethod(entry.getMethod)

          if entry.getMethod == ZipEntry.STORED then
            newEntry.setSize(entry.getSize)
            newEntry.setCompressedSize(entry.getCompressedSize)
            newEntry.setCrc(entry.getCrc)

          var entryOpen = false
          try
            outputZip.putNextEntry(newEntry)
            entryOpen = true
            val buffer = new Array[Byte](8192)
            var read = in.read(buffer)
            while read != -1 do
              outputZip.write(buffer, 0, read)
              read = in.read(buffer)
          finally if entryOpen then outputZip.closeEntry()
        }
        .getOrElse {
          throw new IllegalStateException(s"Entry missing from source: $partPath")
        }
    }

  /**
   * Re-parse structural files from source ZIP for preservation.
   *
   * Returns (ContentTypes, rootRels, workbookRels, workbook) parsed from the original file. If any
   * file is missing or fails to parse, returns None for that component.
   */
  private def parsePreservedStructure(
    source: SourceContent
  ): (Option[ContentTypes], Option[Relationships], Option[Relationships], Option[OoxmlWorkbook]) =
    withSourceZip(source) { zip =>
      val contentTypes = parseOptionalEntry(zip, "[Content_Types].xml")(ContentTypes.fromXml)
      val rootRels = parseOptionalEntry(zip, "_rels/.rels")(Relationships.fromXml)
      val workbookRels =
        parseOptionalEntry(zip, "xl/_rels/workbook.xml.rels")(Relationships.fromXml)
      val workbook = parseOptionalEntry(zip, "xl/workbook.xml")(OoxmlWorkbook.fromXml)
      (contentTypes, rootRels, workbookRels, workbook)
    }

  /**
   * Parse worksheet XML from source ZIP to extract preserved metadata.
   *
   * Returns the parsed OoxmlWorksheet with all metadata (cols, views, etc.) for merging during
   * regeneration.
   */
  private def parsePreservedWorksheet(
    source: SourceContent,
    sheetPath: String
  ): XLResult[Option[OoxmlWorksheet]] =
    Try(withSourceZip(source)(zip => readZipEntry(zip, sheetPath))) match
      case Failure(e) =>
        Left(XLError.IOError(s"Failed to read preserved worksheet $sheetPath: ${e.getMessage}"))
      case Success(None) => Right(None)
      case Success(Some(xmlString)) =>
        for
          elem <- XmlSecurity.parseSafe(xmlString, sheetPath)
          worksheet <- OoxmlWorksheet
            .fromXml(elem)
            .left
            .map(err => XLError.ParseError(sheetPath, err): XLError)
        yield Some(worksheet)

  /**
   * The shared-string references (`t="s"` cells) of a SOURCE sheet part, by SAX scan: their count
   * (GH-304 subtracts a modified sheet's pre-edit contribution from the preserved count attribute)
   * and their positions (GH-768 orphan removal), against a source table of `tableSize` entries
   * (positions at or past it name no entry; see SharedStringCompaction). A missing part references
   * nothing; an unreadable one is Left.
   */
  private def scanSourceSstReferences(
    source: SourceContent,
    sheetPath: String,
    tableSize: Int
  ): Either[String, SharedStringCompaction.RefScan] =
    Try(
      withSourceZip(source)(
        _.withEntry(sheetPath)((_, in) => SharedStringCompaction.scan(in, tableSize))
      )
    ) match
      case Success(Some(scan)) => scan
      case Success(None) => Right(SharedStringCompaction.RefScan.empty)
      case Failure(e) => Left(s"Failed to read $sheetPath: ${e.getMessage}")

  /**
   * GH-768: whether the source table holds an entry no sheet part of the package references (the
   * check `compactSharedStrings` makes before copying a clean workbook verbatim). False when the
   * table or a sheet part cannot be read: the surgical path would keep every entry anyway.
   */
  private def sourceHasSharedStringOrphans(ctx: SourceContext): Boolean =
    parsePreservedSST(ctx.content).exists { table =>
      ctx.partManifest.entries.keysIterator
        .filter(SharedStringCompaction.isCellBearingPart)
        .toVector
        .sorted
        .foldLeft[Either[String, BitSet]](Right(BitSet.empty)) { (acc, path) =>
          acc.flatMap { seen =>
            scanSourceSstReferences(ctx.content, path, table.strings.size).map(seen | _.indices)
          }
        }
        .exists(referenced => table.strings.indices.exists(i => !referenced.contains(i)))
    }

  /**
   * Parse SharedStrings from source ZIP for modified sheet cell encoding.
   *
   * CRITICAL: Modified sheets need the SST to encode cells as t="s" (SST references) instead of
   * t="inlineStr" (inline strings). We copy the SST verbatim to output, but parse it here so
   * modified sheets can reference the same indices as unmodified sheets.
   */
  private def parsePreservedSST(source: SourceContent): Option[SharedStrings] =
    Try(withSourceZip(source)(zip => readZipEntry(zip, "xl/sharedStrings.xml"))) match
      case Failure(_) => None
      case Success(None) => None
      case Success(Some(xmlString)) =>
        XmlSecurity
          .parseSafe(xmlString, "xl/sharedStrings.xml")
          .toOption
          .flatMap(SharedStrings.fromXml(_).toOption)

  /**
   * Parse preserved styles.xml to extract namespace metadata, differential formats and the
   * unmodeled passthrough sections (GH-610: named styles, palette, extLst).
   *
   * Critical for preserving Excel extension namespaces (x14ac, x16r2, xr, mc:Ignorable) and
   * differential formats used by conditional formatting.
   */
  private def parsePreservedStylesMetadata(
    source: SourceContent
  ): (Option[MetaData], NamespaceBinding, Option[Elem], PreservedStyleParts) =
    val none = (None, TopScope, None, PreservedStyleParts.empty)
    Try(withSourceZip(source)(zip => readZipEntry(zip, "xl/styles.xml"))) match
      case Failure(_) => none
      case Success(None) => none
      case Success(Some(xmlString)) =>
        XmlSecurity.parseSafe(xmlString, "xl/styles.xml").toOption match
          case Some(elem) =>
            val dxfs = (elem \ "dxfs").headOption.collect { case e: Elem => e }
            (Some(elem.attributes), elem.scope, dxfs, PreservedStyleParts.fromXml(elem))
          case None => none

  /**
   * Conditional-formatting write plan (GH-136).
   *
   * @param condFmtBySheet
   *   the `<conditionalFormatting>` slot for every regenerated sheet (exactly one producer)
   * @param mergedDxfs
   *   the `<dxfs>` element for styles.xml: untouched source object when no sheet is cf-dirty,
   *   source-prefix + appended entries otherwise (append-only — existing indices never move)
   */
  private final case class CfWritePlan(
    condFmtBySheet: Map[Int, Seq[Elem]],
    mergedDxfs: Option[Elem],
    dxfIds: Map[com.tjclp.xl.styles.Dxf, Int]
  )

  /**
   * Pre-pass: decide per regenerated sheet whether its cf slot is CLEAN (reparse of the preserved
   * worksheet equals the model — emit today's source elements verbatim, zero trust regression) or
   * DIRTY (emit from the model via CfCodec), and plan the merged dxf table for the dirty sheets.
   *
   * The reparse dirty-gate is self-healing: the comparison is keyed by the SAME preserved part that
   * would be passed through, so a wrong sheet-path mapping compares unequal → dirty → emit from
   * model → correct output. A deterministic parser makes reparse-at-write equal parse-at-read for
   * untouched models. Deletion is honored: a cleared model compares dirty and emits nothing (no
   * resurrection).
   */
  private def planCfWrites(
    workbook: Workbook,
    sheetsToRegenerate: Set[Int],
    preservedWorksheets: Map[Int, XLResult[Option[OoxmlWorksheet]]],
    preservedDxfs: Option[Elem]
  ): CfWritePlan =
    import com.tjclp.xl.cf.{CfRule, ConditionalFormat}
    import com.tjclp.xl.ooxml.style.{DxfCodec, DxfTable}
    import com.tjclp.xl.ooxml.worksheet.CfCodec
    val sourceDxfChildren: Vector[Elem] =
      preservedDxfs.map(e => XmlUtil.getChildren(e, "dxf").toVector).getOrElse(Vector.empty)
    // Per regenerated sheet: Left(verbatim source elems) when clean, Right(sheet) when dirty.
    val decisions: Vector[(Int, Either[Seq[Elem], Sheet])] =
      sheetsToRegenerate.toVector.sorted
        .flatMap(idx => workbook.sheets.lift(idx).map(idx -> _))
        .map { case (idx, sheet) =>
          val sourceCf: Option[Seq[Elem]] =
            preservedWorksheets.get(idx).flatMap(_.toOption).flatten.map(_.conditionalFormatting)
          // GH-593: CLEAN needs the model to agree AND the source text to be in storage form —
          // bare `IFS(` parses to the same model as `_xlfn.IFS(`, so the model alone let a
          // bare-writing producer's text ride through every write
          sourceCf match
            case Some(srcElems)
                if CfCodec.parseAll(srcElems, sourceDxfChildren) == sheet.conditionalFormats &&
                  !CfCodec.needsStorageHealing(srcElems) =>
              idx -> Left(srcElems)
            case _ if sheet.conditionalFormats.isEmpty => idx -> Left(Seq.empty)
            case _ => idx -> Right(sheet)
        }
    // Dxf planning only when some sheet is cf-dirty: collect needed dxfs in
    // (sheetIdx, blockIdx, ruleIdx) order, reuse typed-equal source indices, dedup-append.
    val neededDxfs: Vector[com.tjclp.xl.styles.Dxf] =
      decisions.collect { case (_, Right(sheet)) =>
        CfCodec.collectDxfs(sheet.conditionalFormats)
      }.flatten ++ sheetsToRegenerate.toVector.sorted.flatMap(i =>
        com.tjclp.xl.ooxml.worksheet.AutoFilterCodec.dxfs(workbook.sheets(i).autoFilter)
      )
    val dxfPlan = DxfTable.plan(preservedDxfs, neededDxfs)
    // GH-471: on a FRESH write (no source styles part) the dxfs table preserved rules' dxfId
    // refs were baked against is gone — the rebuilt table would hold only the modeled dxfs and
    // the verbatim refs (7, 9, ...) would dangle out of range. Re-register each carried <dxf>
    // payload (dedup by payload; reuse a typed-equal planned entry) and renumber the refs at
    // emission. With a source present the table is append-only and original ids stay valid.
    val preservedDxfPayloads: Vector[String] =
      if preservedDxfs.isDefined then Vector.empty
      else
        decisions
          .collect { case (_, Right(sheet)) => sheet.conditionalFormats }
          .flatten
          .flatMap {
            case ConditionalFormat.Rules(_, rules, _) =>
              rules.collect { case CfRule.Preserved(_, _, Some(payload)) => payload }
            case _: ConditionalFormat.Preserved => Vector.empty
          }
          .distinct
    val (mergedDxfs, preservedDxfIds) =
      if preservedDxfPayloads.isEmpty then (dxfPlan.merged, Map.empty[String, Int])
      else
        val baseChildren: Vector[Elem] =
          dxfPlan.merged.map(e => XmlUtil.getChildren(e, "dxf").toVector).getOrElse(Vector.empty)
        val (ids, appended) =
          preservedDxfPayloads.foldLeft((Map.empty[String, Int], Vector.empty[Elem])) {
            case ((acc, app), payload) =>
              XmlSecurity.parseSafe(payload, "preserved dxf").toOption match
                case None => (acc, app) // non-canonical payload: leave the ref untouched
                case Some(el) =>
                  DxfCodec.parse(el).flatMap(dxfPlan.dxfIds.get) match
                    case Some(idx) => (acc + (payload -> idx), app)
                    case None => (acc + (payload -> (baseChildren.size + app.size)), app :+ el)
          }
        val merged =
          if appended.isEmpty then dxfPlan.merged
          else
            val children = baseChildren ++ appended
            Some(XmlUtil.elem("dxfs", "count" -> children.size.toString)(children*))
        (merged, ids)
    val condFmt: Map[Int, Seq[Elem]] = decisions.map {
      case (idx, Left(verbatim)) => idx -> verbatim
      case (idx, Right(sheet)) =>
        idx -> CfCodec.toElems(sheet.conditionalFormats, dxfPlan.dxfIds, preservedDxfIds)
    }.toMap
    CfWritePlan(condFmt, mergedDxfs, dxfPlan.dxfIds)

  /**
   * Pre-pass for the data-validation slot (GH-375, the planCfWrites contract): per regenerated
   * sheet, CLEAN (reparse of the preserved container equals the model — pass the source element
   * through verbatim, zero trust regression) or DIRTY (emit from the model via DataValidationCodec,
   * overlaying unmodeled container attributes of the source). A cleared model compares dirty and
   * emits nothing (no resurrection).
   */
  private def planDvWrites(
    workbook: Workbook,
    sheetsToRegenerate: Set[Int],
    preservedWorksheets: Map[Int, XLResult[Option[OoxmlWorksheet]]]
  ): Map[Int, Option[Elem]] =
    import com.tjclp.xl.ooxml.worksheet.DataValidationCodec
    sheetsToRegenerate.toVector.sorted
      .flatMap(idx => workbook.sheets.lift(idx).map(idx -> _))
      .map { case (idx, sheet) =>
        val sourceDv: Option[Elem] =
          preservedWorksheets.get(idx).flatMap(_.toOption).flatten.flatMap(_.dataValidations)
        // GH-593: CLEAN needs the model to agree AND the source text to be in storage form
        sourceDv match
          case Some(src)
              if DataValidationCodec.parseAll(Some(src)) == sheet.dataValidations &&
                !DataValidationCodec.needsStorageHealing(src) =>
            idx -> Some(src)
          case _ if sheet.dataValidations.isEmpty => idx -> None
          case _ => idx -> DataValidationCodec.toElem(sheet.dataValidations, sourceDv)
      }
      .toMap

  /**
   * Unified write: intelligently regenerates only what changed, preserves the rest.
   *
   * Strategy:
   *   - With source (surgical mode): Regenerate modified sheets, copy unmodified, preserve unknown
   *     parts
   *   - Without source (new workbook): Regenerate everything (graceful degradation)
   *
   * This unified path handles both surgical modification and normal writes.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def unifiedWrite(
    workbook: Workbook,
    sourceContext: Option[SourceContext],
    target: OutputTarget,
    config: WriterConfig
  ): WriteReport =
    val escapeFormulas = formulaEscapingRequested(config)

    // Determine modification tracking (all sheets modified if no source)
    val tracker = sourceContext.map(_.modificationTracker).getOrElse {
      ModificationTracker(
        modifiedSheets = workbook.sheets.indices.toSet,
        deletedSheets = Set.empty,
        reorderedSheets = false
      )
    }

    val (graph, preservableParts, regenerateParts) = sourceContext match
      case Some(ctx) =>
        val g = RelationshipGraph.fromManifest(ctx.partManifest)
        val pres = determinePreservableParts(workbook, ctx, g)
        val regen = determineRegenerateParts(workbook, ctx)
        (g, pres, regen)
      case None =>
        (RelationshipGraph.empty, Set.empty[String], Set.empty[String])

    // GH-315: resolve a sheet's SOURCE worksheet part by stable identity (the name as read; the
    // context re-keys on rename and drops on delete). An empty mapping is a context built without
    // identity info — fall back to index naming (legacy behavior). A MISS in a populated mapping
    // means the sheet has no source part (added in-session, or untracked direct surgery): no
    // preserved metadata and no pre-edit SST contribution — never another sheet's part.
    def sourceSheetPath(ctx: SourceContext, idx: Int): Option[String] =
      workbook.sheets.lift(idx).flatMap { sheet =>
        ctx.sheetPathMapping.get(sheet.name) match
          case some @ Some(_) => some
          case None if ctx.sheetPathMapping.isEmpty => Some(graph.pathForSheet(idx))
          case None => None
      }

    def sourceSheetRelsPath(ctx: SourceContext, idx: Int): Option[String] =
      sourceSheetPath(ctx, idx).map(partRelsPathOf)

    // GH-417: after a removal, parts reachable ONLY via the removed sheet's rel closure (its
    // drawing → chart → colors/style chain, exclusive media, their .rels) fall out of the write;
    // anything a surviving part references stays. Pruned paths leave BOTH the copy loop
    // (livePreservableParts below) and [Content_Types].xml (withoutParts on the final types).
    val removalOrphans: Set[String] = sourceContext match
      case Some(ctx) if tracker.deletedSheets.nonEmpty =>
        removalOrphanedParts(ctx, workbook.sheets.indices.flatMap(sourceSheetPath(ctx, _)).toSet)
      case _ => Set.empty

    val baseRegeneratedSheets = regeneratedSheets(workbook, tracker, config)

    val sharedStringsPath = "xl/sharedStrings.xml"
    val sourceHasSharedStrings = sourceContext.exists(_.partManifest.contains(sharedStringsPath))

    // The source's shared-string table, parsed once per write; None when the source has none or it
    // cannot be read.
    lazy val parsedSourceSST: Option[SharedStrings] =
      sourceContext.flatMap(ctx => parsePreservedSST(ctx.content))

    // One SAX scan per source sheet part, shared by the reference count (GH-304) and the orphan
    // removal (GH-768). A missing part references nothing; an unreadable one is Left. Positions are
    // checked against the parsed table's size, so the scan holds at most one bit per entry.
    val sourceRefScans = mutable.Map.empty[String, Either[String, SharedStringCompaction.RefScan]]
    def sourceRefScan(ctx: SourceContext, path: String) =
      sourceRefScans.getOrElseUpdate(
        path,
        scanSourceSstReferences(ctx.content, path, parsedSourceSST.fold(0)(_.strings.size))
      )
    def sourceRefCount(ctx: SourceContext, path: String): Int =
      sourceRefScan(ctx, path).fold(_ => 0, _.count)

    // GH-315: a DELETED sheet's source parts are the manifest's worksheet parts no live sheet
    // claims (identity-keyed and rename-stable, so only genuinely deleted parts remain).
    val deletedSheetParts: Vector[String] = sourceContext
      .filter(_.modificationTracker.deletedSheets.nonEmpty)
      .map { ctx =>
        val claimed = workbook.sheets.indices.flatMap(sourceSheetPath(ctx, _)).toSet
        ctx.partManifest.entries.keysIterator
          .filter(p => p.startsWith("xl/worksheets/") && !p.startsWith("xl/worksheets/_rels/"))
          .filterNot(claimed)
          .toVector
          .sorted
      }
      .getOrElse(Vector.empty)

    // One entry per text cell of the given sheets, in deterministic ref order (GH-277: the SST
    // count attribute counts references).
    def textCellEntries(idxs: Vector[Int]): Vector[SSTEntry] =
      idxs.flatMap { idx =>
        workbook.sheets.lift(idx).toList.flatMap { sheet =>
          sheet.cells.iterator.toVector.sortBy(_.ref.toA1).flatMap { cell =>
            cell.value match
              case CellValue.Text(str) => Some(Left(str))
              case CellValue.RichText(rt) => Some(Right(rt))
              case _ => None
          }
        }
      }

    // The sheets whose parts this write emits from the model: the regenerated ones plus any sheet
    // with no source part (GH-323).
    def writtenFromModel(regen: Set[Int]): Vector[Int] = sourceContext match
      case Some(ctx) =>
        (regen ++ workbook.sheets.indices.filter(sourceSheetPath(ctx, _).isEmpty)).toVector.sorted
      case None => workbook.sheets.indices.toVector

    // SST Strategy:
    // - If modified sheets have new strings not in preserved SST → regenerate (to avoid inline string corruption)
    // - If modified sheets only use existing SST strings → copy verbatim (byte-perfect preservation)
    // - If no source SST → generate according to policy
    // - GH-768: entries no cell references after the edit leave the table (see removeOrphans)
    // - GH-781: no string is added while a copied part holds a value naming no entry (appendBlocked)
    def planSharedStrings(regen: Set[Int]): SstPlan =
      if escapeFormulas && sourceHasSharedStrings then escapedSharedStrings(regen)
      else if sourceHasSharedStrings then
        // Parse preserved SST (sourceContext guaranteed to exist if sourceHasSharedStrings is true)
        val parsedSST = parsedSourceSST

        // The sheets this write emits from the model are accounted, not only the modified ones:
        // a regenerated part encodes all its text through whatever SST ships, and a sheet can be
        // regenerated without being modified (a metadata change regenerates every sheet), so its
        // t="s" cells can change in number (GH-784). A NEW sheet (no source counterpart by
        // identity, GH-315, GH-323) is among them; its pre-edit contribution is naturally 0.
        val sstAccountedSheets: Vector[Int] = writtenFromModel(regen)

        // Check if modified sheets contain NEW strings not in the preserved SST.
        // Entries are collected PER REFERENCE (one per text cell, GH-277: the SST count attribute
        // counts references) in deterministic ref order, and compared EXACTLY — no Unicode
        // normalization, byte-different spellings are different strings (GH-277/GH-289).
        val modifiedSheetRefEntries: Vector[Either[String, RichText]] =
          textCellEntries(sstAccountedSheets)

        val preservedEntries: Set[Either[String, RichText]] =
          parsedSST.map(_.strings.toSet).getOrElse(Set.empty)

        // New entries in deterministic first-reference order, storing ORIGINAL strings —
        // normalization is for comparison only, never storage (GH-277)
        val newEntries =
          modifiedSheetRefEntries.distinct.filterNot(preservedEntries.contains)

        // GH-304: the count attribute counts REFERENCES, and edits can REMOVE or DUPLICATE
        // references to existing strings, not just add new ones. Recount the modified sheets'
        // contribution exactly: preserved sheets keep their counted contribution (original count
        // minus the modified sheets' pre-edit t="s" cells), while modified sheets contribute one
        // reference per post-edit text cell (regenerated sheets encode ALL text via the SST).
        // GH-315: each modified sheet's pre-edit part resolves by IDENTITY — after a deletion the
        // current index no longer names the right source part.
        val preEditModifiedRefs = sourceContext
          .map { ctx =>
            sstAccountedSheets
              .map(idx => sourceSheetPath(ctx, idx).fold(0)(sourceRefCount(ctx, _)))
              .sum
          }
          .getOrElse(0)
        // GH-315: a DELETED sheet's references leave the workbook with it.
        val deletedSheetRefs = sourceContext
          .map(ctx => deletedSheetParts.map(sourceRefCount(ctx, _)).sum)
          .getOrElse(0)
        val exactTotalCount = parsedSST match
          case Some(preserved) =>
            math.max(
              0,
              preserved.totalCount - preEditModifiedRefs - deletedSheetRefs +
                modifiedSheetRefEntries.size
            )
          case None => modifiedSheetRefEntries.size

        val orphanRemoval = (sourceContext, parsedSST) match
          case (Some(ctx), Some(preserved)) =>
            removeOrphans(ctx, preserved, newEntries, regen)
          case _ => None

        // GH-781: checked only once orphan removal declined (it never plans with such a part)
        lazy val blocked = sourceContext.exists(appendBlocked(_, regen))

        orphanRemoval match
          case Some(plan) => plan
          case None if newEntries.nonEmpty && !blocked =>
            // New strings detected → build SST from preserved + new entries only
            // Do NOT use SharedStrings.fromWorkbook (includes ALL sheets, even binary system sheets!)
            val combinedEntries =
              parsedSST.map(_.strings).getOrElse(Vector.empty) ++ newEntries

            // Create new SST with combined entries — exact-string keys for plain entries (GH-289),
            // full-run-structure keys for RichText entries (GH-303); exact per-reference total
            // count for the modified sheets (GH-304)
            val combinedSST = SharedStrings.fromDedupedEntries(combinedEntries, exactTotalCount)
            SstPlan(Some(combinedSST), true)
          case None =>
            // GH-781: with the append blocked, a new string is written inline and is no reference
            val keptTotalCount =
              if newEntries.nonEmpty then
                math.max(
                  0,
                  exactTotalCount - modifiedSheetRefEntries.count(e =>
                    !preservedEntries.contains(e)
                  )
                )
              else exactTotalCount
            parsedSST match
              case Some(preserved) if preserved.totalCount != keptTotalCount =>
                // GH-304: same strings, changed reference count → re-emit the SST with the exact
                // count, same entries in the same order.
                SstPlan(Some(preserved.copy(totalCount = keptTotalCount)), true)
              case _ =>
                // No count drift → copy preserved SST verbatim for byte-perfect preservation
                SstPlan(parsedSST, false)
      else
        // No source SST - generate if policy allows. A surgical write builds the table from the
        // sheets it writes: a sheet copied verbatim keeps its inline strings, so its text in the
        // table would be referenced by no cell (GH-768).
        val written = sourceContext match
          case Some(_) => writtenFromModel(regen).flatMap(workbook.sheets.lift)
          case None => workbook.sheets
        val fromWritten = SharedStrings.fromSheets(written, escapeFormulas)
        val generated = config.sstPolicy match
          case SstPolicy.Always => Some(fromWritten)
          case SstPolicy.Never => None
          case SstPolicy.Auto =>
            if SharedStrings.shouldUseSST(workbook) && fromWritten.strings.nonEmpty then
              Some(fromWritten)
            else None
        // GH-781: a copied part's t="s" value names no entry of an absent table; a new table
        // would give it one, so the regenerated sheets keep their strings inline instead
        if generated.isDefined && sourceContext.exists(appendBlocked(_, regen)) then
          SstPlan(None, false)
        else SstPlan(generated, generated.isDefined)

    /*
     * The source parts a write that emits `written` from the model copies byte for byte and whose
     * cells can reference the shared-string table: the worksheets of the other sheets (with their
     * sheet index), and the preserved macro sheets and revision logs xl does not model.
     */
    def copiedCellBearingParts(
      ctx: SourceContext,
      written: Vector[Int]
    ): (Vector[(Int, String)], Vector[String]) =
      val claimed = workbook.sheets.indices.flatMap(sourceSheetPath(ctx, _)).toSet
      val modeled = workbook.sheets.indices
        .filterNot(written.contains)
        .flatMap(idx => sourceSheetPath(ctx, idx).map(idx -> _))
        .toVector
      val unmodeled = (preservableParts -- removalOrphans).toVector.sorted
        .filter(SharedStringCompaction.isCellBearingPart)
        .filterNot(p => claimed.contains(p) || deletedSheetParts.contains(p))
      (modeled, unmodeled)

    /*
     * GH-781: whether this write must add no string to the table. An added string takes a position
     * past the source table's end, and a t="s" value in a copied part that names no entry (an
     * index at or past the table's size, or a value SharedStringIndex does not read as an index,
     * counted in RefScan.outOfRange) could come to name it, changing a cell nobody edited. A part
     * that cannot be read may hold such a value. When a copied part holds one, nothing is added
     * and the regenerated sheets write their new strings inline (ECMA-376 Part 1, §18.3.1.4
     * t="inlineStr"). The scans are the ones orphan removal uses (sourceRefScan), so each copied
     * part is read at most once per write.
     */
    def appendBlocked(ctx: SourceContext, regen: Set[Int]): Boolean =
      val (modeled, unmodeled) = copiedCellBearingParts(ctx, writtenFromModel(regen))
      (modeled.iterator.map(_._2) ++ unmodeled.iterator)
        .exists(sourceRefScan(ctx, _).fold(_ => true, _.outOfRange > 0))

    /*
     * Formula escaping regenerates every worksheet (regeneratedSheets), so the table is built from
     * the cells. A macro sheet or revision log is still copied byte for byte and keeps the source
     * positions its t="s" values name (GH-783). When such a part references the source table, the
     * table keeps the source order up to the highest position the copied parts reference (an entry
     * neither they nor a cell reference becomes empty, as in removeOrphans; the rest above it are
     * dropped), and the cells' strings follow. When a copied part blocks an append
     * (appendBlocked), the source table ships with its entries unchanged and a cell whose escaped
     * text it lacks is written inline.
     */
    def escapedSharedStrings(regen: Set[Int]): SstPlan =
      val built = SharedStrings.fromWorkbook(workbook, escapeFormulas = true)
      (sourceContext, parsedSourceSST) match
        case (Some(ctx), Some(preserved)) =>
          val (modeled, unmodeled) = copiedCellBearingParts(ctx, writtenFromModel(regen))
          val scans = (modeled.map(_._2) ++ unmodeled).map(sourceRefScan(ctx, _))
          val copiedCount = scans.map(_.fold(_ => 0, _.count)).sum
          if appendBlocked(ctx, regen) then
            val cellEntries: Iterator[SSTEntry] =
              workbook.sheets.iterator.flatMap(_.cells.iterator).flatMap { cell =>
                cell.value match
                  case CellValue.Text(str) => Some(Left(CellValue.escape(str)))
                  case CellValue.RichText(rt) => Some(Right(rt))
                  case _ => None
              }
            val inTable = cellEntries.count(_.fold(preserved.indexOf, preserved.indexOf).isDefined)
            SstPlan(Some(preserved.copy(totalCount = inTable + copiedCount)), true)
          else
            val referenced =
              scans.foldLeft(BitSet.empty)((acc, s) => acc | s.fold(_ => BitSet.empty, _.indices))
            referenced.lastOption match
              case None => SstPlan(Some(built), true)
              case Some(pinnedMax) =>
                val cellEntries = built.strings.toSet
                val orphans = BitSet.fromSpecific(
                  preserved.strings.indices.filter(i =>
                    !referenced.contains(i) && !cellEntries.contains(preserved.strings(i))
                  )
                )
                val kept =
                  SharedStringCompaction.withoutOrphans(preserved.strings, orphans, pinnedMax)
                val keptSet = kept.toSet
                val table = SharedStrings.fromDedupedEntries(
                  kept ++ built.strings.filterNot(keptSet.contains),
                  built.totalCount + copiedCount
                )
                SstPlan(Some(table), true)
        case _ => SstPlan(Some(built), true)

    /*
     * GH-768: the entries of the preserved table no cell references once this write lands, removed
     * so that text an edit took out of every cell leaves the package. A part copied verbatim keeps
     * its t="s" positions, so an orphan at or below the highest position such a part references
     * becomes an empty entry and one above it is dropped (SharedStringCompaction.withoutOrphans);
     * the regenerated parts look every string up again. When no part is copied, every entry no
     * regenerated cell references is dropped.
     *
     * Without compactSharedStrings, only the entries this edit released are considered (those the
     * regenerated or deleted parts referenced before the edit), so a write that removes no string
     * scans no untouched part. With it, every entry is considered, and the untouched sheets that
     * reference a position past the first orphan are regenerated instead (extraRegenerated) so the
     * table needs no empty entries; a part xl does not model (a macro sheet, a revision log) is never
     * regenerated, so it still pins the positions it references.
     *
     * None keeps the GH-304 append/recount plan: nothing to remove, a copied part could not be
     * read (an unread part may reference any entry), or a copied part has a t="s" value that names
     * no entry (an index at or past the table's size, ECMA-376 §18.4.9): such a part is malformed,
     * so it is treated like an unreadable one and every entry is kept. In those two cases
     * appendBlocked also holds, so the plan adds no string either (GH-781).
     */
    def removeOrphans(
      ctx: SourceContext,
      preserved: SharedStrings,
      newEntries: Vector[SSTEntry],
      regen: Set[Int]
    ): Option[SstPlan] =
      import SharedStringCompaction.RefScan
      val written = writtenFromModel(regen)
      // one entry per text cell; order does not matter here, so no per-cell sort
      val writtenEntries: Vector[SSTEntry] =
        written.iterator
          .flatMap(workbook.sheets.lift)
          .flatMap(_.cells.iterator)
          .flatMap { cell =>
            cell.value match
              case CellValue.Text(str) => Some(Left(str))
              case CellValue.RichText(rt) => Some(Right(rt))
              case _ => None
          }
          .toVector
      def lookup(table: SharedStrings, entry: SSTEntry): Option[Int] =
        entry.fold(table.indexOf, table.indexOf)
      val writtenReferenced: BitSet =
        writtenEntries.iterator.flatMap(lookup(preserved, _)).to(BitSet)

      val (copiedModeled, copiedUnmodeled) = copiedCellBearingParts(ctx, written)
      val copiedPaths = copiedModeled.map(_._2) ++ copiedUnmodeled
      val allEntries = BitSet.fromSpecific(preserved.strings.indices)

      val candidates: BitSet =
        if copiedPaths.isEmpty || config.compactSharedStrings then allEntries
        else
          val preEdit = (written.flatMap(sourceSheetPath(ctx, _)) ++ deletedSheetParts)
            .map(p => sourceRefScan(ctx, p).fold(_ => BitSet.empty, _.indices))
            .foldLeft(BitSet.empty)(_ | _)
          preEdit & allEntries
      val released = candidates &~ writtenReferenced

      if released.isEmpty then None
      else
        val copiedScans: Either[String, Vector[RefScan]] =
          if copiedPaths.isEmpty then Right(Vector.empty)
          else
            copiedPaths.foldLeft[Either[String, Vector[RefScan]]](Right(Vector.empty)) {
              (acc, path) => acc.flatMap(scans => sourceRefScan(ctx, path).map(scans :+ _))
            }
        copiedScans.toOption.filter(_.forall(_.outOfRange == 0)).flatMap { scans =>
          val copiedReferenced = scans.foldLeft(BitSet.empty)(_ | _.indices)
          val orphans = released &~ copiedReferenced
          orphans.headOption.flatMap { firstOrphan =>
            val blocking = copiedModeled.zip(scans).collect {
              case ((idx, _), scan) if scan.maxIndex > firstOrphan => idx
            }
            if config.compactSharedStrings && blocking.nonEmpty then
              Some(SstPlan(None, false, extraRegenerated = blocking.toSet))
            else
              val pinnedMax = scans.foldLeft(-1)((m, s) => math.max(m, s.maxIndex))
              val kept =
                SharedStringCompaction.withoutOrphans(preserved.strings, orphans, pinnedMax)
              val entries = kept ++ newEntries
              val table = SharedStrings.fromDedupedEntries(entries, 0)
              val count =
                scans.map(_.count).sum + writtenEntries.count(lookup(table, _).isDefined)
              Some(SstPlan(Some(table.copy(totalCount = count)), true))
          }
        }

    // compactSharedStrings: the untouched sheets that pinned an orphan are regenerated, and the
    // table is planned again with them among the written sheets (the set only grows, so this ends).
    @scala.annotation.tailrec
    def settleSharedStrings(regen: Set[Int]): (SstPlan, Set[Int]) =
      val plan = planSharedStrings(regen)
      if plan.extraRegenerated.isEmpty then (plan, regen)
      else settleSharedStrings(regen ++ plan.extraRegenerated)
    val (sstPlan, sheetsToRegenerate) = settleSharedStrings(baseRegeneratedSheets)
    val unboundSst = sstPlan.sst
    val regenerateSharedStrings = sstPlan.regenerate

    // xl/calcChain.xml lists every formula cell by sheet id, and Excel checks it on open: an entry
    // naming a cell that holds no formula triggers the repair prompt. xl neither reads nor emits
    // the part, and a regenerated worksheet may have added, moved or removed formula cells, so the
    // source chain leaves the package (part, Override, Relationship) whenever a worksheet is
    // rewritten or a sheet is removed. Excel rebuilds the chain on its next save; its absence does
    // not force a recalculation on open. A clean write copies the archive verbatim and never
    // reaches this path (GH-555).
    // see: https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-the-calculation-chain
    val droppedCalcChain: Set[String] =
      if sourceContext.exists(_.partManifest.contains(XmlUtil.calcChainPath)) &&
        (sheetsToRegenerate.nonEmpty || tracker.deletedSheets.nonEmpty)
      then Set(XmlUtil.calcChainPath)
      else Set.empty
    val livePreservableParts = preservableParts -- removalOrphans -- droppedCalcChain

    val movedConversations = sourceContext
      .filter(_.xmlGridEdits.nonEmpty)
      .map { ctx =>
        withSourceZip(ctx.content) { archive =>
          ctx.xmlGridEdits.iterator.flatMap { (owner, edits) =>
            val rels = parseOptionalEntry(archive, partRelsPathOf(owner))(Relationships.fromXml)
            rels.toList
              .flatMap(_.findAllByType(ThreadedCommentsXml.threadRel))
              .filter(_.targetMode.forall(_ == "Internal"))
              .flatMap(r => resolveRelTarget(owner, r.target))
              .filter(livePreservableParts)
              .flatMap { part =>
                archive
                  .withEntry(part) { (_, in) =>
                    val root = scala.xml.XML
                      .withSAXParser(XmlSecurity.secureSaxParserFactory().newSAXParser())
                      .load(in)
                    val updated = ThreadedCommentsXml
                      .move(part, root, com.tjclp.xl.context.WorksheetGridEdit.anchor(edits, _))
                      .fold(e => throw com.tjclp.xl.error.XLException(e), identity)
                    Option.unless(updated eq root)(part -> updated)
                  }
                  .flatten
              }
          }.toMap
        }
      }
      .getOrElse(Map.empty[String, Elem])

    val sharedStringsInOutput = sourceHasSharedStrings || regenerateSharedStrings
    // Regenerated sheets ALWAYS encode against whatever SST ships in the output — preserved,
    // combined, or freshly generated. The old `if regenerateSharedStrings then sst else None`
    // orphaned a verbatim-copied SST: modified sheets re-inlined every string while
    // sharedStrings.xml still shipped (GH-277).

    // Build style index (automatic optimization based on sourceContext). Any sheet regenerated
    // from a source-backed workbook needs a local-to-workbook style remapping.
    val (baseStyleIndex, sheetRemappings) =
      StyleIndex.fromWorkbook(workbook, sheetsRequiringRemapping = sheetsToRegenerate)
    val phonetic = PhoneticXml.bind(workbook, baseStyleIndex)
    val styleIndex = phonetic.index
    val sst = unboundSst.map(phonetic.sst)
    val sstForSheets = sst

    // Parse preserved styles metadata (namespaces, dxfs, named styles, palette) if source available
    val (preservedStylesAttrs, preservedStylesScope, preservedDxfs, preservedStyleParts) =
      sourceContext match
        case Some(ctx) => parsePreservedStylesMetadata(ctx.content)
        case None => (None, TopScope, None, PreservedStyleParts.empty)

    // GH-136: parse each regenerated sheet's preserved worksheet ONCE — the cf pre-pass and the
    // sheet loop below both consume this cache (no double parse of large worksheets).
    // GH-315: the source part resolves by identity, so after a delete/reorder every sheet merges
    // ITS OWN preserved metadata (cols, views, drawing refs), not a positional neighbor's.
    val preservedWorksheets: Map[Int, XLResult[Option[OoxmlWorksheet]]] =
      sourceContext match
        case Some(ctx) =>
          sheetsToRegenerate.toVector.sorted
            .filter(workbook.sheets.indices.contains)
            .map(idx =>
              idx -> (sourceSheetPath(ctx, idx) match
                case Some(path) => parsePreservedWorksheet(ctx.content, path)
                case None => Right(None))
            )
            .toMap
        case None => Map.empty

    // Validate source-dependent edits before emitting any ZIP member.
    preservedWorksheets.foreach { (index, prior) =>
      for
        original <- prior.toOption.flatten
        sheet <- workbook.sheets.lift(index)
      do
        SparklineXml
          .checkSourceEdit(original.extLst, sheet.sparklineGroups, sheet.name.value)
          .fold(e => throw com.tjclp.xl.error.XLException(e), identity)
    }

    // GH-136: plan conditional-formatting emission + dxf-table merge BEFORE writeStyles —
    // styles.xml is written before the sheet loop, so dxf indices must be assigned up front.
    val cfPlan = planCfWrites(workbook, sheetsToRegenerate, preservedWorksheets, preservedDxfs)

    // GH-375: plan the per-sheet data-validation slot (clean → verbatim source container,
    // dirty/fresh → DataValidationCodec emission)
    val dvPlan = planDvWrites(workbook, sheetsToRegenerate, preservedWorksheets)

    val styles = OoxmlStyles(
      styleIndex,
      preservedStylesAttrs,
      preservedStylesScope,
      cfPlan.mergedDxfs,
      preservedStyleParts,
      phonetic.raw
    )

    // GH-387: a scratch write (no source theme to copy) whose emitted artifacts reference theme
    // colors must ship a theme part — the <color theme="N"/> records in styles.xml/dxfs/rich-text
    // runs are otherwise unresolvable inside the package (Excel silently substitutes its built-in
    // Office theme; strict consumers see a self-inconsistent package). RGB/indexed-only workbooks
    // gain no part; source-backed writes keep the preservation path untouched.
    val needsGeneratedTheme: Boolean =
      sourceContext.isEmpty && {
        def isThemeColor(c: Color): Boolean = c match
          case Color.Theme(_, _) => true
          case Color.Rgb(_) => false
        def fillHasTheme(f: Fill): Boolean = f match
          case Fill.Solid(c) => isThemeColor(c)
          case Fill.Pattern(fg, bg, _) => fg.exists(isThemeColor) || bg.exists(isThemeColor)
          case Fill.None => false
        def borderHasTheme(b: Border): Boolean =
          Seq(b.left, b.right, b.top, b.bottom, b.diagonal.side)
            .exists(_.color.exists(isThemeColor))
        styleIndex.fonts.exists(_.color.exists(isThemeColor)) ||
        styleIndex.fills.exists(fillHasTheme) ||
        styleIndex.borders.exists(borderHasTheme) ||
        cfPlan.mergedDxfs.exists(dxfs => (dxfs \\ "_").exists(_.attribute("theme").isDefined)) ||
        workbook.sheets.exists(_.cells.iterator.exists(_.value match
          case CellValue.RichText(rt) =>
            rt.runs.exists(_.font.exists(_.color.exists(isThemeColor)))
          case _ => false))
      }

    // Build comments data and VML drawings
    val commentsBySheet = buildCommentsData(workbook).view
      .mapValues(c =>
        if phonetic.ids.isEmpty then c
        else c.copy(comments = c.comments.map(n => n.copy(text = phonetic.text(n.text))))
      )
      .toMap
    val vmlDrawings = commentsBySheet.map { case (idx, comments) =>
      idx -> VmlDrawing.generateForComments(comments, idx)
    }

    // GH-315: ONE deterministic comment-part assignment for every regenerated sheet that emits
    // comments — the rels/emission sites, the preserved-VML skip set (the GH-292 mirroring
    // requirement) and the content-type registration below all consume THIS map. Identity-mapped
    // sheets keep their source part; unmapped sheets (fresh comments) allocate numbers ABOVE
    // everything any manifest comment/VML part or mapping value claims — the drawing layer's
    // maxDrawingNum+1 precedent — so a fresh comments{n}.xml (and its paired vmlDrawing{n}.vml)
    // can never collide with a surviving sheet's identity-mapped part. In the no-source case the
    // counter starts at 1, yielding Excel's own sequential numbering across commented sheets.
    val commentPathBySheet: Map[Int, String] =
      val mapping = sourceContext.map(_.commentPathMapping).getOrElse(Map.empty)
      val claimedPaths =
        sourceContext.map(_.partManifest.entries.keySet).getOrElse(Set.empty) ++ mapping.values
      val maxClaimedNum = claimedPaths
        .flatMap {
          case legacyCommentPathPattern(n) => Some(n.toInt)
          case legacyVmlPathPattern(n) => Some(n.toInt)
          case _ => None
        }
        .maxOption
        .getOrElse(0)
      sheetsToRegenerate.toVector.sorted
        .filter(commentsBySheet.contains)
        .foldLeft((Map.empty[Int, String], maxClaimedNum + 1)) { case ((acc, next), idx) =>
          workbook.sheets.lift(idx).flatMap(s => mapping.get(s.name)) match
            case Some(mapped) => (acc.updated(idx, mapped), next)
            case None => (acc.updated(idx, s"xl/comments$next.xml"), next + 1)
        }
        ._1

    // The exact VML parts those assignments emit (legacy-numbered comment parts pair with
    // vmlDrawing{n}.vml; foreign dialects resolve through the preserved rels, GH-292).
    val vmlPathBySheet: Map[Int, String] = commentPathBySheet.map { case (idx, commentPath) =>
      idx -> vmlPathForSheet(
        sourceContext,
        sourceContext.flatMap(sourceSheetRelsPath(_, idx)),
        idx,
        commentPath
      )
    }

    // VML parts the regeneration supersedes, excluded from the verbatim copy loop (GH-292/GH-315):
    // each regenerated sheet's source-numbered VML (comment removal must drop it) AND the emission
    // target from the SAME per-write assignment the emission consumes. Hoisted so the content-type
    // reconciliation below (GH-322) and the copy loop share one definition.
    val vmlPathsToSkip: Set[String] = sourceContext match
      case None => Set.empty
      case Some(ctx) =>
        sheetsToRegenerate.flatMap { idx =>
          workbook.sheets.lift(idx) match
            case None => Set.empty[String]
            case Some(sheet) =>
              val sourceRels = sourceSheetRelsPath(ctx, idx)
              val mapped = ctx.commentPathMapping.get(sheet.name)
              val emitted = commentPathBySheet.get(idx)
              (mapped.toList ++ emitted.toList)
                .toSet[String]
                .map(cp => vmlPathForSheet(Some(ctx), sourceRels, idx, cp))
        }

    // GH-557/GH-595: the source's table parts by table name — (part path, parsed part) —
    // resolved through each sheet's identity-keyed rels (the reader's own route). Each table keeps
    // its source PART NUMBER (an untouched sibling sheet's verbatim rels still name it) and lends
    // its revision uids to the regenerated part. Table parts are known parts (never
    // verbatim-copied) and tiny, so one pass per write that has any.
    val sourceTableParts: Map[String, (String, OoxmlTable)] = sourceContext match
      case Some(ctx)
          if ctx.partManifest.entries.keysIterator.exists(tablePartNumber(_).isDefined) =>
        withSourceZip(ctx.content) { z =>
          workbook.sheets.indices
            .flatMap(sourceSheetRelsPath(ctx, _))
            .filter(ctx.partManifest.contains)
            .flatMap(relsPath => parseOptionalEntry(z, relsPath)(Relationships.fromXml).toList)
            .flatMap(_.relationships)
            .filter(_.`type` == XmlUtil.relTypeTable)
            .flatMap(rel => normalizeSheetRelTarget(rel.target))
            .distinct
            .flatMap(path => parseOptionalEntry(z, path)(OoxmlTable.fromXml).map(_ -> path))
            .map { case (table, path) => table.name -> (path, table) }
            .toMap
        }
      case _ => Map.empty
    val sourceTablePartNumbers: Map[String, Long] = sourceTableParts.flatMap {
      case (name, (path, _)) => tablePartNumber(path).map(name -> _)
    }
    val sourceTablesByName: Map[String, OoxmlTable] = sourceTableParts.map {
      case (name, (_, table)) => name -> table
    }

    // Build table data: source-keyed part numbers, fresh ones past the highest in use
    val (tablesBySheet, tableIds, tableIdMap) = buildTablesData(workbook, sourceTablePartNumbers)

    // A source table part this write does not emit (its table vanished) leaves the package
    // registration too: the part is never verbatim-copied, so a kept Override would name nothing.
    val staleTableParts: Set[String] =
      sourceTableParts.values.map(_._1).toSet -- tableIds.map(id => s"xl/tables/table$id.xml")

    // GH-221: drawing-layer plan — snapshot-equality dirty test, media dedup, first-drawing wiring
    val drawingPlan = planDrawingWrites(workbook, sourceContext, sheetsToRegenerate)

    // Preserve structural parts from source (or fallback to minimal). Parsed UNGATED (GH-320):
    // the metadata-modified path needs the preserved workbook element (carry-through) and the
    // preserved rels (sheet-rId reconciliation) too, not just the byte-stable path.
    val (preservedStructCt, preservedStructRootRels, preservedStructWbRels, preservedStructWb) =
      sourceContext match
        case Some(ctx) => parsePreservedStructure(ctx.content)
        case None => (None, None, None, None)

    // IMPORTANT: When metadata is modified (add/remove/rename/reorder sheets), the workbook
    // skeleton MUST be regenerated from the domain — these gated views feed the byte-stable
    // preservation branches only.
    val metadataStable = !tracker.modifiedMetadata

    // GH-714: dynamic-array anchors carry `cm`, an index into the workbook's cell-metadata part.
    // The variants the REGENERATED sheets hold (verbatim sheets keep their own bytes) are planned
    // against the source part: reused when it already has their XLDAPR blocks, appended when it
    // lacks one (existing indices never move — rich-value `vm`s and foreign `cm`s stay valid), or
    // generated when the package has none. No dynamic record means no plan: today's exact bytes.
    val neededDynamic: Set[ArrayMode.Dynamic] = dynamicVariants(workbook, sheetsToRegenerate)
    val sourceMetadataPath: Option[String] =
      if neededDynamic.isEmpty then None
      else preservedStructWbRels.flatMap(SheetMetadataPart.locate)
    val sourceMetadataPresent: Boolean =
      sourceMetadataPath.exists(path => sourceContext.exists(_.partManifest.contains(path)))
    val sourceMetadataXml: Option[String] = (sourceContext, sourceMetadataPath) match
      case (Some(ctx), Some(path)) if sourceMetadataPresent =>
        withSourceZip(ctx.content)(readZipEntry(_, path))
      case _ => None
    // a relationship naming a part the package lacks (dangling): the part is generated AT that
    // target, so the relationship (and any Override for it) points at a real part again
    val danglingMetadataPath: Option[String] =
      sourceMetadataPath.filterNot(_ => sourceMetadataPresent)
    val metadataPlan: SheetMetadataPart.CellMetadataPlan =
      (sourceMetadataPath, sourceMetadataXml) match
        // a present part that cannot be read: nothing to extend, and a second part would orphan
        // whatever else it holds — the records are written without `cm` (the report says so)
        case (Some(_), None) if sourceMetadataPresent => SheetMetadataPart.CellMetadataPlan.none
        case (Some(path), Some(xml)) =>
          SheetMetadataPart.plan(Some(xml), neededDynamic, path)
        case _ => SheetMetadataPart.plan(None, neededDynamic)
    val generatedMetadataPath: Option[String] = metadataPlan.output match
      case SheetMetadataPart.MetadataOutput.Generated(_) =>
        val claimed = sourceContext.map(_.partManifest.entries.keySet).getOrElse(Set.empty)
        danglingMetadataPath.orElse(
          // total: `Iterator.from(2)` never ends and the package names finitely many parts, so
          // `next()` always finds a free name
          Some(
            (Iterator.single(SheetMetadataPart.defaultPath) ++
              Iterator.from(2).map(n => s"xl/metadata$n.xml")).filterNot(claimed.contains).next()
          )
        )
      case _ => None
    // GH-714: the report's downgrade is read off this plan — a needed variant it allocated no `cm`
    val metadataDowngrade: Option[String] =
      Option.when(neededDynamic.exists(v => !metadataPlan.cmOf.contains(v)))(
        sourceMetadataPath.getOrElse(SheetMetadataPart.defaultPath)
      )
    // the source path whose bytes this write replaces (skipped by the verbatim copy loop)
    val appendedMetadataPath: Option[String] = metadataPlan.output match
      case SheetMetadataPart.MetadataOutput.Appended(_) => sourceMetadataPath
      case _ => None
    val preservedContentTypes = preservedStructCt.filter(_ => metadataStable)
    val preservedWorkbook = preservedStructWb.filter(_ => metadataStable)

    // GH-314: the preserved [Content_Types].xml matters even when metadata changed — exotic
    // preserved parts (pivots, custom XML, macro payloads) still ride the verbatim copy loop and
    // must stay registered, so the regenerate-from-minimal branch below reconciles instead of
    // dropping their overrides.
    val preservedContentTypesForReconcile: Option[ContentTypes] = preservedStructCt

    // GH-320: workbook.xml.rels is regenerated IN THE SAME PASS as workbook.xml. Sheet rIds are
    // reused from the source rels (matched by identity-resolved source part) and never renumbered;
    // non-sheet rels ride through with stable ids; fresh sheets allocate above the max id. The
    // resulting ids feed the <sheet r:id> emission below, so every reference resolves by
    // construction. (LibreOffice numbers rels theme-first — renumbering sheets rId1..N against the
    // verbatim rels made the first sheet resolve to xl/theme/theme1.xml: a data-corruption class.)
    val sheetSourcePaths: Vector[Option[String]] =
      workbook.sheets.indices.toVector.map(idx => sourceContext.flatMap(sourceSheetPath(_, idx)))
    // GH-327: a sheet's OUTPUT part keeps its identity-resolved SOURCE name whether it is
    // regenerated or copied verbatim. Naming regenerated parts by INDEX collided with an
    // unmodified neighbor riding verbatim copy to the same physical path whenever the source's
    // sheetN.xml numbering was permuted vs logical order (Excel reorders on disk) — a duplicate
    // zip entry that killed the whole write. Sheets with no source part (fresh, or no source at
    // all) allocate numbers ABOVE everything any manifest worksheet part or identity mapping
    // claims (the comment-part precedent), so a fresh part can never collide either. Physical
    // writes, sheet rels, and the workbook-rels reconciliation ALL consume this one vector.
    val sheetOutputPaths: Vector[String] =
      val claimedPaths =
        sourceContext.map(_.partManifest.entries.keySet).getOrElse(Set.empty) ++
          sheetSourcePaths.flatten
      val maxClaimedNum = claimedPaths
        .flatMap {
          case worksheetPathPattern(n) => Some(n.toInt)
          case _ => None
        }
        .maxOption
        .getOrElse(0)
      workbook.sheets.indices.toVector
        .foldLeft((Vector.empty[String], maxClaimedNum + 1)) { case ((acc, next), idx) =>
          sheetSourcePaths(idx) match
            case Some(path) => (acc :+ path, next)
            case None => (acc :+ s"xl/worksheets/sheet$next.xml", next + 1)
        }
        ._1
    val (sheetRelIds, workbookRels) = preservedStructWbRels match
      case Some(preservedRels) =>
        Relationships.reconcileWorkbook(
          preservedRels,
          sheetSourcePaths,
          sheetOutputPaths,
          ensureSharedStrings = sharedStringsInOutput,
          ensureSheetMetadata = generatedMetadataPath
        )
      case None =>
        // GH-327: fresh rels target the SAME output paths the physical writes use (for a
        // scratch workbook these are exactly worksheets/sheet1..N — byte-identical to the
        // legacy sheetCount form). GH-387: the generated theme part gets its relationship
        // appended with the next free rId.
        val base = Relationships.workbookForPaths(
          sheetOutputPaths,
          hasStyles = true,
          hasSharedStrings = sharedStringsInOutput
        )
        val withTheme =
          if needsGeneratedTheme then
            Relationships(
              base.relationships :+ Relationship(
                s"rId${Relationships.maxNumericId(base.relationships) + 1}",
                XmlUtil.relTypeTheme,
                "theme/theme1.xml"
              )
            )
          else base
        // GH-714: the generated cell-metadata part, appended like the theme (each with the next
        // free numeric rId, not the count + 1, so a non-sequential base cannot collide)
        val withMetadata = generatedMetadataPath match
          case Some(path) =>
            Relationships(
              withTheme.relationships :+ Relationship(
                s"rId${Relationships.maxNumericId(withTheme.relationships) + 1}",
                XmlUtil.relTypeSheetMetadata,
                path.stripPrefix("xl/")
              )
            )
          case None => withTheme
        (OoxmlWorkbook.sequentialRelIds(workbook.sheets.size), withMetadata)

    // GH-785: the source's chartsheet, dialog sheet and macro sheet <sheet> entries are not in
    // the model; the layout puts them back among the model's sheets (their parts and rels ride the
    // verbatim copy) and renumbers model positions to <sheets> positions.
    val sheetLayout: SheetLayout = preservedStructWb match
      case Some(wb) =>
        SheetLayout.plan(
          wb.sheets,
          preservedStructWbRels.getOrElse(Relationships.empty),
          sheetSourcePaths
        )
      case None => SheetLayout.identity(workbook.sheets.size)
    // a model sheet named like a kept entry was refused before this pass (keptSheetNameClash)

    // Use preserved workbook structure if available, otherwise create minimal
    val ooxmlWb = preservedWorkbook match
      case Some(preserved) =>
        // Update sheets in preserved structure (names/order/visibility may have changed) with
        // the reconciled rIds. Named ranges (definedNames) ride through verbatim here
        // (byte-identical). Authoring a name marks metadata modified, which routes to the
        // fromDomain branch below (GH-236).
        // GH-294: the model's activeSheetIndex is overlaid on the preserved bookViews (model
        // wins; unmodeled view attributes ride through), clamped like the fromDomain path.
        val updated = preserved
          .updateSheets(workbook.sheets, workbook.metadata.sheetStates, sheetRelIds, sheetLayout)
          .withActiveTab(
            preserved.layoutActiveTab(sheetLayout, workbook.activeSheetIndex, workbook.sheets.size)
          )
        // GH-259: print names (_xlnm.Print_Area/_xlnm.Print_Titles) are modeled on Sheet.pageSetup,
        // so a sheet edit can change them WITHOUT marking metadata modified. Reconcile: keep the
        // preserved definedNames bytes when the model agrees, otherwise regenerate the element.
        updated.copy(definedNames =
          OoxmlWorkbook.reconcileDefinedNames(
            updated.definedNames,
            sheetLayout.namesToOutput(
              workbook.effectiveDefinedNames,
              OoxmlWorkbook.parseDefinedNames(preserved.definedNames)
            )
          )
        )
      case None =>
        // Fallback for programmatically created workbooks OR when metadata was modified — fresh
        // sheets/definedNames from the domain (GH-236/GH-259) with preserved workbook-level
        // elements (fileVersion, calcPr, workbookProtection, bookViews siblings, extLst, ...)
        // carried through when a source exists (GH-320).
        OoxmlWorkbook.fromDomain(workbook, preservedStructWb, sheetRelIds, sheetLayout)

    // GH-242: document properties are model-driven. The reader parses docProps/core.xml and
    // app.xml into WorkbookMetadata (and marks them parsed, so they are never copied verbatim);
    // here the model decides what ships — emitted iff at least one field is present.
    val corePropsXml = DocProps.buildCoreXml(workbook.metadata)
    val appPropsXml = DocProps.buildAppXml(workbook.metadata)

    // GH-328: every comment/VML part this write actually SHIPS — emitted for regenerated sheets
    // plus everything riding verbatim (unmodified sheets' comment parts, surviving VML). A
    // preserved-CT override of the comment classes naming a part outside this set is an orphan
    // (a sheet whose comments were ALL removed) and is pruned below; every other content type
    // rides through untouched (GH-314). Pruning keys on the RESOLVED paths, so foreign comment
    // dialects (openpyxl's xl/comments/comment1.xml) prune correctly too.
    val shippedCommentParts: Set[String] =
      commentPathBySheet.values.toSet ++ vmlPathBySheet.values.toSet ++
        (sourceContext match
          case Some(ctx) =>
            workbook.sheets.zipWithIndex
              .collect {
                case (sheet, idx) if !sheetsToRegenerate.contains(idx) =>
                  ctx.commentPathMapping.get(sheet.name).filter(ctx.partManifest.contains)
              }
              .flatten
              .toSet ++ (livePreservableParts -- vmlPathsToSkip)
          case None => Set.empty)

    // Content types: preserve from source when available, otherwise generate minimal.
    // GH-315: comment/VML registrations follow the EMITTED part paths (identity-mapped or freshly
    // allocated) — withEmittedCommentParts is conservative, so source-declared parts ride through
    // byte-identical and only genuinely fresh parts add overrides.
    val reconciledContentTypes = preservedContentTypes match
      case Some(preserved) =>
        // Add sharedStrings override if we're generating it but source didn't have it
        val withSst =
          if sharedStringsInOutput && !sourceHasSharedStrings then
            preserved.copy(overrides =
              preserved.overrides + ("/xl/sharedStrings.xml" -> XmlUtil.ctSharedStrings)
            )
          else preserved
        // GH-221: source drawing overrides/media defaults are already in the preserved types;
        // register only fresh parts and the media extensions this write touches (idempotent).
        withSst
          .withTableOverrides(tableIds)
          .withDocPropsOverrides(corePropsXml.isDefined, appPropsXml.isDefined)
          .withDrawingOverrides(drawingPlan.freshPartPaths)
          .withChartOverrides(drawingPlan.freshChartPaths)
          .withImageDefaults(drawingPlan.imageDefaults)
          .withEmittedCommentParts(commentPathBySheet.values.toSet, vmlPathBySheet.values.toSet)
          .withoutOrphanCommentParts(shippedCommentParts)
      case None =>
        // GH-221: this branch regenerates [Content_Types].xml from scratch while preserved
        // drawing/media parts still ride the copy loop, so register EVERY drawing part shipping
        // (manifest + fresh) and every known media extension (manifest + written). GH-222: chart
        // parts follow the same allPartPaths pattern. GH-327: worksheet overrides register the
        // ACTUAL output paths — identity-named parts need not be sheet1..sheetN.
        val model = ContentTypes
          .forSheetPaths(
            sheetOutputPaths,
            hasStyles = true,
            hasSharedStrings = sharedStringsInOutput
          )
          .withEmittedCommentParts(commentPathBySheet.values.toSet, vmlPathBySheet.values.toSet)
          .withTableOverrides(tableIds)
          .withDocPropsOverrides(corePropsXml.isDefined, appPropsXml.isDefined)
          .withDrawingOverrides(drawingPlan.allPartPaths)
          .withChartOverrides(drawingPlan.allChartPartPaths)
          .withImageDefaults(drawingPlan.manifestImageDefaults ++ drawingPlan.imageDefaults)
          .withThemeOverride(needsGeneratedTheme)
        // GH-314: a source can still exist here (metadata-modified write) — merge its preserved
        // content types so exotic parts riding the copy loop keep their registrations. docProps
        // reconciliation is re-applied AFTER the merge: it removes stale preserved overrides for
        // docProps the model no longer emits (GH-242), which a plain union would resurrect.
        // GH-322: the verbatim set names the writer-owned parts that ship WITHOUT a model
        // registration — the copy loop's survivors plus the re-emitted VML (Default-covered) —
        // so preserved overrides of writer-owned classes that ship neither way (a deleted
        // sheet's worksheet part) are pruned instead of surviving as dangling entries.
        preservedContentTypesForReconcile match
          case Some(preserved) =>
            ContentTypes
              .reconcile(
                preserved,
                model,
                verbatimParts = livePreservableParts -- vmlPathsToSkip ++ vmlPathBySheet.values
              )
              .withDocPropsOverrides(corePropsXml.isDefined, appPropsXml.isDefined)
          case None => model

    // GH-417: registrations of removal-orphaned parts fall with the parts — including model-side
    // re-registrations (withDrawingOverrides/withChartOverrides register every MANIFEST part) and
    // non-writer-owned classes reconcile keeps (chart colors/style).
    // GH-555: the calcChain Override leaves with the part.
    val contentTypes =
      reconciledContentTypes
        .withoutParts(removalOrphans ++ droppedCalcChain ++ staleTableParts)
        .withSheetMetadataOverride(generatedMetadataPath)

    // GH-320: ungated like the content types (GH-314) — a metadata-modified write must keep the
    // preserved package-level rels (docProps/custom.xml and friends ride the verbatim copy loop).
    val rootRels = preservedStructRootRels
      .getOrElse(Relationships.root())
      .withDocProps(corePropsXml.isDefined, appPropsXml.isDefined)

    // Open output ZIP
    val zip = target match
      case OutputPath(path) => new ZipOutputStream(new FileOutputStream(path.toFile))
      case OutputStreamTarget(stream) => new ZipOutputStream(stream)

    // Set compression level to match Excel (level 1 = super fast, matches original defS)
    zip.setLevel(1)

    try
      // Write structural parts (always regenerated)
      writePart(zip, "[Content_Types].xml", contentTypes, config)
      writePart(zip, "_rels/.rels", rootRels, config)

      // GH-242: document properties — deterministic, model-driven (no GUIDs/wall-clock values).
      // The reader marks docProps as parsed, so these never collide with preserved parts.
      corePropsXml.foreach(x => writePart(zip, DocProps.corePath, x, config))
      appPropsXml.foreach(x => writePart(zip, DocProps.appPath, x, config))

      writePart(zip, "xl/workbook.xml", ooxmlWb, config)
      // GH-555: the calcChain Relationship leaves with the part.
      val workbookRelsOut =
        if droppedCalcChain.isEmpty then workbookRels
        else
          Relationships(workbookRels.relationships.filterNot { rel =>
            rel.`type` == XmlUtil.relTypeCalcChain ||
            Relationships.resolveWorkbookTarget(rel.target) == XmlUtil.calcChainPath
          })
      writePart(zip, "xl/_rels/workbook.xml.rels", workbookRelsOut, config)
      writeStyles(zip, "xl/styles.xml", styles, config)

      // Preserve theme file from source if available
      // Theme is parsed (in "known parts") but not regenerated, so we must copy it explicitly.
      // GH-387: with no source, a workbook whose styles reference theme colors ships the
      // generated default Office theme instead (registered in CT + workbook rels below).
      sourceContext.foreach { ctx =>
        if ctx.partManifest.contains(DefaultTheme.path) then
          copyPreservedPart(ctx.content, DefaultTheme.path, zip)
      }
      if needsGeneratedTheme then writeRawTextPart(zip, DefaultTheme.path, DefaultTheme.xml, config)

      // GH-714: a generated or extended cell-metadata part (an untouched one rides verbatim)
      metadataPlan.output match
        case SheetMetadataPart.MetadataOutput.Generated(xml) =>
          generatedMetadataPath.foreach(writeRawTextPart(zip, _, xml, config))
        case SheetMetadataPart.MetadataOutput.Appended(xml) =>
          appendedMetadataPath.foreach(writeRawTextPart(zip, _, xml, config))
        case SheetMetadataPart.MetadataOutput.Untouched => ()

      if regenerateSharedStrings then
        sst.foreach { sharedStrings =>
          writeSharedStrings(zip, sharedStringsPath, sharedStrings, config)
        }
      else if sourceHasSharedStrings then
        sourceContext.foreach(ctx => copyPreservedPart(ctx.content, sharedStringsPath, zip))

      // Write sheets: regenerate modified, copy unmodified (if source available)
      workbook.sheets.zipWithIndex.foreach { case (originalSheet, idx) =>
        val sheet =
          if sheetsToRegenerate.contains(idx) then phonetic.sheet(originalSheet) else originalSheet
        if sheetsToRegenerate.contains(idx) then
          // Regenerate modified sheet with preserved metadata (if available, via the GH-136
          // pre-pass cache — parsed once, consumed by both the cf plan and this loop).
          // GH-315/GH-327: the sheet's SOURCE parts (worksheet metadata, rels) resolve by
          // identity, and the OUTPUT entry keeps that same name (sheetOutputPaths) so it can
          // never collide with a neighbor riding verbatim copy.
          val sourcePathOpt = sourceContext.flatMap(sourceSheetPath(_, idx))
          val hasComments = commentsBySheet.contains(idx)
          val mappedCommentPart = sourceContext.flatMap(_.commentPathMapping.get(sheet.name))
          // GH-328: this write removes the sheet's LAST comment — the comment/VML parts are
          // withheld (vmlPathsToSkip / buildCommentsData), so the preserved legacyDrawing
          // element and the preserved comment/VML rels must fall with them or they dangle.
          // Keyed on "emits none NOW while the source HAD a part", never on the source alone:
          // form-control VML on a never-commented sheet rides through untouched.
          val staleCommentRels = !hasComments && mappedCommentPart.isDefined
          val parsedMetadata = preservedWorksheets.getOrElse(idx, Right(None)) match
            case Right(value) => value
            case Left(err) =>
              throw new IllegalStateException(
                s"Failed to parse preserved worksheet " +
                  s"${sourcePathOpt.getOrElse(graph.pathForSheet(idx))}: ${err.message}"
              )
          val preservedMetadata =
            if staleCommentRels then parsedMetadata.map(_.copy(legacyDrawing = None))
            else parsedMetadata
          val remapping = sheetRemappings.getOrElse(idx, Map.empty)

          // GH-315/GH-327: the OUTPUT rels entry is the sibling of the sheet's OUTPUT part; the
          // PRESERVED rels are looked up by the sheet's identity-resolved source path (they only
          // differ for a fresh sheet). The comment part comes from the per-write assignment
          // (identity-mapped or collision-free fresh allocation); the index fallback is only
          // reachable for sheets that emit no comments, where the value is never written.
          val relsPath = partRelsPathOf(sheetOutputPaths(idx))
          val sourceRelsPathOpt = sourceContext.flatMap(sourceSheetRelsPath(_, idx))
          val commentPath = commentPathBySheet.getOrElse(idx, s"xl/comments${idx + 1}.xml")
          // GH-292: foreign comment dialects resolve the VML target through the preserved rels
          val vmlPath = vmlPathForSheet(sourceContext, sourceRelsPathOpt, idx, commentPath)

          val tableIds = tablesBySheet.get(idx).map(_.map(_._2)).getOrElse(Seq.empty)
          // A first-drawing rel (rIdDr1, GH-221) when this sheet gained a fresh part.
          val drawingRelAdd = drawingPlan.sheetRelAdditions.get(idx)
          // GH-315: a sheet with preserved rels gaining its FIRST comments needs comment+VML
          // rels appended — the source rels predate them. (A mapped comment part implies the
          // source rels already reference it: the reader resolved the part THROUGH those rels,
          // GH-292 — so only an unmapped emission appends.)
          val needsCommentRels = hasComments && mappedCommentPart.isEmpty
          // The preserved rels, parsed once per sheet (an unparseable part plans as empty, so its
          // bytes still ride verbatim when nothing needs re-numbering).
          val preservedRels: Option[Relationships] =
            (sourceContext, sourceRelsPathOpt) match
              case (Some(ctx), Some(sourceRelsPath)) if ctx.partManifest.contains(sourceRelsPath) =>
                Some(
                  withSourceZip(ctx.content) { z =>
                    parseOptionalEntry(z, sourceRelsPath)(Relationships.fromXml)
                  }.getOrElse(Relationships.empty)
                )
              case _ => None
          // Keep the source subtrees that never became cells. Reserve their r:ids before
          // assigning model links, so a new link cannot redirect a preserved range or MC choice.
          val sourceRels = preservedRels.fold(Seq.empty[Relationship])(_.relationships)
          val sourceTargets = hyperlinkTargets(sourceRels)
          val keptHyperlinks = preservedMetadata
            .flatMap(_.preservedKnown.get("hyperlinks"))
            .flatMap(unmodeledHyperlinksElem(_, sourceTargets, sheet))
          val keptIds =
            if sourceTargets.isEmpty then keptHyperlinks.fold(Set.empty[String])(hyperlinkRelIds)
            else
              preservedMetadata.iterator.flatMap { m =>
                // A worksheet-level MC branch or extension can also refer to a hyperlink rel.
                val remaining = m.preservedKnown.updatedWith("hyperlinks")(_ => keptHyperlinks)
                m.copy(preservedKnown = remaining)
                  .preservedChildElems
                  .iterator
                  .flatMap(hyperlinkRelIds)
              }.toSet
          val reservedIds =
            keptIds ++ sourceRels.iterator.filterNot(_.`type` == XmlUtil.relTypeHyperlink).map(_.id)
          // #931: the range hyperlinks a source element still writes; the rest are generated
          val fromSource = preservedMetadata
            .flatMap(_.preservedKnown.get("hyperlinks"))
            .fold(Vector.empty[com.tjclp.xl.sheets.RangeHyperlink])(
              sourceRangeHyperlinks(_, sourceTargets)
            )
          val links = collectHyperlinks(sheet, reservedIds, fromSource)
          // the fragments of one split range link share its relationship (#931)
          val hlRels = links
            .collect {
              case entry if entry.external =>
                Relationship(entry.relId, XmlUtil.relTypeHyperlink, entry.target, Some("External"))
            }
            .distinctBy(_.id)
          // GH-557: the rels are planned BEFORE the worksheet is emitted; every sheet-level r:id
          // below (<tablePart>, a generated <legacyDrawing>) derives from this plan.
          val relsPlan = planSheetRels(
            preservedRels,
            hasComments,
            needsCommentRels,
            staleCommentRels,
            tableIds,
            hlRels,
            drawingRelAdd,
            commentPath,
            vmlPath,
            sameRelsPath = sourceRelsPathOpt.contains(relsPath),
            keptHyperlinkRelIds = keptIds
          )
          val legacyDrawingRelId = relsPlan.legacyDrawingRelId.getOrElse("rId2")

          // Generate tableParts XML element for modified sheet
          val tablePartsXml = tablesBySheet.get(idx).flatMap { tablesForSheet =>
            if tablesForSheet.isEmpty then None
            else
              val tablePartElems =
                tablesForSheet.sortBy(_._2).map { case (_, tableId) =>
                  import scala.xml.*
                  Elem(
                    prefix = null,
                    label = "tablePart",
                    attributes = new PrefixedAttribute(
                      "r",
                      "id",
                      relsPlan.tableRelIds.getOrElse(tableId, s"rId$tableId"),
                      Null
                    ),
                    scope = NamespaceBinding("r", XmlUtil.nsRelationships, TopScope),
                    minimizeEmpty = true
                  )
                }

              Some(
                XmlUtil
                  .elem("tableParts", "count" -> tablesForSheet.size.toString)(tablePartElems*)
              )
          }

          // For SaxStax backend with no preserved metadata, use direct SAX emission
          // (bypasses intermediate OOXML types for 5-7x performance improvement).
          val writableSheet = sheet.copy(autoFilter =
            com.tjclp.xl.ooxml.worksheet.AutoFilterCodec.remap(sheet.autoFilter, cfPlan.dxfIds)
          )
          // GH-221: sheets with drawings force the OoxmlWorksheet path — DirectSaxEmitter has no
          // <drawing> support yet (deferred). GH-136: same for conditional formats.
          // GH-375: same for data validations.
          (config.backend, preservedMetadata) match
            case (XmlBackend.SaxStax, None)
                if reservedIds.isEmpty && sheet.drawings.isEmpty && sheet.conditionalFormats.isEmpty && sheet.protection.isEmpty &&
                  sheet.dataValidations.isEmpty =>
              writeWorksheetDirect(
                zip,
                sheetOutputPaths(idx),
                writableSheet,
                sstForSheets,
                remapping,
                tablePartsXml,
                escapeFormulas,
                legacyDrawingRelId,
                config,
                metadataPlan.lookup
              )
            case _ =>
              val modeled = buildHyperlinksElem(links)
              val hyperlinks = (keptHyperlinks, modeled) match
                case (Some(kept), Some(cells)) => Some(kept.copy(child = kept.child ++ cells.child))
                case _ => keptHyperlinks.orElse(modeled)
              val ooxmlSheet =
                OoxmlWorksheet.fromDomainWithPlannedHyperlinks(
                  writableSheet,
                  sstForSheets,
                  remapping,
                  preservedMetadata,
                  tablePartsXml,
                  escapeFormulas,
                  drawingPlan.drawingRefs.get(idx),
                  condFmt = Some(cfPlan.condFmtBySheet.getOrElse(idx, Seq.empty)),
                  dataValidations = Some(dvPlan.getOrElse(idx, None)),
                  legacyDrawingRelId = legacyDrawingRelId,
                  cellMetadata = metadataPlan.lookup,
                  hyperlinks = hyperlinks
                )
              writeWorksheet(zip, sheetOutputPaths(idx), ooxmlSheet, config)

          // For modified sheets:
          // 1. Copy relationships from source (preserves printerSettings, drawings, customProperty)
          //    when the plan kept every id, else write the merged/fresh rels the plan produced
          // 2. Regenerate comments/VML from domain model (handles comment add/remove/modify)
          (relsPlan.output, sourceContext) match
            case (None, Some(ctx)) => copyPreservedPart(ctx.content, relsPath, zip)
            case (Some(rels), _) if rels.relationships.nonEmpty =>
              writePart(zip, relsPath, rels, config)
            case _ => // No relationships needed (or nothing left after a full comment removal)

          // Always regenerate comments/VML from domain model for modified sheets
          // This ensures comment add/remove/modify is reflected in output
          commentsBySheet.get(idx).foreach { comments =>
            writePart(zip, commentPath, comments, config)

            vmlDrawings.get(idx).foreach { vmlXml =>
              writeRawTextPart(zip, vmlPath, vmlXml, config)
            }
          }
        else
          // Copy unmodified sheet from source (only if source available). Only reachable with
          // stable indices — deletion/reorder/metadata changes force full regeneration — and the
          // copy target is the SAME output-path vector the regeneration and the workbook-rels
          // reconciliation consume (GH-327): for an unmodified sheet it is always the
          // identity-resolved source part (GH-315), so the paths cannot desync.
          sourceContext.foreach { ctx =>
            val sheetPath = sheetOutputPaths(idx)
            copyPreservedPart(ctx.content, sheetPath, zip)

            // Copy comments and relationships using source's actual paths (from mapping)
            ctx.commentPathMapping.get(sheet.name).foreach { commentPath =>
              if ctx.partManifest.contains(commentPath) then
                copyPreservedPart(ctx.content, commentPath, zip)
            }

            val relsPath = partRelsPathOf(sheetPath)
            if ctx.partManifest.contains(relsPath) then
              copyPreservedPart(ctx.content, relsPath, zip)
          }
      }

      // Write table files for all sheets (always regenerated from domain model; GH-595: the
      // source part of the same name lends its revision uids, so a re-write is byte-stable)
      tablesBySheet.values.flatten.foreach { case (tableSpec, tableId) =>
        val ooxmlTable =
          TableConversions.toOoxml(tableSpec, tableId, sourceTablesByName.get(tableSpec.name))
        writePart(zip, s"xl/tables/table$tableId.xml", ooxmlTable, config)
      }

      // GH-221: regenerated/fresh drawing parts, their rels, and new media
      drawingPlan.parts.foreach { case (path, part) => writePart(zip, path, part, config) }
      drawingPlan.rels.foreach { case (path, rels) => writePart(zip, path, rels, config) }
      drawingPlan.media.foreach { case (path, bytes) =>
        writeBinaryPart(zip, path, bytes.toArray, config)
      }
      // GH-222: regenerated/fresh chart parts (same-path regens are in skipPaths)
      drawingPlan.chartParts.foreach { case (path, part) => writePart(zip, path, part, config) }

      // Copy preserved parts (charts, drawings, images, etc.) if source available
      // Skip VML drawings for regenerated sheets - we regenerate VML from domain model
      // (or omit it if comments were removed); skip drawing parts superseded by same-path
      // regeneration (GH-221). vmlPathsToSkip is hoisted above (shared with GH-322).
      // GH-417: removal-orphaned parts are already subtracted (livePreservableParts).
      sourceContext.foreach { ctx =>
        livePreservableParts.foreach { path =>
          // vmlPathsToSkip holds the exact regeneration targets — including foreign-named VML
          // parts like openpyxl's commentsDrawing1.vml (GH-292), so no filename-prefix guard
          val shouldSkip =
            vmlPathsToSkip.contains(path) || drawingPlan.skipPaths.contains(path) ||
              appendedMetadataPath.contains(path)

          if !shouldSkip then
            movedConversations.get(path) match
              case Some(updated) => writePart(zip, path, updated, config)
              case None => copyPreservedPart(ctx.content, path, zip)
        }
      }

    finally zip.close()
    WriteReport(metadataDowngrade)

  /**
   * Serialise the workbook to XLSX bytes with the default configuration.
   *
   * In memory end to end (GH-516): the archive is assembled straight into the returned array
   * through the same strategy dispatch as [[writeWith]] — no scratch file, so a small, read-only or
   * slow `java.io.tmpdir` cannot fail it. A clean read-back workbook yields its source bytes
   * verbatim: `writeToBytes(readFromBytes(bytes))` is byte-identical to `bytes`.
   *
   * Memory profile: the whole zip lives in heap (so the archive is capped at 2 GB), in ONE array
   * sized from the source archive when the workbook has one (`sourceContext.fingerprint.size` —
   * exact for a clean book's verbatim copy, a close estimate for an edited one) and handed back
   * without a copy when that size was exact. Transient heap is therefore ~1x the archive for a
   * clean book, ≤ ~2x for an edited one whose output fits the estimate (the buffer plus one trimmed
   * copy), and ≤ ~3x when the output outgrows it or there is no source to size from (a fresh
   * workbook): the buffer then doubles like a default `ByteArrayOutputStream`, whose unsized
   * profile was 2–3x for every write.
   */
  def writeToBytes(workbook: Workbook): XLResult[Array[Byte]] =
    writeToBytes(workbook, WriterConfig())

  /**
   * [[writeToBytes]] with a custom configuration — an overload rather than a default argument, so
   * the one-argument signature consumers compiled against keeps its erasure (xl-ooxml is
   * published).
   */
  def writeToBytes(workbook: Workbook, config: WriterConfig): XLResult[Array[Byte]] =
    val out = new SizedByteSink(archiveSizeEstimate(workbook))
    writeToTarget(workbook, OutputStreamTarget(out), config).map(_ => out.result())

  /** A fresh workbook has no source to size its archive from; start where a small book ends. */
  private val DefaultArchiveCapacity = 64 * 1024

  /**
   * The capacity [[writeToBytes]] pre-sizes its array to: the source archive's size when there is
   * one (bounded to what one array can hold), else [[DefaultArchiveCapacity]].
   */
  private def archiveSizeEstimate(workbook: Workbook): Int =
    workbook.sourceContext
      .map(ctx => math.min(ctx.fingerprint.size, (Int.MaxValue - 8).toLong).toInt)
      .filter(_ > 0)
      .getOrElse(DefaultArchiveCapacity)

  /**
   * The in-memory target of [[writeToBytes]]: a `ByteArrayOutputStream` pre-sized from an estimate
   * of the archive, read back WITHOUT the `toByteArray` copy when the estimate was exact (the
   * verbatim copy of a clean book) — one array of the archive's size, nothing else.
   */
  private[ooxml] final class SizedByteSink(capacity: Int) extends ByteArrayOutputStream(capacity):
    /** The bytes written: the buffer itself when exactly full, else one trimmed copy. */
    def result(): Array[Byte] = if count == buf.length then buf else toByteArray
