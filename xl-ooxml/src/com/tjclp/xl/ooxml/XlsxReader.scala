package com.tjclp.xl.ooxml

import com.tjclp.xl.addressing.{ARef, Column, Row, SheetName}
import com.tjclp.xl.cells.{Cell, CellError, CellValue, FormulaKind}
import com.tjclp.xl.api.{CellStore, Sheet, Workbook}
import com.tjclp.xl.sheets.{
  ColumnProperties,
  FreezePane,
  HeaderFooter,
  PageMargins,
  PageSetup,
  PaperSize,
  RowProperties,
  SheetView
}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.context.{ModificationTracker, SourceContent, SourceContext, SourceFingerprint}
import com.tjclp.xl.tables.TableSpec

import scala.xml.*
import java.io.{ByteArrayInputStream, FileInputStream, FilterInputStream, InputStream}
import java.nio.file.{Files, Path, Paths}
import java.util.zip.{ZipFile, ZipInputStream}
import scala.collection.mutable
import scala.collection.immutable.ArraySeq
import com.tjclp.xl.platform.Sha256
import com.tjclp.xl.styles.StyleRegistry
import com.tjclp.xl.styles.font.Font
import com.tjclp.xl.styles.units.StyleId
import com.tjclp.xl.styles.color.ThemePalette
import com.tjclp.xl.workbooks.{DefinedName, WorkbookMetadata}

/**
 * Reader for XLSX files (ZIP parsing)
 *
 * Parses XLSX ZIP structure and converts to domain Workbook.
 *
 * **WARNING**: This is the in-memory reader that loads the entire file into memory. For large files
 * (>10k rows), use `ExcelIO.readStream()` instead for constant-memory streaming.
 *
 * Use this reader for:
 *   - Small files (<10k rows)
 *   - When you need random cell access
 *   - When you need styling information
 *
 * Use `ExcelIO.readStream()` for:
 *   - Large files (100k+ rows)
 *   - Sequential row processing
 *   - Constant-memory requirements (O(1) memory regardless of file size)
 */
object XlsxReader:

  /** Warning emitted while reading XLSX input (non-fatal). */
  enum Warning:
    case MissingStylesXml

    /** A drawing part was structurally unparseable; it rides byte-preservation only (GH-221). */
    case MalformedDrawingPart(path: String)

    /**
     * A chart part behind an otherwise-typeable graphicFrame was structurally unparseable; the
     * anchor stays Preserved and the part rides byte-preservation (GH-222). Charts merely outside
     * the typed subset are silently Preserved (the pic-fence precedent) — no warning.
     */
    case MalformedChartPart(path: String)

  /** Successful read result with accumulated warnings. */
  case class ReadResult(workbook: Workbook, warnings: Vector[Warning])

  /**
   * Configuration for XLSX reader with security limits.
   *
   * These limits protect against ZIP bombs and other denial-of-service attacks. All limits are
   * checked during ZIP entry processing - if any limit is exceeded, reading stops immediately with
   * a SecurityError.
   *
   * @param maxCompressionRatio
   *   Maximum allowed compression ratio (uncompressed/compressed). Default 100:1. Set to 0 to
   *   disable.
   * @param maxUncompressedSize
   *   Maximum total uncompressed size in bytes. Default 100 MB. Set to 0 to disable.
   * @param maxEntryCount
   *   Maximum number of ZIP entries. Default 10,000. Set to 0 to disable.
   * @param maxCellCount
   *   Maximum number of cells per sheet. Default 10 million. Set to 0 to disable.
   * @param maxStringLength
   *   Maximum string length for cell values. Default 32 KB (Excel's limit). Set to 0 to disable.
   */
  case class ReaderConfig(
    maxCompressionRatio: Int = 100,
    maxUncompressedSize: Long = 100_000_000L,
    maxEntryCount: Int = 10_000,
    maxCellCount: Long = 10_000_000L,
    maxStringLength: Int = 32_768
  )

  object ReaderConfig:
    /** Default configuration with sensible security limits. */
    val default: ReaderConfig = ReaderConfig()

    /** Permissive configuration with no limits (use only for trusted files). */
    val permissive: ReaderConfig = ReaderConfig(
      maxCompressionRatio = 0,
      maxUncompressedSize = 0L,
      maxEntryCount = 0,
      maxCellCount = 0L,
      maxStringLength = 0
    )

  /**
   * Handle for the physical source backing a read (enables surgical modification).
   *
   * OnDisk carries the original path plus the streaming digest that fingerprints the file as it is
   * read; InMemory (GH-412) carries the archive itself — the bytes are already resident, so
   * byte-array reads preserve unknown parts exactly like path-based reads.
   */
  enum SourceHandle:
    case OnDisk(path: Path, size: Long, digest: Sha256.Hasher)
    case InMemory(bytes: ArraySeq[Byte])

    def finalizeFingerprint(): SourceFingerprint = this match
      case OnDisk(_, size, digest) =>
        SourceFingerprint(size, ArraySeq.unsafeWrapArray(digest.digest()))
      case InMemory(bytes) =>
        val digest = Sha256.digest(SourceContent.rawArray(bytes))
        SourceFingerprint(bytes.length.toLong, ArraySeq.unsafeWrapArray(digest))

    /** The [[SourceContent]] this handle resolves to (what the SourceContext carries). */
    def toContent: SourceContent = this match
      // #976: absolute, as Excel shows a workbook's full path in CELL("filename") (a relative
      // path read by a library caller would give `[book.xlsx]Sheet1`). Not normalized: the file
      // is reopened by this path, and `..` after a symlink names another file lexically.
      case OnDisk(path, _, _) => SourceContent.OnDisk(path.toAbsolutePath)
      case InMemory(bytes) => SourceContent.InMemory(bytes)

  /**
   * Feeds every byte read through a [[Sha256.Hasher]] — the shim-backed replacement for
   * `java.security.DigestInputStream` (ADR-016). Like DigestInputStream, `skip` is NOT hashed; the
   * ZIP scan and the trailing drain only ever `read`.
   */
  private final class Sha256InputStream(in: InputStream, hasher: Sha256.Hasher)
      extends FilterInputStream(in):
    override def read(): Int =
      val b = super.read()
      if b != -1 then hasher.update(Array(b.toByte), 0, 1)
      b
    override def read(buf: Array[Byte], off: Int, len: Int): Int =
      val n = in.read(buf, off, len)
      if n > 0 then hasher.update(buf, off, n)
      n

  /** Set of ZIP entry paths that XL knows how to parse. All other entries are preserved. */
  private val knownParts: Set[String] = Set(
    "[Content_Types].xml",
    "_rels/.rels",
    "xl/workbook.xml",
    "xl/_rels/workbook.xml.rels",
    "xl/styles.xml",
    "xl/sharedStrings.xml",
    "xl/theme/theme1.xml",
    // GH-242: docProps are parsed into WorkbookMetadata and re-emitted from the model on write
    // (NOT preserved verbatim — the model wins). docProps/custom.xml stays unparsed/preserved.
    DocProps.corePath,
    DocProps.appPath
  )

  /**
   * Checks if the given ZIP entry path is a known part that XL can parse.
   *
   * Known parts include:
   *   - Core OOXML parts (workbook, styles, sharedStrings)
   *   - Worksheets (pattern: xl/worksheets/sheet*.xml)
   *   - Relationships
   *
   * All other parts (charts, drawings, images, etc.) are preserved byte-for-byte. Comment parts are
   * NOT matched here: which part is a sheet's comment part is decided by the worksheet RELATIONSHIP
   * type (GH-292), so the scan only retains candidates (see [[isCommentCandidatePart]]) and the
   * manifest is reconciled after rels resolution.
   */
  private def isKnownPart(path: String): Boolean =
    knownParts.contains(path) ||
      path.matches("xl/worksheets/sheet\\d+\\.xml") ||
      path.matches("xl/tables/table\\d+\\.xml") ||
      path.matches("xl/worksheets/_rels/sheet\\d+\\.xml\\.rels")

  /**
   * Comment-part candidates retained at scan time (GH-292). Producers disagree on comment part
   * paths — Excel writes xl/comments1.xml, openpyxl xl/comments/comment1.xml — so retention is a
   * generous path heuristic while the authoritative sheet→part resolution is the worksheet
   * relationship of type [[XmlUtil.relTypeComments]] (the GH-221 drawing-rel precedent). Retained
   * parts stay UNPARSED in the manifest until a relationship claims them
   * ([[PartManifest.markParsed]]); unclaimed candidates (including threadedComments, which use a
   * different relationship type) keep riding byte-preservation.
   */
  private def isCommentCandidatePart(path: String): Boolean =
    path.startsWith("xl/") && path.endsWith(".xml") && {
      val basename = path.substring(path.lastIndexOf('/') + 1)
      basename.toLowerCase.contains("comment")
    }

  /**
   * Drawing parts and media retained as raw content during the zip scan (GH-221). These entries
   * stay `recordUnparsed` in the manifest — their unparsed status feeds the surgical writer's
   * preservation machinery (determinePreservableParts), which must keep copying them verbatim. Only
   * the media bytes referenced by parsed Pictures survive into the model; this scan-time container
   * is discarded after parsing.
   */
  private case class RetainedDrawingParts(
    xml: Map[String, String], // drawingN.xml and drawingN.xml.rels, as UTF-8
    charts: Map[String, String], // chartN.xml and chartN.xml.rels (GH-222), as UTF-8
    media: Map[String, ArraySeq[Byte]], // xl/media/*
    // GH-714: cell-metadata candidates (xl/metadata.xml), resolved by workbook rel type
    cellMetadata: Map[String, String] = Map.empty,
    // GH-714: each scanned entry's (uncompressed size, CRC-32) as ZipInputStream verified them —
    // what a later reread of one part from the source must match
    scanned: Map[String, (Long, Long)] = Map.empty
  )

  /**
   * The cell-metadata part retained at scan time (GH-714): Excel's own `xl/metadata.xml`. Which
   * part is the workbook's metadata part is decided by the `sheetMetadata` workbook relationship
   * ([[SheetMetadataPart.locate]]); this is only a fast path — a target with any other filename is
   * reread from the source after the scan ([[readSourcePart]]), so no other XML is held. The part
   * stays UNPARSED in the manifest — it rides the verbatim copy loop unless a write must extend it.
   */
  private def isCellMetadataCandidatePart(path: String): Boolean =
    path == SheetMetadataPart.defaultPath

  private def isDrawingXmlPart(path: String): Boolean =
    path.matches("xl/drawings/drawing\\d+\\.xml") ||
      path.matches("xl/drawings/_rels/drawing\\d+\\.xml\\.rels")

  /**
   * Chart parts retained for the typed chart layer (GH-222); stay `recordUnparsed` like drawings.
   */
  private def isChartXmlPart(path: String): Boolean =
    path.matches("xl/charts/chart\\d+\\.xml") ||
      path.matches("xl/charts/_rels/chart\\d+\\.xml\\.rels")

  /**
   * Read workbook from XLSX file (in-memory).
   *
   * Loads entire file into memory. For large files, use `ExcelIO.readStream()` instead.
   *
   * **Surgical Modification**: When reading from a file (or a byte array, GH-412), XL creates a
   * SourceContext that enables surgical writes. Unknown parts (charts, images, etc.) are indexed
   * but not loaded into memory, allowing them to be preserved byte-for-byte on write.
   *
   * @param inputPath
   *   Path to XLSX file
   * @param config
   *   Reader configuration with security limits. Default applies sensible limits.
   */
  def read(inputPath: Path, config: ReaderConfig = ReaderConfig.default): XLResult[Workbook] =
    readWithWarnings(inputPath, config).map(_.workbook)

  /** Read workbook and surface non-fatal warnings. */
  def readWithWarnings(
    inputPath: Path,
    config: ReaderConfig = ReaderConfig.default
  ): XLResult[ReadResult] =
    try
      val size = Files.size(inputPath)
      val hasher = Sha256.hasher()
      val fileStream = new FileInputStream(inputPath.toFile)
      val digestStream = new Sha256InputStream(fileStream, hasher)
      try
        readFromStreamWithWarnings(
          digestStream,
          Some(SourceHandle.OnDisk(inputPath, size, hasher)),
          config
        )
      finally
        digestStream.close()
    catch
      case e: java.nio.file.NoSuchFileException =>
        Left(XLError.IOError(s"no such file: ${Option(e.getFile).getOrElse(inputPath.toString)}"))
      // GH-621: the cause alone — `IOError.message` already says "IO error: "
      case e: Exception => Left(XLError.IOError(Option(e.getMessage).getOrElse(e.toString)))

  /**
   * Read workbook from byte array.
   *
   * Creates an in-memory SourceContext (GH-412): the archive is already resident, so surgical
   * writes preserve unknown parts and unmodeled workbook children exactly like path-based reads —
   * `write(readFromBytes(bytes))` is byte-identical to `write(read(path))` over the same content.
   */
  def readFromBytes(
    bytes: Array[Byte],
    config: ReaderConfig = ReaderConfig.default
  ): XLResult[Workbook] =
    readFromBytesWithWarnings(bytes, config).map(_.workbook)

  def readFromBytesWithWarnings(
    bytes: Array[Byte],
    config: ReaderConfig = ReaderConfig.default
  ): XLResult[ReadResult] =
    try
      // Private snapshot: the SourceContext outlives this call and the caller's array is mutable.
      // Parsing reads the SAME snapshot, so the workbook and its preserved-part source can never
      // desync (the path-read analogue is the fingerprint check against a file changing on disk).
      val snapshot = ArraySeq.unsafeWrapArray(bytes.clone())
      readFromStreamWithWarnings(
        new ByteArrayInputStream(SourceContent.rawArray(snapshot)),
        Some(SourceHandle.InMemory(snapshot)),
        config
      )
    catch case e: Exception => Left(XLError.IOError(s"Failed to read bytes: ${e.getMessage}"))

  /** Read workbook from input stream (no surgical modification support) */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def readFromStream(
    is: InputStream,
    config: ReaderConfig = ReaderConfig.default
  ): XLResult[Workbook] =
    readFromStreamWithWarnings(is, None, config).map(_.workbook)

  /**
   * Read workbook from input stream with optional source handle for surgical modification.
   *
   * @param is
   *   Input stream containing XLSX ZIP data
   * @param source
   *   Optional handle for the physical source (file path, or the in-memory archive). If provided,
   *   creates SourceContext with indexed unknown parts for surgical writes.
   * @param config
   *   Reader configuration with security limits
   * @return
   *   ReadResult with workbook and warnings, or SecurityError if limits exceeded
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def readFromStreamWithWarnings(
    is: InputStream,
    source: Option[SourceHandle],
    config: ReaderConfig
  ): XLResult[ReadResult] =
    val zip = new ZipInputStream(is)
    val parts = mutable.Map[String, String]()
    val drawingXml = mutable.Map[String, String]()
    val chartXml = mutable.Map[String, String]()
    val mediaBytes = mutable.Map[String, ArraySeq[Byte]]()
    val cellMetadataXml = mutable.Map[String, String]()
    val scanned = mutable.Map[String, (Long, Long)]()
    val manifestBuilder = PartManifestBuilder.empty

    // Security tracking
    var entryCount = 0
    var totalUncompressedSize = 0L
    var securityError: Option[XLError] = None

    try
      // Read all ZIP entries - index ALL entries, parse only KNOWN ones
      var builder = manifestBuilder
      var entry = zip.getNextEntry
      while entry != null && securityError.isEmpty do
        if !entry.isDirectory then
          val entryName = entry.getName
          entryCount += 1

          // Security check: Entry count limit
          if config.maxEntryCount > 0 && entryCount > config.maxEntryCount then
            securityError = Some(
              XLError.SecurityError(
                s"ZIP entry count ($entryCount) exceeds limit (${config.maxEntryCount})"
              )
            )
          else
            // Record entry metadata in manifest (size, CRC, etc.)
            builder = builder.recordZipMetadata(
              entryName,
              size = entry.getSize,
              compressedSize = entry.getCompressedSize,
              crc = entry.getCrc,
              method = entry.getMethod
            )

            // Read content with size tracking
            val content = zip.readAllBytes()
            val uncompressedSize = content.length.toLong
            totalUncompressedSize += uncompressedSize
            // fully read, the entry's CRC is final (a data descriptor's included) and verified
            scanned(entryName) = (uncompressedSize, entry.getCrc)

            // Security check: Total uncompressed size
            if config.maxUncompressedSize > 0 && totalUncompressedSize > config.maxUncompressedSize
            then
              securityError = Some(
                XLError.SecurityError(
                  s"Total uncompressed size ($totalUncompressedSize bytes) exceeds limit (${config.maxUncompressedSize} bytes)"
                )
              )

            // Security check: Compression ratio (ZIP bomb detection)
            val compressedSize = entry.getCompressedSize
            if securityError.isEmpty && config.maxCompressionRatio > 0 && compressedSize > 0 then
              val ratio = uncompressedSize.toDouble / compressedSize.toDouble
              if ratio > config.maxCompressionRatio then
                securityError = Some(
                  XLError.SecurityError(
                    f"Compression ratio ($ratio%.1f:1) for '$entryName' exceeds limit (${config.maxCompressionRatio}:1) - possible ZIP bomb"
                  )
                )

            // Only parse known parts to save memory
            if securityError.isEmpty then
              if isKnownPart(entryName) then
                parts(entryName) = new String(content, "UTF-8")
                builder = builder.recordParsed(entryName)
              else
                // GH-221/GH-222: retain drawing/chart XML and media bytes for the drawing layer.
                // The entries stay UNPARSED in the manifest (byte-preservation contract); zero
                // extra IO — content was already read for security accounting. Memory stays
                // bounded by ReaderConfig.maxUncompressedSize.
                if isDrawingXmlPart(entryName) then
                  drawingXml(entryName) = new String(content, "UTF-8")
                else if isChartXmlPart(entryName) then
                  chartXml(entryName) = new String(content, "UTF-8")
                else if isCommentCandidatePart(entryName) then
                  // GH-292: retained for rel-driven comment resolution; parsed status is decided
                  // after the worksheet rels are read (parseWorkbook reconciles the manifest)
                  parts(entryName) = new String(content, "UTF-8")
                else if entryName.startsWith("xl/media/") then
                  mediaBytes(entryName) = ArraySeq.unsafeWrapArray(content)
                else if isCellMetadataCandidatePart(entryName) then
                  cellMetadataXml(entryName) = new String(content, "UTF-8")
                // Unknown part - index but don't store content
                builder = builder.recordUnparsed(entryName)

        zip.closeEntry()
        entry = zip.getNextEntry

      // Return early if security error occurred
      securityError match
        case Some(err) => Left(err)
        case None =>
          // Build final manifest
          val manifest = builder.build()

          // Drain the remaining container bytes through the digest before fingerprinting:
          // ZipInputStream stops consuming at the central directory, but copyVerbatim hashes
          // the whole file — without this drain the fingerprints could never match and every
          // clean file→file write failed loudly (GH-261). In-memory sources digest their full
          // array in finalizeFingerprint, so only on-disk streaming digests need the drain.
          source match
            case Some(SourceHandle.OnDisk(_, _, _)) =>
              val drainBuf = new Array[Byte](8192)
              while is.read(drainBuf) != -1 do ()
            case _ => ()

          // Compute fingerprint if reading from a file
          val fingerprint = source.map(_.finalizeFingerprint())

          // Parse workbook structure from known parts
          parseWorkbook(
            parts.toMap,
            RetainedDrawingParts(
              drawingXml.toMap,
              chartXml.toMap,
              mediaBytes.toMap,
              cellMetadataXml.toMap,
              scanned.toMap
            ),
            source,
            manifest,
            fingerprint,
            config
          )

    finally zip.close()

  /**
   * Parse workbook from collected parts and optionally create SourceContext.
   *
   * @param parts
   *   Map of ZIP entry paths to their content (only known parts)
   * @param source
   *   Optional source handle for enabling surgical modification
   * @param manifest
   *   Part manifest with metadata for all ZIP entries (known + unknown)
   * @param config
   *   Reader configuration with security limits
   * @return
   *   ReadResult with workbook (with optional SourceContext) and warnings
   */
  private def parseWorkbook(
    parts: Map[String, String],
    retainedDrawings: RetainedDrawingParts,
    source: Option[SourceHandle],
    manifest: PartManifest,
    fingerprint: Option[SourceFingerprint],
    config: ReaderConfig
  ): XLResult[ReadResult] =
    for
      // Parse workbook.xml
      workbookXml <- parts
        .get("xl/workbook.xml")
        .toRight(XLError.ParseError("xl/workbook.xml", "Missing workbook.xml"))
      workbookElem <- parseXml(workbookXml, "xl/workbook.xml")
      ooxmlWb <- OoxmlWorkbook
        .fromXml(workbookElem)
        .left
        .map(err => XLError.ParseError("xl/workbook.xml", err): XLError)

      // Parse optional shared strings
      sst <- parseOptionalSST(parts)

      // Parse styles (if present)
      (styles, styleWarnings) <- parseStyles(parts)

      // Parse workbook relationships
      workbookRels <- parseWorkbookRelationships(parts)

      // Parse theme (optional, falls back to Office theme)
      theme = parseTheme(parts)

      // GH-714: the dynamic-array `cm` indices, resolved through the metadata part
      cellMetadata <- readCellMetadata(workbookRels, parts, retainedDrawings, source, config)

      // GH-785: the model holds worksheets only; chartsheets, dialog sheets and macro sheets stay
      // in the package untouched, and every <sheets> index is renumbered to worksheet positions
      sourceIndex = SourceSheetIndex(SheetKinds.worksheetMask(ooxmlWb.sheets, workbookRels))
      worksheetRefs = ooxmlWb.sheets.zip(sourceIndex.mask).collect { case (ref, true) => ref }

      // Parse sheets and collect comment/drawing mappings (GH-221)
      parsedSheets <- parseSheets(
        parts,
        retainedDrawings,
        worksheetRefs,
        sst,
        styles,
        workbookRels,
        cellMetadata
      )
      (sheets, commentPathMapping) = (parsedSheets.sheets, parsedSheets.commentPathMapping)

      // Parse defined names from workbook.xml (shared with the surgical writer)
      definedNames = sourceIndex.namesToModel(OoxmlWorkbook.parseDefinedNames(ooxmlWb.definedNames))

      // Extract sheet visibility states from OOXML
      sheetStates = worksheetRefs
        .filter(_.state.nonEmpty)
        .map(ref => ref.name -> ref.state)
        .toMap

      // GH-242: parse document properties (lenient — absent/malformed parts yield empty fields)
      docProps = parseDocProps(parts)

      // GH-294: bookViews/workbookView activeTab → activeSheetIndex, clamped leniently into
      // [0, sheetCount-1] (malformed or out-of-range values must never fail a read)
      activeSheetIndex = OoxmlWorkbook.clampActiveTab(
        sourceIndex.activeToModel(OoxmlWorkbook.parseActiveTab(ooxmlWb.bookViews).getOrElse(0)),
        sheets.size
      )

      // GH-292: comment parts are identified by the worksheet RELATIONSHIP type, which is only
      // known after the rels are parsed. Mark the resolved parts as parsed so the surgical writer
      // treats them as model-owned (regenerate/copy via commentPathMapping) instead of ALSO
      // shipping the preserved bytes — that dual representation produced duplicate zip entries.
      reconciledManifest = parsedSheets.commentPathMapping.values
        .foldLeft(manifest)(_.markParsed(_))

      // Assemble workbook with optional SourceContext
      sharing <- ooxmlWb.otherElements.find(_.label == "fileSharing") match
        case None => Right(None)
        case Some(e) => ProtectionXml.fileSharing(e).map(Some(_))
      bookProtection <- ooxmlWb.otherElements.find(_.label == "workbookProtection") match
        case None => Right(None)
        case Some(e) => ProtectionXml.book(e).map(Some(_))
      workbook <- assembleWorkbook(
        sheets,
        source,
        reconciledManifest,
        fingerprint,
        theme,
        definedNames,
        sheetStates,
        commentPathMapping,
        date1904 = ooxmlWb.date1904,
        calcPr = ooxmlWb.calcPrSettings,
        protection = bookProtection,
        fileSharing = sharing,
        activeSheetIndex = activeSheetIndex,
        docProps = docProps,
        // GH-425: a stock Calibri-11 Normal is the modeled default — populate only the
        // non-default fact so authored-default books read back defaultFont = None
        defaultFont = styles.normalFont.filter(_ != Font.default),
        drawingPathMapping = parsedSheets.drawingPathMapping,
        drawingSnapshots = parsedSheets.drawingSnapshots,
        chartSnapshots = parsedSheets.chartSnapshots,
        sheetPathMapping = parsedSheets.sheetPathMapping,
        preservedSheetNames = ooxmlWb.sheets.iterator
          .zip(sourceIndex.mask)
          .collect { case (ref, false) =>
            ref.name
          }
          .toSet
      )
    yield ReadResult(workbook, styleWarnings ++ parsedSheets.warnings)

  /**
   * Resolve metadata by relationship even when its filename is unfamiliar or it precedes the
   * workbook relationships in ZIP order. Only that one part is reread; unknown XML is never all
   * retained in memory. The complete archive has already passed the reader's security checks, and
   * only a part that scan read is reread: a central-directory entry the sequential scan never met
   * reads as absent.
   */
  private def readCellMetadata(
    workbookRels: Relationships,
    parts: Map[String, String],
    retained: RetainedDrawingParts,
    source: Option[SourceHandle],
    config: ReaderConfig
  ): XLResult[CellMetadataIndex] =
    SheetMetadataPart.locate(workbookRels) match
      case None => Right(CellMetadataIndex.empty)
      case Some(path) =>
        val cached = parts.get(path).orElse(retained.cellMetadata.get(path))
        val text = (cached, retained.scanned.get(path)) match
          case (Some(xml), _) => Right(Some(xml))
          case (None, Some(expected)) => readSourcePart(source, path, config, expected)
          case (None, None) => Right(None)
        text.map(_.map(SheetMetadataPart.parse(_, path)).getOrElse(CellMetadataIndex.empty))

  /**
   * Reread one part the scan met. The bytes must be the ones the scan read — same length and CRC-32
   * (`expected`) — so a crafted archive cannot show the scan one part and this reader another (a
   * second local entry of the name, or a central directory pointing elsewhere): a mismatch is a
   * [[XLError.SecurityError]].
   */
  private def readSourcePart(
    source: Option[SourceHandle],
    path: String,
    config: ReaderConfig,
    expected: (Long, Long)
  ): XLResult[Option[String]] =
    def readText(in: InputStream): XLResult[Option[String]] =
      // Bound the second read as well, including a file replaced since the initial ZIP scan.
      val bytes =
        if config.maxUncompressedSize > 0 && config.maxUncompressedSize < Int.MaxValue then
          in.readNBytes(config.maxUncompressedSize.toInt + 1)
        else in.readAllBytes()
      if config.maxUncompressedSize > 0 && bytes.length.toLong > config.maxUncompressedSize then
        Left(XLError.SecurityError(s"Metadata part '$path' exceeds uncompressed size limit"))
      else
        val crc = new java.util.zip.CRC32()
        crc.update(bytes)
        if expected != (bytes.length.toLong, crc.getValue) then
          Left(
            XLError.SecurityError(
              s"Metadata part '$path' differs from the entry the archive scan read " +
                "(inconsistent ZIP directory)"
            )
          )
        else Right(Some(new String(bytes, "UTF-8")))

    // an IO failure on either source names the part, as a typed error
    def failed(e: java.io.IOException): XLResult[Option[String]] =
      Left(
        XLError.IOError(
          s"Metadata part '$path' could not be reread from the source: ${e.getMessage}"
        )
      )

    source match
      case None => Right(None)
      case Some(SourceHandle.OnDisk(file, _, _)) =>
        // the file can change or vanish after the scan
        try
          val zip = new ZipFile(file.toFile)
          try
            Option(zip.getEntry(path)) match
              case None => Right(None)
              case Some(entry) =>
                val in = zip.getInputStream(entry)
                try readText(in)
                finally in.close()
          finally zip.close()
        catch case e: java.io.IOException => failed(e)
      case Some(SourceHandle.InMemory(bytes)) =>
        // the scan read these bytes already, but a damaged entry still fails as a typed IO error
        val zip = new ZipInputStream(new ByteArrayInputStream(SourceContent.rawArray(bytes)))
        @annotation.tailrec
        def find(): XLResult[Option[String]] =
          Option(zip.getNextEntry) match
            case None => Right(None)
            case Some(entry) if entry.getName == path => readText(zip)
            case Some(_) => find()
        try
          try find()
          finally zip.close()
        catch case e: java.io.IOException => failed(e)

  /**
   * Parse docProps/core.xml + app.xml into the modeled metadata fields (GH-242).
   *
   * Lenient by design: docProps in the wild are messy and must never fail a read. Absent or
   * malformed parts contribute no fields; unmodeled fields (title, keywords, ...) are ignored.
   */
  private def parseDocProps(parts: Map[String, String]): DocProps.Data =
    def parsePart(path: String, parse: Elem => DocProps.Data): DocProps.Data =
      parts
        .get(path)
        .flatMap(xml => XmlSecurity.parseSafe(xml, path).toOption)
        .map(parse)
        .getOrElse(DocProps.Data.empty)
    DocProps.merge(
      parsePart(DocProps.corePath, DocProps.parseCoreXml),
      parsePart(DocProps.appPath, DocProps.parseAppXml)
    )

  /** Parse optional shared strings table */
  private def parseOptionalSST(parts: Map[String, String]): XLResult[Option[SharedStrings]] =
    parts.get("xl/sharedStrings.xml") match
      case None => Right(None)
      case Some(xml) =>
        for
          elem <- parseXml(xml, "xl/sharedStrings.xml")
          sst <- SharedStrings
            .fromXml(elem)
            .left
            .map(err => XLError.ParseError("xl/sharedStrings.xml", err): XLError)
        yield Some(sst)

  /**
   * Parse worksheet relationships to find comment, table, hyperlink, and drawing references.
   *
   * The rels part is the SIBLING of the sheet's resolved part path (GH-327): sources whose physical
   * sheetN.xml numbering is permuted vs logical order (Excel reorders on disk; the surgical writer
   * preserves identity names) keep each sheet's rels with THAT sheet — an index-derived lookup read
   * a neighbor's rels and mis-associated comments/tables/hyperlinks.
   *
   * Returns (commentPath, tableTargets, hyperlinkRels, drawingPath) where:
   *   - commentPath: Optional path to comments file (e.g., "../comments1.xml")
   *   - tableTargets: Sequence of table file paths (e.g., ["../tables/table1.xml",
   *     "../tables/table2.xml"])
   *   - drawingPath: Optional resolved drawing part path (GH-221) — lenient: an unresolvable target
   *     yields None (the part still rides byte-preservation) rather than failing the read.
   */
  private def parseWorksheetRelationships(
    parts: Map[String, String],
    sheetPath: String
  ): XLResult[(Option[String], Seq[String], Map[String, String], Option[String])] =
    val relsPath =
      val slash = sheetPath.lastIndexOf('/')
      val (dir, name) = sheetPath.splitAt(slash + 1)
      s"${dir}_rels/$name.rels"
    parts.get(relsPath) match
      case None => Right((None, Seq.empty, Map.empty, None)) // No relationships for this sheet
      case Some(xml) =>
        for
          elem <- parseXml(xml, relsPath)
          rels <- Relationships
            .fromXml(elem)
            .left
            .map(err => XLError.ParseError(relsPath, err): XLError)

          // Extract comment relationship (existing logic)
          commentTarget <- rels.relationships
            .find(_.`type` == XmlUtil.relTypeComments) match
            case None => Right(None)
            case Some(rel) => resolveCommentPath(rel.target, relsPath).map(Some(_))

          // Extract table relationships (NEW)
          tableRels = rels.relationships.filter(_.`type` == XmlUtil.relTypeTable)
          tableTargets <- resolveTablePaths(tableRels, relsPath)

          // GH-235: hyperlink relationships (rId -> external target URL)
          hyperlinkRels = com.tjclp.xl.ooxml.worksheet.hyperlinkTargets(rels.relationships)

          // GH-221: drawing relationship — same normalization as comments (the fixture target is
          // ABSOLUTE "/xl/drawings/drawing1.xml"; Excel writes "../drawings/drawing1.xml")
          drawingTarget = rels.relationships
            .find(_.`type` == XmlUtil.relTypeDrawing)
            .flatMap(rel => resolveCommentPath(rel.target, relsPath).toOption)
        yield (commentTarget, tableTargets, hyperlinkRels, drawingTarget)

  private def resolveCommentPath(target: String, relsPath: String): XLResult[String] =
    val cleanedTarget = if target.startsWith("/") then target.drop(1) else target
    val targetPath =
      if cleanedTarget.startsWith("xl/") || cleanedTarget.startsWith("xl\\") then
        Paths.get(cleanedTarget)
      else Paths.get("xl/worksheets").resolve(cleanedTarget)

    val normalized = targetPath.normalize().toString.replace('\\', '/')

    if normalized.startsWith("xl/") then Right(normalized)
    else
      Left(
        XLError.ParseError(
          relsPath,
          s"Invalid comment relationship target outside xl/: $target"
        )
      )

  /**
   * Resolve table relationship target path.
   *
   * Converts relative paths (e.g., "../tables/table1.xml") to absolute paths within xl/. Validates
   * that paths remain within xl/ directory (security check).
   */
  private def resolveTablePath(target: String, relsPath: String): XLResult[String] =
    val cleanedTarget = if target.startsWith("/") then target.drop(1) else target
    val targetPath =
      if cleanedTarget.startsWith("xl/") || cleanedTarget.startsWith("xl\\") then
        Paths.get(cleanedTarget)
      else Paths.get("xl/worksheets").resolve(cleanedTarget)

    val normalized = targetPath.normalize().toString.replace('\\', '/')

    if normalized.startsWith("xl/") then Right(normalized)
    else
      Left(
        XLError.ParseError(
          relsPath,
          s"Invalid table relationship target outside xl/: $target"
        )
      )

  /**
   * Resolve multiple table relationship targets.
   *
   * Processes all table relationships for a worksheet and resolves their paths. Returns sequence of
   * normalized paths or error if any path is invalid.
   */
  private def resolveTablePaths(
    tableRels: Seq[Relationship],
    relsPath: String
  ): XLResult[Seq[String]] =
    tableRels.foldLeft[XLResult[Seq[String]]](Right(Seq.empty)) { (accEither, rel) =>
      for
        acc <- accEither
        path <- resolveTablePath(rel.target, relsPath)
      yield acc :+ path
    }

  /**
   * Parse comments for a single sheet.
   *
   * Resolves relative path from worksheet relationship and parses the comment XML file.
   */
  private def parseCommentsForSheet(
    parts: Map[String, String],
    commentPath: String
  ): XLResult[Map[ARef, com.tjclp.xl.cells.Comment]] =
    parts.get(commentPath) match
      case None => Right(Map.empty) // Missing comment file (graceful degradation)
      case Some(xml) =>
        for
          elem <- parseXml(xml, commentPath)
          ooxmlComments <- OoxmlComments
            .fromXml(elem)
            .left
            .map(err => XLError.ParseError(commentPath, err): XLError)
          domainComments <- convertToDomainComments(ooxmlComments, commentPath)
        yield domainComments

  /**
   * Strip author prefix from comment text if present AND it matches XL's exact format.
   *
   * Only strips if:
   *   1. First run text is exactly "AuthorName:" (colon, no newline)
   *   2. First run is bold
   *   3. Second run starts with newline
   *
   * This ensures we only strip prefixes WE added, not author text from real Excel files.
   */
  private[ooxml] def stripAuthorPrefix(
    text: com.tjclp.xl.richtext.RichText,
    authorName: String
  ): com.tjclp.xl.richtext.RichText =
    text.runs match
      case firstRun +: secondRun +: tail
          if authorPrefixMatches(firstRun, authorName) &&
            firstRun.font.exists(_.bold) &&
            startsWithNewline(secondRun.text) =>
        // Exact match for XL-generated format - strip it
        val cleanedSecondRun = secondRun.copy(text = dropLeadingNewline(secondRun.text))
        val size = firstRun.text.length + secondRun.text.length - cleanedSecondRun.text.length
        if text.phonetics.exists(
            _.effectiveRuns(text.toPlainText.length).exists(_.baseStart < size)
          )
        then text
        else
          text.copy(
            runs = Vector(cleanedSecondRun) ++ tail,
            phonetics = text.phonetics.map(_.shifted(-size))
          )
      case _ =>
        // Different format or no prefix - preserve as-is (might be real Excel file)
        text

  private def authorPrefixMatches(run: com.tjclp.xl.richtext.TextRun, authorName: String): Boolean =
    val normalized = run.text.replace("\u00A0", " ").trim // Excel can emit nbsp and spaces
    normalized == s"$authorName:" || normalized == s"$authorName: "

  private def startsWithNewline(text: String): Boolean =
    text.startsWith("\n") || text.startsWith("\r\n")

  private def dropLeadingNewline(text: String): String =
    if text.startsWith("\r\n") then text.drop(2)
    else if text.startsWith("\n") then text.drop(1)
    else text

  /**
   * The OOXML comments of one sheet as domain comments: author ids resolved (an empty author is
   * unauthored) and the author prefix XL's writer adds stripped. Shared with the streaming reader
   * (`private[xl]`, not published) so both read paths convert through one code and agree on every
   * comment's text.
   */
  private[xl] def convertToDomainComments(
    ooxmlComments: OoxmlComments,
    commentPath: String = "comments.xml"
  ): XLResult[Map[ARef, com.tjclp.xl.cells.Comment]] =
    val authorMap = ooxmlComments.authors.zipWithIndex.map { case (author, idx) =>
      idx -> author
    }.toMap

    ooxmlComments.comments
      .foldLeft[XLResult[Map[ARef, com.tjclp.xl.cells.Comment]]](Right(Map.empty)) {
        case (accEither, ooxmlComment) =>
          for
            acc <- accEither
            _ <- validateAuthorId(ooxmlComment, ooxmlComments.authors.size, commentPath)
            author =
              authorMap
                .get(ooxmlComment.authorId)
                .filter(_.nonEmpty) // Ignore empty string (unauthored)

            cleanedText = author match
              case Some(authorName) =>
                stripAuthorPrefix(ooxmlComment.text, authorName)
              case None => ooxmlComment.text

            domainComment = com.tjclp.xl.cells.Comment(
              text = cleanedText,
              author = author
            )
          yield acc.updated(ooxmlComment.ref, domainComment)
      }

  /**
   * GH-948: the tables of one worksheet, read from its relationships and table parts alone, never
   * its cells. `readPart` gives a part's text, None when the part is absent or unreadable; a
   * missing table part fails like the full read does.
   */
  private[xl] def worksheetTables(
    sheetPath: String,
    readPart: String => Option[String]
  ): XLResult[Map[String, TableSpec]] =
    val relsPath =
      val slash = sheetPath.lastIndexOf('/')
      val (dir, name) = sheetPath.splitAt(slash + 1)
      s"${dir}_rels/$name.rels"
    for
      relations <- parseWorksheetRelationships(
        readPart(relsPath).map(relsPath -> _).toList.toMap,
        sheetPath
      )
      targets = relations._2
      tables <- parseTablesForSheet(
        targets.flatMap(target => readPart(target).map(target -> _)).toMap,
        targets
      )
    yield tables

  /**
   * Parse tables for a single sheet.
   *
   * Resolves relative paths from worksheet relationships and parses all table XML files. Returns a
   * Map[String, TableSpec] keyed by table name.
   */
  private def parseTablesForSheet(
    parts: Map[String, String],
    tablePaths: Seq[String]
  ): XLResult[Map[String, TableSpec]] =
    tablePaths.foldLeft[XLResult[Map[String, TableSpec]]](Right(Map.empty)) {
      case (accEither, tablePath) =>
        for
          acc <- accEither
          xml <- parts
            .get(tablePath)
            .toRight(XLError.ParseError(tablePath, s"Missing table file: $tablePath"))
          elem <- parseXml(xml, tablePath)
          ooxmlTable <- OoxmlTable
            .fromXml(elem)
            .left
            .map(err => XLError.ParseError(tablePath, err): XLError)
          domainTable = TableConversions.fromOoxml(ooxmlTable)
        yield acc.updated(domainTable.name, domainTable)
    }

  private def validateAuthorId(
    ooxmlComment: OoxmlComment,
    authorCount: Int,
    commentPath: String
  ): XLResult[Unit] =
    if ooxmlComment.authorId >= 0 && ooxmlComment.authorId < authorCount then Right(())
    else
      Left(
        XLError.ParseError(
          commentPath,
          s"Invalid authorId ${ooxmlComment.authorId} for comment ${ooxmlComment.ref.toA1} (authors: $authorCount)"
        )
      )

  /** Parse styles table (falls back to default styles if missing) */
  private def parseStyles(parts: Map[String, String]): XLResult[(WorkbookStyles, Vector[Warning])] =
    parts.get("xl/styles.xml") match
      case None => Right((WorkbookStyles.default, Vector(Warning.MissingStylesXml)))
      case Some(xml) =>
        for
          elem <- parseXml(xml, "xl/styles.xml")
          styles <- WorkbookStyles
            .fromXml(elem)
            .left
            .map(err => XLError.ParseError("xl/styles.xml", err): XLError)
        yield (styles, Vector.empty)

  /** Parse workbook relationships (used to resolve worksheet locations) */
  private def parseWorkbookRelationships(parts: Map[String, String]): XLResult[Relationships] =
    parts.get("xl/_rels/workbook.xml.rels") match
      case None => Right(Relationships.empty)
      case Some(xml) =>
        for
          elem <- parseXml(xml, "xl/_rels/workbook.xml.rels")
          rels <- Relationships
            .fromXml(elem)
            .left
            .map(err => XLError.ParseError("xl/_rels/workbook.xml.rels", err): XLError)
        yield rels

  /**
   * Parse theme from xl/theme/theme1.xml.
   *
   * Falls back to Office theme if theme is missing or cannot be parsed. Theme parsing errors are
   * non-fatal since the default Office theme is a reasonable fallback.
   */
  private def parseTheme(parts: Map[String, String]): ThemePalette =
    parts.get("xl/theme/theme1.xml") match
      case None => ThemePalette.office
      case Some(xml) =>
        ThemeParser.parse(xml) match
          case Right(palette) => palette
          case Left(_) => ThemePalette.office

  /** Result of [[parseSheets]]: sheets plus the per-sheet part mappings and read warnings. */
  private case class ParsedSheets(
    sheets: Vector[Sheet],
    commentPathMapping: Map[SheetName, String],
    drawingPathMapping: Map[SheetName, String],
    drawingSnapshots: Map[SheetName, Vector[com.tjclp.xl.drawings.Drawing]],
    chartSnapshots: Map[SheetName, Vector[com.tjclp.xl.context.ChartSnapshot]],
    sheetPathMapping: Map[SheetName, String],
    warnings: Vector[Warning]
  )

  /**
   * Parse all worksheets and collect comment/drawing/worksheet path mappings.
   *
   * All mappings are keyed by the sheet NAME as read — the stable identity that survives
   * delete/reorder/rename edits (GH-315). Names are unique in well-formed workbooks (Excel enforces
   * it); a malformed duplicate name keeps the last entry, which only degrades the surgical-write
   * optimization, never correctness of the parsed model.
   *
   * Excel numbers comment files sequentially (comments1.xml, comments2.xml...) across only sheets
   * that have comments, NOT by sheet index. The mappings preserve the original paths.
   *
   * GH-221: drawing parts are parsed into `Sheet.drawings`; the as-parsed vectors are ALSO recorded
   * (same references) as snapshots for the writer's dirty test. A structurally unparseable drawing
   * part contributes a warning and an empty vector — the part itself still rides byte-preservation.
   *
   * GH-222: typed ChartFrames additionally record (anchorIdx, relId, partPath, chart) snapshots
   * feeding the writer's equality-match part/rel-id reuse.
   */
  private def parseSheets(
    parts: Map[String, String],
    retainedDrawings: RetainedDrawingParts,
    sheetRefs: Seq[SheetRef],
    sst: Option[SharedStrings],
    styles: WorkbookStyles,
    relationships: Relationships,
    cellMetadata: CellMetadataIndex
  ): XLResult[ParsedSheets] =
    val relMap = relationships.relationships.map(rel => rel.id -> rel).toMap
    val commentPathBuilder = Map.newBuilder[SheetName, String]
    val drawingPathBuilder = Map.newBuilder[SheetName, String]
    val drawingSnapshotBuilder = Map.newBuilder[SheetName, Vector[com.tjclp.xl.drawings.Drawing]]
    val chartSnapshotBuilder =
      Map.newBuilder[SheetName, Vector[com.tjclp.xl.context.ChartSnapshot]]
    val sheetPathBuilder = Map.newBuilder[SheetName, String]
    val warningBuilder = Vector.newBuilder[Warning]

    sheetRefs.toVector.zipWithIndex
      .traverse { case (ref, idx) =>
        val sheetPath = relMap
          .get(ref.relationshipId)
          .map(rel => resolveSheetPath(rel.target))
          .getOrElse(defaultSheetPath(ref.sheetId))
        sheetPathBuilder += (ref.name -> sheetPath)

        for
          xml <- parts
            .get(sheetPath)
            .toRight(XLError.ParseError(sheetPath, s"Missing worksheet: $sheetPath"))
          elem <- parseXml(xml, sheetPath)
          ooxmlSheet <- OoxmlWorksheet
            .fromXmlWithSST(elem, sst)
            .left
            .map(err => XLError.ParseError(sheetPath, err): XLError)
          // Parse worksheet relationships to find comment/table references — resolved from the
          // sheet's OWN part path, never its index (GH-327: physical numbering can be permuted)
          (commentTarget, tableTargets, hyperlinkRels, drawingTarget) <-
            parseWorksheetRelationships(parts, sheetPath)

          // Parse comments if relationship exists
          comments <- commentTarget match
            case Some(target) =>
              // Track the mapping from sheet name (stable identity) to comment file path
              commentPathBuilder += (ref.name -> target)
              parseCommentsForSheet(parts, target)
            case None => Right(Map.empty)

          // Parse tables if relationships exist
          tables <- parseTablesForSheet(parts, tableTargets)

          // GH-221: parse the drawing part (total — never fails the read)
          drawings = drawingTarget.filter(retainedDrawings.xml.contains) match
            case Some(drawingPath) =>
              drawingPathBuilder += (ref.name -> drawingPath)
              val parsed = parseDrawingsForSheet(retainedDrawings, drawingPath) match
                case Right(part) =>
                  // GH-222: associate typed ChartFrames with their rel/part provenance
                  part.malformedChartParts
                    .foreach(p => warningBuilder += Warning.MalformedChartPart(p))
                  val snapshots = part.chartRefs.toVector.sortBy(_._1).flatMap {
                    case (anchorIdx, (relId, partPath)) =>
                      part.drawings.lift(anchorIdx).collect {
                        case frame: com.tjclp.xl.drawings.Drawing.ChartFrame =>
                          com.tjclp.xl.context.ChartSnapshot(
                            anchorIdx,
                            relId,
                            partPath,
                            frame.chart
                          )
                      }
                  }
                  if snapshots.nonEmpty then chartSnapshotBuilder += (ref.name -> snapshots)
                  part.drawings
                case Left(warning) =>
                  warningBuilder += warning
                  Vector.empty
              drawingSnapshotBuilder += (ref.name -> parsed)
              parsed
            case None => Vector.empty[com.tjclp.xl.drawings.Drawing]

          domainSheet <- convertToDomainSheet(
            ref.name,
            ooxmlSheet,
            sst,
            styles,
            comments,
            tables,
            hyperlinkRels,
            drawings,
            cellMetadata
          )
        yield domainSheet
      }
      .map(sheets =>
        ParsedSheets(
          sheets,
          commentPathBuilder.result(),
          drawingPathBuilder.result(),
          drawingSnapshotBuilder.result(),
          chartSnapshotBuilder.result(),
          sheetPathBuilder.result(),
          warningBuilder.result()
        )
      )

  /**
   * Parse one drawing part with its rels into the typed/preserved drawing vector (GH-221).
   * Left(warning) when the part XML itself is structurally malformed.
   */
  private def parseDrawingsForSheet(
    retainedDrawings: RetainedDrawingParts,
    drawingPath: String
  ): Either[Warning, com.tjclp.xl.ooxml.drawing.ParsedDrawingPart] =
    import com.tjclp.xl.ooxml.drawing.{ChartPartAccess, DrawingReader, ParsedDrawingPart}
    val relsPath = drawingRelsPath(drawingPath)
    val rels = retainedDrawings.xml
      .get(relsPath)
      .flatMap(xml => XmlSecurity.parseSafe(xml, relsPath).toOption)
      .flatMap(elem => Relationships.fromXml(elem).toOption)
      .getOrElse(Relationships.empty)
    // GH-222: chart-part access mirrors the media accessor; hasRels gates Excel charts whose
    // colors1/style1/userShapes rels would orphan on regeneration
    val chartAccess = ChartPartAccess(
      xml = retainedDrawings.charts.get,
      hasRels = path => retainedDrawings.charts.contains(chartRelsPath(path))
    )
    retainedDrawings.xml.get(drawingPath) match
      case None => Right(ParsedDrawingPart(Vector.empty, Map.empty, Vector.empty))
      case Some(xml) =>
        XmlSecurity.parseSafe(xml, drawingPath) match
          case Left(_) => Left(Warning.MalformedDrawingPart(drawingPath))
          case Right(elem) =>
            Right(DrawingReader.fromElem(elem, rels, retainedDrawings.media.get, chartAccess))

  /**
   * Rels path for a drawing part: xl/drawings/drawing1.xml -> xl/drawings/_rels/drawing1.xml.rels
   */
  private def drawingRelsPath(drawingPath: String): String =
    val slash = drawingPath.lastIndexOf('/')
    val (dir, name) = drawingPath.splitAt(slash + 1)
    s"${dir}_rels/$name.rels"

  /** Rels path for a chart part: xl/charts/chart1.xml -> xl/charts/_rels/chart1.xml.rels */
  private def chartRelsPath(chartPath: String): String =
    val slash = chartPath.lastIndexOf('/')
    val (dir, name) = chartPath.splitAt(slash + 1)
    s"${dir}_rels/$name.rels"

  private def defaultSheetPath(sheetId: Int): String = s"xl/worksheets/sheet$sheetId.xml"

  // GH-320: single source of truth with the writer's rels reconciliation — reader and writer
  // must never disagree on what a workbook-rels target names.
  private def resolveSheetPath(target: String): String =
    Relationships.resolveWorkbookTarget(target)

  /**
   * Convert OoxmlWorksheet to domain Sheet.
   *
   * SST resolution now happens in OoxmlWorksheet.fromXml, so ooxmlCell.value is already the final
   * CellValue (Text or RichText).
   */
  private def convertToDomainSheet(
    name: SheetName,
    ooxmlSheet: OoxmlWorksheet,
    sst: Option[SharedStrings],
    styles: WorkbookStyles,
    comments: Map[ARef, com.tjclp.xl.cells.Comment],
    tables: Map[String, TableSpec],
    hyperlinkRels: Map[String, String],
    drawings: Vector[com.tjclp.xl.drawings.Drawing],
    cellMetadata: CellMetadataIndex
  ): XLResult[Sheet] =
    val (preRegisteredRegistry, styleMapping) = buildStyleRegistry(styles)
    val phoneticDefault =
      ooxmlSheet.preservedKnown.get("phoneticPr").flatMap(e => PhoneticXml.style(e).toOption)

    // One builder pass in parse order (#891): linear when the worksheet lists its cells row-major,
    // as Excel writes them; otherwise the builder sorts once. A repeated ref keeps the last cell.
    val builder = CellStore.newBuilder
    for
      row <- ooxmlSheet.rows
      ooxmlCell <- row.cells
    do
      // SST resolution already done in OoxmlWorksheet.fromXml. GH-714: an array record whose `cm`
      // resolves to XLDAPR dynamic-array properties is a dynamic array.
      val value = ooxmlCell.value match
        case CellValue.RichText(t) if t.phonetics.isDefined =>
          CellValue.RichText(PhoneticXml.inherit(t, phoneticDefault, styles))
        case f @ CellValue.Formula(_, _, arr: FormulaKind.ArrayFormula)
            if ooxmlCell.cellMetadata.isDefined =>
          FormulaKindCodec
            .withCellMetadata(Some(arr), ooxmlCell.cellMetadata.map(_.toString), cellMetadata)
            .fold(f)(k => f.copy(kind = k))
        case other => other
      val styleIdOpt = ooxmlCell.styleIndex.flatMap(styleMapping.get)
      val cell = Cell(ooxmlCell.ref, value, styleIdOpt)
      builder += cell

    val cellsMap = builder.result()

    // GH-235: populate Cell.hyperlink from the worksheet <hyperlinks> element. External targets
    // resolve through the sheet rels (rId -> URL); internal targets use the `location` attribute.
    val cellsWithHyperlinks = ooxmlSheet.preservedKnown.get("hyperlinks") match
      case None => cellsMap
      case Some(hls) =>
        // one merge into the store (#891); a later element for one cell wins, as a fold would
        val linked = (hls \ "hyperlink").iterator.flatMap {
          // GH-895: the same rule the writer uses to decide which preserved links a cell owns
          case e: Elem =>
            com.tjclp.xl.ooxml.worksheet.modeledHyperlink(e, hyperlinkRels).map { (ref, t) =>
              val base =
                cellsMap.get(ref).getOrElse(Cell(ref, com.tjclp.xl.cells.CellValue.Empty))
              base.withHyperlink(t)
            }
          case _ => None
        }
        if linked.hasNext then cellsMap.putAll(linked) else cellsMap

    // #931: a link over a range (`<hyperlink ref="A1:A5">`) becomes a range hyperlink, reported for
    // every covered cell without creating one; the source element still writes it (the writer
    // matches it to this entry through the same rule)
    val rangeHyperlinks = ooxmlSheet.preservedKnown
      .get("hyperlinks")
      .fold(Vector.empty[com.tjclp.xl.sheets.RangeHyperlink])(
        com.tjclp.xl.ooxml.worksheet.sourceRangeHyperlinks(_, hyperlinkRels)
      )

    // Parse column properties from <cols> element
    val columnProperties = ooxmlSheet.cols match
      case Some(colsElem) => parseColumnProperties(colsElem, styleMapping)
      case None => Map.empty[Column, ColumnProperties]

    // Extract row properties from OoxmlRow data
    val rowProperties = extractRowProperties(ooxmlSheet.rows, styleMapping)

    // Parse print setup (scale/orientation/fit, margins, header/footer) — GH-259
    val pageSetup =
      parsePageSetup(
        ooxmlSheet.sheetPr,
        ooxmlSheet.pageSetup,
        ooxmlSheet.pageMargins,
        ooxmlSheet.headerFooter,
        ooxmlSheet.printOptions
      )

    // Parse view settings (gridlines, zoom, tabSelected) from <sheetViews> — GH-258/GH-372
    val viewSettings = parseSheetView(ooxmlSheet.sheetViews)

    // Parse frozen panes into the model (GH-372) so read→modify→write keeps them
    val freezePane = parseFreezePane(ooxmlSheet.sheetViews)

    // Parse the tab color from <sheetPr><tabColor .../> — GH-358
    val tabColor = parseTabColor(ooxmlSheet.sheetPr)

    // Parse sheet-default sizing from <sheetFormatPr> (GH-426) so read→modify→write keeps it
    val (defaultColumnWidth, defaultRowHeight) = parseSheetFormatPr(ooxmlSheet.sheetFormatPr)
    // #869 review: baseColWidth sizes unsized columns when defaultColWidth is absent
    val baseColumnWidth = ooxmlSheet.sheetFormatPr
      .flatMap(_.attributes.asAttrMap.get("baseColWidth"))
      .flatMap(_.toIntOption)

    // Parse conditional formatting into the typed model (GH-136); dxfId attrs resolve through
    // the styles.xml <dxfs> table. Total: unmodeled content rides through Preserved.
    val conditionalFormats =
      com.tjclp.xl.ooxml.worksheet.CfCodec.parseAll(ooxmlSheet.conditionalFormatting, styles.dxfs)

    // Parse data validations into the typed model (GH-375). Total: unmodeled entries ride
    // through Preserved, so read→edit→write keeps them on rewritten sheets.
    val dataValidations =
      com.tjclp.xl.ooxml.worksheet.DataValidationCodec.parseAll(ooxmlSheet.dataValidations)

    // GH-429: lift a parseable sheet-level <autoFilter @ref> into the tri-state overlay model so
    // structural edits keep the filter attached to its data; anything without a parseable ref
    // stays passive (None = the source element rides the preservedKnown passthrough verbatim).
    val autoFilter = ooxmlSheet.preservedKnown
      .get("autoFilter")
      .flatMap(e =>
        com.tjclp.xl.ooxml.worksheet.AutoFilterCodec
          .read(e, styles.dxfs.map(com.tjclp.xl.ooxml.style.DxfCodec.parse))
      )

    val protection = ooxmlSheet.preservedKnown.get("sheetProtection") match
      case None => Right(None)
      case Some(e) => ProtectionXml.sheet(e).map(Some(_))
    for
      value <- protection
      sparklines <- SparklineXml.readList(ooxmlSheet.extLst, ooxmlSheet.rootScope)
    yield Sheet(
      name = name,
      protection = value,
      sparklineGroups = sparklines,
      cells = cellsWithHyperlinks,
      mergedRanges = ooxmlSheet.mergedRanges,
      styleRegistry = preRegisteredRegistry,
      comments = comments.view
        .mapValues(c =>
          if c.text.phonetics.isEmpty then c
          else c.copy(text = PhoneticXml.resolve(c.text, styles))
        )
        .toMap,
      tables = tables,
      columnProperties = columnProperties,
      rowProperties = rowProperties,
      defaultColumnWidth = defaultColumnWidth,
      defaultRowHeight = defaultRowHeight,
      baseColumnWidth = baseColumnWidth,
      pageSetup = pageSetup,
      freezePane = freezePane,
      viewSettings = viewSettings,
      drawings = drawings,
      conditionalFormats = conditionalFormats,
      tabColor = tabColor,
      dataValidations = dataValidations,
      autoFilter = autoFilter,
      rangeHyperlinks = com.tjclp.xl.sheets.RangeHyperlinks.from(rangeHyperlinks)
    )

  private[xl] def buildStyleRegistry(
    styles: WorkbookStyles
  ): (StyleRegistry, Map[Int, StyleId]) =
    // The registry starts from the source table, not StyleRegistry.default, so source style 0
    // stays slot 0 even when it differs from CellStyle.default.
    //
    // GH-610: the source cellXfs are registered POSITIONALLY — cellXf i is registry slot i,
    // canonical-key twins included — so every cell keeps the exact xf its `s=` named, and with
    // it the xfId of the named style that xf derives from, through a regenerating write
    // (StyleIndex.fromWorkbookWithSource maps such slots back to themselves). Twins are real in
    // Excel-authored books: "Comma 2" applied and the same formatting typed by hand are two xfs
    // that differ only in xfId. The key index — what `register` hands a NEW use of that
    // formatting — points at the DIRECT twin (xfId 0) when there is one, else the first: sharing
    // a named-style twin would make Excel show a hand-formatted cell as "Comma 2" and restyle it
    // on "Modify Comma 2".
    val cellXfs = styles.cellStyles
    val keyIndex = cellXfs.zipWithIndex.foldLeft(Map.empty[String, StyleId]) {
      case (acc, (style, idx)) =>
        val key = style.canonicalKey
        acc.get(key) match
          case None => acc + (key -> StyleId(idx))
          case Some(cur) if styles.xfIdAt(cur.value) != 0 && styles.xfIdAt(idx) == 0 =>
            acc + (key -> StyleId(idx))
          case Some(_) => acc
    }
    val mapping = cellXfs.indices.map(idx => idx -> StyleId(idx)).toMap
    (StyleRegistry(cellXfs, keyIndex), mapping)

  /**
   * Parse column properties from <cols> XML element.
   *
   * Each <col> element has min/max (1-indexed) and optional width, hidden, outlineLevel, collapsed.
   * A single <col> can cover multiple columns (min="1" max="3" applies to columns A-C).
   */
  private def parseColumnProperties(
    colsElem: Elem,
    styleMapping: Map[Int, StyleId]
  ): Map[Column, ColumnProperties] =
    val builder = Map.newBuilder[Column, ColumnProperties]
    for colElem <- colsElem.child.collect { case e: Elem if e.label == "col" => e } do
      val attrs = colElem.attributes.asAttrMap
      for
        minStr <- attrs.get("min")
        maxStr <- attrs.get("max")
        min <- minStr.toIntOption
        max <- maxStr.toIntOption
      do
        val props = ColumnProperties(
          width = attrs.get("width").flatMap(_.toDoubleOption),
          hidden = XmlUtil.isXsdTrue(attrs.get("hidden")),
          // GH-445: column-default style — resolved through the same global→local mapping as
          // cell styleIds so read→modify→write re-emits it instead of silently dropping it
          styleId = attrs.get("style").flatMap(_.toIntOption).flatMap(styleMapping.get),
          outlineLevel = attrs.get("outlineLevel").flatMap(_.toIntOption),
          collapsed = XmlUtil.isXsdTrue(attrs.get("collapsed")),
          // #869 review: a width without customWidth was not set manually (an entry widening)
          customWidth = !attrs.contains("width") ||
            XmlUtil.isXsdTrue(attrs.get("customWidth"))
        )
        // Expand range: min and max are 1-indexed, Column is 0-indexed
        for colIdx <- min to max do builder += (Column.from1(colIdx) -> props)
    builder.result()

  /**
   * Extract row properties from parsed OoxmlRow data.
   *
   * Only includes rows that have non-default properties (height, hidden, style, outlineLevel,
   * collapsed).
   */
  private def extractRowProperties(
    rows: Seq[OoxmlRow],
    styleMapping: Map[Int, StyleId]
  ): Map[Row, RowProperties] =
    val builder = Map.newBuilder[Row, RowProperties]
    for row <- rows do
      val props = RowProperties(
        height = row.height,
        hidden = row.hidden,
        // GH-445: row-default style (`<row s=>`), resolved like cell styleIds
        styleId = row.style.flatMap(styleMapping.get),
        outlineLevel = row.outlineLevel,
        collapsed = row.collapsed
      )
      // Only include if not all defaults
      if props.height.isDefined || props.hidden || props.styleId.isDefined ||
        props.outlineLevel.isDefined || props.collapsed
      then builder += (Row.from1(row.rowIndex) -> props)
    builder.result()

  /**
   * Parse print setup from pageSetup, pageMargins, headerFooter and printOptions. Any modeled
   * setting can produce a PageSetup. Print area and repeat rows are lifted from workbook defined
   * names later (PrintNames.extract).
   *
   * The parse is total: out-of-range or unmodeled attribute values (scale outside 10-400,
   * orientation="default", negative margins) fall back to defaults instead of violating the model
   * invariants — a malformed file must never throw.
   */
  private def parsePageSetup(
    sheetPrElem: Option[Elem],
    pageSetupElem: Option[Elem],
    pageMarginsElem: Option[Elem],
    headerFooterElem: Option[Elem],
    printOptionsElem: Option[Elem]
  ): Option[PageSetup] =
    val options = worksheet.parsePrintOptions(printOptionsElem)
    val margins = pageMarginsElem.flatMap(parsePageMargins)
    val headerFooter = headerFooterElem.flatMap(parseHeaderFooter)
    val flag = sheetPrElem.flatMap { props =>
      (props \ "pageSetUpPr").headOption.flatMap { child =>
        (child \@ "fitToPage") match
          case "1" | "true" => Some(true)
          case "0" | "false" => Some(false)
          case _ => None
      }
    }
    val base = pageSetupElem.map { elem =>
      val attrs = elem.attributes.asAttrMap
      val code = attrs.get("paperSize").flatMap(_.toIntOption)
      val size = code.flatMap(PaperSize.fromCode)
      PageSetup(
        scale = attrs
          .get("scale")
          .flatMap(_.toIntOption)
          .filter(s => s >= 10 && s <= 400)
          .getOrElse(100),
        orientation = attrs.get("orientation").filter(o => o == "portrait" || o == "landscape"),
        paperSize = size,
        unmodeledPaperCode = code.filter(_ => size.isEmpty),
        fitToWidth = attrs.get("fitToWidth").flatMap(_.toIntOption).filter(_ >= 0),
        fitToHeight = attrs.get("fitToHeight").flatMap(_.toIntOption).filter(_ >= 0)
      )
    }
    // Keep the derived representation when it already agrees with the file. A bare true
    // flag or inactive saved counts need an override. An absent flag means fixed scale.
    val hasCounts = base.exists(p => p.fitToWidth.isDefined || p.fitToHeight.isDefined)
    val active = flag.getOrElse(false)
    val fit = Option.when(active != hasCounts)(active)
    if fit.isEmpty && base.isEmpty && margins.isEmpty && headerFooter.isEmpty && options == PageSetup.default.printOptions
    then None
    else
      Some(
        base
          .getOrElse(PageSetup.default)
          .copy(
            margins = margins,
            headerFooter = headerFooter,
            printOptions = options,
            fitToPage = fit
          )
      )

  /**
   * Parse <pageMargins>; all six attributes are required by the schema (total: None if invalid).
   */
  private def parsePageMargins(elem: Elem): Option[PageMargins] =
    val attrs = elem.attributes.asAttrMap
    def attr(name: String): Option[Double] =
      attrs.get(name).flatMap(_.toDoubleOption).filter(_ >= 0)
    for
      left <- attr("left")
      right <- attr("right")
      top <- attr("top")
      bottom <- attr("bottom")
      header <- attr("header")
      footer <- attr("footer")
    yield PageMargins(left, right, top, bottom, header, footer)

  /**
   * Parse the modeled header/footer from <headerFooter> (GH-266): all six page parts
   * (odd/even/first × header/footer) plus the differentOddEven/differentFirst flags. Returns Some
   * only when a modeled part or flag is present, so a headerFooter element carrying only unmodeled
   * attributes (scaleWithDoc, ...) rides through as preserved XML.
   */
  private def parseHeaderFooter(elem: Elem): Option[HeaderFooter] =
    def part(label: String): Option[String] =
      (elem \ label).headOption.map(_.text).filter(_.nonEmpty)
    def flag(name: String): Boolean =
      val value = elem \@ name
      value == "1" || value == "true"
    val parsed = HeaderFooter(
      oddHeader = part("oddHeader"),
      oddFooter = part("oddFooter"),
      evenHeader = part("evenHeader"),
      evenFooter = part("evenFooter"),
      firstHeader = part("firstHeader"),
      firstFooter = part("firstFooter"),
      differentOddEven = flag("differentOddEven"),
      differentFirst = flag("differentFirst")
    )
    if parsed == HeaderFooter() then None else Some(parsed)

  /**
   * Parse sheet view settings (GH-258/GH-372/GH-446) from the first <sheetView>.
   *
   * Returns Some only when a modeled attribute (showGridLines, zoomScale, tabSelected, view,
   * zoomScaleNormal, zoomScaleSheetLayoutView, topLeftCell) is present, so typical files keep
   * viewSettings = None and the raw sheetViews XML rides through unchanged on rewrite (passive
   * preserve). Out-of-range zoom values and unknown view modes are dropped rather than violating
   * the SheetView invariant.
   */
  private def parseSheetView(sheetViewsElem: Option[Elem]): Option[SheetView] =
    for
      views <- sheetViewsElem
      viewElem <- (views \ "sheetView").collectFirst { case e: Elem => e }
      attrs = viewElem.attributes.asAttrMap
      showGridLines = attrs.get("showGridLines").map(v => v != "0" && v != "false")
      zoomScale = attrs.get("zoomScale").flatMap(_.toIntOption).filter(z => z >= 10 && z <= 400)
      tabSelected = attrs.get("tabSelected").map(v => v == "1" || v == "true")
      viewMode = attrs.get("view").filter(SheetView.validViews.contains)
      zoomScaleNormal = attrs
        .get("zoomScaleNormal")
        .flatMap(_.toIntOption)
        .filter(z => z >= 10 && z <= 400)
      zoomScaleSheetLayoutView = attrs
        .get("zoomScaleSheetLayoutView")
        .flatMap(_.toIntOption)
        .filter(z => z >= 10 && z <= 400)
      zoomScalePageLayoutView = attrs
        .get("zoomScalePageLayoutView")
        .flatMap(_.toIntOption)
        .filter(SheetView.validZoom)
      topLeftCell = attrs.get("topLeftCell").flatMap(s => ARef.parse(s).toOption)
      if showGridLines.isDefined || zoomScale.isDefined || tabSelected.isDefined ||
        viewMode.isDefined || zoomScaleNormal.isDefined ||
        zoomScaleSheetLayoutView.isDefined || zoomScalePageLayoutView.isDefined || topLeftCell.isDefined
    yield SheetView(
      showGridLines = showGridLines.getOrElse(true),
      zoomScale = zoomScale,
      tabSelected = tabSelected,
      view = viewMode,
      zoomScaleNormal = zoomScaleNormal,
      zoomScaleSheetLayoutView = zoomScaleSheetLayoutView,
      zoomScalePageLayoutView = zoomScalePageLayoutView,
      topLeftCell = topLeftCell
    )

  /**
   * Parse the freeze pane (GH-372) from the first <sheetView>'s <pane> child.
   *
   * Only FROZEN panes (state="frozen"/"frozenSplit") enter the model: for those, xSplit/ySplit
   * count frozen columns/rows, so the freeze anchor derives as (col=xSplit, row=ySplit). Plain
   * split panes (state="split", the schema default) measure the split in 1/20 pt and stay unmodeled
   * — they ride the preserved sheetViews XML. The pane's topLeftCell attribute is the SCROLL
   * target, captured as scrolledTo when it differs from the derived anchor (GH-382) — without it
   * the first read→write of a scrolled pane would lose the scroll.
   *
   * Total: a missing, degenerate (no split), or out-of-range pane yields None — the passive
   * default, never Some(Remove).
   */
  private def parseFreezePane(sheetViewsElem: Option[Elem]): Option[FreezePane] =
    for
      views <- sheetViewsElem
      view <- (views \ "sheetView").collectFirst { case e: Elem => e }
      pane <- (view \ "pane").collectFirst { case e: Elem => e }
      attrs = pane.attributes.asAttrMap
      state <- attrs.get("state")
      if state == "frozen" || state == "frozenSplit"
      xSplit = attrs.get("xSplit").flatMap(_.toIntOption).getOrElse(0)
      ySplit = attrs.get("ySplit").flatMap(_.toIntOption).getOrElse(0)
      if xSplit > 0 || ySplit > 0
      if xSplit >= 0 && xSplit <= Column.MaxIndex0 && ySplit >= 0 && ySplit <= Row.MaxIndex0
    yield
      val anchor = ARef.from0(xSplit, ySplit)
      val scrolledTo = attrs
        .get("topLeftCell")
        .flatMap(t => ARef.parse(t).toOption)
        .filter(_ != anchor)
      FreezePane.At(anchor, scrolledTo)

  /**
   * Parse the sheet-default column width / row height (GH-426) from `<sheetFormatPr>` as
   * (defaultColumnWidth, defaultRowHeight); `baseColWidth` is lifted beside it (#869 review).
   * Everything else (outlineLevelRow, ...) rides the preserved element, and the writer's identity
   * fast-path (mergeSheetFormatPrElem) keeps the element verbatim while the modeled values are
   * unchanged.
   */
  private def parseSheetFormatPr(elem: Option[Elem]): (Option[Double], Option[Double]) =
    val attrs = elem.map(_.attributes.asAttrMap).getOrElse(Map.empty)
    (
      attrs.get("defaultColWidth").flatMap(_.toDoubleOption),
      attrs.get("defaultRowHeight").flatMap(_.toDoubleOption)
    )

  /**
   * Parse the sheet tab color (GH-358) from `<sheetPr><tabColor .../>`, reusing the strict dxf
   * color parser (rgb / theme+tint / indexed-with-palette-mapping). Colors outside that subset
   * (`auto`, unmapped indexed, foreign attrs) yield None and ride the preserved sheetPr XML — the
   * preserve-if-None writer never loses them.
   */
  private def parseTabColor(sheetPrElem: Option[Elem]): Option[com.tjclp.xl.styles.color.Color] =
    for
      sheetPr <- sheetPrElem
      tabColorElem <- (sheetPr \ "tabColor").collectFirst { case e: Elem => e }
      color <- com.tjclp.xl.ooxml.style.DxfCodec.parseColor(tabColorElem)
    yield color

  /**
   * Assemble final workbook with optional SourceContext for surgical modification.
   *
   * If a source handle is provided, creates a SourceContext that enables surgical writes by
   * preserving unknown ZIP entries (charts, images, etc.) byte-for-byte.
   *
   * @param sheets
   *   Parsed sheets
   * @param source
   *   Optional source handle (path to original file)
   * @param manifest
   *   Manifest of all ZIP entries (known + unknown)
   * @param theme
   *   Theme palette parsed from xl/theme/theme1.xml
   * @param definedNames
   *   Defined names from workbook.xml
   * @param sheetStates
   *   Sheet visibility states from workbook.xml
   * @param commentPathMapping
   *   Mapping from sheet name (as read, the stable identity — GH-315) to comment file path (e.g.,
   *   "xl/comments1.xml")
   * @param date1904
   *   True when workbookPr declares the 1904 date system (GH-243)
   * @param calcPr
   *   Modeled `<calcPr>` settings — iterate triple plus calcMode/fullCalcOnLoad/calcId (GH-373,
   *   GH-400)
   * @param activeSheetIndex
   *   Active tab parsed from bookViews, already clamped to the sheet count (GH-294)
   * @param docProps
   *   Document properties parsed from docProps/core.xml + app.xml (GH-242)
   * @param defaultFont
   *   The file's Normal font when non-default (GH-425) — populated into metadata so the write path
   *   keeps a non-Calibri Normal even after the source context is dropped
   * @return
   *   Workbook with optional SourceContext
   */
  private def assembleWorkbook(
    sheets: Vector[Sheet],
    source: Option[SourceHandle],
    manifest: PartManifest,
    fingerprint: Option[SourceFingerprint],
    theme: ThemePalette,
    definedNames: Vector[DefinedName],
    sheetStates: Map[SheetName, Option[String]],
    commentPathMapping: Map[SheetName, String],
    date1904: Boolean,
    calcPr: Option[com.tjclp.xl.workbooks.CalcPr],
    activeSheetIndex: Int,
    docProps: DocProps.Data,
    defaultFont: Option[Font],
    drawingPathMapping: Map[SheetName, String],
    drawingSnapshots: Map[SheetName, Vector[com.tjclp.xl.drawings.Drawing]],
    chartSnapshots: Map[SheetName, Vector[com.tjclp.xl.context.ChartSnapshot]],
    sheetPathMapping: Map[SheetName, String],
    preservedSheetNames: Set[SheetName],
    protection: Option[com.tjclp.xl.protection.WorkbookProtection],
    fileSharing: Option[com.tjclp.xl.protection.FileSharing]
  ): XLResult[Workbook] =
    if sheets.isEmpty then Left(XLError.InvalidWorkbook("Workbook must have at least one sheet"))
    else
      val sourceContextEither: XLResult[Option[SourceContext]] =
        (source, fingerprint) match
          case (Some(handle), Some(fp)) =>
            Right(
              Some(
                SourceContext.fromContent(
                  handle.toContent,
                  manifest,
                  fp,
                  commentPathMapping,
                  drawingPathMapping,
                  drawingSnapshots,
                  chartSnapshots,
                  sheetPathMapping
                )
              )
            )
          case (None, None) => Right(None)
          case (Some(_), None) =>
            Left(XLError.IOError("Missing source fingerprint for workbook"))
          case (None, Some(_)) =>
            Left(XLError.IOError("Unexpected source fingerprint without source handle"))

      // GH-259: lift modelable sheet-scoped print names (_xlnm.Print_Area/_xlnm.Print_Titles)
      // into Sheet.pageSetup; unmodelable forms stay in metadata.definedNames verbatim.
      val (sheetsWithPrint, remainingNames) = PrintNames.extract(sheets, definedNames)

      // GH-242: docProps fields reflect the FILE exactly (None when absent) — never the
      // WorkbookMetadata defaults, so write(read(f)) round-trips document properties.
      val metadata =
        WorkbookMetadata(
          creator = docProps.creator,
          created = docProps.created,
          modified = docProps.modified,
          lastModifiedBy = docProps.lastModifiedBy,
          application = docProps.application,
          appVersion = docProps.appVersion,
          theme = theme,
          definedNames = remainingNames,
          sheetStates = sheetStates,
          date1904 = date1904,
          calcPr = calcPr,
          defaultFont = defaultFont,
          protection = protection,
          fileSharing = fileSharing
        )
      sourceContextEither.map(ctx =>
        Workbook(
          sheets = sheetsWithPrint,
          metadata = metadata,
          activeSheetIndex = activeSheetIndex,
          // GH-470: snapshot the defined names exactly as assembled so the writer can detect
          // untracked copy(metadata = ...) edits and regenerate instead of verbatim-copying.
          sourceContext = ctx.map(
            _.copy(
              definedNamesAsRead = Some(remainingNames),
              protectionAsRead = Some(protection),
              fileSharingAsRead = Some(fileSharing),
              preservedSheetNames = preservedSheetNames
            )
          )
        )
      )

  /**
   * Parse XML string to Elem with XXE protection
   *
   * REQUIRES: xmlString is a valid XML string ENSURES:
   *   - Returns Right(elem) if parsing succeeds
   *   - Returns Left(XLError) if parsing fails
   *   - Strips a benign leading DOCTYPE pre-parse (GH-350); its entity definitions are never
   *     honored (XXE attack prevention)
   *   - Rejects external entity references
   * DETERMINISTIC: Yes (for same input) ERROR CASES: Malformed XML, XXE attempts, parser
   * configuration failures
   */
  private def parseXml(xmlString: String, location: String): XLResult[Elem] =
    XmlSecurity.parseSafe(xmlString, location)

  // parseDefinedNames now lives in OoxmlWorkbook (single source of truth shared with the writer).

  /** Extension for traverse on Vector */
  extension [A](vec: Vector[A])
    private def traverse[B](f: A => XLResult[B]): XLResult[Vector[B]] =
      // Optimization: Use VectorBuilder instead of Vector :+ for O(1) amortized append (was O(n) per append = O(n²) total)
      val builder = Vector.newBuilder[B]
      vec.foldLeft[XLResult[Unit]](Right(())) { (acc, a) =>
        for
          _ <- acc
          b <- f(a)
        yield builder += b
      } match
        case Right(_) => Right(builder.result())
        case Left(err) => Left(err)
