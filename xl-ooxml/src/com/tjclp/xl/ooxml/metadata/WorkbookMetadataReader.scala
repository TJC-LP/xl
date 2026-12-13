package com.tjclp.xl.ooxml.metadata

import java.io.{InputStream, OutputStream}
import java.nio.file.Path
import java.util.zip.{ZipEntry, ZipFile}

import scala.xml.*

import com.tjclp.xl.addressing.{CellRange, SheetName}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.{OoxmlWorkbook, Relationships, SheetKinds, SourceSheetIndex, XmlSecurity}
import com.tjclp.xl.workbooks.DefinedName

/**
 * Lightweight metadata for instant workbook info without loading cell data.
 *
 * @param sheets
 *   Worksheet info including name, ID, visibility, and dimension
 * @param definedNames
 *   Named ranges/formulas defined in the workbook
 * @param date1904
 *   True when workbookPr declares the 1904 date system (GH-243); date serials then count days since
 *   1904-01-01 instead of the default 1900 system
 * @param preservedSheets
 *   Read-only macro, international macro, chart and dialog entries, in source tab order. They are
 *   separate from `sheets` so worksheet selection and defined-name indices remain unchanged.
 */
final case class LightMetadata(
  sheets: Vector[SheetInfo],
  definedNames: Vector[DefinedName],
  date1904: Boolean = false,
  preservedSheets: Vector[PreservedSheetInfo] = Vector.empty
)

/** Read-only non-worksheet entry; `sourceIndex` is its 1-based position in workbook.xml. */
final case class PreservedSheetInfo(
  name: SheetName,
  kind: com.tjclp.xl.ooxml.PreservedSheetKind,
  state: String,
  sourceIndex: Int
)

/**
 * Sheet information extracted from workbook metadata.
 *
 * @param name
 *   Sheet display name
 * @param sheetId
 *   Internal sheet ID
 * @param state
 *   Visibility: None (visible), Some("hidden"), Some("veryHidden")
 * @param dimension
 *   Used range from <dimension ref="..."/> element (may be inaccurate or missing)
 */
final case class SheetInfo(
  name: SheetName,
  sheetId: Int,
  state: Option[String],
  dimension: Option[CellRange]
)

/**
 * Lightweight workbook metadata reader.
 *
 * Parses only workbook.xml and worksheet dimension elements. No cell data is loaded. Suitable for
 * instant (<100ms) metadata queries on files of any size.
 */
object WorkbookMetadataReader:

  private val nsRelationships =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

  /** Safely open a ZIP file, converting exceptions to XLResult errors. */
  private def openZipFile(path: Path): XLResult[ZipFile] =
    try Right(new ZipFile(path.toFile))
    catch
      case e: java.util.zip.ZipException =>
        Left(XLError.ParseError(path.toString, s"Invalid ZIP file: ${e.getMessage}"))
      case e: java.nio.file.NoSuchFileException =>
        Left(XLError.IOError(s"no such file: ${Option(e.getFile).getOrElse(path.toString)}"))
      case e: java.io.IOException =>
        Left(XLError.IOError(Option(e.getMessage).getOrElse(e.toString)))

  /**
   * Read lightweight metadata from XLSX file.
   *
   * Parses workbook.xml for sheets/names, and each worksheet for dimension element. Stops parsing
   * worksheets at <sheetData> for O(1) memory per sheet. The parts it inflates in memory
   * (`workbook.xml`, its rels) are held to [[ReaderConfig.default]]'s ZIP-bomb limits, exactly as
   * `XlsxReader` holds every entry; see the overload for other limits.
   *
   * @param path
   *   Path to XLSX file
   * @return
   *   LightMetadata with sheet info and defined names
   */
  def read(path: Path): XLResult[LightMetadata] = read(path, ReaderConfig.default)

  /**
   * [[read]] under explicit limits: `maxUncompressedSize` caps each inflated part and
   * `maxCompressionRatio` its compression ratio (GH-589 — `Excel.readMetadata` is a public entry
   * point that may face untrusted input). Worksheet `<dimension>` reads stream through SAX and stop
   * at the first `<dimension>`/`<sheetData>`, so they never inflate a part in memory.
   */
  def read(path: Path, config: ReaderConfig): XLResult[LightMetadata] =
    readMetadata(path, config, names = true, dimensions = true)

  /** Sheet listings and views do not consume defined names. The full metadata API still does. */
  private[xl] def readSheetMetadata(path: Path, config: ReaderConfig): XLResult[LightMetadata] =
    readMetadata(path, config, names = false, dimensions = true)

  private def readMetadata(
    path: Path,
    config: ReaderConfig,
    names: Boolean,
    dimensions: Boolean
  ): XLResult[LightMetadata] =
    openZipFile(path).flatMap { zipFile =>
      try directory(zipFile, config, names, dimensions).map(_._1)
      finally zipFile.close()
    }

  /**
   * Worksheet metadata paired with the corresponding ZIP paths in worksheet order. A caller reading
   * explicit windows can resolve every sheet without opening any worksheet up front.
   */
  private[xl] def directory(
    zipFile: ZipFile,
    config: ReaderConfig,
    names: Boolean = false,
    dimensions: Boolean = false
  ): XLResult[(LightMetadata, Vector[String])] =
    for
      // Parse workbook.xml
      wbElem <-
        if names then
          readPart(zipFile, "xl/workbook.xml", config)
            .flatMap(XmlSecurity.parseSafe(_, "xl/workbook.xml"))
        else
          Option(zipFile.getEntry("xl/workbook.xml"))
            .toRight(
              XLError.ParseError("xl/workbook.xml", "Missing required part: xl/workbook.xml")
            )
            .flatMap(entry => withEntry(zipFile, entry, config)(WorkbookSheetHeader.read))

      // Parse workbook.xml.rels to map rId -> sheet path
      wbRels <- readPartOpt(zipFile, "xl/_rels/workbook.xml.rels", config)
      rIdMap = parseRelationships(wbRels)

      // Parse sheets from workbook.xml. GH-785: worksheets only, like the full reader —
      // preserved entries are reported separately, and sheet-scoped names are renumbered
      // to worksheet positions.
      allRefs <- parseSheetRefs(wbElem)
      sourceIndex = SourceSheetIndex(
        allRefs.map(ref => SheetKinds.isWorksheet(rIdMap.get(ref.rId).map(_.relType)))
      )
      sheetRefs = allRefs.zip(sourceIndex.mask).collect { case (ref, true) => ref }

      // For each sheet, read dimension from worksheet (stop at sheetData)
      located = sheetRefs.map { ref =>
        // The rels Target resolved the one way the reader and the writer agree on (GH-320): a
        // leading `/` is package-absolute (openpyxl writes `/xl/worksheets/sheet1.xml`),
        // anything else is relative to xl/. Prefixing `xl/` blindly turned the absolute form
        // into `xl//xl/worksheets/sheet1.xml`, a part no zip has, so every openpyxl-authored
        // sheet lost its <dimension> and the streaming used range fell back to a scan.
        val fullPath = rIdMap
          .get(ref.rId)
          .fold(s"xl/worksheets/sheet${ref.sheetId}.xml")(rel =>
            Relationships.resolveWorkbookTarget(rel.target)
          )
        val dimension =
          if dimensions then readDimensionFromWorksheet(zipFile, fullPath) else None
        SheetInfo(ref.name, ref.sheetId, ref.state, dimension) -> fullPath
      }
    yield
      val definedNames = sourceIndex.namesToModel(parseDefinedNames(wbElem))
      // GH-243: surface the 1904 date system flag so streaming consumers can interpret
      // date serials with the correct epoch (shared parser with the full reader).
      val date1904 = com.tjclp.xl.ooxml.OoxmlWorkbook.parseDate1904(
        (wbElem \ "workbookPr").headOption.collect { case e: Elem => e }
      )
      val preserved = allRefs.zipWithIndex.flatMap { (ref, idx) =>
        rIdMap.get(ref.rId).flatMap(rel => SheetKinds.preservedKind(rel.relType)).map { kind =>
          PreservedSheetInfo(ref.name, kind, ref.state.getOrElse("visible"), idx + 1)
        }
      }
      val (sheets, paths) = located.unzip
      LightMetadata(sheets, definedNames, date1904, preserved) -> paths

  /**
   * Read only the sheet list (no dimensions, no defined names).
   *
   * Even faster than read() when only sheet names are needed.
   */
  def readSheetList(path: Path): XLResult[Vector[SheetInfo]] =
    readMetadata(path, ReaderConfig.default, names = false, dimensions = false).map(_.sheets)

  /**
   * Read only the defined names (no sheet info).
   */
  def readDefinedNames(path: Path): XLResult[Vector[DefinedName]] =
    openZipFile(path).flatMap { zipFile =>
      try
        for
          wbXml <- readPart(zipFile, "xl/workbook.xml", ReaderConfig.default)
          wbElem <- XmlSecurity.parseSafe(wbXml, "xl/workbook.xml")
        yield parseDefinedNames(wbElem)
      finally zipFile.close()
    }

  /**
   * Read dimension for a specific sheet by index (1-based).
   */
  def readDimension(path: Path, sheetIndex: Int): XLResult[Option[CellRange]] =
    openZipFile(path).flatMap { zipFile =>
      try
        val sheetPath = s"xl/worksheets/sheet$sheetIndex.xml"
        Right(readDimensionFromWorksheet(zipFile, sheetPath))
      finally zipFile.close()
    }

  // Internal sheet reference before dimension is added
  private case class SheetRefInternal(
    name: SheetName,
    sheetId: Int,
    rId: String,
    state: Option[String]
  )

  private def readPart(
    zipFile: ZipFile,
    entryName: String,
    config: ReaderConfig
  ): XLResult[String] =
    Option(zipFile.getEntry(entryName)) match
      case None => Left(XLError.ParseError(entryName, s"Missing required part: $entryName"))
      case Some(entry) => readEntry(zipFile, entry, config).map(new String(_, "UTF-8"))

  private def readPartOpt(
    zipFile: ZipFile,
    entryName: String,
    config: ReaderConfig
  ): XLResult[Option[String]] =
    Option(zipFile.getEntry(entryName)) match
      case None => Right(None)
      case Some(entry) => readEntry(zipFile, entry, config).map(b => Some(new String(b, "UTF-8")))

  /**
   * One entry's bytes under the reader's ZIP-bomb limits (the checks `XlsxReader` applies to every
   * entry, GH-589): inflation stops one byte past `maxUncompressedSize` instead of materialising
   * the whole entry first, and the uncompressed/compressed ratio is held to `maxCompressionRatio`.
   * A limit of 0 disables that check, as in [[ReaderConfig]].
   */
  private def readEntry(
    zipFile: ZipFile,
    entry: ZipEntry,
    config: ReaderConfig
  ): XLResult[Array[Byte]] =
    withEntry(zipFile, entry, config)(in => Right(in.readAllBytes()))

  /**
   * One extra byte detects an oversized entry. SAX closes its input on error, so the caller owns
   * the raw stream and drains the bounded remainder to preserve the priority of ZIP limit errors.
   */
  private def withEntry[A](
    zipFile: ZipFile,
    entry: ZipEntry,
    config: ReaderConfig
  )(read: InputStream => XLResult[A]): XLResult[A] =
    val is = zipFile.getInputStream(entry)
    try
      val cap =
        if config.maxUncompressedSize > 0 then
          math.min(config.maxUncompressedSize, (Int.MaxValue - 1).toLong).toInt
        else Int.MaxValue - 1
      val bounded = new EntryStream(is, cap + 1)
      val result = read(bounded)
      bounded.transferTo(OutputStream.nullOutputStream())
      val compressed = entry.getCompressedSize
      val ratio = if compressed > 0 then bounded.count.toDouble / compressed.toDouble else 0.0
      if bounded.count > cap then
        Left(
          XLError.SecurityError(
            s"Uncompressed size of '${entry.getName}' exceeds limit (${config.maxUncompressedSize} bytes)"
          )
        )
      else if config.maxCompressionRatio > 0 && compressed > 0 && ratio > config.maxCompressionRatio
      then
        Left(
          XLError.SecurityError(
            f"Compression ratio ($ratio%.1f:1) for '${entry.getName}' exceeds limit (${config.maxCompressionRatio}:1) - possible ZIP bomb"
          )
        )
      else result
    finally is.close()

  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private final class EntryStream(in: InputStream, limit: Int) extends InputStream:
    private var consumed = 0
    def count: Int = consumed
    override def read(): Int =
      if consumed >= limit then -1
      else
        val b = in.read()
        if b >= 0 then consumed += 1
        b
    override def read(bytes: Array[Byte], offset: Int, len: Int): Int =
      if len == 0 then 0
      else if consumed >= limit then -1
      else
        val n = in.read(bytes, offset, len.min(limit - consumed))
        if n > 0 then consumed += n
        n

  /** One workbook relationship's type and target. */
  private final case class WbRel(relType: String, target: String)

  /** Workbook relationships by id. */
  private def parseRelationships(xmlOpt: Option[String]): Map[String, WbRel] =
    xmlOpt match
      case None => Map.empty
      case Some(xml) =>
        XmlSecurity.parseSafe(xml, "workbook.xml.rels").toOption match
          case None => Map.empty
          case Some(elem) =>
            (elem \ "Relationship").collect { case e: Elem =>
              val id = e \@ "Id"
              val target = e \@ "Target"
              id -> WbRel(e \@ "Type", target)
            }.toMap

  private def parseSheetRefs(wbElem: Elem): XLResult[Vector[SheetRefInternal]] =
    (wbElem \ "sheets").headOption match
      case None => Left(XLError.ParseError("xl/workbook.xml", "Missing <sheets> element"))
      case Some(sheetsElem: Elem) =>
        val refs = (sheetsElem \ "sheet").collect { case e: Elem =>
          val name = e \@ "name"
          val sheetIdStr = e \@ "sheetId"
          val rId = e.attribute(nsRelationships, "id").map(_.text).getOrElse("")
          val state = Option(e \@ "state").filter(_.nonEmpty)

          for
            sheetName <- SheetName(name).left.map(err => XLError.InvalidSheetName(name, err))
            sheetId <- sheetIdStr.toIntOption.toRight(
              XLError.ParseError("xl/workbook.xml", s"Invalid sheetId: $sheetIdStr")
            )
          yield SheetRefInternal(sheetName, sheetId, rId, state)
        }.toVector

        refs.traverse(identity)
      case _ => Left(XLError.ParseError("xl/workbook.xml", "Invalid <sheets> element"))

  // GH-577: the model form, as the full reader hands it out (storage prefixes stripped);
  // GH-696: the full attribute set, through the full reader's own parser
  private def parseDefinedNames(wbElem: Elem): Vector[DefinedName] =
    OoxmlWorkbook.parseDefinedNames((wbElem \ "definedNames").headOption.collect { case e: Elem =>
      e
    })

  /**
   * Read <dimension ref="..."> from worksheet XML.
   *
   * Uses SAX parser to stop immediately after dimension element (or at sheetData). This is O(1)
   * memory and typically completes in <10ms regardless of worksheet size.
   */
  private[xl] def readDimensionFromWorksheet(
    zipFile: ZipFile,
    entryName: String
  ): Option[CellRange] =
    Option(zipFile.getEntry(entryName)) match
      case None => None
      case Some(entry) =>
        val is = zipFile.getInputStream(entry)
        try DimensionExtractor.extract(is)
        finally is.close()

  /** Extension for traverse on Vector */
  extension [A](vec: Vector[A])
    private def traverse[B](f: A => XLResult[B]): XLResult[Vector[B]] =
      val builder = Vector.newBuilder[B]
      vec.foldLeft[XLResult[Unit]](Right(())) { (acc, a) =>
        for
          _ <- acc
          b <- f(a)
        yield builder += b
      } match
        case Right(_) => Right(builder.result())
        case Left(err) => Left(err)

/**
 * SAX-based dimension extractor.
 *
 * Parses worksheet XML just until <dimension> element, then aborts. This is much faster than
 * parsing the entire worksheet when only bounds are needed.
 */
private[metadata] object DimensionExtractor:
  import java.io.InputStream
  import org.xml.sax.{Attributes, InputSource}
  import org.xml.sax.helpers.DefaultHandler
  import com.tjclp.xl.addressing.{ARef, CellRange}
  import com.tjclp.xl.ooxml.XmlSecurity

  // Exception to abort SAX parsing early (no stacktrace for efficiency)
  @SuppressWarnings(Array("org.wartremover.warts.Null"))
  private final class FoundDimension(val range: CellRange)
      extends RuntimeException(null, null, false, false)

  @SuppressWarnings(Array("org.wartremover.warts.Null"))
  private final class NoDimension extends RuntimeException(null, null, false, false)

  /**
   * Extract dimension from worksheet XML using SAX parser.
   *
   * Stops parsing after <dimension> element or at start of <sheetData>. Memory: O(1), Time: ~10ms.
   */
  def extract(stream: InputStream): Option[CellRange] =
    try
      // GH-350: shared XXE hardening + benign-doctype strip, matching the in-memory parseSafe path
      val parser = XmlSecurity.secureSaxParserFactory().newSAXParser()
      val handler = new DimensionHandler()
      parser.parse(InputSource(XmlSecurity.stripLeadingDoctypeStream(stream)), handler)
      // If we get here, no dimension was found before end of document
      None
    catch
      case e: FoundDimension => Some(e.range)
      case _: NoDimension => None
      case _: Throwable => None

  private class DimensionHandler extends DefaultHandler:
    override def startElement(
      uri: String,
      localName: String,
      qName: String,
      attributes: Attributes
    ): Unit =
      localName match
        case "dimension" =>
          val ref = Option(attributes.getValue("ref"))
          ref.flatMap(parseRange) match
            case Some(range) => throw new FoundDimension(range)
            case None => () // Continue, maybe sheetData has data
        case "sheetData" =>
          // If we reached sheetData without finding dimension, abort
          throw new NoDimension
        case _ => ()

    private def parseRange(ref: String): Option[CellRange] =
      // Handle both single cell "A1" and range "A1:E1000000"
      if ref.contains(":") then
        val parts = ref.split(":", 2)
        for
          start <- ARef.parse(parts(0)).toOption
          end <- ARef.parse(parts(1)).toOption
        yield CellRange(start, end)
      else ARef.parse(ref).toOption.map(r => CellRange(r, r))
