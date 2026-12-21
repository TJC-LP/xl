package com.tjclp.xl.io.streaming

import java.io.{
  BufferedInputStream,
  BufferedOutputStream,
  ByteArrayInputStream,
  FilterInputStream,
  SequenceInputStream
}
import java.nio.charset.StandardCharsets
import java.nio.file.{Files as JFiles, Path}
import java.util.zip.{ZipEntry, ZipFile, ZipInputStream, ZipOutputStream}

import scala.util.Using

import cats.effect.Sync

import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.ooxml.{ContentTypes, OutputFileMode, Relationships, XmlSecurity, XmlUtil}
import com.tjclp.xl.styles.CellStyle

/**
 * ZIP-level transformer for streaming worksheet modifications.
 *
 * Orchestrates the streaming transform of XLSX files:
 *   1. Copy unchanged entries verbatim (O(1) memory)
 *   2. Transform styles.xml with new styles (if needed)
 *   3. Stream-transform target worksheets with cell patches
 *
 * Supports:
 *   - Style changes (transformStyle)
 *   - Value changes (transformValues)
 *   - Combined style + value changes (transform)
 *
 * Heap use includes styles, package registrations, supplied patches and worksheet metadata.
 * Worksheet reads use bounded buffers even for edits that splice the unmodified tail.
 */
object ZipTransformer:

  /**
   * Result of streaming transform operation.
   *
   * @param cellCount
   *   Number of cells modified
   * @param stylesAdded
   *   Number of new styles added to styles.xml
   */
  final case class TransformResult(
    cellCount: Long,
    stylesAdded: Int
  )

  /**
   * Transform XLSX file, applying style to cells in range in a streaming pass.
   *
   * This is the main entry point for streaming style operations.
   *
   * @param source
   *   Input XLSX file
   * @param output
   *   Output XLSX file
   * @param worksheetPath
   *   Worksheet entry path inside the XLSX (e.g., xl/worksheets/sheet1.xml)
   * @param range
   *   Cell range to style
   * @param style
   *   CellStyle to apply
   * @param replace
   *   If true, replace style; if false, merge with existing
   * @return
   *   TransformResult with operation statistics
   */
  def transformStyle[F[_]: Sync](
    source: Path,
    output: Path,
    worksheetPath: String,
    range: CellRange,
    style: CellStyle,
    replace: Boolean
  ): F[TransformResult] =
    val restyle: CellStyle => CellStyle =
      if replace then _ => style else existing => StylePatcher.mergeStyles(existing, style)
    transformStyleWith(source, output, worksheetPath, range, restyle, replace)

  /** Share the CLI's per-style edit without expanding the range into individual patches. */
  private[xl] def transformStyleWith[F[_]: Sync](
    source: Path,
    output: Path,
    worksheetPath: String,
    range: CellRange,
    restyle: CellStyle => CellStyle,
    replace: Boolean
  ): F[TransformResult] =
    Sync[F].blocking {
      val (xml, plan) = buildStylePlan(source, worksheetPath, range, restyle, replace)
      transformZip(source, output, worksheetPath, Map.empty, None, Some(xml), Some(plan))
      TransformResult(range.cellCount, plan.remap.size + plan.replacement.fold(0)(_ => 1))
    }

  /**
   * Transform XLSX file, applying value changes to cells in a streaming pass.
   *
   * This is the main entry point for streaming put operations.
   *
   * @param source
   *   Input XLSX file
   * @param output
   *   Output XLSX file
   * @param worksheetPath
   *   Worksheet entry path inside the XLSX (e.g., xl/worksheets/sheet1.xml)
   * @param values
   *   Map of cell references to new values
   * @return
   *   TransformResult with operation statistics
   */
  def transformValues[F[_]: Sync](
    source: Path,
    output: Path,
    worksheetPath: String,
    values: Map[ARef, CellValue]
  ): F[TransformResult] =
    Sync[F].blocking {
      val patches = values.map { (ref, value) =>
        ref -> StreamingTransform.CellPatch.SetValue(value, preserveStyle = true)
      }
      transformZip(source, output, worksheetPath, patches, None, None)
      TransformResult(patches.size.toLong, 0)
    }

  /**
   * Transform XLSX file, applying arbitrary cell patches in a streaming pass.
   *
   * This is the most flexible entry point - supports any combination of style and value changes.
   *
   * @param source
   *   Input XLSX file
   * @param output
   *   Output XLSX file
   * @param worksheetPath
   *   Worksheet entry path inside the XLSX (e.g., xl/worksheets/sheet1.xml)
   * @param patches
   *   Map of cell references to patches
   * @param updatedStylesXml
   *   Optional updated styles.xml content (if styles were modified)
   * @return
   *   TransformResult with operation statistics
   */
  def transform[F[_]: Sync](
    source: Path,
    output: Path,
    worksheetPath: String,
    patches: Map[ARef, StreamingTransform.CellPatch],
    updatedStylesXml: Option[String] = None
  ): F[TransformResult] =
    Sync[F].blocking {
      transformZip(source, output, worksheetPath, patches, None, updatedStylesXml)
      TransformResult(patches.size.toLong, 0)
    }

  /**
   * Transform XLSX file, applying cell patches and worksheet metadata in a streaming pass.
   *
   * This is the most comprehensive entry point - supports cell patches plus worksheet-level changes
   * like column widths, merged cells, and row properties.
   *
   * @param source
   *   Input XLSX file
   * @param output
   *   Output XLSX file
   * @param worksheetPath
   *   Worksheet entry path inside the XLSX (e.g., xl/worksheets/sheet1.xml)
   * @param patches
   *   Map of cell references to patches
   * @param worksheetMetadata
   *   Worksheet-level metadata (columns, merges, row properties)
   * @param updatedStylesXml
   *   Optional updated styles.xml content (if styles were modified)
   * @return
   *   TransformResult with operation statistics
   */
  def transformWithMetadata[F[_]: Sync](
    source: Path,
    output: Path,
    worksheetPath: String,
    patches: Map[ARef, StreamingTransform.CellPatch],
    worksheetMetadata: StreamingTransform.WorksheetMetadata,
    updatedStylesXml: Option[String] = None
  ): F[TransformResult] =
    Sync[F].blocking {
      transformZip(
        source,
        output,
        worksheetPath,
        patches,
        Some(worksheetMetadata),
        updatedStylesXml
      )
      TransformResult(patches.size.toLong, 0)
    }

  private val bufferSize = 64 * 1024

  /** The same atomic ZIP rewrite for plain patches, metadata and contiguous style edits. */
  private def transformZip(
    source: Path,
    output: Path,
    worksheetPath: String,
    patches: Map[ARef, StreamingTransform.CellPatch],
    metadata: Option[StreamingTransform.WorksheetMetadata],
    updatedStylesXml: Option[String],
    styles: Option[StreamingTransform.RangeStyles] = None
  ): Unit =
    val target = normalizeWorksheetPath(worksheetPath)
    val parent = Option(output.getParent).getOrElse(Path.of("."))
    val tempPath = JFiles.createTempFile(parent, ".xl-stream-", ".tmp")

    try
      Using.resources(
        new ZipInputStream(new BufferedInputStream(JFiles.newInputStream(source), bufferSize)),
        new ZipOutputStream(new BufferedOutputStream(JFiles.newOutputStream(tempPath), bufferSize))
      ) { (zipIn, zipOut) =>
        zipOut.setLevel(1)
        val entries = Iterator.continually(Option(zipIn.getNextEntry)).takeWhile(_.nonEmpty).flatten
        entries.foreach { entry =>
          (entry.getName, updatedStylesXml) match
            case ("xl/styles.xml", Some(xml)) =>
              writeEntry(zipOut, entry.getName, xml.getBytes(StandardCharsets.UTF_8))
              zipIn.closeEntry()
            case (`target`, _) =>
              transformWorksheetEntry(zipIn, zipOut, entry, patches, metadata, styles)
            case _ => copyEntryDroppingCalcChain(zipIn, zipOut, entry)
        }
      }

      OutputFileMode.prepare(tempPath, output) // GH-868: umask mode, or the replaced file's
      try
        JFiles.move(
          tempPath,
          output,
          java.nio.file.StandardCopyOption.REPLACE_EXISTING,
          java.nio.file.StandardCopyOption.ATOMIC_MOVE
        )
      catch
        case _: java.nio.file.AtomicMoveNotSupportedException =>
          JFiles.move(tempPath, output, java.nio.file.StandardCopyOption.REPLACE_EXISTING)
      ()
    finally JFiles.deleteIfExists(tempPath)

  /**
   * Build just the style remap. Each source cell carries its old style in the worksheet, so there
   * is no need to retain it by address or expand a range into a map of individual patches.
   */
  private def buildStylePlan(
    source: Path,
    worksheetPath: String,
    range: CellRange,
    restyle: CellStyle => CellStyle,
    replace: Boolean
  ): (String, StreamingTransform.RangeStyles) =
    Using.resource(new ZipFile(source.toFile)) { archive =>
      val stylesXml = Option(archive.getEntry("xl/styles.xml")).fold(minimalStylesXml) { entry =>
        Using.resource(archive.getInputStream(entry)) { in =>
          new String(in.readAllBytes(), StandardCharsets.UTF_8)
        }
      }

      if replace then
        val (updated, id) = StylePatcher
          .addStyle(stylesXml, restyle(CellStyle.default))
          .fold(e => throw new Exception(s"Failed to add style: ${e.message}"), identity)
        (updated, StreamingTransform.RangeStyles(range, Map.empty, Some(id)))
      else
        val name = normalizeWorksheetPath(worksheetPath)
        val entry = Option(archive.getEntry(name))
          .getOrElse(throw new Exception(s"Worksheet not found: $name"))
        val ids = StreamingTransform.scanStyleIds(archive.getInputStream(entry), range)
        val (updated, remap) = ids.foldLeft((stylesXml, Map.empty[Int, Int])) {
          case ((xml, mapping), oldId) =>
            val existing = StylePatcher
              .getStyle(xml, oldId)
              .fold(e => throw new Exception(s"Failed to get style: ${e.message}"), identity)
            val merged = restyle(existing.getOrElse(CellStyle.default))
            val (next, id) = StylePatcher
              .addStyle(xml, merged)
              .fold(e => throw new Exception(s"Failed to add merged style: ${e.message}"), identity)
            (next, mapping.updated(oldId, id))
        }
        (updated, StreamingTransform.RangeStyles(range, remap, None))
    }

  /**
   * SAX closes its input, so shield the archive and flush the worksheet buffer before closing the
   * ZIP entry. Only non-metadata edits in the first 10k rows of a >1 MB worksheet may splice. A ZIP
   * data descriptor can leave the size unknown until EOF. Probe a fixed prefix once in that case,
   * then feed the same bytes to the parser before continuing straight from the entry.
   */
  private def transformWorksheetEntry(
    zipIn: ZipInputStream,
    zipOut: ZipOutputStream,
    source: ZipEntry,
    patches: Map[ARef, StreamingTransform.CellPatch],
    metadata: Option[StreamingTransform.WorksheetMetadata],
    styles: Option[StreamingTransform.RangeStyles]
  ): Unit =
    val input = new FilterInputStream(zipIn):
      override def close(): Unit = ()
    val output = new BufferedOutputStream(zipOut, bufferSize)
    val entry = new ZipEntry(source.getName)
    entry.setTime(0L)
    entry.setMethod(ZipEntry.DEFLATED)
    zipOut.putNextEntry(entry)

    val threshold = 1000000
    val early =
      if metadata.isDefined then None
      else
        styles
          .map(_.range.rowEnd.index1)
          .orElse(StreamingTransform.analyzePatches(patches).map(_.maxRow))
          .filter(_ < 10000)
    val (body, abortAfter) =
      if early.isEmpty || source.getSize > threshold then (input, early)
      else if source.getSize >= 0 then (input, None)
      else
        val head = input.readNBytes(threshold + 1)
        val replay = new SequenceInputStream(new ByteArrayInputStream(head), input)
        (replay, early.filter(_ => head.length > threshold))

    StreamingTransform.transformRows(
      body,
      output,
      patches,
      metadata.getOrElse(StreamingTransform.WorksheetMetadata()),
      styles,
      abortAfter,
      splice = true
    )
    output.flush()
    zipOut.closeEntry()
    zipIn.closeEntry()

  private def normalizeWorksheetPath(path: String): String =
    val trimmed = if path.startsWith("/") then path.drop(1) else path
    if trimmed.startsWith("xl/") then trimmed else s"xl/$trimmed"

  /**
   * Write entry to ZIP with proper metadata.
   */
  private def writeEntry(
    zipOut: ZipOutputStream,
    name: String,
    data: Array[Byte]
  ): Unit =
    val entry = new ZipEntry(name)
    entry.setTime(0L) // Deterministic timestamp
    entry.setMethod(ZipEntry.DEFLATED)
    zipOut.putNextEntry(entry)
    zipOut.write(data)
    zipOut.closeEntry()

  /**
   * Copy an entry, except the calculation chain (GH-555). A transformed worksheet may have changed
   * which cells hold formulas, and Excel repairs a workbook whose `xl/calcChain.xml` names a cell
   * without one, so the part is dropped together with its `[Content_Types].xml` Override and its
   * `workbook.xml.rels` Relationship. Those two parts are re-serialized only when they carry the
   * registration; every other entry copies byte-for-byte.
   */
  private def copyEntryDroppingCalcChain(
    zipIn: ZipInputStream,
    zipOut: ZipOutputStream,
    sourceEntry: ZipEntry
  ): Unit =
    val name = sourceEntry.getName
    if name == XmlUtil.calcChainPath then zipIn.closeEntry()
    else if name == "[Content_Types].xml" then
      rewriteIfRegistered(zipIn, zipOut, name) { text =>
        XmlSecurity
          .parseSafe(text, name)
          .toOption
          .flatMap(ContentTypes.fromXml(_).toOption)
          .map(ct => XmlUtil.compact(ct.withoutParts(Set(XmlUtil.calcChainPath)).toXml))
      }
    else if name == "xl/_rels/workbook.xml.rels" then
      rewriteIfRegistered(zipIn, zipOut, name) { text =>
        XmlSecurity
          .parseSafe(text, name)
          .toOption
          .flatMap(Relationships.fromXml(_).toOption)
          .map { rels =>
            val kept = rels.relationships.filterNot { rel =>
              rel.`type` == XmlUtil.relTypeCalcChain ||
              Relationships.resolveWorkbookTarget(rel.target) == XmlUtil.calcChainPath
            }
            XmlUtil.compact(Relationships(kept).toXml)
          }
      }
    else copyEntry(zipIn, zipOut, sourceEntry)

  /**
   * Write the entry re-serialized by `rewrite` when its text mentions the calculation chain and
   * parses; otherwise write the source bytes unchanged.
   */
  private def rewriteIfRegistered(
    zipIn: ZipInputStream,
    zipOut: ZipOutputStream,
    name: String
  )(rewrite: String => Option[String]): Unit =
    val bytes = zipIn.readAllBytes()
    val text = new String(bytes, StandardCharsets.UTF_8)
    val out =
      if text.contains("calcChain") then
        rewrite(text).fold(bytes)(_.getBytes(StandardCharsets.UTF_8))
      else bytes
    writeEntry(zipOut, name, out)

  /**
   * Copy entry from input to output ZIP.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def copyEntry(
    zipIn: ZipInputStream,
    zipOut: ZipOutputStream,
    sourceEntry: ZipEntry
  ): Unit =
    val newEntry = new ZipEntry(sourceEntry.getName)
    newEntry.setTime(0L) // Deterministic timestamp
    newEntry.setMethod(ZipEntry.DEFLATED)
    zipOut.putNextEntry(newEntry)

    val buffer = new Array[Byte](8192)
    var read = zipIn.read(buffer)
    while read != -1 do
      zipOut.write(buffer, 0, read)
      read = zipIn.read(buffer)

    zipOut.closeEntry()

  /**
   * Minimal styles.xml for files that don't have one.
   */
  private val minimalStylesXml: String =
    """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      |<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
      |<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
      |<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
      |<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
      |<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
      |<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
      |</styleSheet>""".stripMargin.replaceAll("\n", "")
