package com.tjclp.xl.ooxml

import com.tjclp.xl.styles.font.FontScript

import com.tjclp.xl.api.{Sheet, Workbook}
import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.richtext.RichText
import com.tjclp.xl.styles.color.Color
import com.tjclp.xl.styles.font.Underline
import scala.xml.*
import XmlUtil.*
import SaxSupport.*
import java.text.Normalizer

/** SharedString entry: either plain text or rich text with formatting */
type SSTEntry = Either[String, RichText]

/**
 * Shared Strings Table (SST) for xl/sharedStrings.xml
 *
 * Deduplicates string values across the workbook. Cells reference strings by index rather than
 * embedding them inline.
 *
 * Supports both plain text and rich text (formatted runs). Plain entries deduplicate by EXACT
 * string — never by Unicode normalization: NFC "Café" and NFD "Café" are canonically equivalent but
 * different strings, and collapsing them changes cell bytes on round-trip (GH-289). Excel also
 * deduplicates exact strings. RichText entries deduplicate by their FULL run structure (text +
 * formatting), in a separate index (GH-303) — a RichText whose plain text equals a plain entry is a
 * distinct SST entry, never a collision.
 *
 * @param strings
 *   Ordered list of unique entries (plain text or rich text)
 * @param indexMap
 *   Exact plain text → index lookup for PLAIN entries (used for deduplication)
 * @param totalCount
 *   Total number of string cell instances in workbook (including duplicates)
 * @param richIndexMap
 *   Full run structure → index lookup for RichText entries (GH-303)
 */
final case class SharedStrings(
  strings: Vector[SSTEntry],
  indexMap: Map[String, Int],
  totalCount: Int, // Total instances (>= strings.size)
  richIndexMap: Map[RichText, Int] = Map.empty
) extends XmlWritable,
      SaxSerializable:

  /** Get index for plain text string by exact match (returns None if not found) */
  def indexOf(s: String): Option[Int] =
    indexMap.get(s)

  /** Get index for RichText by exact run structure (returns None if not found, GH-303) */
  def indexOf(richText: RichText): Option[Int] =
    richIndexMap.get(richText)

  /** Get entry at index (returns None if out of bounds) */
  def apply(index: Int): Option[SSTEntry] =
    if index >= 0 && index < strings.size then Some(strings(index))
    else None

  /**
   * Convert SST entry to CellValue.
   *
   * Used by worksheet reader to convert SST index references to cell values.
   */
  def toCellValue(entry: SSTEntry): CellValue = entry match
    case Left(text) => CellValue.Text(text)
    case Right(richText) => CellValue.RichText(richText)

  /** Count of unique entries */
  def uniqueCount: Int = strings.size

  /**
   * Serialize SharedStrings to XML (ECMA-376 Part 1, §18.4.9)
   *
   * REQUIRES: strings is a valid Vector of SST entries (plain text or RichText) ENSURES:
   *   - Emits <sst> root element with xmlns namespace
   *   - count attribute = totalCount (total string cell instances)
   *   - uniqueCount attribute = strings.size (unique entries)
   *   - Plain text: <si><t>text</t></si>
   *   - RichText: <si><r><rPr>...</rPr><t>text</t></r>...</si>
   *   - Adds xml:space="preserve" for text with leading/trailing/double spaces
   * DETERMINISTIC: Yes (Vector iteration order is stable) ERROR CASES: None (total function)
   *
   * @return
   *   XML element representing xl/sharedStrings.xml
   */
  def toXml: Elem =
    val siElems = strings.map {
      case Left(s) =>
        // Plain text: <si><t>text</t></si> (_xHHHH_-escaped per GH-288)
        val escaped = escapeXstring(s)
        val needsPreserve = needsXmlSpacePreserve(escaped)
        val tElem =
          if needsPreserve then
            Elem(
              null,
              "t",
              PrefixedAttribute("xml", "space", "preserve", Null),
              TopScope,
              false,
              Text(escaped)
            )
          else elem("t")(Text(escaped))

        elem("si")(tElem)

      case Right(richText) =>
        // RichText: <si><r><rPr>...</rPr><t>text</t></r>...</si>
        val runElems = richText.runs.map { run =>
          // Use preserved raw <rPr> if available (byte-perfect), otherwise build from Font
          val rPrElems = run.rawRPrXml.flatMap { xmlString =>
            // Parse preserved XML string back to Elem with XXE protection
            XmlSecurity.parseSafe(xmlString, "SST richtext rPr").toOption.map { elem =>
              // Strip redundant xmlns recursively from entire tree (namespace already on parent <sst>)
              XmlUtil.richRunNamespaces(elem)
            }
          }.toList match
            case preserved if preserved.nonEmpty => preserved
            case _ =>
              // Build from Font model if no raw XML or parse failed
              run.font.map { f =>
                import com.tjclp.xl.styles.font.Font
                val fontProps = Seq.newBuilder[Elem]

                if f.bold then fontProps += elem("b")()
                if f.italic then fontProps += elem("i")()
                if f.strike then fontProps += elem("strike")()
                if f.script != FontScript.Baseline then
                  fontProps += elem("vertAlign", "val" -> f.script.token)()
                f.underline match
                  case Underline.None => ()
                  case Underline.Single => fontProps += elem("u")()
                  case other => fontProps += elem("u", "val" -> Underline.token(other))()

                f.color.foreach {
                  case Color.Rgb(argb) =>
                    fontProps += elem("color", "rgb" -> f"$argb%08X")()
                  case Color.Theme(slot, tint) =>
                    fontProps += elem(
                      "color",
                      "theme" -> com.tjclp.xl.ooxml.style.ColorHelpers
                        .themeSlotToIndex(slot)
                        .toString,
                      "tint" -> tint.toString
                    )()
                }

                fontProps += elem("sz", "val" -> f.sizePt.toString)()
                // CT_RPrElt spells the font element <rFont>, not the CT_Font <name> (GH-383)
                fontProps += elem("rFont", "val" -> f.name)()

                elem("rPr")(fontProps.result()*)
              }.toList

          // Build <t> with optional xml:space="preserve" (_xHHHH_-escaped per GH-288)
          val runText = escapeXstring(run.text)
          val needsPreserve = needsXmlSpacePreserve(runText)
          val textElem =
            if needsPreserve then
              Elem(
                null,
                "t",
                PrefixedAttribute("xml", "space", "preserve", Null),
                TopScope,
                true,
                Text(runText)
              )
            else elem("t")(Text(runText))

          elem("r")(rPrElems ++ Seq(textElem)*)
        }

        elem("si")((runElems ++ PhoneticXml.elements(richText))*)
    }

    elem(
      "sst",
      "xmlns" -> nsSpreadsheetML,
      "count" -> totalCount.toString, // Total instances
      "uniqueCount" -> strings.size.toString // Unique entries
    )(siElems*)

  def writeSax(writer: SaxWriter): Unit =
    writer.startDocument()
    writer.startElement("sst")
    SaxWriter.withAttributes(
      writer,
      "xmlns" -> nsSpreadsheetML,
      "count" -> totalCount.toString,
      "uniqueCount" -> strings.size.toString
    ) {
      strings.foreach {
        case Left(text) =>
          val escaped = escapeXstring(text)
          writer.startElement("si")
          writer.startElement("t")
          if needsXmlSpacePreserve(escaped) then writer.writeAttribute("xml:space", "preserve")
          writer.writeCharacters(escaped)
          writer.endElement() // t
          writer.endElement() // si

        case Right(richText) =>
          writer.startElement("si")
          richText.runs.foreach { run =>
            writer.startElement("r")

            val preservedRpr = run.rawRPrXml.flatMap { xmlString =>
              XmlSecurity
                .parseSafe(xmlString, "SST richtext rPr")
                .toOption
                .map(XmlUtil.richRunNamespaces)
            }

            preservedRpr match
              case Some(elem) => writer.writeElem(elem)
              case None => run.font.foreach(writeFontSax(writer, _))

            val runText = escapeXstring(run.text)
            writer.startElement("t")
            if needsXmlSpacePreserve(runText) then writer.writeAttribute("xml:space", "preserve")
            writer.writeCharacters(runText)
            writer.endElement() // t

            writer.endElement() // r
          }
          PhoneticXml.elements(richText).foreach(writer.writeElem)
          writer.endElement() // si
      }
    }
    writer.endElement() // sst
    writer.endDocument()
    writer.flush()

  private def writeFontSax(writer: SaxWriter, font: com.tjclp.xl.styles.font.Font): Unit =
    writer.startElement("rPr")
    if font.bold then
      writer.startElement("b")
      writer.endElement()
    if font.italic then
      writer.startElement("i")
      writer.endElement()
    if font.strike then
      writer.startElement("strike")
      writer.endElement()
    if font.script != FontScript.Baseline then
      writer.startElement("vertAlign")
      writer.writeAttribute("val", font.script.token)
      writer.endElement()
    if font.underline != Underline.None then
      writer.startElement("u")
      if font.underline != Underline.Single then
        writer.writeAttribute("val", Underline.token(font.underline))
      writer.endElement()

    font.color.foreach {
      case Color.Rgb(argb) =>
        writer.startElement("color")
        writer.writeAttribute("rgb", f"$argb%08X")
        writer.endElement()
      case Color.Theme(slot, tint) =>
        writer.startElement("color")
        writer.writeAttribute(
          "theme",
          com.tjclp.xl.ooxml.style.ColorHelpers.themeSlotToIndex(slot).toString
        )
        writer.writeAttribute("tint", tint.toString)
        writer.endElement()
    }

    writer.startElement("sz")
    writer.writeAttribute("val", font.sizePt.toString)
    writer.endElement()

    // CT_RPrElt spells the font element <rFont>, not the CT_Font <name> (GH-383)
    writer.startElement("rFont")
    writer.writeAttribute("val", font.name)
    writer.endElement()

    writer.endElement() // rPr

object SharedStrings extends XmlReadable[SharedStrings]:
  val empty: SharedStrings = SharedStrings(Vector.empty, Map.empty, 0)

  /**
   * Build the plain and rich index maps for a deduplicated entry vector (GH-303): plain entries key
   * by exact string, RichText entries by full run structure — separate maps, so equal plain text
   * never collides across the two kinds. Shared by every SharedStrings constructor site
   * (fromStrings/fromEntries/fromXml and the writer's surgical combine).
   */
  def buildIndexMaps(entries: Vector[SSTEntry]): (Map[String, Int], Map[RichText, Int]) =
    val plainBuilder = Map.newBuilder[String, Int]
    val richBuilder = Map.newBuilder[RichText, Int]
    entries.iterator.zipWithIndex.foreach {
      case (Left(text), idx) => plainBuilder += (text -> idx)
      case (Right(richText), idx) => richBuilder += (richText -> idx)
    }
    (plainBuilder.result(), richBuilder.result())

  /** Construct from already-deduplicated entries, deriving both index maps (GH-303). */
  def fromDedupedEntries(entries: Vector[SSTEntry], totalCount: Int): SharedStrings =
    val (indexMap, richIndexMap) = buildIndexMaps(entries)
    SharedStrings(entries, indexMap, totalCount, richIndexMap)

  /**
   * Create SharedStrings from a collection of strings with deduplication
   * @param strings
   *   Collection of strings (may contain duplicates)
   * @param totalCount
   *   Total number of string instances (defaults to strings.size for backward compatibility)
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  def fromStrings(strings: Iterable[String], totalCount: Option[Int] = None): SharedStrings =
    // Stream through strings with LinkedHashSet for O(1) deduplication (50-70% memory reduction)
    // Deduplicate by EXACT string (GH-289): Unicode-equivalent spellings stay distinct entries
    import scala.collection.mutable
    val seenKeys = mutable.LinkedHashSet.empty[String]
    val uniqueStrings = mutable.ArrayBuffer.empty[String]
    var count = 0
    strings.foreach { s =>
      count += 1
      if seenKeys.add(s) then uniqueStrings += s
    }
    val entries = uniqueStrings.toVector.map(s => Left(s): SSTEntry)
    fromDedupedEntries(entries, totalCount.getOrElse(count))

  /**
   * Normalize string to NFC form. NOT used for SST deduplication (which is exact, GH-289) — kept
   * for callers that need canonical-equivalence comparison.
   */
  def normalize(s: String): String =
    Normalizer.normalize(s, Normalizer.Form.NFC)

  // row-major: the order a generated table numbers its first references in (#891)
  private val rowMajor: java.util.Comparator[Cell] = (x, y) =>
    val byRow = Integer.compare(x.ref.row.index0, y.ref.row.index0)
    if byRow != 0 then byRow else Integer.compare(x.ref.col.index0, y.ref.col.index0)

  /**
   * Build SharedStrings table from workbook text and rich text cells
   *
   * Extracts all CellValue.Text and CellValue.RichText instances, deduplicates by plain text
   * content, and tracks total count.
   *
   * REQUIRES: wb contains valid CellValue.Text or CellValue.RichText cells ENSURES:
   *   - strings contains unique entries (plain text or RichText)
   *   - indexMap maps plain text to SST index (deduplication by content)
   *   - totalCount = number of text/richtext cell instances in workbook
   *   - totalCount >= strings.size (equality only when no duplicates)
   *   - Entries are numbered in first-reference order: sheets in Vector order, cells row-major
   * DETERMINISTIC: Yes (canonical traversal, deterministic deduplication) ERROR CASES: None (total
   * function, handles empty workbook → empty SST)
   *
   * @param wb
   *   Workbook to extract strings from
   * @return
   *   SharedStrings with deduplicated entries and total count
   */
  def fromWorkbook(wb: Workbook, escapeFormulas: Boolean = false): SharedStrings =
    fromSheets(wb.sheets, escapeFormulas)

  /**
   * [[fromWorkbook]] over the given sheets only: a surgical write builds a fresh table from the
   * sheets it regenerates, since a sheet copied verbatim keeps its own inline strings (GH-768).
   */
  def fromSheets(sheets: Iterable[Sheet], escapeFormulas: Boolean): SharedStrings =
    // #891: each sheet's cells row-major, never in hash order. The table's indices are written
    // into every text cell, so the order of the walk is part of the written bytes. The entries
    // are streamed into the table: nothing is held per occurrence, only per distinct string.
    dedupe(
      sheets.iterator.flatMap(sheet => entriesOf(rowMajorCells(sheet), escapeFormulas)),
      None
    )

  /**
   * Whether `sheet.cells` iterates in the table's row-major order ([[rowMajor]]: rows, then
   * columns, both as signed `Int`s). The store goes by rows as unsigned numbers, then signed
   * columns, so the two agree exactly when no stored row is negative, which the store's extent (its
   * signed minimum row, read from the trie's summaries) answers without a scan. Rows past Excel's
   * grid and columns off it either way keep the same order in both.
   */
  private[ooxml] def storeIsRowMajor(sheet: Sheet): Boolean =
    sheet.cells.extent.forall(_.rowStart.index0 >= 0)

  /**
   * A sheet's cells in the table's order: the store's own iteration when [[storeIsRowMajor]] (no
   * copy, no sort), else its text cells sorted ([[sortedTextCells]]). A negative row is off the
   * grid and only `ARef.shift` mints one, but the writer does emit such a sheet, so its table keeps
   * the numbering it has always had.
   */
  private[ooxml] def rowMajorCells(sheet: Sheet): Iterator[Cell] =
    if storeIsRowMajor(sheet) then sheet.cells.iterator else sortedTextCells(sheet).iterator

  /** The text and rich-text cells of a sheet, copied and sorted row-major (signed). */
  private[ooxml] def sortedTextCells(sheet: Sheet): Array[Cell] =
    val cells = sheet.cells.iterator.filter { cell =>
      cell.value match
        case _: CellValue.Text | _: CellValue.RichText => true
        case _ => false
    }.toArray
    java.util.Arrays.sort(cells, SharedStrings.rowMajor)
    cells

  /**
   * The table entry of each text and rich-text cell, in the order given, one cell at a time: a cell
   * is read from `cells` only when the entry before it has been taken.
   */
  private[ooxml] def entriesOf(cells: Iterator[Cell], escapeFormulas: Boolean): Iterator[SSTEntry] =
    cells.collect(cell =>
      cell.value match
        case CellValue.Text(s) => Left(if escapeFormulas then CellValue.escape(s) else s)
        case CellValue.RichText(rt) => Right(rt)
    )

  /**
   * Create SharedStrings from SST entries with deduplication.
   *
   * Plain entries deduplicate by EXACT string (GH-289); RichText entries by full run structure
   * (GH-303) — a structural `SSTEntry` seen-set keeps the two kinds from ever colliding.
   */
  def fromEntries(entries: Iterable[SSTEntry], totalCount: Option[Int] = None): SharedStrings =
    dedupe(entries.iterator, totalCount)

  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private def dedupe(entries: Iterator[SSTEntry], totalCount: Option[Int]): SharedStrings =
    import scala.collection.mutable
    val seen = mutable.LinkedHashSet.empty[SSTEntry]
    val entryVec = Vector.newBuilder[SSTEntry]
    var count = 0

    entries.foreach { entry =>
      count += 1
      if seen.add(entry) then entryVec += entry
    }

    fromDedupedEntries(entryVec.result(), totalCount.getOrElse(count))

  /**
   * Determine if using SST saves space vs inline strings
   *
   * Heuristic: Use SST if total string bytes saved > SST overhead. SST overhead ≈ 200 bytes + 50
   * bytes per unique string. Inline overhead ≈ 30 bytes per cell + string length.
   */
  def shouldUseSST(wb: Workbook): Boolean =
    val textCells = wb.sheets.flatMap { sheet =>
      sheet.cells.iterator.flatMap { cell =>
        cell.value match
          case com.tjclp.xl.cells.CellValue.Text(s) => Some(s)
          case _ => None
      }
    }

    if textCells.isEmpty then false
    else
      val uniqueStrings = textCells.toSet
      val totalCells = textCells.size
      val uniqueCount = uniqueStrings.size

      // Simple heuristic: use SST if we have duplicates and >10 total cells
      totalCells > uniqueCount && totalCells > 10

  def fromXml(elem: Elem): Either[String, SharedStrings] =
    val siElems = getChildren(elem, "si")

    val entries = siElems.map { si =>
      val rElems = getChildren(si, "r")

      val base: Either[String, CellValue] =
        if rElems.nonEmpty then parseTextRuns(rElems).map(CellValue.RichText.apply)
        else
          (si \ "t").headOption
            .collect { case e: Elem =>
              CellValue.Text(decodeXstring(getTextPreservingWhitespace(e)))
            }
            .toRight("SharedString <si> missing <t> element and has no <r> runs")
      base.flatMap(PhoneticXml.attach(si, _)).flatMap {
        case CellValue.Text(text) => Right(Left(text): SSTEntry)
        case CellValue.RichText(t) => Right(Right(t): SSTEntry)
        case _ => Left("invalid shared string value")
      }
    }

    val errors = entries.collect { case Left(err) => err }

    if errors.nonEmpty then Left(s"SharedStrings parse errors: ${errors.mkString(", ")}")
    else
      val entryVec = entries.collect { case Right(entry) => entry }.toVector

      // Try to read totalCount from count attribute, fall back to uniqueCount
      val totalCount = elem
        .attribute("count")
        .flatMap(_.text.toIntOption)
        .getOrElse(entryVec.size) // Default to unique count if missing

      // Index maps: exact plain text (GH-289) and full rich structure (GH-303)
      Right(fromDedupedEntries(entryVec, totalCount))
