package com.tjclp.xl.ooxml.style

import com.tjclp.xl.api.Workbook
import com.tjclp.xl.context.{SourceContent, SourceContext}
import com.tjclp.xl.ooxml.XmlSecurity
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.border.Border
import com.tjclp.xl.styles.fill.Fill
import com.tjclp.xl.styles.font.Font
import com.tjclp.xl.styles.numfmt.NumFmt
import com.tjclp.xl.styles.units.StyleId

/**
 * Style components and indexing for xl/styles.xml
 *
 * Styles are deduplicated by canonical keys to avoid Excel's 64k style limit. The StyleIndex builds
 * collections of unique fonts, fills, borders, and cellXfs.
 */

/**
 * Index mapping for style components
 *
 * @param xfIds
 *   per cellXf, the `xfId` of the named-style master it derives from (GH-610), parallel to
 *   `cellStyles`. Source-backed writes carry the source values for the preserved cellXfs; every
 *   xl-authored cellXf — and every entry on a fresh write — is 0 (Normal). Shorter than
 *   `cellStyles` means the tail is 0.
 */
final case class StyleIndex(
  fonts: Vector[Font],
  fills: Vector[Fill],
  borders: Vector[Border],
  numFmts: Vector[(Int, NumFmt)], // Custom formats with IDs
  cellStyles: Vector[CellStyle],
  styleToIndex: Map[String, StyleId], // Canonical key -> cellXf index
  xfIds: Vector[Int] = Vector.empty
):
  /** Get style index for a CellStyle (returns 0 if not found - default style) */
  def indexOf(style: CellStyle): StyleId =
    styleToIndex.getOrElse(style.canonicalKey, StyleId(0))

  /** The named-style master (`xfId`) cellXf `index` derives from; 0 (Normal) when unrecorded. */
  def xfIdAt(index: Int): Int = xfIds.lift(index).getOrElse(0)

object StyleIndex:

  /**
   * GH-995: a custom format whose code is the built-in code of the style's own id (`d-mmm-yy` read
   * from id 15) keeps that id and needs no `<numFmt>` declaration, as Excel writes it.
   *
   * Not for the locale-dependent ids (the currency and accounting ids 5-8 and 41-44, the short date
   * 14 and 22): Excel shows an undeclared one in the reader's locale (£ or € for `"$"`), so a code
   * that names its symbol or field order stays declared at 164+, as it was before GH-995.
   */
  private def keepsBuiltInId(style: CellStyle, code: String): Boolean =
    style.numFmtId.exists(id => !localeDependentIds.contains(id) && NumFmt.isBuiltInCode(id, code))

  private val localeDependentIds: Set[Int] = Set(5, 6, 7, 8, 14, 22, 41, 42, 43, 44)

  /** Empty StyleIndex with only default style (useful for testing) */
  val empty: StyleIndex = StyleIndex(
    fonts = Vector.empty,
    fills = Vector.empty,
    borders = Vector.empty,
    numFmts = Vector.empty,
    cellStyles = Vector(CellStyle.default),
    styleToIndex = Map(CellStyle.default.canonicalKey -> StyleId(0))
  )

  /**
   * Build unified style index from workbook with automatic optimization.
   *
   * Strategy (automatic based on workbook.sourceContext):
   *   - **With source**: Preserve original styles for byte-perfect surgical modification
   *   - **Without source**: Full deduplication for optimal compression
   *
   * Users don't choose the strategy - the method transparently optimizes based on available
   * context. This enables read-modify-write workflows to preserve structure automatically while
   * allowing programmatic creation to produce optimal output.
   *
   * @param wb
   *   The workbook to index
   * @param sheetsRequiringRemapping
   *   Source-backed sheets that will be regenerated from the domain model and therefore need
   *   sheet-local style IDs remapped to workbook-level style IDs.
   * @return
   *   (StyleIndex for writing, Map[sheetIndex -> Map[localStyleId -> globalStyleId]])
   */
  def fromWorkbook(
    wb: Workbook,
    sheetsRequiringRemapping: Set[Int] = Set.empty
  ): (StyleIndex, Map[Int, Map[Int, Int]]) =
    wb.sourceContext match
      case Some(ctx) =>
        // Has source: surgical mode (preserve original structure)
        fromWorkbookWithSource(wb, ctx, sheetsRequiringRemapping)
      case None =>
        // No source: full deduplication (optimal compression)
        fromWorkbookWithoutSource(wb)

  /**
   * Build unified style index from a workbook with full deduplication (no source).
   *
   * Extracts styles from each sheet's StyleRegistry, builds a unified index with deduplication, and
   * creates remapping tables to convert sheet-local styleIds to workbook-level indices.
   *
   * @param wb
   *   The workbook to index
   * @return
   *   (StyleIndex, Map[sheetIndex -> Map[localStyleId -> globalStyleId]])
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private def fromWorkbookWithoutSource(wb: Workbook): (StyleIndex, Map[Int, Map[Int, Int]]) =
    import scala.collection.mutable

    // Build unified style index by merging all sheet registries
    // Optimization: Use VectorBuilder instead of Vector :+ for O(1) amortized append (was O(n) per append = O(n^2) total)
    val stylesBuilder = Vector.newBuilder[CellStyle]
    stylesBuilder += CellStyle.default
    var unifiedIndex = Map(CellStyle.default.canonicalKey -> StyleId(0))
    var nextIdx = 1

    // Build per-sheet remapping tables
    val remappings = wb.sheets.zipWithIndex.map { case (sheet, sheetIdx) =>
      val registry = sheet.styleRegistry
      val remapping = mutable.Map[Int, Int]()

      // Map each local styleId to global index
      registry.styles.zipWithIndex.foreach { case (style, localIdx) =>
        val key = style.canonicalKey

        unifiedIndex.get(key) match
          case Some(globalIdx) =>
            // Style already in unified index (deduplication)
            remapping(localIdx) = globalIdx.value
          case None =>
            // New style - add to unified index
            stylesBuilder += style
            unifiedIndex = unifiedIndex + (key -> StyleId(nextIdx))
            remapping(localIdx) = nextIdx
            nextIdx += 1
      }

      sheetIdx -> remapping.toMap
    }.toMap

    val unifiedStyles = stylesBuilder.result()
    val workbookDefaultFont = wb.metadata.defaultFont.getOrElse(Font.default)
    (fromStyles(unifiedStyles, unifiedIndex, workbookDefaultFont), remappings)

  /**
   * The component tables of a fresh (source-less) styles.xml for an already-deduplicated cellXf
   * list — `unified(i)` is cellXf `i`, `unified(0)` the default, `styleToIndex` its canonical-key
   * index. Shared by the in-memory writer ([[fromWorkbookWithoutSource]]) and the streaming
   * writer's style table (`StreamingXmlWriter.buildStyleTable`, GH-675), so the two cannot drift:
   *   - font slot 0 is `defaultFont` and a style's `Font.default` sentinel resolves to it (GH-425);
   *   - fonts, fills and borders dedup in first-occurrence order;
   *   - custom number formats are declared at 164+ in first-occurrence order;
   *   - every cellXf's numFmt reference is re-pointed through that rebuilt registry (GH-471).
   */
  private[xl] def fromStyles(
    unified: Vector[CellStyle],
    styleToIndex: Map[String, StyleId],
    defaultFont: Font
  ): StyleIndex =
    import scala.collection.mutable
    // GH-425: font slot 0 is the Normal font — the xfId-0 cellStyleXf hardcodes fontId=0 in
    // both serializer backends. Seed it, and resolve the Font.default sentinel on styles to
    // it ("unspecified — inherit the workbook default"): the sentinel then never enters the
    // table, so the emitters' fontMap.getOrElse(font, 0) resolves it to slot 0. With no
    // authored defaultFont this is byte-identical to the previous layout (CellStyle.default
    // is style 0, so Font.default already led the table).
    val (fontSet, fillSet, borderSet) = {
      val fonts = mutable.LinkedHashSet.empty[Font]
      val fills = mutable.LinkedHashSet.empty[Fill]
      val borders = mutable.LinkedHashSet.empty[Border]
      fonts += defaultFont
      unified.foreach { style =>
        fonts += (if style.font == Font.default then defaultFont else style.font)
        fills += style.fill
        borders += style.border
      }
      (fonts, fills, borders)
    }

    // Collect custom number formats (built-ins don't need entries)
    val customNumFmts = {
      val seen = mutable.LinkedHashSet.empty[String]
      unified.foreach { style =>
        style.numFmt match
          // GH-995: a code-only built-in (d-mmm-yy under id 15) keeps its id, undeclared
          case NumFmt.Custom(code) if !keepsBuiltInId(style, code) => seen += code
          case _ => ()
      }
      seen.toVector.zipWithIndex.map { case (code, idx) =>
        (164 + idx, NumFmt.Custom(code))
      }
    }

    // GH-471: a fresh write rebuilds the numFmt registry at 164+, but styles read from a source
    // carry the SOURCE ids in CellStyle.numFmtId — and the serializers prefer the raw id over a
    // code lookup. Re-map every cellXf numFmt reference through the rebuilt registry (keyed by
    // format CODE): custom codes point at the rebuilt declaration; a raw id survives only when
    // it is a genuine built-in (< NumFmt.FirstCustomId, undeclared by definition). Without this,
    // non-contiguous source ids (194, 300, 407) ship undeclared and cells silently change
    // display format. canonicalKey excludes numFmtId, so styleToIndex stays valid as-is.
    val customIdByCode: Map[String, Int] = customNumFmts.collect { case (id, NumFmt.Custom(code)) =>
      code -> id
    }.toMap
    val remappedStyles = unified.map { style =>
      style.numFmt match
        case NumFmt.Custom(code) if keepsBuiltInId(style, code) => style
        case NumFmt.Custom(code) =>
          val rebuiltId = customIdByCode.get(code)
          if style.numFmtId == rebuiltId then style else style.copy(numFmtId = rebuiltId)
        case fmt =>
          // A raw id in the custom range with a built-in semantic type (only constructible via
          // withNumFmtId) would dangle in the rebuilt table — fall back to the built-in id.
          if style.numFmtId.exists(_ >= NumFmt.FirstCustomId) then
            style.copy(numFmtId = NumFmt.builtInId(fmt))
          else style
    }

    StyleIndex(
      fontSet.toVector,
      fillSet.toVector,
      borderSet.toVector,
      customNumFmts,
      remappedStyles,
      styleToIndex
    )

  /**
   * Build style index for workbook with source, preserving original styles.
   *
   * This variant is used during surgical modification to avoid corruption:
   *   - Preserves ALL original styles from source (including duplicates)
   *   - Deduplicates only truly new styles from modified sheets
   *   - Generates remappings for regenerated sheets (not just modified ones)
   *
   * Sheets need remappings when they are regenerated from the domain model, not copied verbatim
   * from source. Metadata-only changes (add-sheet, reorder) and escape-driven secure writes can
   * force otherwise-unmodified sheets through regeneration. Without remappings, those sheets would
   * fall back to styleId 0, stripping all styles (TJC-751).
   *
   * @param wb
   *   The workbook with modified sheets
   * @param ctx
   *   Source context providing modification tracker and the source archive (file or in-memory)
   * @param sheetsRequiringRemapping
   *   Additional sheet indices that the writer will regenerate even if the modification tracker is
   *   clean, such as secure formula-escaping rewrites.
   * @return
   *   (StyleIndex with all original + new styles, Map[sheetIdx -> remapping])
   */
  @SuppressWarnings(
    Array(
      "org.wartremover.warts.Var",
      "org.wartremover.warts.While",
      "org.wartremover.warts.IterableOps" // .head is safe - groupBy guarantees non-empty lists
    )
  )
  private def fromWorkbookWithSource(
    wb: Workbook,
    ctx: SourceContext,
    sheetsRequiringRemapping: Set[Int]
  ): (StyleIndex, Map[Int, Map[Int, Int]]) =
    val tracker = ctx.modificationTracker
    val needsRemappingForAll = tracker.modifiedMetadata || tracker.reorderedSheets
    import scala.collection.mutable
    import java.util.zip.ZipInputStream
    import java.io.{ByteArrayInputStream, FileInputStream}

    // Step 1: Parse original styles.xml to get ALL components (byte-perfect preservation).
    // GH-412: the source archive may live on disk or in memory (byte-array reads).
    val originalWorkbookStyles: WorkbookStyles = {
      val rawStream = ctx.content match
        case SourceContent.OnDisk(path) => new FileInputStream(path.toFile)
        case SourceContent.InMemory(bytes) =>
          new ByteArrayInputStream(SourceContent.rawArray(bytes))
      val sourceZip = new ZipInputStream(rawStream)
      try
        var entry = sourceZip.getNextEntry
        var result: WorkbookStyles = WorkbookStyles.default

        while entry != null && result == WorkbookStyles.default do
          if entry.getName == "xl/styles.xml" then
            val content = new String(sourceZip.readAllBytes(), "UTF-8")
            // Parse styles.xml using WorkbookStyles parser (with XXE protection)
            XmlSecurity.parseSafe(content, "xl/styles.xml").toOption.foreach { parsed =>
              WorkbookStyles.fromXml(parsed).foreach { wbStyles =>
                result = wbStyles
              }
            }

          sourceZip.closeEntry()
          entry = sourceZip.getNextEntry

        result
      finally sourceZip.close()
    }

    val originalStyles = originalWorkbookStyles.cellStyles

    // Step 2: Build index preserving ALL original styles (including duplicates)
    // Use groupBy to map each canonicalKey to ALL indices that have that key
    // This prevents the critical bug where duplicate styles in source get lost
    var unifiedStyles = originalStyles
    val unifiedIndex: Map[String, List[Int]] = originalStyles.zipWithIndex
      .groupBy { case (style, _) => style.canonicalKey }
      .view
      .mapValues(_.map(_._2).toList)
      .toMap
    var nextIdx = originalStyles.size
    var additionalStyles = mutable.Map[String, Int]() // Track styles added after original

    // GH-610 (review): when several source xfs share a canonical key, a NEW use of that
    // formatting shares the DIRECT one (xfId 0) if there is one — sharing a named-style twin
    // would make Excel show the cell as, say, "Comma 2" and "Modify Comma 2" would restyle it.
    // Otherwise the first twin, as before.
    def preferredSlot(indices: List[Int]): Int =
      indices.find(i => originalWorkbookStyles.xfIdAt(i) == 0).getOrElse(indices.head)

    // Step 3: Build mutable component collections starting from original
    // These will grow if new styles introduce new fonts/fills/borders/numFmts
    val fontsBuilder = mutable.ArrayBuffer.from(originalWorkbookStyles.fonts)
    val fillsBuilder = mutable.ArrayBuffer.from(originalWorkbookStyles.fills)
    val bordersBuilder = mutable.ArrayBuffer.from(originalWorkbookStyles.borders)
    val numFmtsBuilder = mutable.ArrayBuffer.from(originalWorkbookStyles.customNumFmts)

    // Build lookup sets for O(1) deduplication of new components
    val fontSet = mutable.LinkedHashSet.from(originalWorkbookStyles.fonts)
    val fillSet = mutable.LinkedHashSet.from(originalWorkbookStyles.fills)
    val borderSet = mutable.LinkedHashSet.from(originalWorkbookStyles.borders)

    // GH-425: an authored defaultFont overrides the Normal slot (font 0). A reader-populated
    // defaultFont equals the parsed font 0 (it is only populated when Normal maps there), so
    // unchanged round-trips are byte-identical no-ops; only a genuine withDefaultFont change
    // rewrites the slot — which IS what changing the Normal font means for every xf that
    // references fontId 0. New styles carrying the Font.default sentinel are NOT resolved
    // here: parsed literal Calibri fonts are indistinguishable from the sentinel in source
    // mode, and original font indices must stay stable.
    wb.metadata.defaultFont.foreach { f =>
      if fontsBuilder.nonEmpty && fontsBuilder(0) != f then
        fontsBuilder(0) = f
        fontSet += f
    }
    val numFmtCodeSet = mutable.Set.from(originalWorkbookStyles.customNumFmts.map(_._2 match {
      case NumFmt.Custom(code) => code
      case _ => ""
    }))
    var nextNumFmtId = if numFmtsBuilder.isEmpty then 164 else numFmtsBuilder.map(_._1).max + 1

    // Step 4: Process sheets for style remapping
    // When metadata or reorder changes force ALL sheets to be regenerated from domain model,
    // every sheet needs a remapping — otherwise unmodified sheets fall back to styleId 0,
    // stripping all styles (TJC-751). Secure writes can also force clean sheets through
    // regeneration, so the writer passes those sheet indices explicitly.
    val remappings = wb.sheets.zipWithIndex.map { case (sheet, sheetIdx) =>
      val needsRemapping =
        needsRemappingForAll ||
          tracker.modifiedSheets.contains(sheetIdx) ||
          sheetsRequiringRemapping.contains(sheetIdx)

      if needsRemapping then
        val registry = sheet.styleRegistry
        val remapping = mutable.Map[Int, Int]()

        // Map each local styleId to global index
        registry.styles.zipWithIndex.foreach { case (style, localIdx) =>
          val key = style.canonicalKey

          // GH-610: the reader registers the source cellXfs POSITIONALLY (XlsxReader
          // buildStyleRegistry), so a local id below the source table size that still holds the
          // source's style IS that cellXf. Keep it — its xfId (named-style master) and its
          // canonical-key twins intact — rather than collapsing onto the first twin, which may
          // derive from a different named style. Excel treats xfId as part of the xf.
          if localIdx < originalStyles.size && originalStyles(localIdx) == style then
            remapping(localIdx) = localIdx
          else
            // First, check if this key exists in original styles
            unifiedIndex.get(key) match
              case Some(indices) =>
                // Style exists in original - share the direct twin, else the FIRST matching index
                // This preserves original layout and avoids adding duplicates
                remapping(localIdx) = preferredSlot(indices)
              case None =>
                // Not in original - check if we've already added it
                additionalStyles.get(key) match
                  case Some(addedIdx) =>
                    // Already added by earlier sheet processing
                    remapping(localIdx) = addedIdx
                  case None =>
                    // Truly new style - add it now
                    unifiedStyles = unifiedStyles :+ style
                    additionalStyles(key) = nextIdx
                    remapping(localIdx) = nextIdx
                    nextIdx += 1

                    // CRITICAL: Also add new font/fill/border/numFmt if not already present
                    // Without this, new styles reference non-existent component indices
                    if !fontSet.contains(style.font) then
                      fontSet += style.font
                      fontsBuilder += style.font

                    if !fillSet.contains(style.fill) then
                      fillSet += style.fill
                      fillsBuilder += style.fill

                    if !borderSet.contains(style.border) then
                      borderSet += style.border
                      bordersBuilder += style.border

                    style.numFmt match
                      case NumFmt.Custom(code)
                          if !numFmtCodeSet.contains(code) && !keepsBuiltInId(style, code) =>
                        numFmtCodeSet += code
                        numFmtsBuilder += ((nextNumFmtId, NumFmt.Custom(code)))
                        nextNumFmtId += 1
                      case _ => ()
        }

        sheetIdx -> remapping.toMap
      else
        // Unmodified sheet copied verbatim from source — remapping unused
        sheetIdx -> Map.empty[Int, Int]
    }.toMap

    // Step 5: Finalize component vectors (original + any new components)
    val uniqueFonts = fontsBuilder.toVector
    val uniqueFills = fillsBuilder.toVector
    val uniqueBorders = bordersBuilder.toVector
    val customNumFmts = numFmtsBuilder.toVector

    // Convert unifiedIndex back to Map[String, StyleId] for StyleIndex
    // Direct twin, else first index from each canonicalKey's list (preserves original layout)
    val styleToIndexMap =
      unifiedIndex.view.mapValues(indices => StyleId(preferredSlot(indices))).toMap

    // GH-610: the preserved cellXfs keep the named-style master they derive from; every style
    // xl appended is direct formatting on Normal (xfId 0).
    val xfIds = originalWorkbookStyles.xfIds
      .padTo(originalStyles.size, 0)
      .padTo(unifiedStyles.size, 0)

    val styleIndex = StyleIndex(
      uniqueFonts,
      uniqueFills,
      uniqueBorders,
      customNumFmts,
      unifiedStyles,
      styleToIndexMap,
      xfIds
    )

    (styleIndex, remappings)
