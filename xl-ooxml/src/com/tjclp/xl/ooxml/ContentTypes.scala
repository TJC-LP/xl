package com.tjclp.xl.ooxml

import scala.xml.*
import XmlUtil.*

/**
 * Content Types for [Content_Types].xml
 *
 * Defines MIME types for parts in the OOXML package. This is a required part at the root of every
 * XLSX file.
 */
case class ContentTypes(
  defaults: Map[String, String], // extension → contentType
  overrides: Map[String, String] // partName → contentType
) extends XmlWritable,
      SaxSerializable:

  private lazy val partTypes =
    overrides.iterator.map((name, ct) => OpcPartName.key(name) -> ct).toMap
  private lazy val extensionTypes =
    defaults.iterator.map((ext, ct) => OpcPartName.key(ext) -> ct).toMap

  private[xl] def contentType(path: String): Option[String] =
    val part = OpcPartName.key(path.stripPrefix("/"))
    partTypes.get("/" + part).orElse(extensionTypes.get(part.drop(part.lastIndexOf('.') + 1)))

  def withCommentOverrides(sheetsWithComments: Set[Int]): ContentTypes =
    if sheetsWithComments.isEmpty then this
    else
      val overridesToAdd =
        ContentTypes.commentOverrides(sheetsWithComments) ++ ContentTypes.vmlOverrides(
          sheetsWithComments
        )
      copy(overrides = overrides ++ overridesToAdd)

  /**
   * Register the comment + VML parts a write actually EMITS, by exact part path (GH-315): fresh
   * comment parts allocate numbers above everything the source claims, so index-derived overrides
   * can name the wrong part. Conservative — an Override is added only when the part is not already
   * covered (an existing Override; for VML, also a matching extension Default) — so preserved
   * content types ride through byte-identical when the source already declared the part.
   */
  def withEmittedCommentParts(commentPaths: Set[String], vmlPaths: Set[String]): ContentTypes =
    val commentAdds = commentPaths
      .filterNot(p => overrides.contains(s"/$p"))
      .map(p => s"/$p" -> ctComments)
    val vmlAdds = vmlPaths
      .filterNot { p =>
        overrides.contains(s"/$p") ||
        ContentTypes
          .extensionOf(p)
          .exists(ext => defaults.keysIterator.exists(_.equalsIgnoreCase(ext)))
      }
      .map(p => s"/$p" -> ctVmlDrawing)
    if commentAdds.isEmpty && vmlAdds.isEmpty then this
    else copy(overrides = overrides ++ commentAdds ++ vmlAdds)

  /**
   * Prune comment-class overrides (comments + VML) whose parts are NOT in `shippedParts` (zip paths
   * without the leading slash) — the mirror of [[withEmittedCommentParts]] for the preserved-CT
   * branch (GH-328): a cell edit that removes a sheet's LAST comment keeps the preserved
   * [Content_Types].xml byte-stable, whose comment/VML overrides would otherwise dangle behind the
   * withheld parts. Only the writer-owned comment classes are touched — every other preserved
   * override (pivots, customXml, threadedComments, macro payloads) rides through untouched (the
   * GH-314 invariant). The metadata-modified branch gets the same guarantee from
   * [[ContentTypes.reconcile]] (GH-322).
   */
  def withoutOrphanCommentParts(shippedParts: Set[String]): ContentTypes =
    val shippedNames = shippedParts.map(p => s"/$p")
    copy(overrides = overrides.filter { case (partName, ct) =>
      (ct != ctComments && ct != ctVmlDrawing) || shippedNames.contains(partName)
    })

  /**
   * Remove the overrides naming any of `paths` (zip paths without the leading slash) — the GH-417
   * removal-orphan prune. Unlike [[withoutOrphanCommentParts]] this is PATH-keyed, not class-keyed:
   * a removed sheet's rel closure can include non-writer-owned classes (chart colors/style parts),
   * whose registrations must fall with the pruned parts. Extension Defaults are untouched (they
   * declare mappings, not parts).
   */
  def withoutParts(paths: Set[String]): ContentTypes =
    if paths.isEmpty then this
    else
      val partNames = paths.map(p => OpcPartName.key("/" + p))
      copy(overrides =
        overrides.filterNot((partName, _) => partNames.contains(OpcPartName.key(partName)))
      )

  /** Register table parts `table1.xml`..`table<tableCount>.xml` (a fresh book's numbering). */
  def withTableOverrides(tableCount: Int): ContentTypes =
    withTableOverrides((1 to tableCount).map(_.toLong))

  /**
   * Register the table parts this write emits, by part number — not necessarily contiguous: a table
   * the source holds keeps its source part number (GH-557). Idempotent.
   */
  def withTableOverrides(tableIds: Seq[Long]): ContentTypes =
    if tableIds.isEmpty then this
    else copy(overrides = overrides ++ ContentTypes.tableOverrides(tableIds))

  /**
   * Register the generated default theme part (GH-387) — only when the write actually emits it (a
   * scratch workbook whose styles reference theme colors). Idempotent.
   */
  def withThemeOverride(hasGeneratedTheme: Boolean): ContentTypes =
    if !hasGeneratedTheme then this
    else copy(overrides = overrides + ("/xl/theme/theme1.xml" -> ctTheme))

  /**
   * GH-714: register a generated cell-metadata part (`xl/metadata.xml`). Adds only a missing
   * override: a source registration rides through untouched.
   */
  def withSheetMetadataOverride(path: Option[String]): ContentTypes =
    path match
      case Some(p) if !overrides.contains(s"/$p") =>
        copy(overrides = overrides + (s"/$p" -> ctSheetMetadata))
      case _ => this

  /**
   * Register drawing-part overrides (GH-221). `partPaths` are zip paths without the leading slash
   * ("xl/drawings/drawing1.xml"). Idempotent.
   */
  def withDrawingOverrides(partPaths: Set[String]): ContentTypes =
    if partPaths.isEmpty then this
    else copy(overrides = overrides ++ partPaths.map(p => s"/$p" -> ctDrawing))

  /**
   * Register chart-part overrides (GH-222). `partPaths` are zip paths without the leading slash
   * ("xl/charts/chart1.xml"). Idempotent.
   */
  def withChartOverrides(partPaths: Set[String]): ContentTypes =
    if partPaths.isEmpty then this
    else copy(overrides = overrides ++ partPaths.map(p => s"/$p" -> ctChart))

  /**
   * Register media extension Defaults (GH-221), e.g. "png" -> "image/png", derived from the media
   * filenames actually written or reused by the drawing layer. Idempotent.
   */
  def withImageDefaults(extToCt: Map[String, String]): ContentTypes =
    if extToCt.isEmpty then this
    else copy(defaults = defaults ++ extToCt)

  /**
   * Reconcile docProps overrides with what the writer actually emits (GH-242).
   *
   * Idempotent: adds the override when the part is emitted, removes any stale override when it is
   * not (e.g. a preserved [Content_Types].xml whose source had docProps that the model no longer
   * carries).
   */
  def withDocPropsOverrides(hasCore: Boolean, hasApp: Boolean): ContentTypes =
    def adjust(ov: Map[String, String], present: Boolean, part: String, ct: String) =
      if present then ov + (part -> ct) else ov - part
    copy(overrides =
      adjust(
        adjust(overrides, hasCore, "/docProps/core.xml", ctCoreProperties),
        hasApp,
        "/docProps/app.xml",
        ctExtendedProperties
      )
    )

  def toXml: Elem =
    val defaultElems = defaults.toSeq.sortBy(_._1).map { (ext, ct) =>
      elem("Default", "Extension" -> ext, "ContentType" -> ct)()
    }

    val overrideElems = overrides.toSeq.sortBy(_._1).map { (partName, ct) =>
      elem("Override", "PartName" -> partName, "ContentType" -> ct)()
    }

    elem("Types", "xmlns" -> nsContentTypes)(defaultElems ++ overrideElems*)

  def writeSax(writer: SaxWriter): Unit =
    writer.startDocument()
    writer.startElement("Types")
    SaxWriter.withAttributes(writer, "xmlns" -> nsContentTypes) {
      defaults.toSeq.sortBy(_._1).foreach { case (ext, ct) =>
        writer.startElement("Default")
        writer.writeAttribute("ContentType", ct)
        writer.writeAttribute("Extension", ext)
        writer.endElement()
      }

      overrides.toSeq.sortBy(_._1).foreach { case (partName, ct) =>
        writer.startElement("Override")
        writer.writeAttribute("ContentType", ct)
        writer.writeAttribute("PartName", partName)
        writer.endElement()
      }
    }
    writer.endElement()
    writer.endDocument()
    writer.flush()

object ContentTypes extends XmlReadable[ContentTypes]:
  /** Create minimal content types for a workbook */
  def minimal(
    hasStyles: Boolean = false,
    hasSharedStrings: Boolean = false,
    sheetCount: Int = 1,
    sheetsWithComments: Set[Int] = Set.empty
  ): ContentTypes =
    forSheetIndices((1 to sheetCount).toSeq, hasStyles, hasSharedStrings, sheetsWithComments)

  /** Create content types using explicit sheet indices (supports non-sequential sheets). */
  def forSheetIndices(
    sheetIndices: Seq[Int],
    hasStyles: Boolean = false,
    hasSharedStrings: Boolean = false,
    sheetsWithComments: Set[Int] = Set.empty
  ): ContentTypes =
    forSheetPaths(
      sheetIndices.distinct.sorted.map(idx => s"xl/worksheets/sheet$idx.xml"),
      hasStyles,
      hasSharedStrings,
      sheetsWithComments
    )

  /**
   * Create content types registering worksheet parts at their ACTUAL part paths (GH-327): a
   * source-backed write keeps every sheet's identity-resolved part name, which need not follow the
   * sheet1..sheetN index scheme. `sheetPaths` are zip paths without the leading slash.
   */
  def forSheetPaths(
    sheetPaths: Seq[String],
    hasStyles: Boolean = false,
    hasSharedStrings: Boolean = false,
    sheetsWithComments: Set[Int] = Set.empty
  ): ContentTypes =
    val baseDefaults = Map(
      "rels" -> ctRelationships,
      "xml" -> "application/xml",
      "vml" -> ctVmlDrawing
    )

    val sheetOverrides = sheetPaths.distinct.map { path =>
      s"/$path" -> ctWorksheet
    }

    // Add comment overrides for sheets with comments
    val commentOverrides = ContentTypes.commentOverrides(sheetsWithComments)
    val vmlOverrides = ContentTypes.vmlOverrides(sheetsWithComments)

    val baseOverrides = Map(
      "/xl/workbook.xml" -> ctWorkbook
    ) ++ sheetOverrides ++ commentOverrides ++ vmlOverrides

    val stylesOverride = if hasStyles then Map("/xl/styles.xml" -> ctStyles) else Map.empty
    val sstOverride =
      if hasSharedStrings then Map("/xl/sharedStrings.xml" -> ctSharedStrings) else Map.empty

    ContentTypes(
      defaults = baseDefaults,
      overrides = baseOverrides ++ stylesOverride ++ sstOverride
    )

  /**
   * Reconcile a PRESERVED [Content_Types].xml with the MODEL-required content types (GH-314).
   *
   * Used when a write regenerates the structural parts (metadata-modified surgical writes) but
   * exotic preserved parts (pivots, custom XML, macro payloads) still ride the verbatim copy loop:
   * their registrations must survive, or the package is corrupted.
   *
   * Union of Defaults and Overrides from both sides; the model wins on conflict — it knows exactly
   * which worksheets/styles/sharedStrings/comments/tables ship — EXCEPT `/xl/workbook.xml`, whose
   * content type encodes the package dialect (macro-enabled, template) that the domain model does
   * not track.
   *
   * GH-322: a preserved override of a WRITER-OWNED part class whose part no longer ships — e.g. a
   * deleted sheet's `/xl/worksheets/sheetN.xml` — must not survive the union as a dangling entry.
   * Such an override is kept only when the model registers the part or it rides the verbatim copy
   * loop (`verbatimParts`, zip paths without the leading slash). Non-writer-owned registrations
   * (pivots, customXml, macro payloads, themes) always survive.
   */
  def reconcile(
    preserved: ContentTypes,
    model: ContentTypes,
    verbatimParts: Set[String] = Set.empty
  ): ContentTypes =
    val verbatimPartNames = verbatimParts.map(p => s"/$p")
    val livePreserved = preserved.overrides.filter { case (partName, ct) =>
      !writerOwnedContentTypes.contains(ct) ||
      model.overrides.contains(partName) ||
      verbatimPartNames.contains(partName)
    }
    val workbookDialect =
      preserved.overrides.get(workbookPartName).map(workbookPartName -> _)
    ContentTypes(
      defaults = preserved.defaults ++ model.defaults,
      overrides = livePreserved ++ model.overrides ++ workbookDialect
    )

  private val workbookPartName = "/xl/workbook.xml"

  /**
   * Content types of the part classes the writer fully owns (GH-322): every shipping part of these
   * classes is registered by the model (worksheets, comments, tables, styles, sharedStrings,
   * drawings, charts) or named in the verbatim set handed to [[reconcile]], so a preserved override
   * of one of these types covering neither is a dangling registration.
   */
  private val writerOwnedContentTypes: Set[String] = Set(
    ctWorksheet,
    ctComments,
    ctVmlDrawing,
    ctDrawing,
    ctChart,
    ctTable,
    ctSharedStrings,
    ctStyles
  )

  def fromXml(elem: Elem): Either[String, ContentTypes] =
    val defaults = getChildren(elem, "Default").map { e =>
      for
        ext <- getAttr(e, "Extension")
        ct <- getAttr(e, "ContentType")
      yield ext -> ct
    }

    val overrides = getChildren(elem, "Override").map { e =>
      for
        partName <- getAttr(e, "PartName")
        ct <- getAttr(e, "ContentType")
      yield partName -> ct
    }

    // Collect errors
    val defaultErrors = defaults.collect { case Left(err) => err }
    val overrideErrors = overrides.collect { case Left(err) => err }
    val errors = defaultErrors ++ overrideErrors

    if errors.nonEmpty then Left(s"ContentTypes parse errors: ${errors.mkString(", ")}")
    else
      val ds = defaults.collect { case Right(pair) => pair }
      val os = overrides.collect { case Right(pair) => pair }
      // OPC names compare case-insensitively. Spellings that agree on the content type are one
      // declaration (keep the first, so the written package never repeats it); only spellings
      // that declare different types are ambiguous.
      def ambiguous(pairs: Seq[(String, String)]) =
        pairs
          .groupBy((name, _) => OpcPartName.key(name))
          .exists((_, group) => group.map(_._2).distinct.size > 1)
      def canonical(pairs: Seq[(String, String)]) =
        pairs.distinctBy((name, _) => OpcPartName.key(name)).toMap
      if ambiguous(ds) || ambiguous(os) then Left("ambiguous OPC content type declarations")
      else Right(ContentTypes(canonical(ds), canonical(os)))

  private def commentOverrides(sheetsWithComments: Set[Int]): Seq[(String, String)] =
    sheetsWithComments.toSeq.sorted.map { idx =>
      s"/xl/comments$idx.xml" -> ctComments
    }

  private def vmlOverrides(sheetsWithComments: Set[Int]): Seq[(String, String)] =
    sheetsWithComments.toSeq.sorted.map { idx =>
      s"/xl/drawings/vmlDrawing$idx.vml" -> ctVmlDrawing
    }

  private def tableOverrides(tableIds: Seq[Long]): Seq[(String, String)] =
    tableIds.map(id => s"/xl/tables/table$id.xml" -> ctTable)

  /** File extension of a zip part path ("xl/drawings/vmlDrawing2.vml" -> "vml"). */
  private[ooxml] def extensionOf(path: String): Option[String] =
    val slash = path.lastIndexOf('/')
    val dot = path.lastIndexOf('.')
    Option.when(dot > slash && dot < path.length - 1)(path.substring(dot + 1))
