package com.tjclp.xl.ooxml

import scala.xml.*
import XmlUtil.*
import SaxSupport.*

// Default namespace bindings for generated workbook parts. When reading from an existing workbook
// we capture the original scope (which may include mc/xr/x15, etc.) and reuse it to avoid Excel
// namespace warnings.
private val defaultWorkbookScope =
  NamespaceBinding(null, nsSpreadsheetML, NamespaceBinding("r", nsRelationships, TopScope))
import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.api.Workbook
import com.tjclp.xl.workbooks.{CalcMode, CalcPr, DefinedName}

/**
 * Sheet reference in workbook.xml
 *
 * @param name
 *   Sheet name
 * @param sheetId
 *   Sheet ID (original, not renumbered - preserve 872, 871, 699, etc.)
 * @param relationshipId
 *   Relationship ID (r:id) linking to worksheet part
 * @param state
 *   Visibility: None (visible), Some("hidden"), Some("veryHidden")
 */
case class SheetRef(
  name: SheetName,
  sheetId: Int,
  relationshipId: String,
  state: Option[String] = None
)

/**
 * Workbook for xl/workbook.xml
 *
 * Contains sheet references and workbook-level properties. For surgical modification, preserves all
 * unparsed elements from the original workbook.xml (defined names, workbook properties, etc.) to
 * maintain Excel compatibility and prevent corruption warnings.
 *
 * @param sheets
 *   Sheet references (name, ID, visibility, relationship)
 * @param fileVersion
 *   File version metadata (appName, lastEdited, etc.)
 * @param workbookPr
 *   Workbook properties (codeName, defaultThemeVersion, etc.)
 * @param alternateContent
 *   mc:AlternateContent element (file path metadata)
 * @param revisionPtr
 *   xr:revisionPtr element (revision tracking)
 * @param bookViews
 *   Book views (window size, active tab, first visible sheet)
 * @param definedNames
 *   Defined names element with ALL named ranges (CRITICAL - thousands in real files)
 * @param calcPr
 *   Calculation properties (calcId, fullCalcOnLoad, etc.)
 * @param extLst
 *   Extensions list
 * @param otherElements
 *   Any other top-level elements not explicitly handled
 */
case class OoxmlWorkbook(
  sheets: Seq[SheetRef],
  fileVersion: Option[Elem] = None,
  workbookPr: Option[Elem] = None,
  alternateContent: Option[Elem] = None,
  revisionPtr: Option[Elem] = None,
  bookViews: Option[Elem] = None,
  definedNames: Option[Elem] = None,
  calcPr: Option[Elem] = None,
  extLst: Option[Elem] = None,
  otherElements: Seq[Elem] = Seq.empty,
  rootAttributes: MetaData = Null,
  rootScope: NamespaceBinding = defaultWorkbookScope
) extends XmlWritable,
      SaxSerializable:

  /**
   * True when this workbook uses the 1904 date system (`<workbookPr date1904="1"/>`, GH-243). Date
   * serials then count days since 1904-01-01 instead of the default 1900 system.
   */
  def date1904: Boolean = OoxmlWorkbook.parseDate1904(workbookPr)

  /** The typed modeled settings of the raw `<calcPr>` element (GH-373, GH-400). */
  def calcPrSettings: Option[CalcPr] = OoxmlWorkbook.parseCalcPr(calcPr)

  /**
   * Overlay the model's active tab onto the bookViews element (GH-294, model wins). See
   * [[OoxmlWorkbook.buildBookViews]] for the merge rules; the caller clamps.
   */
  def withActiveTab(activeTab: Int): OoxmlWorkbook =
    copy(bookViews = OoxmlWorkbook.buildBookViews(bookViews, activeTab))

  /**
   * The `<sheets>` position of the model's active sheet under `layout` (GH-785), read against this
   * (source) workbook's own activeTab; equal to the clamped model index when nothing is kept.
   */
  def layoutActiveTab(layout: SheetLayout, modelActive: Int, modelCount: Int): Int =
    if layout.kept.isEmpty then OoxmlWorkbook.clampActiveTab(modelActive, modelCount)
    // a missing activeTab is the spec default 0, as the reader takes it
    else layout.activeTab(modelActive, Some(OoxmlWorkbook.parseActiveTab(bookViews).getOrElse(0)))

  /**
   * Update sheets while preserving all workbook metadata.
   *
   * Maps domain sheets to SheetRefs, preserving original sheetIds from the source file. For new
   * sheets, generates new IDs. Applies state overrides from domain metadata.
   *
   * @param newSheets
   *   Domain sheets to update
   * @param stateOverrides
   *   Visibility overrides from domain metadata (SheetName -> state)
   */
  def updateSheets(
    newSheets: Vector[com.tjclp.xl.api.Sheet],
    stateOverrides: Map[SheetName, Option[String]] = Map.empty
  ): OoxmlWorkbook =
    updateSheets(newSheets, stateOverrides, OoxmlWorkbook.sequentialRelIds(newSheets.size))

  /**
   * Update sheets with EXPLICIT relationship ids (GH-320). The ids must come from the same
   * reconciliation pass that regenerates workbook.xml.rels — renumbering them independently
   * (rId1..N) corrupted foreign files whose preserved rels number sheets after the theme part
   * (LibreOffice maps rId1 to the theme, so the first sheet resolved to xl/theme/theme1.xml).
   * GH-785: assumes this workbook's `sheets` are worksheets only; a chartsheet, dialog sheet or
   * macro sheet entry would be dropped. Pass the layout from [[SheetLayout.plan]] for such a
   * source.
   */
  def updateSheets(
    newSheets: Vector[com.tjclp.xl.api.Sheet],
    stateOverrides: Map[SheetName, Option[String]],
    relationshipIds: Seq[String]
  ): OoxmlWorkbook =
    updateSheets(newSheets, stateOverrides, relationshipIds, SheetLayout.identity(newSheets.size))

  /**
   * Update sheets with explicit relationship ids, placing the source's non-worksheet `<sheet>`
   * entries where `layout` puts them (GH-785). Kept entries are emitted verbatim and never match a
   * model sheet; their sheetIds still seed fresh-id allocation, so ids stay unique.
   */
  def updateSheets(
    newSheets: Vector[com.tjclp.xl.api.Sheet],
    stateOverrides: Map[SheetName, Option[String]],
    relationshipIds: Seq[String],
    layout: SheetLayout
  ): OoxmlWorkbook =
    // Fresh sheetId allocation threads through the pass (seeded with the preserved max, which
    // already covers every matched sheet's id) so multiple unmatched sheets in one session —
    // multi-add, multi-rename — get DISTINCT ids; ECMA-376 requires sheetId uniqueness. Mirrors
    // the rId counter in Relationships.reconcileWorkbook.
    val seedMaxId = sheets.map(_.sheetId).maxOption.getOrElse(0)
    val keptRefs = layout.kept.toSet
    val worksheetRefs = sheets.filterNot(keptRefs.contains)
    val (updatedRefs, _) = newSheets.zipWithIndex
      .foldLeft((Vector.empty[SheetRef], seedMaxId)) { case ((acc, maxId), (sheet, idx)) =>
        val relId = relationshipIds.lift(idx).getOrElse(s"rId${idx + 1}")
        // Check for explicit state override from domain metadata
        val overriddenState = stateOverrides.get(sheet.name)

        // Try to find original SheetRef to preserve sheetId
        worksheetRefs.find(_.name == sheet.name) match
          case Some(original) =>
            // Use override if present, otherwise preserve original state
            val finalState = overriddenState.getOrElse(original.state)
            (acc :+ original.copy(relationshipId = relId, state = finalState), maxId)
          case None =>
            // New sheet - allocate above every id seen so far, use override or default to visible
            val newId = maxId + 1
            val finalState = overriddenState.getOrElse(None)
            (acc :+ SheetRef(sheet.name, newId, relId, finalState), newId)
      }
    copy(sheets = layout.interleave(updatedRefs))

  /**
   * Preserved CT_Workbook children from `otherElements` with the given label, in source order
   * (fileRecoveryPr is maxOccurs>1). GH-397: these are emitted at their canonical schema slots by
   * both backends — appending them after extLst produced the exact child-order violation the
   * structural lint flags, on every surgical write.
   */
  private def slotted(labels: Seq[String]): Seq[Elem] =
    labels.flatMap(label => otherElements.filter(_.label == label))

  /** `otherElements` with no canonical slot (unknown labels), emitted last like before. */
  private def unslottedOtherElements: Seq[Elem] =
    otherElements.filterNot(e => OoxmlWorkbook.slottedLabels.contains(e.label))

  def toXml: Elem =
    val children = Seq.newBuilder[Node]

    // Emit elements in OOXML Part 1 schema order (critical for Excel compatibility)
    fileVersion.foreach(children += _)
    slotted(OoxmlWorkbook.preservedAfterFileVersion).foreach(children += _)
    workbookPr.foreach(children += _)
    alternateContent.foreach(children += _)
    revisionPtr.foreach(children += _)
    slotted(OoxmlWorkbook.preservedAfterWorkbookPr).foreach(children += _)
    bookViews.foreach(children += _)

    // Sheets element (regenerated with current names/order/visibility)
    // Use a scope with "r" namespace bound for r:id attributes
    val sheetScope = NamespaceBinding("r", nsRelationships, TopScope)
    val sheetElems = sheets.map { ref =>
      val baseAttrs = Seq(
        "name" -> ref.name.value,
        "sheetId" -> ref.sheetId.toString
      )
      // Add state attribute if sheet is hidden/veryHidden
      val stateAttr = ref.state.map(s => Seq("state" -> s)).getOrElse(Seq.empty)
      val allAttrs = baseAttrs ++ stateAttr

      // Build with r:id as namespaced attribute
      val rId = new PrefixedAttribute("r", "id", ref.relationshipId, Null)
      val attrs = allAttrs.foldRight(rId: MetaData) { case ((k, v), acc) =>
        new UnprefixedAttribute(k, v, acc)
      }
      Elem(null, "sheet", attrs, sheetScope, minimizeEmpty = true)
    }
    children += Elem(null, "sheets", Null, TopScope, minimizeEmpty = false, sheetElems*)

    // GH-397: functionGroups / externalReferences (between sheets and definedNames)
    slotted(OoxmlWorkbook.preservedAfterSheets).foreach(children += _)

    // Defined names (CRITICAL - preserve all named ranges)
    definedNames.foreach(children += _)

    // Calculation properties
    calcPr.foreach(children += _)

    // GH-397: oleSize .. webPublishObjects (between calcPr and extLst)
    slotted(OoxmlWorkbook.preservedAfterCalcPr).foreach(children += _)

    // Extensions
    extLst.foreach(children += _)

    // Any other elements (no canonical slot)
    unslottedOtherElements.foreach(children += _)

    val scope = Option(rootScope).getOrElse(defaultWorkbookScope)
    val attrs = Option(rootAttributes).getOrElse(Null)

    Elem(null, "workbook", attrs, scope, minimizeEmpty = false, children.result()*)

  def writeSax(writer: SaxWriter): Unit =
    writer.startDocument()
    writer.startElement("workbook")

    val scope = Option(rootScope).getOrElse(defaultWorkbookScope)
    val attrs = Option(rootAttributes).getOrElse(Null)

    SaxWriter.withAttributes(writer, writer.combinedAttributes(scope, attrs)*) {
      fileVersion.foreach(writer.writeElem)
      slotted(OoxmlWorkbook.preservedAfterFileVersion).foreach(writer.writeElem)
      workbookPr.foreach(writer.writeElem)
      alternateContent.foreach(writer.writeElem)
      revisionPtr.foreach(writer.writeElem)
      slotted(OoxmlWorkbook.preservedAfterWorkbookPr).foreach(writer.writeElem)
      bookViews.foreach(writer.writeElem)

      writer.startElement("sheets")
      sheets.foreach { ref =>
        writer.startElement("sheet")
        val baseAttrs = Seq(
          "name" -> ref.name.value,
          "sheetId" -> ref.sheetId.toString
        )
        val stateAttrs = ref.state.map("state" -> _).toList
        val sheetAttrs = baseAttrs ++ stateAttrs
        SaxWriter.withAttributes(writer, sheetAttrs*) {
          writer.writeAttribute("r:id", ref.relationshipId)
        }
        writer.endElement()
      }
      writer.endElement() // sheets

      // GH-397: preserved CT_Workbook children at their canonical slots (mirrors toXml)
      slotted(OoxmlWorkbook.preservedAfterSheets).foreach(writer.writeElem)
      definedNames.foreach(writer.writeElem)
      calcPr.foreach(writer.writeElem)
      slotted(OoxmlWorkbook.preservedAfterCalcPr).foreach(writer.writeElem)
      extLst.foreach(writer.writeElem)
      unslottedOtherElements.foreach(writer.writeElem)
    }

    writer.endElement()
    writer.endDocument()
    writer.flush()

object OoxmlWorkbook extends XmlReadable[OoxmlWorkbook]:
  /** Create minimal workbook with one sheet */
  def minimal(sheetName: String = "Sheet1"): OoxmlWorkbook =
    OoxmlWorkbook(Seq(SheetRef(SheetName.unsafe(sheetName), 1, "rId1")))

  /** Sequential rId1..N — the fresh-workbook id scheme (matches Relationships.workbook). */
  private[ooxml] def sequentialRelIds(count: Int): Vector[String] =
    (1 to count).map(idx => s"rId$idx").toVector

  // ===== Preserved known CT_Workbook children (GH-397) =====
  // CT_Workbook members captured in `otherElements` (no dedicated field) that must be re-emitted at
  // their canonical schema positions rather than appended after extLst — appending produced the
  // exact child-order violation the structural lint flags, on EVERY surgical write (workbook.xml
  // always regenerates). The worksheet preservedAfter* groups (GH-232) are the template. Note
  // mc:AlternateContent / xr:revisionPtr are markup-compatibility members, not CT_Workbook sequence
  // members — they ride between workbookPr and workbookProtection like Excel emits them.
  private[ooxml] val preservedAfterFileVersion: Seq[String] = Seq("fileSharing")
  private[ooxml] val preservedAfterWorkbookPr: Seq[String] = Seq("workbookProtection")
  private[ooxml] val preservedAfterSheets: Seq[String] =
    Seq("functionGroups", "externalReferences")
  private[ooxml] val preservedAfterCalcPr: Seq[String] = Seq(
    "oleSize",
    "customWorkbookViews",
    "pivotCaches",
    "smartTagPr",
    "smartTagTypes",
    "webPublishing",
    "fileRecoveryPr",
    "webPublishObjects"
  )

  /** Union of the position-slotted labels (emitted by the groups above, never re-appended). */
  private[ooxml] val slottedLabels: Set[String] =
    (preservedAfterFileVersion ++ preservedAfterWorkbookPr ++ preservedAfterSheets ++
      preservedAfterCalcPr).toSet

  /**
   * The full CT_Workbook child sequence (ECMA-376 Part 1 §18.2.27, transitional sml.xsd). Single
   * source of truth for the writer's slot positions (WorkbookPreservationInvariantSpec ties the
   * emission order to it) and for the structural lint's child-order check (GH-397).
   */
  val canonicalChildOrder: Vector[String] = Vector(
    "fileVersion",
    "fileSharing",
    "workbookPr",
    "workbookProtection",
    "bookViews",
    "sheets",
    "functionGroups",
    "externalReferences",
    "definedNames",
    "calcPr",
    "oleSize",
    "customWorkbookViews",
    "pivotCaches",
    "smartTagPr",
    "smartTagTypes",
    "webPublishing",
    "fileRecoveryPr",
    "webPublishObjects",
    "extLst"
  )

  /** Create workbook from domain model */
  def fromDomain(wb: Workbook): OoxmlWorkbook =
    fromDomain(wb, None, sequentialRelIds(wb.sheets.size))

  /**
   * [[fromDomain]] with no kept `<sheet>` entries (GH-785): `preserved` must hold worksheets only.
   * A preserved chartsheet, dialog sheet or macro sheet entry would be dropped while its
   * relationship stays; pass the layout from [[SheetLayout.plan]] for such a source.
   */
  def fromDomain(
    wb: Workbook,
    preserved: Option[OoxmlWorkbook],
    relationshipIds: Seq[String]
  ): OoxmlWorkbook =
    fromDomain(wb, preserved, relationshipIds, SheetLayout.identity(wb.sheets.size))

  /**
   * Create workbook.xml from the domain model, carrying preserved workbook-level elements through
   * when the source structure is available (GH-320 — the metadata-modified path).
   *
   * The model wins for everything it represents — sheets (names/order/visibility), activeTab,
   * definedNames, date1904 — while unmodeled preserved elements ride through in schema order:
   * fileVersion, workbookPr attributes, mc:AlternateContent, xr:revisionPtr, bookViews siblings,
   * calcPr, extLst, and otherElements (workbookProtection, pivotCaches, externalReferences, ...) —
   * the worksheet-level preserved-metadata machinery applied at workbook level. The relationship
   * ids come from the rels reconciliation pass (see [[Relationships.reconcileWorkbook]]) so every
   * emitted `r:id` resolves. GH-785: `layout` places the preserved non-worksheet `<sheet>` entries
   * and renumbers the model's sheet positions (active tab, `localSheetId`) to `<sheets>` positions.
   */
  def fromDomain(
    wb: Workbook,
    preserved: Option[OoxmlWorkbook],
    relationshipIds: Seq[String],
    layout: SheetLayout
  ): OoxmlWorkbook =
    preserved match
      case Some(p) =>
        p.updateSheets(wb.sheets, wb.metadata.sheetStates, relationshipIds, layout)
          // GH-294: model activeTab overlaid on the preserved bookViews (siblings ride through)
          .withActiveTab(p.layoutActiveTab(layout, wb.activeSheetIndex, wb.sheets.size))
          .copy(
            workbookPr = reconcileDate1904(p.workbookPr, wb.metadata.date1904),
            otherElements = p.otherElements.filterNot(e =>
              e.label == "workbookProtection" || e.label == "fileSharing"
            ) ++ ProtectionXml
              .fileSharingElement(
                p.otherElements.find(_.label == "fileSharing"),
                wb.metadata.fileSharing
              )
              .toList ++ ProtectionXml
              .bookElement(
                p.otherElements.find(_.label == "workbookProtection"),
                wb.metadata.protection
              )
              .toList,
            definedNames = reconcileDefinedNames(
              p.definedNames,
              layout.namesToOutput(wb.effectiveDefinedNames, parseDefinedNames(p.definedNames))
            ),
            calcPr = reconcileCalcPr(p.calcPr, wb.metadata.calcPr)
          )
      case None =>
        val sheetRefs = wb.sheets.zipWithIndex.map { case (sheet, idx) =>
          val state = wb.metadata.sheetStates.get(sheet.name).flatten
          val relId = relationshipIds.lift(idx).getOrElse(s"rId${idx + 1}")
          SheetRef(sheet.name, idx + 1, relId, state)
        }
        // GH-243: preserve-the-system — declare the 1904 date system when the model says so, so the
        // raw serials riding through (and DateTime cells serialized with the 1904 epoch) stay
        // correct.
        val workbookPr =
          if wb.metadata.date1904 then Some(elem("workbookPr", "date1904" -> "1")()) else None
        // GH-236: serialize named ranges from the typed model (previously dropped on write).
        // GH-259: print area / repeat rows live on Sheet.pageSetup and are appended here as
        // sheet-scoped _xlnm.Print_Area / _xlnm.Print_Titles names.
        OoxmlWorkbook(
          sheetRefs,
          workbookPr = workbookPr,
          otherElements = ProtectionXml
            .fileSharingElement(None, wb.metadata.fileSharing)
            .toList ++ ProtectionXml.bookElement(None, wb.metadata.protection).toList,
          // GH-294: fresh workbooks always ship bookViews/activeTab (Excel always writes bookViews)
          bookViews = buildBookViews(None, clampActiveTab(wb.activeSheetIndex, wb.sheets.size)),
          definedNames = buildDefinedNames(wb.effectiveDefinedNames),
          // GH-373/GH-400: scratch builds emit all authored calcPr settings — the iterate triple
          // plus calcMode/fullCalcOnLoad/calcId (no calcId unless authored, the LO precedent)
          calcPr = reconcileCalcPr(None, wb.metadata.calcPr)
        )

  /**
   * Keep the preserved `<definedNames>` bytes when the model agrees with them AND every name is
   * already in Excel's storage form; regenerate the element from the model otherwise (the GH-259
   * reconcile, shared by both writer branches). Bare `IFS(` parses to the same model as
   * `_xlfn.IFS(`, so the model comparison alone let a bare-writing producer's text ride through
   * every write (GH-593); the storage-form check uses the lint's own rule so the two agree.
   */
  def reconcileDefinedNames(
    preservedElem: Option[Elem],
    expected: Vector[DefinedName]
  ): Option[Elem] =
    if parseDefinedNames(preservedElem).toSet == expected.toSet &&
      !preservedElem.exists(definedNamesNeedHealing)
    then preservedElem
    else buildDefinedNames(expected)

  /**
   * GH-593: does any `<definedName>` body in the raw element still lack its storage prefix
   * ([[FormulaStorage.bareFutureCalls]] non-empty — exactly the text [[buildDefinedNames]] would
   * spell differently)? GH-687: or carry xl 0.23.x's `_xlfn.ANCHORARRAY(Sheet!)REF!`, which the
   * reader heals to `Sheet!#REF!` — the model then agrees, so only this check regenerates the
   * element ([[FormulaStorage.storageNeedsHealing]]). Total; false on every Excel-authored table.
   */
  def definedNamesNeedHealing(elem: Elem): Boolean =
    (elem \ "definedName").exists(dn => FormulaStorage.storageNeedsHealing(dn.text))

  /**
   * Reconcile the date1904 declaration with the model (model wins, GH-243) while every other
   * preserved workbookPr attribute (codeName, defaultThemeVersion, ...) rides through.
   * Byte-identical when the model agrees with the preserved spelling.
   */
  def reconcileDate1904(preservedPr: Option[Elem], date1904: Boolean): Option[Elem] =
    if parseDate1904(preservedPr) == date1904 then preservedPr
    else
      (preservedPr, date1904) match
        case (Some(pr), true) => Some(pr % new UnprefixedAttribute("date1904", "1", Null))
        case (Some(pr), false) => Some(pr.copy(attributes = pr.attributes.remove("date1904")))
        case (None, true) => Some(elem("workbookPr", "date1904" -> "1")())
        case (None, false) => None

  /** OOXML ST_CalcMode token for a [[CalcMode]] (GH-400). */
  private def calcModeToken(mode: CalcMode): String = mode match
    case CalcMode.Manual => "manual"
    case CalcMode.Auto => "auto"
    case CalcMode.AutoNoTable => "autoNoTable"

  /** Total ST_CalcMode parse (GH-400): unknown tokens yield None — a read never fails on them. */
  private def parseCalcModeToken(value: String): Option[CalcMode] = value match
    case "manual" => Some(CalcMode.Manual)
    case "auto" => Some(CalcMode.Auto)
    case "autoNoTable" => Some(CalcMode.AutoNoTable)
    case _ => None

  /** Total xsd:boolean parse: canonical and lexical forms; anything else yields None. */
  private def parseXsdBoolean(value: String): Option[Boolean] = value match
    case "1" | "true" => Some(true)
    case "0" | "false" => Some(false)
    case _ => None

  /** The CT_CalcPr attributes the model represents (GH-373 iterate triple + GH-400 facts). */
  private val modeledCalcPrAttrs =
    Seq("iterate", "iterateCount", "iterateDelta", "calcMode", "fullCalcOnLoad", "calcId")

  /**
   * Parse the modeled attributes of a raw `<calcPr>` element: the iterative-calculation triple
   * (GH-373 — OOXML spells it `iterate` / `iterateCount` / `iterateDelta`, the model uses friendly
   * names) plus `calcMode` / `fullCalcOnLoad` / `calcId` (GH-400). Some only when at least one
   * modeled attribute NAME is present — a calcPr carrying only still-unmodeled attributes (refMode,
   * concurrentCalc, ...) parses to None and rides through on write. Lenient: malformed values
   * (unknown calcMode token, non-numeric calcId, ...) contribute no field — a read must never fail
   * on them.
   */
  def parseCalcPr(calcPr: Option[Elem]): Option[CalcPr] =
    calcPr.flatMap { e =>
      val attrs = e.attributes.asAttrMap
      Option.when(modeledCalcPrAttrs.exists(attrs.contains))(
        CalcPr(
          iterativeCalculation = attrs.get("iterate").flatMap(parseXsdBoolean).getOrElse(false),
          maxIterations = attrs.get("iterateCount").flatMap(_.toIntOption),
          maxChange =
            attrs.get("iterateDelta").flatMap(s => scala.util.Try(BigDecimal(s.trim)).toOption),
          calcMode = attrs.get("calcMode").flatMap(parseCalcModeToken),
          fullCalcOnLoad = attrs.get("fullCalcOnLoad").flatMap(parseXsdBoolean),
          calcId = attrs.get("calcId").flatMap(_.toIntOption)
        )
      )
    }

  /**
   * Reconcile the `<calcPr>` modeled attributes with the model (model wins, GH-373/GH-400 — the
   * reconcileDate1904 pattern) while every still-unmodeled preserved attribute (refMode,
   * concurrentCalc, ...) rides through. Byte-identical when the model agrees with the preserved
   * spelling; a fresh element is built when nothing is preserved (no calcId needed unless authored
   * — the LibreOffice precedent), with ascending-sorted attributes on both XML backends.
   *
   * Two write semantics by attribute family:
   *   - Iterate triple (GH-373): the model is the full truth — a default/None field emits no
   *     attribute and removes a stale preserved one (absent means the Excel defaults 100/0.001). A
   *     model of None strips the triple too.
   *   - Facts (GH-400: calcMode / fullCalcOnLoad / calcId): Some(x) overlays x in place; a None
   *     field NEVER strips a preserved attribute — nothing is emitted on scratch and the preserved
   *     spelling rides through on source-backed writes, exactly like still-unmodeled attributes.
   */
  def reconcileCalcPr(preservedPr: Option[Elem], model: Option[CalcPr]): Option[Elem] =
    if parseCalcPr(preservedPr) == model then preservedPr
    else
      val iterateAttrs: Seq[(String, String)] = model.toList.flatMap { cp =>
        (if cp.iterativeCalculation then List("iterate" -> "1") else Nil) ++
          cp.maxIterations.map(n => "iterateCount" -> n.toString).toList ++
          cp.maxChange.map(d => "iterateDelta" -> d.toString).toList
      }
      val factAttrs: Seq[(String, String)] = model.toList.flatMap { cp =>
        cp.calcMode.map(m => "calcMode" -> calcModeToken(m)).toList ++
          cp.fullCalcOnLoad.map(b => "fullCalcOnLoad" -> (if b then "1" else "0")).toList ++
          cp.calcId.map(id => "calcId" -> id.toString).toList
      }
      val modelAttrs = (iterateAttrs ++ factAttrs).sortBy(_._1)
      preservedPr match
        case None =>
          // model must be Some here (the equal-guard covers None/None); an all-default CalcPr
          // carries no attributes and emits nothing. elemOrdered keeps the pre-sorted order on
          // the scala-xml backend (elem's fold would reverse it); the SAX backend re-sorts
          // ascending itself — so both backends emit identical, deterministic attribute order.
          if modelAttrs.isEmpty then None else Some(elemOrdered("calcPr", modelAttrs*)())
        case Some(pr) =>
          // strip the iterate triple always (model truth) and the fact keys the model re-sets
          // (replace, never duplicate); a None fact key is NOT stripped and rides through
          val stripped = (Seq("iterate", "iterateCount", "iterateDelta") ++ factAttrs.map(_._1))
            .foldLeft(pr.attributes)(_.remove(_))
          val overlaid = modelAttrs.foldRight(stripped) { case ((k, v), acc) =>
            new UnprefixedAttribute(k, v, acc)
          }
          Some(pr.copy(attributes = overlaid))

  /** Clamp an active-tab index into [0, sheetCount-1] (write side; the reader clamps too). */
  def clampActiveTab(index: Int, sheetCount: Int): Int =
    index.max(0).min((sheetCount - 1).max(0))

  /**
   * Parse `<bookViews>/<workbookView activeTab>` (first view wins, like Excel). Returns None when
   * the element or attribute is absent — the schema default is 0.
   */
  def parseActiveTab(bookViews: Option[Elem]): Option[Int] =
    for
      bv <- bookViews
      view <- (bv \ "workbookView").collectFirst { case e: Elem => e }
      value <- getAttrOpt(view, "activeTab")
      tab <- value.toIntOption
    yield tab

  /**
   * Overlay the model's activeTab onto a (possibly preserved) `<bookViews>` element — the model
   * value wins (GH-294, docProps GH-242 precedent) while unmodeled attributes (window geometry,
   * tabRatio, ...) ride through:
   *   - no element / no `<workbookView>` child: a fresh `<workbookView activeTab="N"/>` is added
   *     (always, including N=0 — Excel always writes bookViews)
   *   - existing first `<workbookView>`: activeTab is set to N; when N=0 and the source omitted the
   *     attribute it stays omitted (0 is the schema default), so parse→merge is an identity for
   *     both the Excel (omitted) and openpyxl (explicit ="0") spellings
   */
  def buildBookViews(preserved: Option[Elem], activeTab: Int): Option[Elem] =
    val base = preserved.getOrElse(elem("bookViews")())
    val firstViewIdx = base.child.indexWhere {
      case e: Elem => e.label == "workbookView"
      case _ => false
    }
    val children =
      if firstViewIdx < 0 then
        base.child :+ elem("workbookView", "activeTab" -> activeTab.toString)()
      else
        base.child.zipWithIndex.map {
          case (e: Elem, idx) if idx == firstViewIdx =>
            if activeTab > 0 || getAttrOpt(e, "activeTab").isDefined then
              e % new UnprefixedAttribute("activeTab", activeTab.toString, Null)
            else e
          case (other, _) => other
        }
    Some(base.copy(child = children))

  /**
   * Build a `<definedNames>` element from the typed model (GH-236), or None when empty. Order
   * follows the model (preserving the source order on round-trips); attributes are emitted in a
   * fixed order for deterministic output. The name's text is formula text and crosses the same
   * storage boundary as a cell `<f>` (GH-577): [[FormulaStorage.toStored]] prefixes post-2007 calls
   * and drops a leading '='.
   */
  def buildDefinedNames(names: Vector[DefinedName]): Option[Elem] =
    if names.isEmpty then None
    else
      val children = names.map { dn =>
        // GH-696: every CT_DefinedName attribute, in the schema's order (the order Excel writes)
        val attrs = Seq.newBuilder[(String, String)]
        def text(key: String, value: Option[String]): Unit =
          value.foreach(v => attrs += (key -> XmlUtil.escapeXstringAttr(v)))
        def flag(key: String, on: Boolean): Unit = if on then attrs += (key -> "1")
        attrs += ("name" -> XmlUtil.escapeXstringAttr(dn.name))
        text("comment", dn.comment)
        text("customMenu", dn.customMenu)
        text("description", dn.description)
        text("help", dn.help)
        text("statusBar", dn.statusBar)
        text("localSheetId", dn.localSheetId.map(_.toString))
        flag("hidden", dn.hidden)
        flag("function", dn.function)
        flag("vbProcedure", dn.vbProcedure)
        flag("xlm", dn.xlm)
        text("functionGroupId", dn.functionGroupId.map(_.toString))
        text("shortcutKey", dn.shortcutKey)
        flag("publishToServer", dn.publishToServer)
        flag("workbookParameter", dn.workbookParameter)
        attrs ++= passthroughAttributes(dn.otherAttributes)
        elemOrdered("definedName", attrs.result()*)(Text(FormulaStorage.toStored(dn.formula)))
      }
      Some(elem("definedNames")(children*))

  /**
   * The `otherAttributes` that can be written: a typed key would repeat an attribute and a prefixed
   * one has no namespace declaration to bind to (either is malformed XML), and a repeated key keeps
   * its first value. The reader never produces any of the three; a hand-built name can.
   */
  private def passthroughAttributes(attrs: Vector[(String, String)]): Vector[(String, String)] =
    attrs
      .filterNot((key, _) => typedDefinedNameAttributes.contains(key) || key.contains(':'))
      .distinctBy(_._1)

  /** The largest `xsd:unsignedInt`. */
  private val MaxUnsignedInt: Long = 4294967295L

  /** The CT_DefinedName attributes [[DefinedName]] types (ECMA-376 §18.2.5). */
  private val typedDefinedNameAttributes: Set[String] = Set(
    "name",
    "comment",
    "customMenu",
    "description",
    "help",
    "statusBar",
    "localSheetId",
    "hidden",
    "function",
    "vbProcedure",
    "xlm",
    "functionGroupId",
    "shortcutKey",
    "publishToServer",
    "workbookParameter"
  )

  /**
   * One `<definedName>` into the model (GH-696: the full attribute set). Shared by the full reader
   * and the metadata reader. Booleans are xsd:boolean ("1" or "true"). Prefixed (extension
   * namespace) attributes are not modelled: the preserved branch keeps them, a regeneration has no
   * declaration to bind their prefix to.
   */
  def parseDefinedName(e: Elem): DefinedName =
    def text(key: String): Option[String] =
      Option(e \@ key).filter(_.nonEmpty).map(XmlUtil.decodeXstring)
    // xsd:boolean and xsd:unsignedInt collapse whitespace (` true ` is true); xsd:string keeps it
    def token(key: String): Option[String] = text(key).map(_.trim).filter(_.nonEmpty)
    def flag(key: String): Boolean = token(key).exists(v => v == "1" || v == "true")
    DefinedName(
      name = XmlUtil.decodeXstring(e \@ "name"),
      formula = FormulaStorage.fromStored(e.text.trim),
      localSheetId = token("localSheetId").flatMap(_.toIntOption),
      hidden = flag("hidden"),
      comment = text("comment"),
      customMenu = text("customMenu"),
      description = text("description"),
      help = text("help"),
      statusBar = text("statusBar"),
      function = flag("function"),
      vbProcedure = flag("vbProcedure"),
      xlm = flag("xlm"),
      // xsd:unsignedInt: the whole 0..4294967295 range, past Int's (GH-696)
      functionGroupId = token("functionGroupId")
        .flatMap(_.toLongOption)
        .filter(id => id >= 0 && id <= MaxUnsignedInt),
      shortcutKey = text("shortcutKey"),
      publishToServer = flag("publishToServer"),
      workbookParameter = flag("workbookParameter"),
      otherAttributes = e.attributes.iterator.collect {
        case a: UnprefixedAttribute if !typedDefinedNameAttributes.contains(a.key) =>
          a.key -> a.value.text
      }.toVector
    )

  /**
   * Parse the `date1904` attribute of a raw `<workbookPr>` element (GH-243). Single source of truth
   * shared by the full reader and the lightweight metadata reader. OOXML uses xsd:boolean, so both
   * "1" and "true" mean the 1904 date system; absent attribute/element means 1900.
   */
  def parseDate1904(workbookPr: Option[Elem]): Boolean =
    workbookPr.exists { e =>
      val value = e \@ "date1904"
      value == "1" || value == "true"
    }

  /**
   * Parse `<definedNames>` into the typed model. Single source of truth shared by the reader and
   * the surgical writer (so the writer can detect whether the model is unchanged and keep raw
   * bytes). The text comes back in the model form — `_xlfn.` / `_xlfn._xlws.` stripped from
   * post-2007 calls ([[FormulaStorage.fromStored]], GH-577) — so an Excel-authored name and an
   * xl-authored one compare equal and the preserved bytes survive a clean round trip.
   */
  def parseDefinedNames(rawElem: Option[Elem]): Vector[DefinedName] =
    rawElem match
      case None => Vector.empty
      case Some(dnsElem) =>
        (dnsElem \ "definedName").collect { case e: Elem => parseDefinedName(e) }.toVector

  def fromXml(elem: Elem): Either[String, OoxmlWorkbook] =
    for
      // Parse sheets (required element)
      sheetsElem <- getChild(elem, "sheets")
      sheetElems = getChildren(sheetsElem, "sheet")
      sheets <- parseSheets(sheetElems)

      // Extract all preserved elements (optional)
      fileVersion = (elem \ "fileVersion").headOption.collect { case e: Elem => e }
      workbookPr = (elem \ "workbookPr").headOption.collect { case e: Elem => e }

      // Handle mc:AlternateContent (may have namespace prefix)
      alternateContent = elem.child.collectFirst {
        case e: Elem if e.label == "AlternateContent" => e
      }

      // Handle xr:revisionPtr (may have namespace prefix)
      revisionPtr = elem.child.collectFirst {
        case e: Elem if e.label == "revisionPtr" => e
      }

      bookViews = (elem \ "bookViews").headOption.collect { case e: Elem => e }
      definedNames = (elem \ "definedNames").headOption.collect { case e: Elem => e }
      calcPr = (elem \ "calcPr").headOption.collect { case e: Elem => e }
      extLst = (elem \ "extLst").headOption.collect { case e: Elem => e }

      // Collect any other top-level elements we don't explicitly handle
      knownElements = Set(
        "fileVersion",
        "workbookPr",
        "AlternateContent",
        "revisionPtr",
        "bookViews",
        "sheets",
        "definedNames",
        "calcPr",
        "extLst"
      )
      otherElements = elem.child.collect {
        case e: Elem if !knownElements.contains(e.label) => e
      }
    yield OoxmlWorkbook(
      sheets,
      fileVersion,
      workbookPr,
      alternateContent,
      revisionPtr,
      bookViews,
      definedNames,
      calcPr,
      extLst,
      otherElements.toSeq,
      rootAttributes = elem.attributes,
      rootScope = Option(elem.scope).getOrElse(defaultWorkbookScope)
    )

  private def parseSheets(elems: Seq[Elem]): Either[String, Seq[SheetRef]] =
    val parsed = elems.map { e =>
      for
        name <- getAttr(e, "name")
        sheetIdStr <- getAttr(e, "sheetId")
        sheetId <- sheetIdStr.toIntOption.toRight(s"Invalid sheetId: $sheetIdStr")
        rId <- e.attribute(nsRelationships, "id").map(_.text).toRight("Missing r:id")
        state = getAttrOpt(e, "state") // Extract visibility: "hidden" | "veryHidden"
      yield SheetRef(SheetName.unsafe(name), sheetId, rId, state)
    }

    val errors = parsed.collect { case Left(err) => err }
    if errors.nonEmpty then Left(s"Sheet parse errors: ${errors.mkString(", ")}")
    else Right(parsed.collect { case Right(ref) => ref })
