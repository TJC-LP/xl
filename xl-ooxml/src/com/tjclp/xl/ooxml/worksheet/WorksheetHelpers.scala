package com.tjclp.xl.ooxml.worksheet

import scala.xml.*

import com.tjclp.xl.addressing.{ARef, CellRange, Column}
import com.tjclp.xl.ooxml.XmlUtil
import com.tjclp.xl.ooxml.XmlUtil.nsSpreadsheetML
import com.tjclp.xl.ooxml.style.DxfCodec
import com.tjclp.xl.sheets.{
  AutoFilterState,
  ColumnProperties,
  FreezePane,
  PageSetup,
  PrintOptions,
  RangeHyperlink,
  RowProperties,
  Sheet,
  SheetEdits,
  SheetView
}
import com.tjclp.xl.styles.color.Color
import com.tjclp.xl.styles.units.StyleId

// Default namespaces for generated worksheets. Real files capture the original scope/attributes to
// avoid redundant declarations and preserve mc/x14/xr bindings from the source sheet.
private[ooxml] val defaultWorksheetScope: NamespaceBinding =
  NamespaceBinding(null, nsSpreadsheetML, NamespaceBinding("r", XmlUtil.nsRelationships, TopScope))

/** Check if a NamespaceBinding chain contains a given prefix. */
private[ooxml] def scopeHasPrefix(scope: NamespaceBinding, prefix: String): Boolean =
  @annotation.tailrec
  def loop(s: NamespaceBinding): Boolean =
    if s == null || s == TopScope then false
    else if s.prefix == prefix then true
    else loop(s.parent)
  loop(scope)

private[ooxml] def cleanNamespaces(elem: Elem): Elem =
  val cleanedChildren = elem.child.map {
    case e: Elem => cleanNamespaces(e)
    case other => other
  }
  elem.copy(scope = TopScope, child = cleanedChildren)

// ===== Namespace preservation on regeneration (GH-291) =====
// Some producers (openpyxl) bind a prefix locally on a child element — e.g.
// `<drawing xmlns:r="…" r:id="rId1"/>` — instead of on the worksheet root. Regeneration strips
// child scopes (cleanNamespaces) to avoid redundant re-declarations, so a binding that exists
// ONLY on a child must be re-bound or the emitted prefix is unbound and Excel reports the
// workbook as corrupt. The reader captures each preserved subtree with the bindings it actually
// uses (rebindUsedNamespaces); emission hoists any binding the root lacks onto the regenerated
// worksheet root (hoistUsedBindings) — the standard Excel layout.

/**
 * Well-known OOXML prefixes, used as a last resort when a used prefix's binding was lost before
 * capture (mirrors StaxSaxWriter.knownNamespaces, which heals the same way on the StAX path).
 */
private val wellKnownNamespaces: Map[String, String] = Map(
  "r" -> XmlUtil.nsRelationships,
  "mc" -> "http://schemas.openxmlformats.org/markup-compatibility/2006",
  "xr" -> "http://schemas.microsoft.com/office/spreadsheetml/2014/revision",
  "x14ac" -> "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac",
  "x14" -> "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
  "xm" -> "http://schemas.microsoft.com/office/excel/2006/main"
)

/**
 * Prefix -> URI for every namespace prefix USED by the tree (on element tags and attributes),
 * resolved against the scope in effect at the point of use, falling back to wellKnownNamespaces.
 * First binding wins (document order); unresolvable prefixes are omitted (the input was already
 * namespace-broken). `xml` and `xmlns` are never collected. Attributes built via XmlUtil.elem carry
 * the prefix inside the key ("x14ac:dyDescent"), so colon-keys are treated as prefixed. Parsed
 * trees carry full scope chains on every element; for programmatically built trees (child scope
 * TopScope) the nearest ancestor scope is consulted instead.
 */
private[ooxml] def usedPrefixBindings(root: Elem): Seq[(String, String)] =
  usedPrefixBindings(root, TopScope)

/**
 * [[usedPrefixBindings]] resolving against `inheritedScope` when `root` itself carries no scope —
 * for capturing a CHILD of an already-rebound element in isolation. The reader's per-element rebind
 * hoists used bindings onto the captured ROOT and severs every descendant chain (cleanNamespaces),
 * so a fragment cut from below such a root (a `cfRule` inside a rebound `conditionalFormatting`
 * block) must consult the parent's scope to resolve prefixes like x14/xm (GH-136: the dataBar
 * extLst pairing) or the binding is silently omitted.
 */
private[ooxml] def usedPrefixBindings(
  root: Elem,
  inheritedScope: NamespaceBinding
): Seq[(String, String)] =
  @annotation.tailrec
  def attrPrefixes(md: MetaData, acc: List[String]): List[String] = md match
    case Null => acc.reverse
    case PrefixedAttribute(pre, _, _, next) => attrPrefixes(next, pre :: acc)
    case UnprefixedAttribute(key, _, next) =>
      key.split(":", 2) match
        case Array(pre, _) => attrPrefixes(next, pre :: acc)
        case _ => attrPrefixes(next, acc)
  def collect(e: Elem, inherited: NamespaceBinding): Vector[(String, String)] =
    val own = Option(e.scope).filterNot(_ == TopScope)
    val effectiveScope = own.getOrElse(inherited)
    // MC Choice also uses prefixes as attribute *values*. They must stay bound on regeneration.
    val required =
      if e.label == "Choice" && Option(e.prefix).exists(p =>
          effectiveScope.getURI(p) == XmlUtil.nsMarkupCompatibility
        )
      then (e \@ "Requires").split("\\s+").toList
      else Nil
    val prefixes = (Option(e.prefix).toList ++ attrPrefixes(e.attributes, Nil) ++ required)
      .filter(p => p.nonEmpty && p != "xml" && p != "xmlns")
    val here = prefixes.flatMap { p =>
      Option(effectiveScope.getURI(p))
        .orElse(wellKnownNamespaces.get(p))
        .map(p -> _)
    }
    here.toVector ++
      e.child.collect { case c: Elem => c }.toVector.flatMap(collect(_, effectiveScope))
  collect(root, inheritedScope).distinctBy(_._1)

/**
 * cleanNamespaces, then re-bind the prefixes the subtree actually uses on the subtree root, so a
 * preserved element stays namespace-well-formed in isolation (GH-291). Bindings are attached in
 * sorted-prefix order for deterministic output.
 */
private[ooxml] def rebindUsedNamespaces(elem: Elem): Elem =
  rebindUsedNamespaces(elem, includeDefault = false)

/**
 * The default-namespace URI the subtree's unprefixed elements resolve to, taken from the scope in
 * effect at the first unprefixed element in document order (GH-221: preserved drawing anchors are
 * unprefixed in the openpyxl dialect, so their default binding must travel with the fragment for it
 * to be scope-self-contained). None when every element is prefixed or the binding is absent.
 */
private[ooxml] def usedDefaultNamespace(root: Elem): Option[String] =
  usedDefaultNamespace(root, TopScope)

/** [[usedDefaultNamespace]] resolving against `inheritedScope` (see [[usedPrefixBindings]]). */
private[ooxml] def usedDefaultNamespace(
  root: Elem,
  inheritedScope: NamespaceBinding
): Option[String] =
  def find(e: Elem, inherited: NamespaceBinding): Option[String] =
    val effective = Option(e.scope).filterNot(_ == TopScope).getOrElse(inherited)
    val here =
      if e.prefix == null || e.prefix.isEmpty then Option(effective.getURI(null))
      else None
    here.orElse {
      e.child.collect { case c: Elem => c }.foldLeft(Option.empty[String]) { (acc, c) =>
        acc.orElse(find(c, effective))
      }
    }
  find(root, inheritedScope)

/**
 * rebindUsedNamespaces extended to also re-bind the DEFAULT namespace used by unprefixed elements
 * (GH-221). Used for preserved drawing fragments, which must remain namespace-self-contained as
 * standalone strings; the worksheet path keeps the prefix-only variant (the worksheet's default
 * namespace is structural and never travels with fragments).
 */
private[ooxml] def rebindUsedNamespaces(elem: Elem, includeDefault: Boolean): Elem =
  rebindUsedNamespaces(elem, includeDefault, TopScope)

/**
 * [[rebindUsedNamespaces]] resolving against `inheritedScope` for bindings no longer reachable from
 * `elem`'s own chain (see [[usedPrefixBindings]] — GH-136 rule-level cf capture).
 */
private[ooxml] def rebindUsedNamespaces(
  elem: Elem,
  includeDefault: Boolean,
  inheritedScope: NamespaceBinding
): Elem =
  val used = usedPrefixBindings(elem, inheritedScope)
  val default = if includeDefault then usedDefaultNamespace(elem, inheritedScope) else None
  val cleaned = cleanNamespaces(elem)
  if used.isEmpty && default.isEmpty then cleaned
  else
    val base = default.fold(TopScope: NamespaceBinding)(NamespaceBinding(null, _, TopScope))
    val scope = used.sortBy(_._1).foldRight(base) { case ((prefix, uri), parent) =>
      NamespaceBinding(prefix, uri, parent)
    }
    cleaned.copy(scope = scope)

/**
 * Extend `base` with bindings for prefixes used by `children` but not bound on `base` — hoisting
 * locally-declared child bindings onto the regenerated worksheet root, the standard Excel layout
 * (GH-291). Missing prefixes are prepended in sorted order for deterministic output. A prefix
 * already bound on `base` (even to a different URI) is left untouched.
 */
private[ooxml] def hoistUsedBindings(
  base: NamespaceBinding,
  children: Seq[Elem]
): NamespaceBinding =
  children
    .flatMap(usedPrefixBindings)
    .distinctBy(_._1)
    .filterNot { case (prefix, _) => scopeHasPrefix(base, prefix) }
    .sortBy(_._1)
    .foldRight(base) { case ((prefix, uri), parent) => NamespaceBinding(prefix, uri, parent) }

/**
 * Ensure a single well-known prefix is bound on `scope` (no-op for unknown prefixes). Rows re-emit
 * `x14ac:dyDescent` as a raw qualified attribute outside the Elem-based collection, so
 * OoxmlWorksheet binds that prefix explicitly when any row carries the attribute (GH-291).
 */
private[worksheet] def ensureWellKnownPrefix(
  scope: NamespaceBinding,
  prefix: String
): NamespaceBinding =
  if scopeHasPrefix(scope, prefix) then scope
  else wellKnownNamespaces.get(prefix).fold(scope)(uri => NamespaceBinding(prefix, uri, scope))

// ===== Preserved inline worksheet elements (GH-232) =====
// Inline CT_Worksheet children that are listed in WorksheetReader.knownElements (so they are
// excluded from the `otherElements` catch-all) but have NO dedicated field on OoxmlWorksheet.
// Without capturing these, any modification of a sheet silently DROPS data validations, sheet
// protection, autofilters, hyperlinks, etc. They are captured into OoxmlWorksheet.preservedKnown
// and re-emitted at their correct OOXML schema positions (ECMA-376 18.3.1.99) by the groups below.
private[worksheet] val preservedAfterSheetData: Seq[String] =
  Seq(
    "sheetCalcPr",
    "sheetProtection",
    "protectedRanges",
    "scenarios",
    "autoFilter",
    "sortState",
    "dataConsolidate",
    "customSheetViews"
  )
private[worksheet] val preservedAfterMergeCells: Seq[String] = Seq("phoneticPr")
// GH-375: dataValidations graduated from this group to a dedicated modeled field on
// OoxmlWorksheet (emitted between conditionalFormatting and hyperlinks, its schema slot).
private[worksheet] val preservedAfterCondFmt: Seq[String] = Seq("hyperlinks")
private[worksheet] val preservedAfterCustomProps: Seq[String] =
  Seq("cellWatches", "ignoredErrors", "smartTags")
private[worksheet] val preservedAfterLegacyDrawing: Seq[String] = Seq("legacyDrawingHF")
private[worksheet] val preservedAfterControls: Seq[String] = Seq("webPublishItems")

/** Union of all inline labels preserved via OoxmlWorksheet.preservedKnown (used by the reader). */
private[ooxml] val preservedKnownLabels: Set[String] =
  (preservedAfterSheetData ++ preservedAfterMergeCells ++ preservedAfterCondFmt ++
    preservedAfterCustomProps ++ preservedAfterLegacyDrawing ++ preservedAfterControls).toSet

/**
 * All inline CT_Worksheet child labels the reader recognizes (excluded from the `otherElements`
 * verbatim catch-all). INVARIANT: every label here MUST be either modeled by a dedicated
 * OoxmlWorksheet field, regenerated (sheetData, mergeCells), OR captured in `preservedKnownLabels`.
 * A label that is none of these is silently dropped on modification — the GH-232 class of bug. The
 * invariant is enforced by WorksheetPreservationInvariantSpec.
 */
private[ooxml] val worksheetKnownElements: Set[String] = Set(
  // Modeled by a dedicated field or regenerated
  "sheetPr",
  "dimension",
  "sheetViews",
  "sheetFormatPr",
  "cols",
  "sheetData",
  "mergeCells",
  "conditionalFormatting",
  "printOptions",
  "rowBreaks",
  "colBreaks",
  "customProperties",
  "pageMargins",
  "pageSetup",
  "headerFooter",
  "drawing",
  "legacyDrawing",
  "picture",
  "oleObjects",
  "controls",
  "tableParts",
  "extLst",
  // Preserved via OoxmlWorksheet.preservedKnown (GH-232)
  "sheetCalcPr",
  "sheetProtection",
  "protectedRanges",
  "scenarios",
  "autoFilter",
  "sortState",
  "dataConsolidate",
  "customSheetViews",
  "phoneticPr",
  "dataValidations",
  "hyperlinks",
  "cellWatches",
  "ignoredErrors",
  "smartTags",
  "legacyDrawingHF",
  "webPublishItems"
)

/**
 * The full CT_Worksheet child sequence (ECMA-376 Part 1 §18.3.1.99, transitional sml.xsd) — the
 * canonical order table for the structural lint (GH-397). Includes members xl neither models nor
 * preserves (drawingHF); `worksheetKnownElements` must stay a subset of this set, enforced by
 * WorksheetPreservationInvariantSpec.
 */
private[ooxml] val worksheetCanonicalOrder: Vector[String] = Vector(
  "sheetPr",
  "dimension",
  "sheetViews",
  "sheetFormatPr",
  "cols",
  "sheetData",
  "sheetCalcPr",
  "sheetProtection",
  "protectedRanges",
  "scenarios",
  "autoFilter",
  "sortState",
  "dataConsolidate",
  "customSheetViews",
  "mergeCells",
  "phoneticPr",
  "conditionalFormatting",
  "dataValidations",
  "hyperlinks",
  "printOptions",
  "pageMargins",
  "pageSetup",
  "headerFooter",
  "rowBreaks",
  "colBreaks",
  "customProperties",
  "cellWatches",
  "ignoredErrors",
  "smartTags",
  "drawing",
  "legacyDrawing",
  "legacyDrawingHF",
  "drawingHF",
  "picture",
  "oleObjects",
  "controls",
  "webPublishItems",
  "tableParts",
  "extLst"
)

// ===== Hyperlink authoring (GH-235) =====
// Cell.hyperlink is the typed model. On write we emit a <hyperlinks> element (and, for external
// targets, sheet .rels relationships) so the model is no longer a silent no-op.

/**
 * A hyperlink to emit: its `ref` as written (`B7`, or a range such as `A1:A5`), target, whether
 * external (needs a rel), its rel id, and the tooltip/display a range hyperlink carries (#932).
 */
private[ooxml] case class HyperlinkEntry(
  ref: String,
  target: String,
  external: Boolean,
  relId: String,
  tooltip: Option[String] = None,
  display: Option[String] = None
)

/** External hyperlinks (URLs/mailto/file) need a relationship; others are internal `location`s. */
private[ooxml] def isExternalHyperlink(target: String): Boolean =
  target.contains("://") || target.startsWith("mailto:") || target.startsWith("file:")

/**
 * Collect a sheet's hyperlinks in deterministic order: cell links by cell ref, then the range
 * hyperlinks no source element writes (`fromSource`, see [[sourceRangeHyperlinks]]) in model order,
 * one entry per rectangle they still cover (#932). External targets get a stable relationship id
 * ("rIdHL{n}") used by BOTH the `<hyperlink r:id>` attribute and the sheet .rels, so the two agree
 * without explicit plumbing (GH-235).
 */
private[ooxml] def collectHyperlinks(
  sheet: Sheet,
  reservedIds: Set[String] = Set.empty,
  fromSource: Vector[RangeHyperlink] = Vector.empty
): Seq[HyperlinkEntry] =
  val ids = Iterator.from(1).map(i => s"rIdHL$i").filterNot(reservedIds)
  val cellLinks = sheet.cells.iterator.flatMap { cell =>
    cell.hyperlink.map { link =>
      val target = link.target
      val external = isExternalHyperlink(target)
      HyperlinkEntry(cell.ref.toA1, target, external, if external then ids.next() else "")
    }
  }.toVector
  // matched by identity in one set, not a scan per link: a sheet can hold a link per row (#931)
  val written = fromSource.iterator.map(_.identity).toSet
  val rangeLinks = sheet.rangeHyperlinks.iterator
    .filterNot(link => written.contains(link.identity))
    .flatMap { link =>
      val target = link.link.target
      val external = isExternalHyperlink(target)
      // the cells with their own link override the range there (#925)
      val own = sheet.cells
        .inRange(link.range)
        .filter(_.hyperlink.isDefined)
        .map(c => CellRange(c.ref, c.ref))
      val parts = RangeHyperlink.remaining(link.range, link.excluded ++ own)
      // one relationship serves every fragment of the link
      val relId = if external && parts.nonEmpty then ids.next() else ""
      parts.map { part =>
        val ref = fragmentRef(part, link.tooltip.isDefined || link.display.isDefined)
        HyperlinkEntry(ref, target, external, relId, link.tooltip, link.display)
      }
    }
    .toVector
  cellLinks ++ rangeLinks

/**
 * #952: the `ref` a fragment of a range link is written with. A one-cell part is written `A1`, as
 * Excel writes it, and reads back as a cell link to the same target. A link with a tooltip or a
 * display text keeps the `A1:A1` form: a cell link carries neither, so only the range form reads
 * them back.
 */
private def fragmentRef(part: CellRange, annotated: Boolean): String =
  if part.start == part.end && !annotated then part.start.toA1 else part.toA1

/**
 * Whether a one-cell fragment of the source `<hyperlink>` must keep the range form, because the
 * cell-link writer would not rebuild the element from its target alone (#952 review). A cell link
 * is written as `ref` plus an `r:id` when its target is external ([[isExternalHyperlink]]), else a
 * `location`. So the bare form is used only for an element holding nothing but `ref` and either an
 * `r:id` whose rel target is external, or a `location` that is not. A tooltip, a display text, a
 * `location` next to an `r:id`, a relative file target (`Book2.xlsx`) or any other attribute keeps
 * the range form.
 */
private def annotated(e: Elem, hyperlinkTargets: Map[String, String]): Boolean =
  val names = e.attributes.iterator.map {
    case a: PrefixedAttribute => s"${a.pre}:${a.key}"
    case a => a.key
  }.toSet - "ref"
  val rebuilt =
    if names == Set("location") then !isExternalHyperlink(e \@ "location")
    else
      names.size == 1 && names.exists(_.endsWith(":id")) &&
      hyperlinkTarget(e, hyperlinkTargets).exists(isExternalHyperlink)
  !rebuilt

/**
 * GH-235/GH-895: a sheet's hyperlink targets by rel id, from its rels of type
 * `XmlUtil.relTypeHyperlink`. The reader resolves `r:id`s through this map and the writer asks the
 * same map which preserved links the reader resolved; one definition keeps the two in step.
 */
private[ooxml] def hyperlinkTargets(
  rels: Seq[com.tjclp.xl.ooxml.Relationship]
): Map[String, String] =
  rels.filter(_.`type` == XmlUtil.relTypeHyperlink).map(r => r.id -> r.target).toMap

/**
 * GH-235/GH-895: the cell and target a `<hyperlink>` puts on the model, or None when the reader
 * leaves it unmodeled. The `ref` must be one cell, and the target is the `r:id`'s rel target
 * (`hyperlinkTargets`) or else a non-empty `location`. `XlsxReader` populates `Cell.hyperlink` with
 * it, and the writer treats exactly these links as the model's to write or drop, so the reader and
 * writer can never disagree about which preserved links a cell owns.
 */
private[ooxml] def modeledHyperlink(
  e: Elem,
  hyperlinkTargets: Map[String, String]
): Option[(ARef, String)] =
  for
    ref <- ARef.parse(e \@ "ref").toOption
    t <- hyperlinkTarget(e, hyperlinkTargets)
  yield ref -> t

/** The target a `<hyperlink>` names: its `r:id`'s hyperlink rel target, else its `location`. */
private def hyperlinkTarget(e: Elem, hyperlinkTargets: Map[String, String]): Option[String] =
  val rid = e.attributes.collectFirst { case a: PrefixedAttribute if a.key == "id" => a.value.text }
  rid.flatMap(hyperlinkTargets.get).orElse(Option(e \@ "location").filter(_.nonEmpty))

/**
 * #931: the range hyperlink a direct `<hyperlink>` child puts on the model: a `ref` that is a range
 * (`A1:A5`, or the `E2:E2` remnant a split writes) rather than one cell, with a target resolved
 * like [[modeledHyperlink]]'s. The reader fills `Sheet.rangeHyperlinks` with it and the writer
 * matches its source elements against the model through it, so the two share one rule.
 */
private[ooxml] def modeledRangeHyperlink(
  e: Elem,
  hyperlinkTargets: Map[String, String]
): Option[RangeHyperlink] =
  val ref = e \@ "ref"
  for
    _ <- Option.when(ARef.parse(ref).isLeft)(())
    range <- CellRange.parse(ref).toOption
    t <- hyperlinkTarget(e, hyperlinkTargets)
  yield RangeHyperlink(
    range,
    com.tjclp.xl.cells.Hyperlink(t),
    tooltip = Option(e \@ "tooltip").filter(_.nonEmpty),
    display = Option(e \@ "display").filter(_.nonEmpty)
  )

/**
 * #931: the range hyperlinks of a source `<hyperlinks>` element, from its direct children in
 * document order (the children the reader selects; links nested in `mc:AlternateContent` are not
 * modeled).
 */
private[ooxml] def sourceRangeHyperlinks(
  hyperlinks: Elem,
  hyperlinkTargets: Map[String, String]
): Vector[RangeHyperlink] =
  hyperlinks.child.iterator
    .collect {
      case e: Elem if e.label == "hyperlink" => modeledRangeHyperlink(e, hyperlinkTargets)
    }
    .flatten
    .toVector

/**
 * GH-895: the part of a preserved `<hyperlinks>` element the cell model does not own: a range `ref`
 * (`B7:C8`, which Excel writes for a link over a multi-cell selection) or a link whose target the
 * reader cannot resolve (an ISO Strict rel type, say). Those have no `Cell.hyperlink` and ride
 * through as preserved XML. None when nothing unmodeled is left.
 */
private[ooxml] def unmodeledHyperlinksElem(
  preserved: Elem,
  hyperlinkTargets: Map[String, String],
  sheet: Sheet
): Option[Elem] =
  // #931: the model's range links by identity, the first of equal ones winning (as a scan in model
  // order would), built once per write: a sheet can hold a link per row
  val models = sheet.rangeHyperlinks.iterator.foldLeft(Map.empty[RangeHyperlink, RangeHyperlink]) {
    (acc, link) => if acc.contains(link.identity) then acc else acc.updated(link.identity, link)
  }
  // a spreadsheetML hyperlink the model does not own: keep it, minus cells with an own link (#925)
  def unowned(e: Elem): Seq[Node] =
    if Option(e.prefix).isEmpty || preserved.getNamespace(e.prefix) == nsSpreadsheetML then
      CellRange
        .parse(e \@ "ref")
        .fold(_ => Seq(e), range => uncoveredHyperlinks(e, range, sheet, hyperlinkTargets))
    else Seq(e)
  // rebindUsedNamespaces puts descendant prefix bindings on the preserved subtree root.
  def keep(node: Node, direct: Boolean): Seq[Node] = node match
    // The reader selects direct hyperlink children by label, regardless of their prefix.
    case e: Elem if direct && e.label == "hyperlink" =>
      if modeledHyperlink(e, hyperlinkTargets).isDefined then Nil
      else
        modeledRangeHyperlink(e, hyperlinkTargets) match
          // #931: a direct range link is the model's: the matching entry says what it still
          // covers, and a link no entry matches was removed
          case Some(source) =>
            models.get(source).fold(Seq.empty[Node]) { model =>
              uncoveredHyperlinks(e, source.range, sheet, hyperlinkTargets).flatMap(
                withoutExcluded(_, model.excluded, hyperlinkTargets)
              )
            }
          case None => unowned(e)
    case e: Elem if e.label == "hyperlink" => unowned(e)
    case e: Elem
        if preserved.getNamespace(e.prefix) == XmlUtil.nsMarkupCompatibility &&
          (e.label == "AlternateContent" || e.label == "Choice" || e.label == "Fallback") =>
      Seq(e.copy(child = e.child.flatMap(keep(_, direct = false))))
    case other => Seq(other)

  val kept = preserved.child.flatMap(keep(_, direct = true))
  Option.when(kept.exists { case _: Elem => true; case _ => false })(preserved.copy(child = kept))

/**
 * #931: `fragment` (a copy of a source link) minus the parts a removal excluded. Unchanged when
 * nothing is excluded, so an unedited link keeps its exact source element.
 */
private def withoutExcluded(
  fragment: Elem,
  excluded: Vector[CellRange],
  hyperlinkTargets: Map[String, String]
): Seq[Elem] =
  if excluded.isEmpty then Seq(fragment)
  else
    CellRange
      .parse(fragment \@ "ref")
      .fold(
        _ => Seq(fragment),
        range =>
          val parts = RangeHyperlink.remaining(range, excluded)
          if parts == Vector(range) then Seq(fragment)
          else
            val keepRange = annotated(fragment, hyperlinkTargets)
            parts.map(part =>
              fragment % new UnprefixedAttribute("ref", fragmentRef(part, keepRange), Null)
            )
      )

/** Keep the source link on the cells for which the writer will not emit a model hyperlink. */
private def uncoveredHyperlinks(
  source: Elem,
  range: CellRange,
  sheet: Sheet,
  hyperlinkTargets: Map[String, String]
): Seq[Elem] =
  val overrides = sheet.cells.inRange(range).filter(_.hyperlink.isDefined).map(_.ref).buffered
  if !overrides.hasNext then Seq(source)
  else
    val fragments = Vector.newBuilder[Elem]
    val keepRange = annotated(source, hyperlinkTargets)
    val left = range.colStart.index0
    val right = range.colEnd.index0

    def keep(fromCol: Int, fromRow: Int, toCol: Int, toRow: Int): Unit =
      if fromCol <= toCol && fromRow <= toRow then
        val first = ARef.from0(fromCol, fromRow)
        val last = ARef.from0(toCol, toRow)
        // #952: a one-cell part is a bare E2, as Excel writes it (a cell link on reread), unless
        // the link carries a tooltip or display text only the range form reads back
        val ref = fragmentRef(CellRange(first, last), keepRange)
        fragments += source % new UnprefixedAttribute("ref", ref, Null)

    // inRange visits stored cells in row-major order. Emit full-width bands between edited rows
    // and horizontal runs within each edited row, even for a range spanning the whole sheet.
    var nextRow = range.rowStart.index0
    while overrides.hasNext do
      val row = overrides.head.row.index0
      keep(left, nextRow, right, row - 1)
      var nextCol = left
      while overrides.headOption.exists(_.row.index0 == row) do
        val col = overrides.next().col.index0
        keep(nextCol, row, col - 1, row)
        nextCol = col + 1
      keep(nextCol, row, right, row)
      nextRow = row + 1
    keep(left, nextRow, right, range.rowEnd.index0)
    fragments.result()

/** Preserved links may be nested, e.g. in both branches of mc:AlternateContent. */
private[ooxml] def hyperlinkRelIds(hyperlinks: Elem): Set[String] =
  hyperlinks.descendant_or_self.iterator
    .collect { case e: Elem => e }
    .flatMap { e =>
      e.attributes.iterator.collect { case a: PrefixedAttribute if a.key == "id" => a.value.text }
    }
    .toSet

/** Build a `<hyperlinks>` element from collected entries (GH-235), or None if empty. */
private[ooxml] def buildHyperlinksElem(entries: Seq[HyperlinkEntry]): Option[Elem] =
  if entries.isEmpty then None
  else
    val children = entries.map { e =>
      // GH-406: OOXML location wants no leading '#' — defense for targets that bypassed
      // Cell.withHyperlink (direct construction). External targets keep their fragments.
      // ref, then r:id or location, then the tooltip and display a range link carries (#932)
      val shown = e.display.fold(Null: MetaData)(d => new UnprefixedAttribute("display", d, Null))
      val tipped = e.tooltip.fold(shown)(t => new UnprefixedAttribute("tooltip", t, shown))
      val tail: MetaData =
        if e.external then new PrefixedAttribute("r", "id", e.relId, tipped)
        else new UnprefixedAttribute("location", e.target.stripPrefix("#"), tipped)
      val attrs = new UnprefixedAttribute("ref", e.ref, tail)
      Elem(null, "hyperlink", attrs, TopScope, minimizeEmpty = true)
    }
    // External entries use r:id — carry the binding so emission can hoist it (GH-291)
    val scope =
      if entries.exists(_.external) then NamespaceBinding("r", XmlUtil.nsRelationships, TopScope)
      else TopScope
    Some(Elem(null, "hyperlinks", Null, scope, minimizeEmpty = false, children*))

/**
 * Group consecutive columns with identical properties into spans.
 *
 * Excel's `<col>` element supports min/max attributes to apply the same properties to a range of
 * columns. This reduces file size by avoiding repeated `<col>` elements.
 *
 * @return
 *   Sequence of (minCol, maxCol, properties) tuples for span generation
 */
private[ooxml] def groupConsecutiveColumns(
  props: Map[Column, ColumnProperties]
): Seq[(Column, Column, ColumnProperties)] =
  if props.isEmpty then Seq.empty
  else
    props.toSeq
      .sortBy(_._1.index0)
      .foldLeft(Vector.empty[(Column, Column, ColumnProperties)]) { case (acc, (col, p)) =>
        acc.lastOption match
          case Some((minCol, maxCol, lastProps))
              if maxCol.index0 + 1 == col.index0 && lastProps == p =>
            // Extend current span
            acc.dropRight(1) :+ (minCol, col, p)
          case _ =>
            // Start new span
            acc :+ (col, col, p)
      }

/**
 * Build `<cols>` XML element from domain column properties.
 *
 * Generates OOXML-compliant column definitions: {{{<cols> <col min="1" max="3" width="15.5"
 * customWidth="1" hidden="1"/> </cols>}}}
 *
 * @return
 *   Some(cols element) if there are column properties, None otherwise
 */
private[ooxml] def buildColsElement(
  sheet: Sheet,
  styleRemapping: Map[Int, Int] = Map.empty
): Option[Elem] =
  val props = sheet.columnProperties
  if props.isEmpty then None
  else
    val spans = groupConsecutiveColumns(props)
    // GH-1004: Excel opens a <col> without width at width 0 (hidden), so an unsized one gets the
    // width an unsized column already has, without customWidth
    val unsizedWidth = SheetEdits.unsizedColumnFileWidth(sheet)
    val colElems = spans.map { case (minCol, maxCol, p) =>
      // Build attribute sequence (only include non-default values).
      // Attribute order matches Excel's own writer: min, max, width, style, customWidth, ...
      val attrs = Seq.newBuilder[(String, String)]
      attrs += ("min" -> (minCol.index0 + 1).toString) // OOXML is 1-based
      attrs += ("max" -> (maxCol.index0 + 1).toString)
      attrs += ("width" -> p.width.getOrElse(unsizedWidth).toString)
      // GH-445: column-default style, remapped from the sheet-local id to the workbook xf index
      // exactly like cell styleIds. Index 0 is the workbook default — omitted, same as cells.
      remappedStyleAttr(p.styleId, styleRemapping).foreach(s => attrs += ("style" -> s))
      // #869 review: an entry-widened width is not custom, so a later entry may widen it again
      if p.width.isDefined && p.customWidth then attrs += ("customWidth" -> "1")
      if p.hidden then attrs += ("hidden" -> "1")
      p.outlineLevel.foreach(l => attrs += ("outlineLevel" -> l.toString))
      if p.collapsed then attrs += ("collapsed" -> "1")

      XmlUtil.elemOrdered("col", attrs.result()*)( /* no children */ )
    }
    Some(XmlUtil.elem("cols")(colElems*))

/**
 * Remap a sheet-local [[StyleId]] to its workbook-level xf index for `<col style=>` / `<row s=>`
 * emission (GH-445). Returns None for the workbook default (index 0) or an unmapped id — the
 * attribute is omitted rather than written as a redundant "0", mirroring the cell path.
 */
private[ooxml] def remappedStyleAttr(
  styleId: Option[StyleId],
  styleRemapping: Map[Int, Int]
): Option[String] =
  styleId
    .map(sid => styleRemapping.getOrElse(sid.value, 0))
    .filter(_ > 0)
    .map(_.toString)

// ===== Sheet view authoring (GH-258) =====
// Shared by the DOM writer (OoxmlWorksheet) and the streaming writer (DirectSaxEmitter, GH-265)
// so freeze panes and view settings serialize identically on both paths.

/**
 * Build sheetViews XML from the modeled freeze pane and view settings (GH-258), overlaying any
 * preserved `<sheetViews>` element.
 *
 * The freeze pane override runs first (creating a minimal `<sheetViews><sheetView/></sheetViews>`
 * when needed), then view settings are merged onto the same `<sheetView>` element, so freeze panes
 * and view settings always share ONE sheetView.
 */
private[ooxml] def buildSheetViewsElem(
  existing: Option[Elem],
  freezeOverride: Option[FreezePane],
  viewSettings: Option[SheetView]
): Option[Elem] =
  applyViewSettingsOverride(applyFreezePaneOverride(existing, freezeOverride), viewSettings)

/**
 * Apply sheet view settings to sheetViews XML.
 *
 * When `None`, preserves existing sheetViews unchanged (passive default, mirroring freezePane).
 * When `Some(view)`, sets `showGridLines` ("1"/"0", always written so the setting round-trips),
 * `zoomScale` (written when defined, removed when None), and `tabSelected` (GH-372: overlaid when
 * defined, LEFT AS PRESERVED when None) on every `<sheetView>` element, creating a minimal
 * `<sheetViews><sheetView workbookViewId="0"/></sheetViews>` when absent. Unmodeled attributes
 * (rightToLeft, topLeftCell, view, workbookViewId, ...) are preserved.
 */
private def applyViewSettingsOverride(
  existing: Option[Elem],
  viewSettings: Option[SheetView]
): Option[Elem] =
  viewSettings match
    case None => existing
    case Some(view) =>
      val base = existing.getOrElse(
        XmlUtil.elem("sheetViews")(XmlUtil.elem("sheetView", "workbookViewId" -> "0")())
      )
      // Degenerate guard: a <sheetViews> without any <sheetView> child gets one appended
      val hasSheetView = base.child.exists {
        case e: Elem => e.label == "sheetView"
        case _ => false
      }
      val withView =
        if hasSheetView then base
        else base.copy(child = base.child :+ XmlUtil.elem("sheetView", "workbookViewId" -> "0")())
      val newChildren = withView.child.map {
        case e: Elem if e.label == "sheetView" => applyViewAttrs(e, view)
        case other => other
      }
      Some(withView.copy(child = newChildren))

/** Set the modeled view attributes on a single `<sheetView>` element. */
private def applyViewAttrs(sheetView: Elem, view: SheetView): Elem =
  // set-or-remove: the reader always models an in-range/legal source value for these, so a
  // None here means "not set" and any stale source attribute must go (the zoomScale precedent)
  def setOrRemove(e: Elem, name: String, value: Option[String]): Elem =
    value match
      case Some(v) => e % new UnprefixedAttribute(name, v, Null)
      case None => e.copy(attributes = e.attributes.remove(name))

  val withGrid = sheetView % new UnprefixedAttribute(
    "showGridLines",
    if view.showGridLines then "1" else "0",
    Null
  )
  val withZoom = setOrRemove(withGrid, "zoomScale", view.zoomScale.map(_.toString))
  // GH-446: view mode, per-mode zoom memories, and scroll position
  val withMode = setOrRemove(withZoom, "view", view.view)
  val withZoomNormal =
    setOrRemove(withMode, "zoomScaleNormal", view.zoomScaleNormal.map(_.toString))
  val withZoomLayout = setOrRemove(
    withZoomNormal,
    "zoomScaleSheetLayoutView",
    view.zoomScaleSheetLayoutView.map(_.toString)
  )
  val withPageLayout = setOrRemove(
    withZoomLayout,
    "zoomScalePageLayoutView",
    view.zoomScalePageLayoutView.map(_.toString)
  )
  val withTopLeft = setOrRemove(withPageLayout, "topLeftCell", view.topLeftCell.map(_.toA1))
  view.tabSelected match
    case Some(selected) =>
      withTopLeft % new UnprefixedAttribute("tabSelected", if selected then "1" else "0", Null)
    // Three-valued (GH-372): None means "not modeled" — a preserved tabSelected attribute
    // must ride through, so it is never removed here (unlike zoomScale, where the reader
    // always models an in-range source value)
    case None => withTopLeft

/**
 * Apply freeze pane override to sheetViews XML.
 *
 * When `freezeOverride` is `Some(FreezePane.At(ref))`, injects a `<pane>` element. When
 * `Some(FreezePane.Remove)`, strips `<pane>` from existing sheetViews. When `None`, preserves
 * existing sheetViews unchanged.
 */
private def applyFreezePaneOverride(
  existing: Option[Elem],
  freezeOverride: Option[FreezePane]
): Option[Elem] =
  freezeOverride match
    case None => existing
    case Some(FreezePane.Remove) =>
      existing.map { sv =>
        val newChildren = sv.child.map {
          case e: Elem if e.label == "sheetView" =>
            e.copy(child = e.child.filterNot {
              case c: Elem => c.label == "pane"
              case _ => false
            })
          case other => other
        }
        sv.copy(child = newChildren)
      }
    case Some(FreezePane.At(ref, scrolledTo)) =>
      val colSplit = ref.col.index0
      val rowSplit = ref.row.index0
      if colSplit == 0 && rowSplit == 0 then existing
      else
        val activePane = (colSplit > 0, rowSplit > 0) match
          case (true, true) => "bottomRight"
          case (false, true) => "bottomLeft"
          case (true, false) => "topRight"
          case _ => "bottomLeft"

        val paneAttrs: Vector[(String, String)] =
          (if colSplit > 0 then Vector("xSplit" -> colSplit.toString) else Vector.empty) ++
            (if rowSplit > 0 then Vector("ySplit" -> rowSplit.toString) else Vector.empty) ++
            Vector(
              // The OOXML topLeftCell attribute is the SCROLL target of the scrollable pane;
              // unscrolled panes point it at the freeze anchor (GH-382)
              "topLeftCell" -> scrolledTo.getOrElse(ref).toA1,
              "activePane" -> activePane,
              "state" -> "frozen"
            )

        val paneElem = XmlUtil.elem("pane", paneAttrs*)()

        // Inject pane into existing sheetViews or create new
        existing match
          case Some(sv) =>
            val newChildren = sv.child.map {
              case e: Elem if e.label == "sheetView" =>
                // Remove old pane, add new one at the beginning (before selection elements)
                val withoutPane = e.child.filterNot {
                  case c: Elem => c.label == "pane"
                  case _ => false
                }
                e.copy(child = paneElem +: withoutPane)
              case other => other
            }
            Some(sv.copy(child = newChildren))
          case None =>
            // Create minimal sheetViews from scratch
            val sheetView = XmlUtil.elem(
              "sheetView",
              "workbookViewId" -> "0"
            )(paneElem)
            Some(XmlUtil.elem("sheetViews")(sheetView))

// ===== Sheet-level autoFilter overlay (GH-429) =====

/**
 * Overlay the modeled [[AutoFilterState]] onto the preserved `<autoFilter>` element (the
 * FreezePane/tabColor/mergePageSetupElem precedent):
 *   - `None` → passthrough (the passive default; source XML rides verbatim)
 *   - `Ranged` → replace ONLY the `ref` attribute, all children (filterColumn/sortState) verbatim;
 *     identity fast-path when the source ref already parses to the same range (zero churn on
 *     untouched sheets); a fresh minimal `<autoFilter ref="..."/>` when no source exists
 *   - `Remove` → delete the element (a collapsed range must not resurrect the stale filter)
 */
private[ooxml] def mergeAutoFilterElem(
  existing: Option[Elem],
  state: Option[AutoFilterState]
): Option[Elem] =
  state match
    case None => existing
    case Some(AutoFilterState.Remove) => None
    case Some(f: AutoFilterState.Filtered) => Some(AutoFilterCodec.merge(existing, f))
    case Some(AutoFilterState.Ranged(range)) =>
      existing match
        case Some(e) if parseAutoFilterRef(e).contains(range) => Some(e)
        case Some(e) => Some(setOrRemoveAttr(e, "ref", Some(range.toA1)))
        case None => Some(XmlUtil.elem("autoFilter", "ref" -> range.toA1)())

/** Parse `@ref` as a range (single-cell promotes to 1×1, the parseSqref grammar). */
private[ooxml] def parseAutoFilterRef(e: Elem): Option[CellRange] =
  Option(e \@ "ref").filter(_.nonEmpty).flatMap { refText =>
    CellRange
      .parse(refText)
      .toOption
      .orElse(ARef.parse(refText).toOption.map(r => CellRange(r, r)))
  }

// ===== Sheet-default sizing (GH-426) =====

/**
 * Overlay the modeled sheet defaults (`Sheet.defaultColumnWidth` / `Sheet.defaultRowHeight` /
 * `Sheet.baseColumnWidth`) onto the preserved `<sheetFormatPr>` element (the mergePageSetupElem
 * precedent). Shared by both writer backends so the element serializes identically on the DOM and
 * streaming paths.
 *
 *   - both fields None → passthrough (the passive default: a sheet that never had the element and
 *     sets no defaults emits nothing; a preserved element rides verbatim)
 *   - a modeled value equal to the parsed source attribute leaves the element untouched (identity
 *     fast-path — zero churn when the reader populated the model from this very element)
 *   - a model-driven defaultRowHeight also sets customHeight="1" (ECMA-376 18.3.1.81: true when the
 *     default row height "has been manually set"), matching what Excel writes
 *   - a FRESH element authored for a width-only model backfills defaultRowHeight="15" (the
 *     Calibri-11 grid default) — CT_SheetFormatPr REQUIRES the attribute; preserved elements are
 *     never healed, only overlaid
 *
 * Unmodeled attributes (zeroHeight, thickTop/thickBottom, outlineLevelRow/Col, ...) ride through
 * untouched.
 */
private[ooxml] def mergeSheetFormatPrElem(
  existing: Option[Elem],
  defaultColumnWidth: Option[Double],
  defaultRowHeight: Option[Double],
  maxRowOutline: Int = 0,
  maxColOutline: Int = 0,
  baseColumnWidth: Option[Int] = None
): Option[Elem] =
  if defaultColumnWidth.isEmpty && defaultRowHeight.isEmpty && baseColumnWidth.isEmpty &&
    maxRowOutline == 0 && maxColOutline == 0
  then existing
  else
    def attrDouble(e: Elem, key: String): Option[Double] =
      Option(e \@ key).filter(_.nonEmpty).flatMap(_.toDoubleOption)
    val base = existing.getOrElse(XmlUtil.elem("sheetFormatPr")())
    // #869 review: baseColWidth, overlaid like defaultColWidth (same identity fast-path)
    val withBase =
      baseColumnWidth.filterNot(b => (base \@ "baseColWidth").toIntOption.contains(b)) match
        case Some(b) => setOrRemoveAttr(base, "baseColWidth", Some(b.toString))
        case None => base
    val withWidth =
      defaultColumnWidth.filterNot(attrDouble(withBase, "defaultColWidth").contains) match
        case Some(w) => setOrRemoveAttr(withBase, "defaultColWidth", Some(w.toString))
        case None => withBase
    val withHeight =
      defaultRowHeight.filterNot(attrDouble(withWidth, "defaultRowHeight").contains) match
        case Some(h) =>
          setOrRemoveAttr(
            setOrRemoveAttr(withWidth, "defaultRowHeight", Some(h.toString)),
            "customHeight",
            Some("1")
          )
        case None => withWidth
    // GH-448: the outline summary attributes Excel stamps when any row/col carries an
    // outlineLevel. Set-or-remove: the reader models outline levels on every row/col, so the
    // recomputed max IS ground truth — after an ungroup the stale summary attr must go too.
    val withRowOutline = setOrRemoveAttr(
      withHeight,
      "outlineLevelRow",
      Option.when(maxRowOutline > 0)(maxRowOutline.toString)
    )
    val withColOutline = setOrRemoveAttr(
      withRowOutline,
      "outlineLevelCol",
      Option.when(maxColOutline > 0)(maxColOutline.toString)
    )
    val withRequiredHeight =
      if existing.isEmpty && (withColOutline \@ "defaultRowHeight").isEmpty then
        setOrRemoveAttr(withColOutline, "defaultRowHeight", Some("15"))
      else withColOutline
    Some(
      if existing.isEmpty && baseColumnWidth.isDefined then
        XmlUtil.elemOrdered(
          "sheetFormatPr",
          withRequiredHeight.attributes.asAttrMap.toVector.sortBy(_._1)*
        )()
      else withRequiredHeight
    )

/** Max row/col outline levels of a sheet's domain properties (0 = no outlining) — GH-448. */
private[ooxml] def sheetOutlineMaxes(sheet: Sheet): (Int, Int) =
  val rowMax = sheet.rowProperties.values.flatMap(_.outlineLevel).maxOption.getOrElse(0)
  val colMax = sheet.columnProperties.values.flatMap(_.outlineLevel).maxOption.getOrElse(0)
  (rowMax, colMax)

// ===== Print setup authoring (GH-259, GH-266) =====
// PageSetup is the typed model for <pageMargins>, <pageSetup>, <headerFooter>, and the
// sheetPr/pageSetUpPr fitToPage flag. The merge helpers below overlay the modeled fields onto any
// preserved source XML so unmodeled attributes (printer r:id, scaleWithDoc, ...)
// survive a rewrite.

/** Replace or remove an unprefixed attribute on an element (deterministic for a given input). */
private def setOrRemoveAttr(e: Elem, key: String, value: Option[String]): Elem =
  value match
    case Some(v) => e % new UnprefixedAttribute(key, v, Null)
    case None => e.copy(attributes = e.attributes.remove(key))

/**
 * Build a `<pageMargins>` element from the domain margins, or None when not set.
 *
 * All six attributes are required by the schema (CT_PageMargins), so the element is fully modeled
 * and regenerated rather than merged.
 */
private[ooxml] def buildPageMarginsElem(pageSetup: Option[PageSetup]): Option[Elem] =
  pageSetup.flatMap(_.margins).map { m =>
    XmlUtil.elem(
      "pageMargins",
      "left" -> m.left.toString,
      "right" -> m.right.toString,
      "top" -> m.top.toString,
      "bottom" -> m.bottom.toString,
      "header" -> m.header.toString,
      "footer" -> m.footer.toString
    )()
  }

private def printFlag(existing: Option[Elem], name: String): Option[Boolean] =
  existing.flatMap(_.attribute(name)).map(_.text).collect {
    case "1" | "true" => true
    case "0" | "false" => false
  }

private[ooxml] def parsePrintOptions(existing: Option[Elem]): PrintOptions =
  def flag(name: String): Option[Boolean] = printFlag(existing, name)
  PrintOptions(
    // Both flags must permit printing. The schema default for gridLinesSet is true.
    if flag("gridLinesSet").contains(false) then Some(false) else flag("gridLines"),
    flag("headings"),
    flag("horizontalCentered"),
    flag("verticalCentered")
  )

/** Keep the source spelling (true vs 1) on untouched flags and preserve printer extensions. */
private[ooxml] def mergePrintOptionsElem(
  existing: Option[Elem],
  pageSetup: Option[PageSetup]
): Option[Elem] =
  pageSetup match
    case None => existing
    case Some(ps) =>
      val old = parsePrintOptions(existing)
      val next = ps.printOptions
      val flags = Seq(
        ("gridLines", old.gridLines, next.gridLines),
        ("headings", old.headings, next.headings),
        ("horizontalCentered", old.horizontalCentered, next.horizontalCentered),
        ("verticalCentered", old.verticalCentered, next.verticalCentered)
      )
      flags.foldLeft(existing) {
        case (elem, (key, previous, Some(value))) if !previous.contains(value) =>
          val base = elem.getOrElse(XmlUtil.elem("printOptions")())
          val updated = setOrRemoveAttr(base, key, Some(if value then "1" else "0"))
          // Only an effective change to enabled should lift a source veto. A no-op must
          // preserve both original attributes, even gridLines="1" with gridLinesSet="0".
          if key == "gridLines" && value && printFlag(existing, "gridLinesSet").contains(false) then
            Some(setOrRemoveAttr(updated, "gridLinesSet", Some("1")))
          else Some(updated)
        case (elem, _) => elem
      }

/**
 * Merge the modeled `<pageSetup>` attributes into the preserved element, keeping unmodeled
 * attributes (r:id, dpi, ...) intact.
 *
 * Default-valued fields remove their attribute (the OOXML defaults match), so parse-then-merge of
 * an untouched sheet is an identity. When nothing is preserved and every modeled field is at its
 * default, no element is emitted.
 */
private[ooxml] def mergePageSetupElem(
  existing: Option[Elem],
  pageSetup: Option[PageSetup]
): Option[Elem] =
  pageSetup match
    case None => existing
    case Some(ps) =>
      val base = existing.getOrElse(XmlUtil.elem("pageSetup")())
      val overrides: Seq[(String, Option[String])] = Seq(
        "scale" -> Some(ps.scale.toString).filter(_ => ps.scale != 100),
        "orientation" -> ps.orientation,
        "fitToWidth" -> ps.fitToWidth.map(_.toString),
        "fitToHeight" -> ps.fitToHeight.map(_.toString)
      )
      val withPaper = ps.paperSize match
        case Some(size)
            if !base.attribute("paperSize").flatMap(_.text.toIntOption).contains(size.code) =>
          setOrRemoveAttr(base, "paperSize", Some(size.code.toString))
        case _ => base
      val updated = overrides.foldLeft(withPaper) { case (e, (key, value)) =>
        setOrRemoveAttr(e, key, value)
      }
      if existing.isEmpty && updated.attributes == Null then None else Some(updated)

/** CT_HeaderFooter child labels in schema sequence order (ECMA-376 18.3.1.46). */
private val headerFooterPartLabels: Seq[String] =
  Seq("oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter")

/**
 * Merge the modeled header/footer into the preserved `<headerFooter>` element. All six page parts
 * (odd/even/first × header/footer) plus the differentOddEven/differentFirst flags are modeled
 * (GH-266); remaining unmodeled bits (scaleWithDoc/alignWithMargins attributes, foreign children)
 * stay intact. `headerFooter = None` preserves the source element verbatim; `Some(HeaderFooter())`
 * actively clears all modeled parts.
 */
private[ooxml] def mergeHeaderFooterElem(
  existing: Option[Elem],
  pageSetup: Option[PageSetup]
): Option[Elem] =
  pageSetup.flatMap(_.headerFooter) match
    case None => existing
    case Some(hf) =>
      val base = existing.getOrElse(XmlUtil.elem("headerFooter")())
      val unmodeled = base.child.filterNot {
        case e: Elem => headerFooterPartLabels.contains(e.label)
        case _ => false
      }
      val parts: Seq[Option[String]] = Seq(
        hf.oddHeader,
        hf.oddFooter,
        hf.evenHeader,
        hf.evenFooter,
        hf.firstHeader,
        hf.firstFooter
      )
      // CT_HeaderFooter children precede any foreign content — prepend in schema order
      val partElems: Seq[Node] = headerFooterPartLabels.zip(parts).flatMap { (label, text) =>
        text.map(t => XmlUtil.elem(label)(Text(t)))
      }
      val flagged = Seq(
        "differentOddEven" -> Option.when(hf.differentOddEven)("1"),
        "differentFirst" -> Option.when(hf.differentFirst)("1")
      ).foldLeft(base.copy(child = partElems ++ unmodeled)) { case (e, (key, value)) =>
        setOrRemoveAttr(e, key, value)
      }
      if flagged.child.isEmpty && flagged.attributes == Null then None else Some(flagged)

/**
 * Reconcile `<sheetPr>` with the model: the pageSetUpPr fitToPage flag (GH-266, GH-284 — Excel
 * ignores pageSetup's fitToWidth/fitToHeight without it) and the tab color (GH-358).
 *
 * `PageSetup.fitToPage` is a write-only tri-state (GH-284):
 *   - Some(true): force the flag (even without fitTo* fields)
 *   - Some(false): actively strip the flag from preserved sheetPr — pageSetUpPr is dropped when
 *     nothing else remains on it, and sheetPr itself when that leaves it empty; unrelated sheetPr
 *     content (codeName, tabColor, outlinePr, ...) always survives
 *   - None: derive — ensure the flag when fitToWidth/fitToHeight are modeled, otherwise the
 *     preserved element rides through verbatim. Absence of the model fields is not evidence the
 *     source flag should be cleared (fitToWidth/fitToHeight default to 1 in OOXML, so a bare flag
 *     without pageSetup attributes is still meaningful).
 *
 * `tabColor` overlays a `<tabColor>` child when Some (replacing an existing one in place,
 * PREPENDING otherwise — tabColor is FIRST in the CT_SheetPr child sequence, unlike pageSetUpPr
 * which is last; misplacing it makes Excel show a repair prompt) and leaves the preserved sheetPr
 * untouched when None (preserve-if-None, the viewSettings precedent).
 */
private[ooxml] def mergeSheetPrElem(
  existing: Option[Elem],
  pageSetup: Option[PageSetup],
  tabColor: Option[Color]
): Option[Elem] =
  val derivedFit = pageSetup.exists(ps => ps.fitToWidth.isDefined || ps.fitToHeight.isDefined)
  val withFit = pageSetup.flatMap(_.fitToPage) match
    case Some(false) => stripFitToPage(existing)
    case Some(true) => ensureFitToPage(existing)
    case None => if derivedFit then ensureFitToPage(existing) else existing
  applyTabColor(withFit, tabColor)

/** Overlay the modeled tab color onto sheetPr (GH-358); None preserves the input untouched. */
private def applyTabColor(existing: Option[Elem], tabColor: Option[Color]): Option[Elem] =
  tabColor match
    case None => existing
    case Some(color) =>
      // Theme colors keep their theme/tint attrs (DxfCodec.colorToXml), relabeled per the
      // fgColor/bgColor pattern
      val colorElem = DxfCodec.colorToXml(color).copy(label = "tabColor")
      val base = existing.getOrElse(XmlUtil.elem("sheetPr")())
      val hasTabColor = base.child.exists {
        case e: Elem => e.label == "tabColor"
        case _ => false
      }
      val children =
        if hasTabColor then
          base.child.map {
            case e: Elem if e.label == "tabColor" => colorElem
            case other => other
          }
        // CT_SheetPr's child sequence STARTS with tabColor — prepend (pageSetUpPr appends)
        else colorElem +: base.child
      Some(base.copy(child = children))

/** Set fitToPage="1", creating sheetPr/pageSetUpPr as needed (GH-266 behavior). */
private def ensureFitToPage(existing: Option[Elem]): Option[Elem] =
  val base = existing.getOrElse(XmlUtil.elem("sheetPr")())
  val hasPageSetUpPr = base.child.exists {
    case e: Elem => e.label == "pageSetUpPr"
    case _ => false
  }
  val children =
    if hasPageSetUpPr then
      base.child.map {
        case e: Elem if e.label == "pageSetUpPr" =>
          e % new UnprefixedAttribute("fitToPage", "1", Null)
        case other => other
      }
    // CT_SheetPr's child sequence ends with pageSetUpPr — appending keeps schema order
    else base.child :+ XmlUtil.elem("pageSetUpPr", "fitToPage" -> "1")()
  Some(base.copy(child = children))

/**
 * Remove the fitToPage attribute from a preserved sheetPr (GH-284 clear path), dropping elements
 * that the removal leaves empty. Nothing preserved means nothing to strip.
 */
private def stripFitToPage(existing: Option[Elem]): Option[Elem] =
  existing.flatMap { base =>
    val children = base.child.flatMap {
      case e: Elem if e.label == "pageSetUpPr" =>
        val stripped = e.copy(attributes = e.attributes.remove("fitToPage"))
        // Drop a pageSetUpPr that carries nothing else (no attributes, no children)
        if stripped.attributes == Null && stripped.child.isEmpty then None else Some(stripped)
      case other => Some(other)
    }
    val result = base.copy(child = children)
    if result.child.isEmpty && result.attributes == Null then None else Some(result)
  }

/**
 * Apply domain RowProperties to an OoxmlRow.
 *
 * The domain entry is authoritative for every attribute the reader models into `RowProperties`
 * (GH-558): `s`/`customFormat` (the GH-445 styleId, remapped like cell styleIds — the workbook
 * default xf 0 is omitted exactly as for cells), `ht`/`customHeight`, `hidden`, `outlineLevel` and
 * `collapsed`. `None`/`false` actively clears: a source row that carried a modelled attribute the
 * domain no longer has at this index loses it, which is what lets a structural shift leave nothing
 * behind at the old index (and lets a caller unhide / uncollapse / unstyle a row). Unmodelled row
 * metadata (`spans`, `thickBot`, `thickTop`, `x14ac:dyDescent`) is untouched by the copy.
 */
private[ooxml] def applyDomainRowProps(
  row: OoxmlRow,
  props: RowProperties,
  styleRemapping: Map[Int, Int] = Map.empty
): OoxmlRow =
  val remappedStyle =
    props.styleId.map(sid => styleRemapping.getOrElse(sid.value, 0)).filter(_ > 0)
  row.copy(
    style = remappedStyle,
    customFormat = remappedStyle.isDefined,
    height = props.height,
    customHeight = props.height.isDefined,
    hidden = props.hidden,
    outlineLevel = props.outlineLevel,
    collapsed = props.collapsed
  )
