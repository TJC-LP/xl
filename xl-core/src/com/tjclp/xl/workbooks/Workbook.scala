package com.tjclp.xl.workbooks

import com.tjclp.xl.context.SourceContext
import com.tjclp.xl.addressing.{RefType, SheetName}
import com.tjclp.xl.cells.Cell
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ops.{Edit, FormulaSupport, Scope}
import com.tjclp.xl.sheets.Sheet

/**
 * An Excel workbook containing multiple sheets.
 *
 * Immutable design with efficient persistent data structures.
 */
final case class Workbook(
  sheets: Vector[Sheet] = Vector.empty,
  metadata: WorkbookMetadata = WorkbookMetadata(),
  activeSheetIndex: Int = 0,
  sourceContext: Option[SourceContext] = None
):

  /** Get sheet by index */
  def apply(index: Int): XLResult[Sheet] =
    if index >= 0 && index < sheets.size then Right(sheets(index))
    else Left(XLError.OutOfBounds(s"sheet[$index]", s"Valid range: 0 to ${sheets.size - 1}"))

  /**
   * Get sheet by name, matched as Excel matches a reference's sheet qualifier (#752): the exact
   * spelling first, else the one sheet whose name is equal ignoring case, so `data` reads the tab
   * `Data`. A name that folds onto two tabs differing only by case and spells neither is
   * [[XLError.InvalidReference]] ([[SheetName.indexIn]]).
   */
  def apply(name: SheetName): XLResult[Sheet] =
    sheetIndexOf(name).map(sheets(_))

  /** The position of the sheet `name` resolves to under [[apply]]'s rule. */
  private[xl] def sheetIndexOf(name: SheetName): XLResult[Int] =
    sheets.indexWhere(_.name == name) match
      case -1 => SheetName.indexIn(sheets.map(_.name), name)
      case exact => Right(exact)

  /**
   * Get sheet by name string.
   *
   * When called with a string literal, the name format is validated at compile time. Invalid
   * literals like "Invalid:Name" fail to compile. Runtime strings are validated at runtime.
   *
   * Always returns XLResult[Sheet] since sheet existence is runtime-dependent.
   */
  @annotation.targetName("applyByString")
  transparent inline def apply(inline name: String): XLResult[Sheet] =
    ${ com.tjclp.xl.macros.WorkbookMacros.applyImpl('{ this }, 'name) }

  /**
   * Access cell(s) using unified reference type.
   *
   * For qualified refs (Sales!A1), looks up sheet first. For unqualified refs (A1), returns error
   * since workbook needs sheet qualification.
   *
   * Returns Cell for single refs, Iterable[Cell] for ranges.
   */
  @annotation.targetName("applyRefType")
  def apply(ref: RefType): XLResult[Cell | Iterable[Cell]] =
    ref match
      case RefType.Cell(_) | RefType.Range(_) =>
        Left(
          XLError.InvalidReference("Workbook access requires sheet-qualified ref (e.g., Sales!A1)")
        )
      case RefType.QualifiedCell(sheetName, cellRef) =>
        apply(sheetName).map(sheet => sheet(cellRef))
      case RefType.QualifiedRange(sheetName, range) =>
        apply(sheetName).map(sheet => sheet.getRange(range))

  /**
   * Adopt an unchanged sheet from `from` without silently rebinding external-workbook ordinals
   * (GH-526). Unlike [[put]], this is an add-only, fallible preservation guard. The sheet must be a
   * member of the supplied source workbook, compared by value including styles and properties.
   *
   * This first slice accepts source-free, fully modeled sheets with no external ordinal formulas,
   * tables, drawings, conditional formats or validations. Source and destination must share the
   * same effective default font and theme palette; mismatches are refused. Foreign source-backed
   * sheets are refused: their opaque parts and workbook-scoped style context cannot yet be migrated
   * safely. Names are compared case-insensitively and collisions are refused. An identical
   * source/destination workbook is a no-op only after membership validation; edited sheets are
   * never discarded.
   *
   * The sheet's visibility in `from` (hidden or veryHidden) is carried to the destination; a hidden
   * sheet is refused if the destination would then have no visible sheet.
   *
   * `from` is trusted caller input: every check reads it as supplied, and a [[Sheet]] carries no
   * record of the file it came from. Pass the workbook the sheet was actually read from. Wrapping a
   * loaded sheet in a fresh `Workbook(sheet)` hides its source context, default font and theme, so
   * the guard cannot refuse it.
   *
   * No formula/name rewriting, link-table merging or cached-value materialization is performed.
   * Ordinary formula dependencies remain the caller's responsibility. Raw put/update are unchanged.
   */
  def adopt(sheet: Sheet, from: Workbook): XLResult[Workbook] =
    SheetAdoption.adopt(this, sheet, from)

  /**
   * Put sheet (add-or-replace by name).
   *
   * If a sheet with the same name exists, replaces it in-place and marks as modified for surgical
   * writes. Otherwise, adds at end. This is the preferred method for adding/updating sheets.
   *
   * This operation is infallible - it always succeeds for valid Sheet inputs.
   *
   * Example:
   * {{{
   * val sales = Sheet("Sales").put(ref"A1" -> "Revenue")
   * val wb2 = wb.put(sales)  // Add or replace "Sales" sheet
   * }}}
   */
  def put(sheet: Sheet): Workbook =
    sheets.indexWhere(_.name == sheet.name) match
      case -1 =>
        // Sheet doesn't exist → add at end and mark metadata as modified (workbook.xml changes)
        val updatedContext = sourceContext.map(_.markMetadataModified)
        copy(sheets = sheets :+ sheet, sourceContext = updatedContext)
      case index =>
        // Sheet exists → replace in-place and track modification
        val updatedContext = sourceContext.map(_.markSheetModified(index))
        copy(sheets = sheets.updated(index, sheet), sourceContext = updatedContext)

  /**
   * Put sheet with explicit name (rename if needed, then add-or-replace).
   *
   * Useful for renaming sheets during updates.
   */
  def put(name: SheetName, sheet: Sheet): Workbook =
    put(sheet.copy(name = name))

  /**
   * Put sheet with explicit name (string variant).
   *
   * When called with a string literal, the name format is validated at compile time and returns
   * Workbook directly. Invalid literals like "Invalid:Name" fail to compile. Runtime strings return
   * XLResult[Workbook].
   */
  @annotation.targetName("putWithStringName")
  transparent inline def put(inline name: String, sheet: Sheet): Workbook | XLResult[Workbook] =
    ${ com.tjclp.xl.macros.WorkbookMacros.putStringNameImpl('{ this }, 'name, 'sheet) }

  /**
   * Put multiple sheets (batch operation).
   *
   * Adds or replaces each sheet by name. This operation is infallible since each individual put is
   * infallible.
   *
   * Example:
   * {{{
   * val updated = wb.put(Sheet("Sales"), Sheet("Marketing"), Sheet("Finance"))
   * }}}
   */
  def put(firstSheet: Sheet, restSheets: Sheet*): Workbook =
    (firstSheet +: restSheets).foldLeft(this) { (acc, sheet) =>
      acc.put(sheet)
    }

  /**
   * Whether a sheet other than `except` already carries `name` — compared the way Excel compares
   * sheet names, case-insensitively: a book with tabs `S` and `s` is one Excel refuses to open
   * cleanly, and a formula naming `s` resolves against `S`.
   */
  private def hasSheetNamed(name: SheetName, except: Option[SheetName] = None): Boolean =
    sheets.exists(s => !except.contains(s.name) && s.name.value.equalsIgnoreCase(name.value))

  /** Remove sheet by name (preferred method), matched by [[apply]]'s rule (#752). */
  def remove(name: SheetName): XLResult[Workbook] =
    sheetIndexOf(name).flatMap(removeAt)

  /**
   * Remove sheet by name (string variant).
   *
   * When called with a string literal, the name format is validated at compile time. Invalid
   * literals fail to compile. Always returns XLResult since sheet existence is runtime-dependent.
   */
  @annotation.targetName("removeByString")
  transparent inline def remove(inline name: String): XLResult[Workbook] =
    ${ com.tjclp.xl.macros.WorkbookMacros.removeImpl('{ this }, 'name) }

  /** Remove sheet by index (Excel requires at least one sheet to remain). */
  def removeAt(index: Int): XLResult[Workbook] =
    // Validation: Excel workbooks must have at least one sheet
    if sheets.size <= 1 then Left(XLError.InvalidWorkbook("Cannot remove last sheet"))
    else if index >= 0 && index < sheets.size then
      val newSheets = sheets.patch(index, Nil, 1)
      val newActiveIndex =
        if activeSheetIndex >= newSheets.size then newSheets.size - 1 else activeSheetIndex
      // GH-315: the deleted NAME drops out of the identity-keyed source mappings, so a later
      // sheet reusing the name carries no stale source identity.
      val updatedContext = sourceContext.map(_.markSheetDeleted(index, sheets(index).name))
      // GH-434: localSheetId is positional — names above the removal shift down, names scoped
      // to the removed sheet leave the workbook with it (Excel's delete-sheet semantics).
      val remapped = remapDefinedNameScopes(i =>
        if i == index then None
        else if i > index then Some(i - 1)
        else Some(i)
      )
      Right(
        copy(
          sheets = newSheets,
          metadata = remapped,
          activeSheetIndex = newActiveIndex,
          sourceContext = updatedContext
        )
      )
    else Left(XLError.OutOfBounds(s"sheet[$index]", s"Valid range: 0 to ${sheets.size - 1}"))

  /**
   * Rename sheet (marks both sheet and metadata as modified).
   *
   * Typed-chart data references (`DataRef.sheet` / `SeriesName.FromCell.sheet`) matching the old
   * name are remapped across ALL sheets (GH-222) — Excel tracks renames in chart sources. Preserved
   * chart fragments and formula strings are NOT remapped (existing limitation, documented).
   *
   * The new name is refused as [[XLError.DuplicateSheet]] when ANOTHER sheet already carries it in
   * any case (Excel sheet names are case-insensitive: renaming `T` to `s` beside `S` would write
   * two tabs Excel treats as one, and `=s!A1` would resolve against `S`). Renaming a sheet to a
   * different spelling of its own name (`Data` to `DATA`) is a plain rename. `oldName` is matched
   * by [[apply]]'s rule (#752), so `rename("data", ...)` renames the tab `Data`.
   */
  def rename(oldName: SheetName, newName: SheetName): XLResult[Workbook] =
    sheetIndexOf(oldName).flatMap { index =>
      val tab = sheets(index).name
      if hasSheetNamed(newName, except = Some(tab)) then Left(XLError.DuplicateSheet(newName.value))
      else
        val updated = sheets(index).copy(name = newName)
        val renamedSheets = sheets
          .updated(index, updated)
          .map(Workbook.remapChartSheetName(_, tab, newName))
        // Mark both: metadata (workbook.xml has sheet names) AND sheet (to regenerate styles).
        // GH-315: the identity-keyed source mappings follow the rename, so the renamed sheet
        // keeps its source comment/drawing/worksheet parts.
        val updatedContext = sourceContext.map(
          _.markSheetModified(index).markMetadataModified.markSheetRenamed(tab, newName)
        )
        Right(copy(sheets = renamedSheets, sourceContext = updatedContext))
    }

  /**
   * Apply `edits` (ADR-017 §2.12) under no default sheet: a qualified target names its sheet, an
   * unqualified one resolves to the only sheet of a single-sheet book and otherwise fails
   * `SheetRequired`. Fail-fast and all-or-nothing — `Left(EditFailed(i, op, cause))` names the
   * 1-based position that failed and this workbook is untouched. Needs a [[FormulaSupport]]: the
   * scripting prelude and `import com.tjclp.xl.{*, given}` (with xl-evaluator) provide the
   * evaluator's; `FormulaSupport.textOnly` refuses the edits that rewrite formulas.
   */
  def edit(edits: Edit*)(using FormulaSupport): XLResult[Workbook] =
    Edit.applyAll(this, edits.toVector, Scope.none).map(_.workbook)

  /** [[edit]] with `defaultSheet` as the sheet of every unqualified target (the CLI's `-s`). */
  def editIn(defaultSheet: SheetName)(edits: Edit*)(using FormulaSupport): XLResult[Workbook] =
    Edit.applyAll(this, edits.toVector, Scope.of(defaultSheet)).map(_.workbook)

  /**
   * Update sheet by applying a function to it.
   *
   * Convenience method for modify-in-place pattern. Extracts sheet, applies function, puts back.
   *
   * Example:
   * {{{
   * workbook.update("Sales", _.put(ref"A1" -> "Revenue"))
   * }}}
   */
  def update(name: SheetName, f: Sheet => Sheet): XLResult[Workbook] =
    sheetIndexOf(name).flatMap(updateAt(_, f))

  /**
   * Update sheet by applying a function (string variant).
   *
   * When called with a string literal, the name format is validated at compile time. Invalid
   * literals fail to compile. Always returns XLResult since sheet existence is runtime-dependent.
   */
  @annotation.targetName("updateByString")
  transparent inline def update(inline name: String, f: Sheet => Sheet): XLResult[Workbook] =
    ${ com.tjclp.xl.macros.WorkbookMacros.updateImpl('{ this }, 'name, 'f) }

  /**
   * Update the named sheet, or create it by applying f to a fresh empty sheet when absent.
   *
   * The total counterpart of `update`, parallel to `put`'s add-or-replace semantics: totality comes
   * from create-on-missing. On a malformed book with ambiguous case-only twins, it leaves the
   * workbook unchanged. Use the exact spelling to select a twin or [[update]] for a diagnostic.
   *
   * Example:
   * {{{
   * wb.upsert(SheetName.unsafe("Summary"), _.put(ref"A1" -> "Total"))  // creates Summary if absent
   * }}}
   *
   * The sheet is matched by [[apply]]'s rule (#752), so `upsert("data", f)` updates the tab `Data`
   * rather than adding a tab Excel would treat as the same name.
   */
  def upsert(name: SheetName, f: Sheet => Sheet): Workbook =
    sheetIndexOf(name) match
      case Left(_: XLError.SheetNotFound) => put(f(Sheet(name)))
      case Left(_) => this
      case Right(idx) =>
        val updatedContext = sourceContext.map(_.markSheetModified(idx))
        copy(sheets = sheets.updated(idx, f(sheets(idx))), sourceContext = updatedContext)

  /**
   * Upsert by name (string variant).
   *
   * When called with a string literal, the name format is validated at compile time and returns
   * Workbook directly (the operation itself is total). Runtime strings return XLResult[Workbook]
   * because the name format is runtime-dependent.
   */
  @annotation.targetName("upsertByString")
  transparent inline def upsert(
    inline name: String,
    f: Sheet => Sheet
  ): Workbook | XLResult[Workbook] =
    ${ com.tjclp.xl.macros.WorkbookMacros.upsertImpl('{ this }, 'name, 'f) }

  /** Update sheet by index while tracking modification state. */
  def updateAt(idx: Int, f: Sheet => Sheet): XLResult[Workbook] =
    if idx < 0 || idx >= sheets.size then
      Left(XLError.OutOfBounds(s"sheet[$idx]", s"Valid range: 0 to ${sheets.size - 1}"))
    else
      val updatedSheet = f(sheets(idx))
      val newSheets = sheets.updated(idx, updatedSheet)
      val updatedContext = sourceContext.map(_.markSheetModified(idx))
      Right(copy(sheets = newSheets, sourceContext = updatedContext))

  /** Delete sheet by name ([[apply]]'s rule, #752) while tracking modification state. */
  def delete(name: SheetName): XLResult[Workbook] =
    sheetIndexOf(name).flatMap(removeAt)

  /**
   * Delete sheet by name (string variant).
   *
   * When called with a string literal, the name format is validated at compile time. Invalid
   * literals fail to compile. Always returns XLResult since sheet existence is runtime-dependent.
   */
  @annotation.targetName("deleteByString")
  transparent inline def delete(inline name: String): XLResult[Workbook] =
    ${ com.tjclp.xl.macros.WorkbookMacros.deleteImpl('{ this }, 'name) }

  /** Reorder sheets to the provided order while tracking modifications. */
  def reorder(newOrder: Vector[SheetName]): XLResult[Workbook] =
    if newOrder.size != sheets.size || newOrder.toSet != sheets.map(_.name).toSet then
      Left(XLError.InvalidWorkbook("Sheet names must match existing set"))
    else
      val nameToSheet = sheets.map(sheet => sheet.name -> sheet).toMap
      val reordered = newOrder.map(nameToSheet)
      val activeName = sheets.lift(activeSheetIndex).map(_.name)
      val newActiveIndex = activeName
        .flatMap(name =>
          newOrder.indexWhere(_ == name) match
            case -1 => None
            case idx => Some(idx)
        )
        .getOrElse(activeSheetIndex)
      // Sheet reordering only modifies workbook.xml (order metadata), not individual sheet files.
      // Therefore we mark reordered but don't mark individual sheets as modified.
      val updatedContext = sourceContext.map(_.markReordered)
      // GH-434: localSheetId is positional — apply the old-index -> new-index permutation.
      val permutation = sheets.zipWithIndex.map { case (sheet, oldIdx) =>
        oldIdx -> newOrder.indexWhere(_ == sheet.name)
      }.toMap
      val remapped = remapDefinedNameScopes(i => Some(permutation.getOrElse(i, i)))
      Right(
        copy(
          sheets = reordered,
          metadata = remapped,
          activeSheetIndex = newActiveIndex,
          sourceContext = updatedContext
        )
      )

  /**
   * Insert sheet at specific index (explicit positioning - rarely needed). A name already used, in
   * any case, is [[XLError.DuplicateSheet]].
   */
  def insertAt(index: Int, sheet: Sheet): XLResult[Workbook] =
    if index < 0 || index > sheets.size then
      Left(XLError.OutOfBounds(s"insert[$index]", s"Valid range: 0 to ${sheets.size}"))
    else if hasSheetNamed(sheet.name) then Left(XLError.DuplicateSheet(sheet.name.value))
    else
      val (before, after) = sheets.splitAt(index)
      val updatedContext = sourceContext.map(_.markMetadataModified)
      // GH-434: localSheetId is positional — names at or above the insertion point shift up.
      val remapped = remapDefinedNameScopes(i => if i >= index then Some(i + 1) else Some(i))
      Right(
        copy(
          sheets = before ++ (sheet +: after),
          metadata = remapped,
          sourceContext = updatedContext
        )
      )

  /**
   * Remap sheet-scoped defined-name indices after a sheet-order mutation (GH-434). `localSheetId`
   * stores a raw positional index, so every insert/remove/reorder must translate it or the name
   * silently attaches to whatever sheet now occupies the old position. `remap` returns the new
   * index for an old one, or None to drop the name (its sheet was removed). Workbook-scoped names
   * (no localSheetId) always ride through untouched.
   */
  private def remapDefinedNameScopes(remap: Int => Option[Int]): WorkbookMetadata =
    if metadata.definedNames.forall(_.localSheetId.isEmpty) then metadata
    else
      metadata.copy(definedNames = metadata.definedNames.flatMap { dn =>
        dn.localSheetId match
          case None => Some(dn)
          case Some(idx) => remap(idx).map(newIdx => dn.copy(localSheetId = Some(newIdx)))
      })

  /**
   * Set active sheet index.
   *
   * Serialized as `bookViews/workbookView@activeTab` (GH-294). A changed index marks workbook
   * metadata modified so a surgical write regenerates workbook.xml instead of copying the source
   * verbatim (which would silently drop the change).
   */
  def setActiveSheet(index: Int): XLResult[Workbook] =
    if index >= 0 && index < sheets.size then
      if index == activeSheetIndex then Right(this)
      else
        val updatedContext = sourceContext.map(_.markMetadataModified)
        Right(copy(activeSheetIndex = index, sourceContext = updatedContext))
    else Left(XLError.OutOfBounds(s"active[$index]", s"Valid range: 0 to ${sheets.size - 1}"))

  /** Get active sheet */
  def activeSheet: XLResult[Sheet] = apply(activeSheetIndex)

  /** Get sheet names */
  def sheetNames: Seq[SheetName] = sheets.map(_.name)

  /**
   * The sheet names as spelled, for every `SheetNotFound` this workbook raises (GH-615): the
   * nearest become the error's `candidates` ("did you mean"), the message lists them all.
   */
  private def sheetNameValues: Vector[String] = sheets.map(_.name.value)

  /** Number of sheets */
  def sheetCount: Int = sheets.size

  // ========== Sheet Visibility ==========

  // Listing the visibility of every tab uses its exact name. Build this set once so the listing
  // stays linear even when only a few tabs have entries in sheetStates.
  private lazy val exactSheetNames = sheets.iterator.map(_.name).toSet

  /**
   * Get sheet visibility state.
   *
   * @return
   *   None if visible (default), Some("hidden") if hidden, Some("veryHidden") if very hidden
   */
  def getSheetState(name: SheetName): Option[String] =
    if metadata.sheetStates.isEmpty then None
    else if exactSheetNames.contains(name) then metadata.sheetStates.get(name).flatten
    else sheetIndexOf(name).toOption.flatMap(i => metadata.sheetStates.get(sheets(i).name).flatten)

  /**
   * Set sheet visibility state.
   *
   * @param name
   *   Sheet name
   * @param state
   *   None for visible, Some("hidden") for hidden, Some("veryHidden") for very hidden
   * @return
   *   Updated workbook or error if sheet not found ([[apply]]'s rule, #752), invalid state, or last
   *   visible sheet
   */
  def setSheetState(name: SheetName, state: Option[String]): XLResult[Workbook] =
    sheetIndexOf(name).flatMap { index =>
      val tab = sheets(index).name
      state match
        case Some(s) if s != "hidden" && s != "veryHidden" =>
          Left(
            XLError.InvalidWorkbook(s"Invalid sheet state: '$s' (must be 'hidden' or 'veryHidden')")
          )
        case Some(_) =>
          // Single-pass: count visible sheets and check if target is currently visible
          val (visibleCount, isCurrentlyVisible) = sheets.foldLeft((0, false)) {
            case ((count, found), sheet) =>
              val isVisible = metadata.sheetStates.get(sheet.name).flatten.isEmpty
              (
                if isVisible then count + 1 else count,
                found || (sheet.name == tab && isVisible)
              )
          }
          if isCurrentlyVisible && visibleCount <= 1 then
            Left(XLError.InvalidWorkbook("Cannot hide the last visible sheet"))
          else Right(withUpdatedSheetState(tab, state))
        case None =>
          // Making visible is always allowed
          Right(withUpdatedSheetState(tab, state))
    }

  /** Helper: update sheet state in metadata and mark as modified. */
  private def withUpdatedSheetState(name: SheetName, state: Option[String]): Workbook =
    val newStates = metadata.sheetStates + (name -> state)
    val newMetadata = metadata.copy(sheetStates = newStates)
    val updatedContext = sourceContext.map(_.markMetadataModified)
    copy(metadata = newMetadata, sourceContext = updatedContext)

  /**
   * Add or replace a workbook-scoped defined name / named range (GH-236).
   *
   * `refersTo` is the reference or formula the name points to, e.g. `"Sheet1!$A$1:$A$10"` or
   * `"0.08"`. Every workbook-scoped entry of the same identifier — matched case-insensitively, as
   * Excel and the evaluator match names (GH-538) — is replaced by one entry spelled as given, so a
   * table that held case-colliding duplicates holds one afterwards (the state Excel's own repair
   * produces). Marks metadata modified so a surgical write reflects the change.
   */
  def withDefinedName(name: String, refersTo: String): Workbook =
    defineName(DefinedName(name = name, formula = refersTo))

  /**
   * Add or replace a defined name scoped to `scope` (GH-462) — the form Excel uses for a sheet's
   * `_xlnm.Print_Area` / `_xlnm.Print_Titles`. `localSheetId` is the sheet's current position and
   * follows it across sheet-order edits (GH-434). The sheet is matched case-insensitively, like
   * every sheet lookup; `Left(SheetNotFound)` lists the sheets when there is none. The
   * workbook-scoped entry of the same identifier is untouched. Writing `_xlnm.Print_Area` /
   * `_xlnm.Print_Titles` also clears the field a read lifted into the sheet's PageSetup, so the
   * entry is the sheet's one print name afterwards.
   */
  def withDefinedName(name: String, refersTo: String, scope: SheetName): XLResult[Workbook] =
    localSheetIdOf(scope).flatMap(idx =>
      defineName(DefinedName(name = name, formula = refersTo, localSheetId = Some(idx)))
        .clearLiftedPrintField(name, idx)
    )

  /**
   * Set the workbook's calculation properties (GH-373, GH-400), serialized as `<calcPr>`
   * attributes: the iterate triple (`iterate` / `iterateCount` / `iterateDelta`) plus `calcMode`,
   * `fullCalcOnLoad` and `calcId`. A None fact field (calcMode / fullCalcOnLoad / calcId) leaves a
   * source file's preserved attribute untouched; still-unmodeled attributes (refMode,
   * concurrentCalc, ...) always ride through — see [[CalcPr]] for the per-family semantics. Marks
   * metadata modified so a surgical write regenerates workbook.xml instead of copying the source
   * verbatim (which would silently drop the change — the GH-294 setActiveSheet precedent).
   *
   * Example (the TJC house shape: sticky data tables plus bounded iteration):
   * {{{
   * wb.withCalcPr(CalcPr(iterativeCalculation = true, calcMode = Some(CalcMode.AutoNoTable), calcId = Some(191029)))
   * }}}
   */
  def withCalcPr(calcPr: CalcPr): Workbook =
    copy(
      metadata = metadata.copy(calcPr = Some(calcPr)),
      sourceContext = sourceContext.map(_.markMetadataModified)
    )

  def withFileSharing(value: com.tjclp.xl.protection.FileSharing): Workbook =
    copy(
      metadata = metadata.copy(fileSharing = Some(value)),
      sourceContext = sourceContext.map(_.markMetadataModified)
    )
  def withoutFileSharing: Workbook =
    copy(
      metadata = metadata.copy(fileSharing = None),
      sourceContext = sourceContext.map(_.markMetadataModified)
    )

  def withProtection(value: com.tjclp.xl.protection.WorkbookProtection): Workbook =
    copy(
      metadata = metadata.copy(protection = Some(value)),
      sourceContext = sourceContext.map(_.markMetadataModified)
    )
  def withoutProtection: Workbook =
    copy(
      metadata = metadata.copy(protection = None),
      sourceContext = sourceContext.map(_.markMetadataModified)
    )

  /**
   * Clear the modeled calculation settings (GH-373): the three iterate attributes are stripped from
   * `<calcPr>` on write while every other attribute — the independent facts (calcMode,
   * fullCalcOnLoad, calcId; a cleared model has no opinion on them, GH-400) and still-unmodeled
   * attributes (refMode, ...) — survives. Marks metadata modified (see [[withCalcPr]]).
   */
  def removeCalcPr: Workbook =
    copy(
      metadata = metadata.copy(calcPr = None),
      sourceContext = sourceContext.map(_.markMetadataModified)
    )

  /**
   * Set the workbook default (Normal cell style) font (GH-425), e.g. Times New Roman 10 on house
   * models. Feeds font slot 0 and the xfId-0 cellStyleXf on write, so untouched grid cells — and
   * cells authored without an explicit font — render in it instead of Excel's stock Calibri 11.
   * Marks metadata modified so a surgical write reflects the change (the GH-294 precedent).
   *
   * Example:
   * {{{
   * wb.withDefaultFont(Font("Times New Roman", 10.0))
   * }}}
   */
  def withDefaultFont(font: com.tjclp.xl.styles.font.Font): Workbook =
    copy(
      metadata = metadata.copy(defaultFont = Some(font)),
      sourceContext = sourceContext.map(_.markMetadataModified)
    )

  /**
   * Remove a workbook-scoped defined name by identifier (GH-236): every workbook-scoped entry of
   * the identifier, matched case-insensitively (GH-538). Total — an absent name leaves the table as
   * it is. Marks metadata modified.
   */
  def removeDefinedName(name: String): Workbook = dropDefinedNames(name, None)

  /**
   * Remove the defined name `name` scoped to `scope` (GH-462); the workbook-scoped entry of the
   * same identifier is untouched. `Left(SheetNotFound)` for an unknown sheet; an absent name is not
   * an error, as for the workbook-scoped form. Removing `_xlnm.Print_Area` / `_xlnm.Print_Titles`
   * also clears the field a read lifted into the sheet's PageSetup — where the name lives after any
   * read, the table holding no entry for it.
   */
  def removeDefinedName(name: String, scope: SheetName): XLResult[Workbook] =
    localSheetIdOf(scope).flatMap(idx =>
      dropDefinedNames(name, Some(idx)).clearLiftedPrintField(name, idx)
    )

  /**
   * The workbook's defined-name table as Excel sees it and the writer emits it (GH-674): the
   * metadata names, then the print names each sheet's PageSetup denotes — a sheet-scoped
   * `_xlnm.Print_Area` for `printArea`, `_xlnm.Print_Titles` for either title span, in sheet order.
   * A read lifts a modelable print name out of `metadata.definedNames` into the sheet's PageSetup
   * (GH-259), so the metadata table alone omits it; this is the table to report. A PageSetup field
   * overrides the same sheet's metadata entry of that identifier, matched case-insensitively
   * (GH-538), so each (identifier, sheet) appears once, as Excel requires. The override is whole:
   * an explicit print setup replaces an attributed metadata entry (a `description`, GH-696) with a
   * plain derived name, the user's edit winning. Without print setups it is `metadata.definedNames`
   * itself.
   */
  def effectiveDefinedNames: Vector[DefinedName] = namesWithPrintSettings(includeAreas = true)

  /** The preserving XLSB path lifts titles only. Its existing print areas stay in metadata. */
  private[xl] def namesWithPrintSettings(includeAreas: Boolean): Vector[DefinedName] =
    val names = metadata.definedNames
    val derived = DefinedName.fromPageSetups(sheets, includeAreas)
    if derived.isEmpty then names
    else
      def overridden(dn: DefinedName): Boolean =
        dn.localSheetId.flatMap(sheets.lift).flatMap(_.pageSetup).exists { setup =>
          (includeAreas && DefinedName.sameName(
            dn.name,
            DefinedName.PrintArea
          ) && setup.printArea.isDefined) ||
          (DefinedName.sameName(dn.name, DefinedName.PrintTitles) && setup.hasPrintTitles)
        }
      // One pass over the table (10^5 entries on bank-authored books), not one per derived name.
      names.filterNot(overridden) ++ derived

  /**
   * The `localSheetId` a name scoped to `scope` carries: the sheet's position, matched by
   * [[apply]]'s rule (#752: the exact spelling first, else the one sheet equal ignoring case). The
   * one scope lookup of every defined-name mutation path — the Edit algebra and the CLI resolve a
   * name's scope through it.
   */
  private[xl] def localSheetIdOf(scope: SheetName): XLResult[Int] = sheetIndexOf(scope)

  /**
   * The identifiers `removeDefinedName` can remove in `scope` (a `localSheetId`; None = workbook),
   * GH-462: the table's same-scope entries plus, for a sheet scope, the print names a read lifted
   * out of the table into that sheet's PageSetup — `_xlnm.Print_Area` while `printArea` is set,
   * `_xlnm.Print_Titles` while either title span is set. The one existence check (and
   * `NameNotFound` candidate list) of the Edit algebra and the CLI.
   */
  private[xl] def definedNamesIn(scope: Option[Int]): Vector[String] =
    val table = metadata.definedNames.collect { case dn if dn.localSheetId == scope => dn.name }
    val lifted = scope.flatMap(sheets.lift).flatMap(_.pageSetup).toList.flatMap { setup =>
      setup.printArea.map(_ => DefinedName.PrintArea).toList ++
        Option.when(setup.hasPrintTitles)(DefinedName.PrintTitles).toList
    }
    (table ++ lifted).distinct

  /**
   * After a read a sheet's `_xlnm.Print_Area` / `_xlnm.Print_Titles` live in its PageSetup
   * (`printArea` / repeated rows and columns: the reader lifts them out of the table), so a scoped
   * write or remove of either identifier also clears that field — the table entry, or nothing, is
   * then the single in-memory truth and what the writer emits (GH-462). Identity for every other
   * identifier; a tracked update, so a surgical write regenerates the sheet.
   */
  private def clearLiftedPrintField(name: String, idx: Int): XLResult[Workbook] =
    val setup = sheets.lift(idx).flatMap(_.pageSetup)
    val cleared =
      if DefinedName.sameName(name, DefinedName.PrintArea) then
        setup.filter(_.printArea.isDefined).map(_.copy(printArea = None))
      else if DefinedName.sameName(name, DefinedName.PrintTitles) then
        setup.filter(_.hasPrintTitles).map(_.copy(repeatRows = None, repeatColumns = None))
      else None
    cleared.fold[XLResult[Workbook]](Right(this))(ps => updateAt(idx, _.withPageSetup(ps)))

  /** Replace the whole same-scope class of `dn.name` (GH-538) with `dn`, appended. */
  private def defineName(dn: DefinedName): Workbook =
    withDefinedNames(metadata.definedNames.filterNot(_.matches(dn.name, dn.localSheetId)) :+ dn)

  private def dropDefinedNames(name: String, scope: Option[Int]): Workbook =
    withDefinedNames(metadata.definedNames.filterNot(_.matches(name, scope)))

  private def withDefinedNames(names: Vector[DefinedName]): Workbook =
    copy(
      metadata = metadata.copy(definedNames = names),
      sourceContext = sourceContext.map(_.markMetadataModified)
    )

object Workbook:

  /**
   * Remap typed-chart references on `sheet` from `oldName` to `newName` (GH-222). Matching is
   * case-insensitive (Excel sheet-reference semantics, the FormulaShifter convention).
   */
  private def remapChartSheetName(sheet: Sheet, oldName: SheetName, newName: SheetName): Sheet =
    remapChartSheetNames(sheet, Map(oldName.folded -> newName))

  private[xl] def remapChartSheetNames(sheet: Sheet, renamed: Map[String, SheetName]): Sheet =
    import com.tjclp.xl.charts.{DataRef, SeriesName}
    import com.tjclp.xl.drawings.Drawing
    def remapRef(ref: DataRef): DataRef =
      renamed.get(ref.sheet.folded).fold(ref)(n => ref.copy(sheet = n))
    val newDrawings = sheet.drawings.map {
      case Drawing.ChartFrame(anchor, chart, n) =>
        val remappedSeries = chart.series.map { series =>
          series.copy(
            values = remapRef(series.values),
            categories = series.categories.map(remapRef),
            name = series.name.map {
              case c @ SeriesName.FromCell(s, ref) =>
                renamed.get(s.folded).fold(c)(SeriesName.FromCell(_, ref))
              case other => other
            }
          )
        }
        Drawing.ChartFrame(anchor, chart.copy(series = remappedSeries), n)
      case other => other
    }
    val sparklines = com.tjclp.xl.charts.SparklineGroup.rename(sheet.sparklineGroups, renamed)
    if newDrawings == sheet.drawings && sparklines == sheet.sparklineGroups then sheet
    else sheet.copy(drawings = newDrawings, sparklineGroups = sparklines)

  /**
   * Create workbook from a single sheet.
   *
   * Example:
   * {{{
   * val sheet = Sheet("Sales").put(ref"A1" -> "Revenue").unsafe
   * val workbook = Workbook(sheet)
   * }}}
   */
  def apply(sheet: Sheet): Workbook = Workbook(Vector(sheet))

  /**
   * Create workbook from multiple sheets.
   *
   * Example:
   * {{{
   * val workbook = Workbook(salesSheet, marketingSheet, financeSheet)
   * }}}
   */
  def apply(first: Sheet, second: Sheet, rest: Sheet*): Workbook =
    Workbook((first +: second +: rest).toVector)

  /**
   * Create workbook with a single empty sheet, with compile-time or runtime validation.
   *
   * Uses `transparent inline` to enable '''type narrowing''' based on the argument:
   *   - '''String literal''' ("Sales"): Validated at compile time, returns `Workbook` directly
   *   - '''Runtime expression''' (variable): Validated at runtime, returns `XLResult[Workbook]`
   *
   * The union return type `Workbook | XLResult[Workbook]` allows the compiler to narrow to the
   * appropriate type at each call site, providing both type safety and ergonomics.
   *
   * @example
   *   {{{
   *   // Literal string → compile-time validation → Workbook
   *   val wb1: Workbook = Workbook("Sales")
   *
   *   // Runtime string → runtime validation → XLResult[Workbook]
   *   val name = getUserInput()
   *   val wb2: XLResult[Workbook] = Workbook(name)
   *   wb2 match
   *     case Right(wb) => // valid
   *     case Left(err) => // invalid sheet name
   *   }}}
   */
  transparent inline def apply(inline sheetName: String): Workbook | XLResult[Workbook] =
    ${ com.tjclp.xl.macros.WorkbookMacros.createSingleImpl('sheetName) }

  /**
   * Create workbook with multiple empty sheets, with compile-time or runtime validation.
   *
   * Uses `transparent inline` to enable '''type narrowing''' based on all arguments:
   *   - '''All string literals''': Validated at compile time, returns `Workbook` directly
   *   - '''Any runtime expression''': Validated at runtime, returns `XLResult[Workbook]`
   *
   * @example
   *   {{{
   *   // All literals → Workbook
   *   val wb1: Workbook = Workbook("Sales", "Marketing", "Finance")
   *
   *   // Any runtime value → XLResult[Workbook]
   *   val dept = getDepartment()
   *   val wb2: XLResult[Workbook] = Workbook("Sales", dept)
   *   }}}
   */
  transparent inline def apply(
    inline first: String,
    inline second: String,
    inline rest: String*
  ): Workbook | XLResult[Workbook] =
    ${ com.tjclp.xl.macros.WorkbookMacros.createMultiImpl('first, 'second, 'rest) }

  /**
   * Create a workbook with one empty sheet from a name computed at runtime — the explicit twin of
   * the union-typed `apply(String)` (GH-465, the [[com.tjclp.xl.sheets.Sheet.named]] pattern).
   *
   * Semantically the dynamic branch of `apply`: the same [[SheetName]] validation and the same
   * [[XLError.InvalidSheetName]] error, but non-inline with the `XLResult` spelled in the
   * signature, so the `.map`/`.unsafe` step is expected rather than a surprise:
   *
   * {{{
   * val nm: String = config.sheetName
   * val wb: XLResult[Workbook] = Workbook.named(nm).map(_.upsert("Log", identity))
   * }}}
   */
  def named(name: String): XLResult[Workbook] =
    Sheet.named(name).map(sheet => Workbook(Vector(sheet)))

  /**
   * Create a workbook with several empty sheets from names computed at runtime — the twin of
   * `apply(first, second, rest*)` (GH-465).
   *
   * Names are validated in argument order and the first failure wins: an invalid name is
   * [[XLError.InvalidSheetName]]; a name already used earlier in the list is
   * [[XLError.DuplicateSheet]] (Excel compares sheet names case-insensitively, so `"Data"` and
   * `"data"` repeat). The union-typed `apply` performs no duplicate check.
   */
  def named(first: String, second: String, rest: String*): XLResult[Workbook] =
    (first +: second +: rest)
      .foldLeft[XLResult[Vector[Sheet]]](Right(Vector.empty)) { (acc, name) =>
        acc.flatMap { sheets =>
          if sheets.exists(_.name.value.equalsIgnoreCase(name)) then
            Left(XLError.DuplicateSheet(name))
          else Sheet.named(name).map(sheets :+ _)
        }
      }
      .map(sheets => Workbook(sheets))

  /** Create empty workbook with a single sheet named "Sheet1" */
  def empty: Workbook =
    Workbook(Vector(Sheet(SheetName.unsafe("Sheet1"))))
