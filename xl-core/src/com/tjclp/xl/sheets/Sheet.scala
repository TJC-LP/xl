package com.tjclp.xl.sheets

import scala.annotation.{experimental, unroll}

import com.tjclp.xl.addressing.{ARef, CellRange, Column, RefType, Row, SheetName}
import com.tjclp.xl.cells.{Cell, CellValue, Comment, Hyperlink}
import com.tjclp.xl.cf.{CfRule, ConditionalFormat}
import com.tjclp.xl.charts.{Chart, DataRef, Series, SeriesName}
import com.tjclp.xl.codec.{CellCodec, CellWritable, CellWriter}
import com.tjclp.xl.drawings.{AnchorPoint, Drawing, DrawingAnchor, EditAs, Extent, ImageData}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ops.{ClearWhat, ColSpan, Edit, FormulaSupport, OffGridRef, RowSpan, Scope}
import com.tjclp.xl.styles.{CellStyle, StyleRegistry}
import com.tjclp.xl.styles.color.Color
import com.tjclp.xl.styles.units.StyleId
import com.tjclp.xl.tables.{TableColumn, TableSpec}
import com.tjclp.xl.workbooks.Workbook

import scala.collection.immutable.{Map, Set}
import scala.util.boundary, boundary.break

/**
 * A worksheet containing cells, merged ranges, and properties.
 *
 * Immutable design: all operations return new Sheet instances. Uses persistent data structures for
 * efficient updates.
 *
 * @param freezePane
 *   Freeze pane override with three-valued semantics:
 *   - `None`: preserve existing `<sheetViews>` XML (no change on write)
 *   - `Some(FreezePane.At(ref))`: inject/replace `<pane>` in sheetViews
 *   - `Some(FreezePane.Remove)`: strip any existing `<pane>` from sheetViews
 *
 * The distinction between `None` and `Some(Remove)` matters: `None` is the passive default;
 * `Some(Remove)` is the active intent to remove freeze panes even when the source XML had them.
 * Since GH-372 the reader populates this from frozen `<pane>` elements (anchor from xSplit/ySplit,
 * scroll target from the pane's topLeftCell attribute), so a read→modify→write regenerates the pane
 * from the model and keeps the freeze through the rewrite. Plain SPLIT panes stay unmodeled
 * (`None`) and ride the preserved XML.
 *
 * @param viewSettings
 *   Sheet view settings (gridline visibility, zoom, tab selection). `None` preserves any existing
 *   `<sheetView>` attributes on write; `Some(view)` sets them. The reader populates this whenever a
 *   modeled attribute is present in the source (GH-258/GH-372). Freeze panes and view settings
 *   share a single `<sheetView>` element in the serialized XML.
 *
 * @param drawings
 *   Drawing objects (pictures and preserved fragments, GH-221). Document order is z-order is
 *   emission order: appended drawings paint on top.
 *
 * @param conditionalFormats
 *   Conditional-formatting blocks (GH-136). Document order is emission order; use
 *   [[conditionalFormat]] to append (it assigns priorities) rather than constructing directly.
 *
 * @param tabColor
 *   Sheet tab color (GH-358), serialized as `<sheetPr><tabColor .../>`. `None` preserves any
 *   existing tabColor XML on write (passive default, the viewSettings precedent); `Some(color)`
 *   overlays it onto the preserved sheetPr. Both RGB and theme+tint colors are legal; the reader
 *   populates it whenever the source color is in the typed subset (rgb / theme+tint / indexed).
 *
 * @param dataValidations
 *   Data-validation entries (GH-375). Document order is emission order inside the single
 *   `<dataValidations>` container; use [[withDataValidation]] to append. Unmodeled entries ride
 *   through as [[DataValidation.Preserved]] (the conditionalFormats pattern).
 *
 * @param autoFilter
 *   Sheet-level autoFilter overlay (GH-429, lift-and-overlay tri-state). `None` is the passive
 *   default: any source `<autoFilter>` rides the preservedKnown passthrough verbatim.
 *   `Some(Ranged(r))` overlays the `ref` attribute on write (filterColumn/sortState children ride
 *   verbatim); the reader populates it from a parseable source `@ref` so structural edits keep the
 *   filter attached to its data. `Some(Remove)` actively strips the element (a collapsed range must
 *   not resurrect the stale source filter).
 *
 * @param rangeHyperlinks
 *   Hyperlinks applied to a range of cells (#931), such as the `<hyperlink ref="A1:A5">` Excel
 *   writes for a link over a selection. Covered cells carry no `Cell.hyperlink` of their own;
 *   [[apply]] and [[hyperlinkAt]] report the link for them. See [[RangeHyperlink]].
 *
 * @param baseColumnWidth
 *   `<sheetFormatPr baseColWidth>` (#869 review): the width of an unsized column in characters of
 *   the default font's widest digit, not counting padding (Excel's default is 8; Excel for Mac
 *   writes 10). It sizes an unsized column only when [[defaultColumnWidth]] is absent.
 */
final case class Sheet(
  name: SheetName,
  cells: CellStore = CellStore.empty,
  mergedRanges: Set[CellRange] = Set.empty,
  columnProperties: Map[Column, ColumnProperties] = Map.empty,
  rowProperties: Map[Row, RowProperties] = Map.empty,
  defaultColumnWidth: Option[Double] = None,
  defaultRowHeight: Option[Double] = None,
  styleRegistry: StyleRegistry = StyleRegistry.default,
  comments: Map[ARef, Comment] = Map.empty,
  tables: Map[String, TableSpec] = Map.empty,
  pageSetup: Option[PageSetup] = None,
  freezePane: Option[FreezePane] = None,
  viewSettings: Option[SheetView] = None,
  drawings: Vector[Drawing] = Vector.empty,
  conditionalFormats: Vector[ConditionalFormat] = Vector.empty,
  tabColor: Option[Color] = None,
  dataValidations: Vector[DataValidation] = Vector.empty,
  autoFilter: Option[AutoFilterState] = None,
  rangeHyperlinks: RangeHyperlinks = RangeHyperlinks.empty,
  @experimental @unroll protection: Option[com.tjclp.xl.protection.SheetProtection] = None,
  @experimental @unroll sparklineGroups: Vector[com.tjclp.xl.charts.SparklineGroup] = Vector.empty,
  @experimental @unroll baseColumnWidth: Option[Int] = None
):

  def withSparklineGroups(groups: Vector[com.tjclp.xl.charts.SparklineGroup]): XLResult[Sheet] =
    com.tjclp.xl.charts.SparklineGroup.validate(groups).map(_ => copy(sparklineGroups = groups))

  def withProtection(value: com.tjclp.xl.protection.SheetProtection): Sheet =
    copy(protection = Some(value))
  def withoutProtection: Sheet = copy(protection = None)

  /** Resolve the protection XF at this cell, including row, column and default styles. */
  def cellProtectionAt(ref: ARef): com.tjclp.xl.protection.CellProtection =
    val style = cells
      .styleAt(ref)
      .orElse(rowProperties.get(ref.row).flatMap(_.styleId))
      .orElse(columnProperties.get(ref.col).flatMap(_.styleId))
      .getOrElse(StyleId(0))
    styleRegistry.get(style).fold(com.tjclp.xl.protection.CellProtection())(_.effectiveProtection)

  /**
   * Get cell at reference (returns empty cell if not present). A cell with no hyperlink of its own
   * reports the range hyperlink covering it (#931), so `sheet(ref).hyperlink` is the link a reader
   * of the file sees at `ref`.
   */
  def apply(ref: ARef): Cell =
    withRangeLink(cells.get(ref).getOrElse(Cell.empty(ref)))

  /** `cell` with the covering range hyperlink when it has none of its own. */
  private def withRangeLink(cell: Cell): Cell =
    if rangeHyperlinks.isEmpty || cell.hyperlink.isDefined then cell
    else rangeHyperlinkAt(cell.ref).fold(cell)(r => cell.copy(hyperlink = Some(r.link)))

  /**
   * The hyperlink at `ref`: the cell's own, else the range hyperlink covering it (#931). None when
   * neither links the cell.
   */
  def hyperlinkAt(ref: ARef): Option[Hyperlink] =
    cells.hyperlinkAt(ref).orElse(rangeHyperlinkAt(ref).map(_.link))

  /**
   * The range hyperlink covering `ref` (the latest, if several do), whatever the cell's own link.
   */
  def rangeHyperlinkAt(ref: ARef): Option[RangeHyperlink] =
    // indexed past a few links: one link per row is a common export shape (#931)
    rangeHyperlinks.at(ref)

  /**
   * Link every cell of `range` to `link`, as Excel does for a selection (#932). Existing links in
   * the range, the cells' own and the covered parts of range hyperlinks, are replaced. One cell
   * gets a `Cell.hyperlink`; a larger range becomes one [[RangeHyperlink]], written as a single
   * `<hyperlink ref="…">` without creating a cell per position.
   */
  def setHyperlink(range: CellRange, link: Hyperlink): Sheet =
    val cleared = removeHyperlinks(range)
    if range.start == range.end then
      val ref = range.start
      cleared.copy(cells =
        cleared.cells.updated(cleared.cells.get(ref).getOrElse(Cell.empty(ref)).withHyperlink(link))
      )
    else cleared.copy(rangeHyperlinks = cleared.rangeHyperlinks :+ RangeHyperlink(range, link))

  /**
   * Remove every hyperlink from the cells of `range`: the cells' own links and the coverage of
   * range hyperlinks, which split around the removed part as in Excel (#931). Cells are kept (a
   * cell that held only a link stays as an empty record, as `Cell.clearHyperlink` leaves it).
   */
  def removeHyperlinks(range: CellRange): Sheet =
    val unlinked = cells.inRange(range).filter(_.hyperlink.isDefined).map(_.clearHyperlink).toVector
    val withCells = if unlinked.isEmpty then this else copy(cells = cells.putAll(unlinked))
    withCells.removeRangeHyperlinkCoverage(range)

  /** Cut `range` out of every range hyperlink's coverage, leaving the cells' own links alone. */
  private[xl] def removeRangeHyperlinkCoverage(range: CellRange): Sheet =
    val cut = rangeHyperlinks.without(range)
    if cut eq rangeHyperlinks then this else copy(rangeHyperlinks = cut)

  /** Get cell at A1 notation */
  def apply(a1: String): XLResult[Cell] =
    ARef
      .parse(a1)
      .left
      .map(err => XLError.InvalidCellRef(a1, err))
      .map(apply)

  /**
   * Access cell(s) using unified reference type.
   *
   * Sheet-qualified refs (Sales!A1) ignore the sheet name and use only the cell/range part.
   *
   * Returns Cell for single refs, Iterable[Cell] for ranges.
   */
  @annotation.targetName("applyRefType")
  def apply(ref: RefType): Cell | Iterable[Cell] =
    ref match
      case RefType.Cell(cellRef) => apply(cellRef)
      case RefType.Range(range) => getRange(range)
      case RefType.QualifiedCell(_, cellRef) => apply(cellRef)
      case RefType.QualifiedRange(_, range) => getRange(range)

  /** Check if cell exists (not empty) */
  def contains(ref: ARef): Boolean =
    cells.contains(ref)

  /**
   * Put cell at reference (always succeeds - Cell is pre-validated). Comments are not part of the
   * cell: they live in [[comments]] (see `comment`).
   */
  def put(cell: Cell): Sheet =
    // #931: a link equal to the covering range hyperlink is the range's (it is what `apply` put
    // there), so it stays inherited rather than splitting the range into an own link.
    val own =
      if rangeHyperlinks.isEmpty || cell.hyperlink.isEmpty then cell
      else if rangeHyperlinkAt(cell.ref).exists(r => cell.hyperlink.contains(r.link)) then
        cell.copy(hyperlink = None)
      else cell
    copy(cells = cells.updated(own))

  // ===== Structural editing: insert/delete rows & columns (GH-128, GH-129) =====
  // PURE cell/merge/property/freeze shifting along one axis. Formula-reference rewriting is layered
  // on top in xl-evaluator (Sheet lives in xl-core, which has no access to the formula engine).

  /**
   * Insert `count` blank rows at 0-based row index `at`; cells in that row and below shift down.
   */
  def insertRows(at: Int, count: Int): Sheet =
    if count <= 0 then this else shiftAxis(rowAxis = true, at, count, deleting = false)

  /**
   * Delete `count` rows from 0-based row index `at`; deleted cells removed, rows below shift up.
   */
  def deleteRows(at: Int, count: Int): Sheet =
    if count <= 0 then this else shiftAxis(rowAxis = true, at, count, deleting = true)

  /** Insert `count` blank columns at 0-based column index `at`; columns at/right shift right. */
  def insertColumns(at: Int, count: Int): Sheet =
    if count <= 0 then this else shiftAxis(rowAxis = false, at, count, deleting = false)

  /**
   * Delete `count` columns from 0-based column index `at`; deleted cells removed, right shifts
   * left.
   */
  def deleteColumns(at: Int, count: Int): Sheet =
    if count <= 0 then this else shiftAxis(rowAxis = false, at, count, deleting = true)

  /**
   * Highest populated 0-based index on one axis — the farthest position a structural insert would
   * shift (GH-472). "Populated" covers every carrier of absolute positions that [[shiftAxis]]
   * rebuilds WITHOUT clamping: cells, comments, row/column properties, drawing cell anchors, and
   * the freeze-pane anchor/scroll target. Range-shaped structures (merges, cf/dv envelopes, print
   * areas, tables, autoFilter) clamp at the sheet edge instead (GH-428) and can never overflow.
   * `None` = nothing populated on the axis. Callers use this to REFUSE an insert that would push
   * any of these past the sheet edge — Excel refuses such files outright, so writing one is never
   * acceptable.
   */
  private[xl] def maxPopulatedIndex(rowAxis: Boolean): Option[Int] =
    def axisOf(ref: ARef): Int = if rowAxis then ref.row.index0 else ref.col.index0
    def anchorCells(anchor: DrawingAnchor): List[ARef] = anchor match
      case DrawingAnchor.OneCell(from, _) => List(from.cell)
      case DrawingAnchor.TwoCell(from, to, _) => List(from.cell, to.cell)
      case _: DrawingAnchor.Absolute => Nil
    val drawingRefs = drawings.iterator.flatMap {
      case Drawing.Picture(anchor, _, _, _) => anchorCells(anchor)
      case Drawing.ChartFrame(anchor, _, _) => anchorCells(anchor)
      case _: Drawing.Preserved => Nil
    }
    val freezeRefs = freezePane.iterator.flatMap {
      case FreezePane.At(topLeftCell, scrolledTo) => topLeftCell :: scrolledTo.toList
      case FreezePane.Remove => Nil
    }
    val propIndices =
      if rowAxis then rowProperties.keysIterator.map(_.index0)
      else columnProperties.keysIterator.map(_.index0)
    ((sparklineGroups.iterator.flatMap(
      _.sparklines.iterator.map(_.location)
    ) ++ cells.refs ++ comments.keysIterator ++ drawingRefs ++ freezeRefs).map(axisOf)
      ++ propIndices).maxOption

  /**
   * Shared structural-shift engine for one axis (row or column).
   *
   * Maps a 0-based index on the active axis: insert shifts indices `>= at` by `+count`; delete
   * drops indices in `[at, at+count)` and shifts those `>= at+count` by `-count`. Cells/comments
   * are remapped (dropped cells removed), row/column properties shifted, merged ranges and freeze
   * panes split/clamped/dropped, all on the active axis only.
   */
  private def shiftAxis(rowAxis: Boolean, at: Int, requested: Int, deleting: Boolean): Sheet =
    // `at + count` must stay an Int: a count past the end of the axis removes or moves no more
    // than one that reaches it
    val count = math.min(requested, Int.MaxValue - math.max(at, 0))
    // Index transform on the active axis. None = the index was deleted.
    def idx(i: Int): Option[Int] =
      if !deleting then Some(if i >= at then i + count else i)
      else if i < at then Some(i)
      else if i >= at + count then Some(i - count)
      else None
    // Active-axis index of an ARef, and a rebuilder that replaces it.
    def axisOf(ref: ARef): Int = if rowAxis then ref.row.index0 else ref.col.index0
    def rebuild(ref: ARef, newIdx: Int): ARef =
      if rowAxis then ARef.from0(ref.col.index0, newIdx) else ARef.from0(newIdx, ref.row.index0)

    // the store re-keys its rows (or each row's columns) in place of a rebuild (#891)
    val (from, by) = if deleting then (at + count, -count) else (at, count)
    val newCells = if rowAxis then cells.shiftRows(from, by) else cells.shiftCols(from, by)
    val newComments = comments.flatMap { case (ref, c) =>
      idx(axisOf(ref)).map(ni => rebuild(ref, ni) -> c)
    }
    val newRowProps =
      if !rowAxis then rowProperties
      else rowProperties.flatMap { case (row, p) => idx(row.index0).map(ni => Row.from0(ni) -> p) }
    val newColProps =
      if rowAxis then columnProperties
      else
        columnProperties.flatMap { case (col, p) =>
          idx(col.index0).map(ni => Column.from0(ni) -> p)
        }

    // Shared range algebra on the active axis (Sheet.shiftSpan): clamp the span at the sheet
    // edge (GH-428) and drop it when it collapses into a deletion or is pushed fully past the
    // edge. Used by merged ranges, conditional-format envelopes, data validations, print areas,
    // tables, and the autoFilter range — every sqref-shaped structure must shift identically.
    def shiftRangeOnAxis(range: CellRange): Option[CellRange] =
      Sheet.shiftRange(range, rowAxis, at, count, deleting)

    // Merged ranges: clamp the active-axis span; drop if it collapses entirely into the deletion.
    val newMerges = mergedRanges.flatMap(shiftRangeOnAxis)
    val shiftedLinks = rangeHyperlinks.links.flatMap { link =>
      shiftRangeOnAxis(link.range).flatMap { range =>
        val excluded = link.excluded.flatMap(shiftRangeOnAxis)
        if range == link.range && excluded == link.excluded then Some(link)
        else
          val shifted = link.copy(range = range, excluded = excluded)
          Option.when(excluded.isEmpty || shifted.coverage.nonEmpty)(shifted)
      }
    }

    // Freeze pane: shift/clamp BOTH the anchor and the scroll target on the active axis
    // (clamp a deleted ref to `at`) — dropping scrolledTo here would silently unscroll the
    // pane on a structural edit (GH-382).
    val newFreeze = freezePane.map {
      case FreezePane.At(ref, scrolledTo) =>
        val ni = idx(axisOf(ref)).getOrElse(at)
        val newScrolled = scrolledTo.map { s =>
          rebuild(s, idx(axisOf(s)).getOrElse(at))
        }
        FreezePane.At(rebuild(ref, ni), newScrolled)
      case other => other
    }

    // Drawings: remap each cell anchor point; a deleted anchor index clamps to `at` — unlike
    // comments, Excel keeps pictures when their anchor row/column is deleted (a fully-deleted
    // TwoCell range degenerates to zero extent). Absolute and Preserved anchors are untouched;
    // editAs-aware size recomputation is deliberately not attempted (GH-221, deferred).
    // ChartFrames additionally shift their SAME-SHEET data references (GH-222) — cross-sheet
    // chart shifts are layered in xl-evaluator's StructuralEditor (which sees all sheets).
    def remapPoint(p: AnchorPoint): AnchorPoint =
      val ni = idx(axisOf(p.cell)).getOrElse(at)
      p.copy(cell = rebuild(p.cell, ni))
    def remapAnchor(anchor: DrawingAnchor): DrawingAnchor = anchor match
      case DrawingAnchor.OneCell(from, extent) =>
        DrawingAnchor.OneCell(remapPoint(from), extent)
      case DrawingAnchor.TwoCell(from, to, editAs) =>
        DrawingAnchor.TwoCell(remapPoint(from), remapPoint(to), editAs)
      case abs: DrawingAnchor.Absolute => abs
    val newDrawings = drawings.map {
      case Drawing.Picture(anchor, image, n, d) =>
        Drawing.Picture(remapAnchor(anchor), image, n, d)
      case Drawing.ChartFrame(anchor, chart, n) =>
        Drawing.ChartFrame(
          remapAnchor(anchor),
          Sheet.shiftChartReferences(chart, name.value, rowAxis, at, count, deleting),
          n
        )
      case preserved: Drawing.Preserved => preserved
    }

    // Conditional formats (GH-136): the EXACT mergedRanges clamp/split/drop algebra on each typed
    // block's envelope. A range collapsing entirely is dropped; a block whose ranges all drop is
    // removed (Excel deletes rules whose entire range is deleted). Rules themselves — including
    // CfRule.Preserved payloads — are untouched here; typed formula rewriting is layered in
    // xl-evaluator's StructuralEditor. ConditionalFormat.Preserved blocks shift their root
    // sqref textually (GH-429, SqrefShift) — an unmovable payload rides unchanged, a fully
    // collapsed one drops.
    val newCondFmts = conditionalFormats.flatMap {
      case cf: ConditionalFormat.Rules =>
        val shiftedRanges = cf.ranges.flatMap(shiftRangeOnAxis)
        if shiftedRanges.isEmpty then None
        else Some(cf.copy(ranges = shiftedRanges))
      case ConditionalFormat.Preserved(xml) =>
        SqrefShift
          .shiftPayload(xml, "conditionalFormatting", shiftRangeOnAxis)
          .map(ConditionalFormat.Preserved.apply)
    }

    // Data validations (GH-375): same envelope algebra — without it, dropdowns detach from their
    // cells on row/column insert or delete. An entry whose ranges all drop is removed (Excel
    // deletes validations whose entire range is deleted); Preserved entries shift their sqref
    // textually like Preserved cf blocks (GH-429).
    val newDataValidations = dataValidations.flatMap {
      case dv: DataValidation.Rules =>
        val shiftedRanges = dv.ranges.flatMap(shiftRangeOnAxis)
        if shiftedRanges.isEmpty then None
        else Some(dv.copy(ranges = shiftedRanges))
      case DataValidation.Preserved(xml) =>
        SqrefShift
          .shiftPayload(xml, "dataValidation", shiftRangeOnAxis)
          .map(DataValidation.Preserved.apply)
    }

    // Print setup (GH-429, GH-685): only the title span on the edited axis moves. A collapsed
    // span clears that component, leaving the other title intact. The model has no #REF! state.
    val newPageSetup = pageSetup.map { ps =>
      ps.copy(
        printArea = ps.printArea.flatMap(shiftRangeOnAxis),
        repeatRows =
          if !rowAxis then ps.repeatRows
          else
            ps.repeatRows.flatMap((s, e) =>
              Sheet
                .shiftSpan(s - 1, e - 1, at, count, deleting, Row.MaxIndex0)
                .map((ns, ne) => (ns + 1, ne + 1))
            )
        ,
        repeatColumns =
          if rowAxis then ps.repeatColumns
          else
            ps.repeatColumns.flatMap { span =>
              Sheet
                .shiftSpan(
                  span.start.index0,
                  span.end.index0,
                  at,
                  count,
                  deleting,
                  Column.MaxIndex0
                )
                .flatMap((a, b) =>
                  RepeatColumns.from(ColSpan(Column.from0(a), Column.from0(b))).toOption
                )
            }
      )
    }

    // Tables (GH-429): shift each spec's range; drop the table when the range collapses or
    // shrinks below header+totals+one-data-row (never emit a table Excel must repair). Row-axis
    // edits keep columns; column-axis edits retabulate them (drop deleted columns, splice
    // synthesized ones for interior inserts) and stamp synthesized header names into their
    // header-row cells — Excel itself writes "Column1" into the header cell, and a name/cell
    // mismatch risks table repair.
    val (newTables, headerStamps) =
      tables.foldLeft((Map.empty[String, TableSpec], Vector.empty[(ARef, Cell)])) {
        case ((accTables, accStamps), (key, spec)) =>
          val shifted = shiftRangeOnAxis(spec.range).flatMap { newRange =>
            val minHeight =
              (if spec.showHeaderRow then 1 else 0) + (if spec.showTotalsRow then 1 else 0) + 1
            if newRange.height < minHeight then None
            else if rowAxis then Some((spec.copy(range = newRange), Vector.empty))
            else Sheet.retabulateColumns(spec, newRange, at, count, deleting)
          }
          shifted match
            case Some((newSpec, freshCols)) =>
              val stamps =
                if newSpec.showHeaderRow then
                  freshCols.map { (colIdx, colName) =>
                    val ref = ARef.from0(colIdx, newSpec.range.start.row.index0)
                    ref -> Cell(ref, CellValue.Text(colName))
                  }
                else Vector.empty
              (accTables.updated(key, newSpec), accStamps ++ stamps)
            case None => (accTables, accStamps)
      }

    // Sheet-level autoFilter overlay (GH-429): Ranged shifts like every sqref; a collapse becomes
    // an active Remove (a plain None would resurrect the stale source filter on write).
    val newAutoFilter = autoFilter.map {
      case AutoFilterState.Ranged(r) =>
        shiftRangeOnAxis(r).fold(AutoFilterState.Remove)(AutoFilterState.Ranged.apply)
      case AutoFilterState.Filtered(r, columns) =>
        shiftRangeOnAxis(r).fold[AutoFilterState](AutoFilterState.Remove) { moved =>
          val shifted =
            if rowAxis then columns
            else
              columns.flatMap { column =>
                idx(r.colStart.index0 + column.colId)
                  .filter(c => c >= moved.colStart.index0 && c <= moved.colEnd.index0)
                  .map(c => column.copy(colId = c - moved.colStart.index0))
              }
          if shifted.isEmpty then AutoFilterState.Ranged(moved)
          else AutoFilterState.Filtered(moved, shifted)
        }
      case AutoFilterState.Remove => AutoFilterState.Remove
    }

    copy(
      cells = newCells.putAll(headerStamps.iterator.map(_._2)).recordAxis(rowAxis, at, by),
      comments = newComments,
      rowProperties = newRowProps,
      columnProperties = newColProps,
      mergedRanges = newMerges,
      rangeHyperlinks =
        if shiftedLinks == rangeHyperlinks.links then rangeHyperlinks
        else RangeHyperlinks.from(shiftedLinks),
      freezePane = newFreeze,
      drawings = newDrawings,
      sparklineGroups = com.tjclp.xl.charts.SparklineGroup
        .shift(sparklineGroups, name, name.value, rowAxis, at, count, deleting, true),
      conditionalFormats = newCondFmts,
      dataValidations = newDataValidations,
      pageSetup = newPageSetup,
      tables = newTables,
      autoFilter = newAutoFilter
    )

  /** Put CellValue at reference (always succeeds - CellValue is pre-validated) */
  def put(ref: ARef, value: CellValue): Sheet =
    // GH-1002: a new cell in a styled row or column takes that style
    inheritedStyleId(ref) match
      case Some(_) if !cells.contains(ref) => copy(cells = cells.updated(newCell(ref, value)))
      case _ => copy(cells = cells.updatedValue(ref, value))

  /**
   * This sheet with `values(i)` at `refs(i)`, as a fold of [[put]] over the pairs in order (a later
   * pair wins at a shared reference), in one rebuild of the cell store (#891). Existing cells keep
   * their style and hyperlink.
   */
  def withValues(refs: IArray[ARef], values: IArray[CellValue]): Sheet =
    if refs.isEmpty then this
    else
      val stored = cells.withValues(refs, values)
      if !hasAxisStyles then copy(cells = stored)
      else
        // GH-1002: the references that had no cell take their row's or column's style
        val n = math.min(refs.length, values.length)
        val fresh = (0 until n).iterator
          .map(refs(_))
          .filter(ref => !cells.contains(ref) && inheritedStyleId(ref).isDefined)
          .toSet
        val restyled = fresh.iterator.flatMap(ref =>
          stored.get(ref).map(_.copy(styleId = inheritedStyleId(ref)))
        )
        copy(cells = stored.putAll(restyled))

  /**
   * Put a single value at reference.
   *
   * Accepts any supported type: String, Int, Long, Double, BigDecimal, Boolean, LocalDate,
   * LocalDateTime, RichText, Formatted, CellValue. Returns XLResult for consistent error handling.
   *
   * '''Type safety''': Uses compile-time checked `CellWriter` type class. Unsupported types fail at
   * compile time, not runtime.
   *
   * Examples:
   * {{{
   * sheet.put(ref"A1", "Hello")           // String
   * sheet.put(ref"A1", 42)                // Int
   * sheet.put(ref"A1", money"$$100")      // Formatted
   * sheet.put(ref"A1", fx"=SUM(B1:B10)")  // Formula
   * }}}
   */
  def put[A: CellWriter](ref: ARef, value: A): Sheet =
    putSingle(ref, value)

  /**
   * Put a single value at string reference with compile-time or runtime validation.
   *
   * Uses `transparent inline` to enable '''type narrowing''' based on the argument:
   *   - '''String literal''' ("A1"): Validated at compile time, returns `Sheet` directly
   *   - '''Runtime expression''' (variable): Validated at runtime, returns `XLResult[Sheet]`
   *
   * The union return type `Sheet | XLResult[Sheet]` allows the compiler to narrow to the
   * appropriate type at each call site, providing both type safety and ergonomics.
   *
   * @example
   *   {{{
   *   // Literal string → compile-time validation → Sheet
   *   val s1: Sheet = sheet.put("A1", "Hello")
   *
   *   // Runtime string → runtime validation → XLResult[Sheet]
   *   val name = getUserInput()
   *   val s2: XLResult[Sheet] = sheet.put(name, 42)
   *   s2 match
   *     case Right(s) => // valid
   *     case Left(err) => // invalid reference
   *   }}}
   *
   * The literal-vs-dynamic specialization is invisible at the call site. For a reference computed
   * at runtime prefer [[putAt]], which spells the `XLResult` in its signature (GH-465).
   */
  @annotation.targetName("putString")
  transparent inline def put[A](inline ref: String, value: A)(using
    inline cw: CellWriter[A]
  ): Sheet | XLResult[Sheet] =
    ${ com.tjclp.xl.macros.PutLiteral.putImpl('{ this }, 'ref, 'value, 'cw) }

  /**
   * Put a single value at reference with explicit style.
   *
   * Merges explicit style with codec-inferred style: explicit properties take precedence, but if
   * explicit has General NumFmt and codec provides non-General, codec's NumFmt is used.
   */
  def put[A: CellWriter](ref: ARef, value: A, style: CellStyle): Sheet =
    val s = putSingle(ref, value)
    // Get the codec-inferred style (if any) from the cell after putSingle
    val codecStyle = s.cells.get(ref).flatMap(_.styleId).flatMap(s.styleRegistry.get)
    // Merge: explicit style properties take precedence, but use codec NumFmt if explicit is General
    val mergedStyle = codecStyle match
      case Some(cs)
          if style.numFmt == com.tjclp.xl.styles.numfmt.NumFmt.General && cs.numFmt != com.tjclp.xl.styles.numfmt.NumFmt.General =>
        style.copy(numFmt = cs.numFmt)
      case _ => style
    import com.tjclp.xl.sheets.styleSyntax.withCellStyle
    s.withCellStyle(ref, mergedStyle)

  /**
   * Put a single value at string reference with explicit style.
   *
   * For string literals, validates at compile time and returns `Sheet` directly. For runtime
   * strings, validates at runtime and returns `XLResult[Sheet]`. For a reference computed at
   * runtime prefer the styled [[putAt]], which spells the `XLResult` in its signature (GH-465).
   */
  @annotation.targetName("putStringStyled")
  transparent inline def put[A](inline ref: String, value: A, style: CellStyle)(using
    inline cw: CellWriter[A]
  ): Sheet | XLResult[Sheet] =
    ${ com.tjclp.xl.macros.PutLiteral.putStyledImpl('{ this }, 'ref, 'value, 'style, 'cw) }

  // Internal helper for single-cell put with CellWriter type class
  // Uses the CellWriter[CellWritable] instance which handles all supported types via pattern matching
  // Returns Sheet directly (infallible) since CellWriter.write cannot fail
  // GH-297: style registration and the cell update are fused into a single copy (register once,
  // set the styleId directly). The previous register + withCellStyle sequence recomputed the
  // canonical key and copied the sheet three times per styled put.
  private def putSingle[A: CellWriter](ref: ARef, value: A): Sheet =
    import com.tjclp.xl.codec.given
    val (cellValue, styleOpt) = CellWriter[A].write(value)
    // GH-1002: a new cell starts from its row's or column's style
    val updatedCell = cellWithValue(ref, cellValue)
    styleOpt match
      case Some(codecStyle) =>
        val mergedStyle = updatedCell.styleId.flatMap(styleRegistry.get) match
          case Some(existingStyle) =>
            Sheet.mergeStyles(existingStyle, codecStyle, inherited = !cells.contains(ref))
          case None => codecStyle
        val (newRegistry, styleId) = styleRegistry.register(mergedStyle)
        copy(
          styleRegistry = newRegistry,
          cells = cells.updated(updatedCell.withStyle(styleId))
        )
      case None =>
        copy(cells = cells.updated(updatedCell))

  /**
   * Batch put with mixed value types and automatic style inference.
   *
   * Accepts (ARef, A) pairs where A is any type with a CellWriter instance. Auto-infers styles
   * based on value types (dates get date format, decimals get number format, etc.). Formatted
   * literals (money"", date"", percent"") preserve their NumFmt.
   *
   * '''Type safety''': Due to contravariance of `CellWriter[-A]` and the master
   * `CellWriter[CellWritable]` instance, heterogeneous types like `String | Int | LocalDate` are
   * accepted and checked at compile time.
   *
   * This is the recommended API for large batch upserts due to its clean, token-efficient syntax:
   * {{{
   * sheet.put(
   *   ref"A1" -> "Revenue",
   *   ref"B1" -> LocalDate.of(2025, 11, 10),
   *   ref"C1" -> money"$$1,234.56"
   * ).unsafe
   * }}}
   *
   * Supported types: String, Int, Long, Double, BigDecimal, Boolean, LocalDate, LocalDateTime,
   * RichText, Formatted, CellValue. Unsupported types fail at compile time.
   *
   * For demos/REPLs, use .unsafe (requires explicit import):
   * {{{
   * import com.tjclp.xl.unsafe.*
   * sheet.put(ref"A1" -> "Hello").unsafe
   * }}}
   *
   * @param updates
   *   Varargs of (ARef, A) pairs
   * @return
   *   Updated sheet (always succeeds - type safety is enforced at compile time)
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  def put[A: CellWriter](updates: (ARef, A)*): Sheet =
    import com.tjclp.xl.codec.given

    // NOTE: Local mutation for performance - buffers are private to this method
    // and never escape. The function remains pure (referentially transparent) because:
    // 1. All mutations are confined to this scope
    // 2. No shared mutable state is accessed
    // 3. Output depends only on inputs (deterministic)
    // This is a common FP optimization pattern for bulk operations (similar to Scala stdlib).

    // Single-pass: build cells and collect resolved style ids simultaneously (GH-297: the
    // style is registered once here; the previous per-cell withCellStyle fold re-registered
    // each style and copied the whole sheet once per styled cell)
    val builtCells = scala.collection.mutable.ArrayBuffer[Cell]()
    val cellsWithStyles = scala.collection.mutable.ArrayBuffer[(ARef, StyleId)]()
    var registry = styleRegistry
    val writer = CellWriter[A]

    updates.foreach { (ref, value) =>
      val (cellValue, styleOpt) = writer.write(value)
      // GH-1002: a new cell starts from its row's or column's style
      val updatedCell = cellWithValue(ref, cellValue)
      builtCells += updatedCell
      styleOpt.foreach { codecStyle =>
        val mergedStyle = updatedCell.styleId.flatMap(this.styleRegistry.get) match
          case Some(existingStyle) =>
            Sheet.mergeStyles(existingStyle, codecStyle, inherited = !this.cells.contains(ref))
          case None => codecStyle
        val (newRegistry, styleId) = registry.register(mergedStyle)
        registry = newRegistry
        cellsWithStyles += ((ref, styleId))
      }
    }

    applyBulkCells(builtCells, cellsWithStyles, registry)

  /**
   * Type-safe variant of [[put]] that requires a single `CellCodec` for all values.
   *
   * This avoids runtime type inspection and lets the compiler inline the codec implementation,
   * ensuring zero-overhead writes when the value type is known statically.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  def putTyped[A](updates: (ARef, A)*)(using CellCodec[A]): Sheet =
    val builtCells = scala.collection.mutable.ArrayBuffer[Cell]()
    val cellsWithStyles = scala.collection.mutable.ArrayBuffer[(ARef, StyleId)]()
    var registry = styleRegistry
    val codec = summon[CellCodec[A]]

    updates.foreach { (ref, value) =>
      val (cellValue, styleOpt) = codec.write(value)
      // GH-1002: a new cell starts from its row's or column's style
      val updatedCell = cellWithValue(ref, cellValue)
      builtCells += updatedCell
      styleOpt.foreach { codecStyle =>
        val mergedStyle = updatedCell.styleId.flatMap(this.styleRegistry.get) match
          case Some(existingStyle) =>
            Sheet.mergeStyles(existingStyle, codecStyle, inherited = !this.cells.contains(ref))
          case None => codecStyle
        val (newRegistry, styleId) = registry.register(mergedStyle)
        registry = newRegistry
        cellsWithStyles += ((ref, styleId))
      }
    }

    applyBulkCells(builtCells, cellsWithStyles, registry)

  /**
   * Batch put multiple values using string references with compile-time validation.
   *
   * When all refs are string literals, validates them at compile time and returns `Sheet` directly.
   * When any ref is a runtime expression, falls back to runtime parsing and returns
   * `XLResult[Sheet]`.
   *
   * This enables the clean map syntax without requiring the `ref"..."` macro:
   * {{{
   * // All literals → returns Sheet (compile-time validated)
   * val sheet = Sheet("Demo").put(
   *   "A1" -> "Revenue",
   *   "B1" -> 100,
   *   "C1" -> fx"=A1+B1"
   * )
   *
   * // Runtime ref → returns XLResult[Sheet]
   * val col = "A"
   * val result = Sheet("Demo").put(s"$${col}1" -> "Dynamic")
   * }}}
   *
   * For references computed at runtime prefer [[putAt]] (one cell per call, `XLResult` spelled in
   * the signature) or fold a [[com.tjclp.xl.patch.Patch]] over `ref.tryDown`/`tryRight` (GH-465).
   */
  @annotation.targetName("putStringTuples")
  transparent inline def put[A](inline updates: (String, A)*)(using
    inline cw: CellWriter[A]
  ): Sheet | XLResult[Sheet] =
    ${ com.tjclp.xl.macros.PutLiteral.putTuplesImpl('{ this }, 'updates, 'cw) }

  // GH-907: resolve styles before building the store. Applying them one by one to the
  // finished store copies a row or band and its trie path for every styled cell.
  private def applyBulkCells(
    builtCells: Iterable[Cell],
    styled: Iterable[(ARef, StyleId)],
    newRegistry: StyleRegistry
  ): Sheet =
    val incoming =
      if styled.isEmpty then builtCells.iterator
      else if styled.size == builtCells.size then
        // Both writers append at most one id per input, in input order. When all inputs
        // carry a style, the last cell at each reference also has the last style.
        builtCells.iterator.zip(styled.iterator).map { case (cell, (_, id)) => cell.withStyle(id) }
      else
        // GH-297: the last value and the last codec style win independently. An unstyled
        // later input must not erase an earlier style at the same reference.
        val lastStyle = styled.toMap
        builtCells.iterator.map(cell => lastStyle.get(cell.ref).fold(cell)(cell.withStyle))
    copy(styleRegistry = newRegistry, cells = cells.putAll(incoming))

  /**
   * Apply a patch to this sheet.
   *
   * Patches enable declarative composition of updates (Put, SetStyle, Merge, etc.). This operation
   * is infallible since patches contain only validated references.
   *
   * Example:
   * {{{
   * val patch = (ref"A1" := "Title") ++ range"A1:C1".merge
   * val updated = sheet.put(patch)
   * }}}
   *
   * @param patch
   *   The patch to apply
   * @return
   *   The updated sheet
   */
  def put(patch: com.tjclp.xl.patch.Patch): Sheet =
    com.tjclp.xl.patch.Patch.applyPatch(this, patch)

  /** Remove cell at reference */
  def remove(ref: ARef): Sheet =
    copy(cells = cells.removed(ref))

  /** Remove all cells in range */
  def removeRange(range: CellRange): Sheet =
    // The store drops the range's rows' cells without visiting positions: full column/row
    // references like A:A or 1:1 never materialize their 1M+ positions.
    copy(cells = cells.removedIn(range))

  /** Get all cells in a range */
  def getRange(range: CellRange): Iterable[Cell] =
    // #931: like `apply`, a stored cell without an own link reports its covering range hyperlink
    if rangeHyperlinks.isEmpty then cells.inRange(range).toSeq
    else cells.inRange(range).map(withRangeLink).toSeq

  /**
   * Merge cells in range (GH-935). A non-empty upper-left cell keeps its value and every other cell
   * is cleared like Clear Contents (value, formula and hyperlink go; the cell's own style and
   * comment stay), as Excel's Merge Cells does.
   *
   * When the upper-left cell is empty, Excel moves the first non-empty cell (row-major) into it and
   * rewrites every formula that read it. This sheet-level method has no formula parser, so it does
   * NOT move that cell: it stays where it is and every OTHER cell is cleared. Readers keep Excel's
   * values; only the merged cell's display differs. For Excel's move use `wb.edit(Edit.Merge(...))`
   * or xl-evaluator's `CellMover.merge`.
   *
   * Only this operation clears: a sheet read from a file whose merge already hides values keeps
   * them.
   */
  def merge(range: CellRange): Sheet =
    SheetEdits.merge(this, range)

  /**
   * Unmerge every merged area `range` intersects (GH-935 review 3), as Excel's Unmerge Cells does
   * for a selection: `unmerge(A1:C3)` over a merged `A2:B2` unmerges it, and a single cell of a
   * merge unmerges that merge. A range that touches no merge changes nothing ([[mergesIn]] says
   * which areas a call unmerges).
   */
  def unmerge(range: CellRange): Sheet =
    copy(mergedRanges = mergedRanges.filterNot(_.intersects(range)))

  /** The merged areas [[unmerge]] of `range` removes, in reading order. */
  def mergesIn(range: CellRange): Vector[CellRange] =
    mergedRanges
      .filter(_.intersects(range))
      .toVector
      .sortBy(m => (m.start.row.index0, m.start.col.index0))

  /** Check if cell is part of a merged range */
  def isMerged(ref: ARef): Boolean =
    mergedRanges.exists(_.contains(ref))

  /** Get merged range containing ref (if any) */
  def getMergedRange(ref: ARef): Option[CellRange] =
    mergedRanges.find(_.contains(ref))

  /** Add comment to cell */
  def comment(ref: ARef, comment: Comment): Sheet =
    copy(comments = comments.updated(ref, comment))

  /**
   * Add comment to cell (string variant).
   *
   * When called with a string literal, the cell reference is validated at compile time and returns
   * `Sheet` directly. Invalid literals fail to compile. Runtime strings return `XLResult[Sheet]`.
   * For a reference computed at runtime prefer [[commentAt]], which spells the `XLResult` in its
   * signature (GH-465).
   */
  @annotation.targetName("commentString")
  transparent inline def comment(inline ref: String, cmt: Comment): Sheet | XLResult[Sheet] =
    ${ com.tjclp.xl.macros.PutLiteral.commentImpl('{ this }, 'ref, 'cmt) }

  // ===== Runtime twins of the transparent-inline string forms (GH-465) =====
  //
  // `put(String, …)`, `style(String, …)`, `merge(String)` and `comment(String, …)` are
  // `transparent inline`: a string literal specializes to `Sheet`, a computed String to
  // `XLResult[Sheet]`, and nothing at the call site says which — the top scripting footgun. The
  // twins below spell the `XLResult` in a plain non-inline signature, share one parser (RefType,
  // so a sheet-qualified ref is recognized and refused explicitly instead of failing as garbage),
  // and delegate to the very same ARef/CellRange overloads the literal forms expand to — codec
  // formats, style-registry deduplication and existing-style merging are identical by construction.

  /**
   * Put a value at a cell reference computed at runtime — the explicit twin of `put(ref: String,
   * value)` (GH-465).
   *
   * Reaches the same `put(ARef, A)` the literal form expands to, so inferred number formats and
   * style handling are identical. `ref` must be an unqualified single cell (`"B7"`, `"b7"`):
   *   - a range is `Left(InvalidCellRef(ref, "expected a single cell"))`,
   *   - a sheet-qualified ref (`"Sales!B7"`) is `Left(InvalidReference(…))` — qualify at the
   *     workbook instead: `wb.update(sheet, _.putAt("B7", v))`,
   *   - anything unparseable is `Left(InvalidCellRef(ref, reason))`.
   *
   * {{{
   * val cell: String = s"B${row + 1}"
   * val updated: XLResult[Sheet] = sheet.putAt(cell, total)
   * }}}
   */
  def putAt[A: CellWriter](ref: String, value: A): XLResult[Sheet] =
    Sheet.runtimeCell(ref).map(aref => put(aref, value))

  /**
   * Put a value with an explicit style at a cell reference computed at runtime — the twin of
   * `put(ref: String, value, style)` (GH-465). Same reference contract as [[putAt]]; the explicit
   * style merges with the codec-inferred format exactly as the literal form does.
   */
  def putAt[A: CellWriter](ref: String, value: A, style: CellStyle): XLResult[Sheet] =
    Sheet.runtimeCell(ref).map(aref => put(aref, value, style))

  /**
   * Apply a style at a cell or range reference computed at runtime — the twin of `style(ref:
   * String, style)` (GH-465). A cell styles that cell (`withCellStyle`); a range styles every cell
   * in it (`withRangeStyle`, creating blank styled cells where needed). A sheet-qualified ref is
   * `Left(InvalidReference(…))`; unparseable input is `Left(InvalidRange(…))` when it contains `:`
   * and `Left(InvalidCellRef(…))` otherwise.
   *
   * Corner forms only (`A1`, `A1:B2`), like the literal form: full-column/row spellings (`A:A`,
   * `1:1`) and `$` anchors are rejected — unlike the dynamic branch of the transparent `style`
   * (`CellRange.parse`-backed); parse those with `String.asRange` and call `style(range, style)`.
   */
  def styleAt(ref: String, style: CellStyle): XLResult[Sheet] =
    import com.tjclp.xl.sheets.styleSyntax.{withCellStyle, withRangeStyle}
    Sheet.runtimeCellOrRange(ref).map {
      case Left(aref) => this.withCellStyle(aref, style)
      case Right(range) => this.withRangeStyle(range, style)
    }

  /**
   * Merge a range reference computed at runtime — the twin of `merge(range: String)` (GH-465).
   * Requires a range: a single cell is `Left(InvalidRange(range, "expected a range like A1:B2"))`
   * (the literal form rejects it at compile time), a sheet-qualified ref is
   * `Left(InvalidReference(…))`, unparseable input is `Left(InvalidRange(range, reason))`.
   *
   * Corner forms only (`A1:B2`), like the literal form: full-column/row spellings (`A:A`, `1:1`),
   * `$` anchors and one-cell merges are rejected — unlike the dynamic branch of the transparent
   * `merge` (`CellRange.parse`-backed); parse those with `String.asRange` and call `merge(range)`.
   */
  def mergeAt(range: String): XLResult[Sheet] =
    Sheet.runtimeRange(range).map(merge)

  /**
   * Add a comment at a cell reference computed at runtime — the twin of `comment(ref: String, cmt)`
   * (GH-465). Same reference contract as [[putAt]].
   */
  def commentAt(ref: String, comment: Comment): XLResult[Sheet] =
    Sheet.runtimeCell(ref).map(aref => this.comment(aref, comment))

  /** Get comment at cell reference */
  def getComment(ref: ARef): Option[Comment] =
    comments.get(ref)

  /** Remove comment from cell */
  def removeComment(ref: ARef): Sheet =
    copy(comments = comments.removed(ref))

  /** Check if cell has a comment */
  def hasComment(ref: ARef): Boolean =
    comments.contains(ref)

  // ===== Drawings: embedded images (GH-221) =====

  /** Add an image with full anchor control (total). */
  def addImage(image: ImageData, anchor: DrawingAnchor): Sheet =
    copy(drawings = drawings :+ Drawing.Picture(anchor, image))

  /**
   * Add an image one-cell-anchored at `at`, sized to its natural pixel dimensions at 96 DPI.
   * Returns Left when the dimensions cannot be sniffed from the bytes (Tiff/Emf/Wmf or malformed
   * headers) — no silent size guessing; pass an explicit [[Extent]] instead.
   */
  def addImage(image: ImageData, at: ARef): XLResult[Sheet] =
    image.naturalExtent match
      case Some(extent) => Right(addImage(image, DrawingAnchor.at(at, extent)))
      case None =>
        Left(
          XLError.ParseError(
            "image bytes",
            s"cannot sniff natural size for ${image.format} image — use addImage(image, at, extent)"
          )
        )

  /** Add an image one-cell-anchored at `at` with an explicit extent (total). */
  def addImage(image: ImageData, at: ARef, extent: Extent): Sheet =
    addImage(image, DrawingAnchor.at(at, extent))

  /** Add an image two-cell-anchored over `range` (total). */
  def addImage(image: ImageData, range: CellRange, editAs: EditAs = EditAs.TwoCell): Sheet =
    addImage(image, DrawingAnchor.over(range, editAs))

  /** All typed pictures in z-order (Preserved fragments excluded). */
  def pictures: Vector[Drawing.Picture] =
    drawings.collect { case p: Drawing.Picture => p }

  // ===== Drawings: typed charts (GH-222) =====

  /** Add a chart with full anchor control (total). */
  def addChart(chart: Chart, anchor: DrawingAnchor): Sheet =
    copy(drawings = drawings :+ Drawing.ChartFrame(anchor, chart))

  /** Add a chart two-cell-anchored over `range` (total). */
  def addChart(chart: Chart, over: CellRange, editAs: EditAs = EditAs.TwoCell): Sheet =
    addChart(chart, DrawingAnchor.over(over, editAs))

  /** All typed charts in z-order (Preserved fragments excluded). */
  def charts: Vector[Drawing.ChartFrame] =
    drawings.collect { case c: Drawing.ChartFrame => c }

  /**
   * Shift this sheet's typed-chart data references that point at sheet `edited` through a
   * structural edit on that sheet (GH-222): `delta > 0` inserts `delta` rows/columns at 0-based
   * `at`, `delta < 0` deletes `-delta`. Anchors are NOT touched — they live on this sheet, whose
   * own geometry did not change. Used by xl-evaluator's StructuralEditor for cross-sheet chart
   * tracking; the edited sheet's own charts are handled inside the structural shift itself.
   */
  def shiftChartRefs(edited: String, isRow: Boolean, at: Int, delta: Int): Sheet =
    if delta == 0 then this
    else
      val deleting = delta < 0
      val count = math.abs(delta)
      val newDrawings = drawings.map {
        case Drawing.ChartFrame(anchor, chart, n) =>
          Drawing.ChartFrame(
            anchor,
            Sheet.shiftChartReferences(chart, edited, isRow, at, count, deleting),
            n
          )
        case other => other
      }
      copy(
        drawings = newDrawings,
        sparklineGroups = com.tjclp.xl.charts.SparklineGroup
          .shift(sparklineGroups, name, edited, isRow, at, count, deleting, false)
      )

  /** Remove the drawing at `index` (z-order position); identity when out of range. */
  def removeDrawing(index: Int): Sheet =
    if drawings.isDefinedAt(index) then copy(drawings = drawings.patch(index, Nil, 1))
    else this

  // ===== Conditional formatting (GH-136) =====

  /**
   * Append ONE conditional-formatting block applying `rule` (and `more`) to `range`.
   *
   * Authoring always appends a new block, never merges into existing blocks (Excel accepts and
   * itself writes multiple blocks). Rules with `priority <= 0` ([[CfRule.AutoPriority]]) are
   * assigned `maxExistingPriority + 1, +2, ...` in argument order — above every priority already on
   * the sheet, including those of Preserved rules/blocks. Allocation saturates at `Int.MaxValue` (a
   * wrapped negative priority would be schema-invalid; a collision at the ceiling is
   * Excel-tolerated). Explicit positive priorities pass through unvalidated; colliding priorities
   * are Excel-tolerated but discouraged.
   */
  def conditionalFormat(range: CellRange, rule: CfRule, more: CfRule*): Sheet =
    conditionalFormat(Vector(range), (rule +: more).toVector)

  /** Multi-range variant of [[conditionalFormat]]: one block, several sqref ranges. */
  def conditionalFormat(ranges: Vector[CellRange], rules: Vector[CfRule]): Sheet =
    if ranges.isEmpty || rules.isEmpty then this
    else
      val maxExisting = Sheet.maxCfPriority(conditionalFormats)
      val (stamped, _) = rules.foldLeft((Vector.empty[CfRule], maxExisting)) {
        case ((acc, cur), rule) =>
          CfRule.priorityOf(rule) match
            case Some(p) if p <= 0 =>
              val next = Sheet.nextCfPriority(cur)
              (acc :+ CfRule.withPriority(rule, next), next)
            case _ => (acc :+ rule, cur)
      }
      copy(conditionalFormats = conditionalFormats :+ ConditionalFormat.Rules(ranges, stamped))

  /** Remove the conditional-format block at `index`; identity when out of range. */
  def removeConditionalFormat(index: Int): Sheet =
    if conditionalFormats.isDefinedAt(index) then
      copy(conditionalFormats = conditionalFormats.patch(index, Nil, 1))
    else this

  /** All typed conditional-format blocks in document order (Preserved fragments excluded). */
  def typedConditionalFormats: Vector[ConditionalFormat.Rules] =
    conditionalFormats.collect { case r: ConditionalFormat.Rules => r }

  // ===== Data validation (GH-375) =====

  /**
   * Append ONE data validation applying `dv` to `range` — list dropdowns first:
   * {{{
   * sheet.withDataValidation(ref"B2:B10", DataValidation.listOf("Low", "Med", "High"))
   * sheet.withDataValidation(ref"C2:C10", DataValidation.list("$Z$1:$Z$3", allowBlank = false))
   * }}}
   * Authoring always appends a new entry (Excel accepts several validations per sheet); any ranges
   * already on `dv` are replaced by `range`.
   */
  def withDataValidation(range: CellRange, dv: DataValidation.Rules): Sheet =
    withDataValidation(Vector(range), dv)

  /** Multi-range variant of [[withDataValidation]]: one entry, several sqref ranges. */
  def withDataValidation(ranges: Vector[CellRange], dv: DataValidation.Rules): Sheet =
    if ranges.isEmpty then this
    else copy(dataValidations = dataValidations :+ dv.copy(ranges = ranges))

  /** Remove the data validation at `index` (document order); identity when out of range. */
  def removeDataValidation(index: Int): Sheet =
    if dataValidations.isDefinedAt(index) then
      copy(dataValidations = dataValidations.patch(index, Nil, 1))
    else this

  /** All typed data validations in document order (Preserved entries excluded). */
  def typedDataValidations: Vector[DataValidation.Rules] =
    dataValidations.collect { case r: DataValidation.Rules => r }

  /** Add or update table in sheet */
  def withTable(table: TableSpec): Sheet =
    copy(tables = tables.updated(table.name, table))

  /** Get table by name */
  def getTable(name: String): Option[TableSpec] =
    tables.get(name)

  /** Remove table by name */
  def removeTable(name: String): Sheet =
    copy(tables = tables.removed(name))

  /** Check if table exists */
  def hasTable(name: String): Boolean =
    tables.contains(name)

  /** Get all tables in sheet */
  def allTables: Iterable[TableSpec] =
    tables.values

  /** Set column properties */
  def setColumnProperties(col: Column, props: ColumnProperties): Sheet =
    copy(columnProperties = columnProperties.updated(col, props))

  /** Get column properties */
  def getColumnProperties(col: Column): ColumnProperties =
    columnProperties.getOrElse(col, ColumnProperties())

  /** Set row properties */
  def setRowProperties(row: Row, props: RowProperties): Sheet =
    copy(rowProperties = rowProperties.updated(row, props))

  /** Get row properties */
  def getRowProperties(row: Row): RowProperties =
    rowProperties.getOrElse(row, RowProperties())

  /**
   * Set a column-default style (GH-445): cells in this column with no explicit style render with
   * `style`, and cells typed into the column later inherit it — the `<col style=>` mechanism
   * professional workbooks use for a sheet-wide body font without touching the Normal style.
   *
   * The style is interned into the sheet's [[StyleRegistry]]; other column properties (width,
   * hidden, outline) already set on the column are preserved.
   */
  def withColumnStyle(col: Column, style: CellStyle): Sheet =
    val (newRegistry, styleId) = styleRegistry.register(style)
    copy(
      styleRegistry = newRegistry,
      columnProperties = columnProperties.updated(
        col,
        getColumnProperties(col).copy(styleId = Some(styleId))
      )
    )

  /**
   * Set a row-default style (GH-445): the `<row s= customFormat="1">` mechanism, used for
   * full-width spacer and rule rows. Interns the style; other row properties are preserved.
   */
  def withRowStyle(row: Row, style: CellStyle): Sheet =
    val (newRegistry, styleId) = styleRegistry.register(style)
    copy(
      styleRegistry = newRegistry,
      rowProperties = rowProperties.updated(
        row,
        getRowProperties(row).copy(styleId = Some(styleId))
      )
    )

  /**
   * The style a cell newly created at `ref` takes (GH-1002): its row's default style, else its
   * column's, else none — what Excel gives a value typed into a formatted row or column. A cell
   * that already exists keeps its own style, and a cell read from a file is never restyled, so a
   * read → write stays byte-identical.
   */
  def inheritedStyleId(ref: ARef): Option[StyleId] =
    val fromRow =
      if rowProperties.isEmpty then None else rowProperties.get(ref.row).flatMap(_.styleId)
    fromRow.orElse(
      if columnProperties.isEmpty then None
      else columnProperties.get(ref.col).flatMap(_.styleId)
    )

  /**
   * The style Excel shows at `ref`: the cell record's own style when there is a record (even one
   * with no `s`, which is General), else the row's default style, else the column's (GH-1003).
   */
  def effectiveStyleId(ref: ARef): Option[StyleId] =
    cells.get(ref).fold(inheritedStyleId(ref))(_.styleId)

  /**
   * An empty, record-less position drawn with its row's or column's style, for renderers and
   * readers: None when the position has a record, or inherits nothing but the default style.
   */
  private[xl] def axisStyledEmpty(ref: ARef): Option[Cell] =
    if cells.contains(ref) then None
    else
      inheritedStyleId(ref)
        .filter(id => styleRegistry.get(id).exists(_ != CellStyle.default))
        .map(id => Cell(ref, CellValue.Empty, Some(id)))

  /** True when some row or column has a default style, so a new cell may inherit one. */
  private[xl] def hasAxisStyles: Boolean =
    rowProperties.valuesIterator.exists(_.styleId.isDefined) ||
      columnProperties.valuesIterator.exists(_.styleId.isDefined)

  /** A cell newly created at `ref` holding `value`, with its [[inheritedStyleId]] (GH-1002). */
  private[xl] def newCell(ref: ARef, value: CellValue): Cell =
    Cell(ref, value, inheritedStyleId(ref))

  /** The existing cell at `ref` with `value`, else a [[newCell]]. */
  private[xl] def cellWithValue(ref: ARef, value: CellValue): Cell =
    cells.get(ref).fold(newCell(ref, value))(_.withValue(value))

  /** Get all non-empty cells */
  def nonEmptyCells: Iterable[Cell] =
    cells.iterator.filter(_.nonEmpty).toVector

  /**
   * Get used range (bounding box of all non-empty cells). Read from the store's summaries, not a
   * scan: O(trie height).
   */
  def usedRange: Option[CellRange] = cells.usedRange

  /** Freeze panes at the given cell (rows above and columns left are frozen). */
  def freezeAt(ref: ARef): Sheet = copy(freezePane = Some(FreezePane.At(ref)))

  /**
   * Freeze panes at `ref` with the scrollable pane scrolled so `scrolledTo` is its top-left visible
   * cell (GH-382) — the OOXML `<pane topLeftCell=".."/>` attribute.
   */
  def freezeAt(ref: ARef, scrolledTo: ARef): Sheet =
    copy(freezePane = Some(FreezePane.At(ref, Some(scrolledTo))))

  /** Remove freeze panes. */
  def unfreeze: Sheet = copy(freezePane = Some(FreezePane.Remove))

  /**
   * Set sheet view settings (gridline visibility, zoom).
   *
   * Example:
   * {{{
   * sheet.withViewSettings(SheetView(showGridLines = false, zoomScale = Some(85)))
   * }}}
   */
  def withViewSettings(view: SheetView): Sheet = copy(viewSettings = Some(view))

  /**
   * Set page setup (print scale/orientation, margins, header/footer, print area, repeat rows).
   *
   * Example:
   * {{{
   * sheet.withPageSetup(PageSetup(
   *   orientation = Some("landscape"),
   *   headerFooter = Some(HeaderFooter(oddFooter = Some("Page &P of &N")))
   * ))
   * }}}
   */
  def withPageSetup(setup: PageSetup): Sheet = copy(pageSetup = Some(setup))

  /**
   * Set the sheet tab color (GH-358). Both RGB and theme colors are legal:
   * {{{
   * sheet.withTabColor(Color.Rgb(0xFF1F4E79))                 // navy
   * sheet.withTabColor(Color.Theme(ThemeSlot.Accent2, 0.25))  // theme + tint
   * }}}
   */
  def withTabColor(color: Color): Sheet = copy(tabColor = Some(color))

  /**
   * Clear the modeled tab color back to the passive default. NOTE: on write, `None` PRESERVES any
   * tabColor already present in the source XML (preserve-if-None, the viewSettings precedent) — it
   * does not actively strip a preserved color.
   */
  def withoutTabColor: Sheet = copy(tabColor = None)

  /** Count of non-empty cells */
  def cellCount: Int = cells.size

  /** Clear all cells */
  def clearCells: Sheet =
    copy(cells = CellStore.empty.withGridTrace(cells.gridTrace))

  /** Clear all merged ranges */
  def clearMerged: Sheet =
    copy(mergedRanges = Set.empty)

  /**
   * Clear styles from cells in range (set styleId to None).
   *
   * This resets cells in the range to the default style without affecting their contents or
   * comments. Cells outside the range are unchanged.
   *
   * @param range
   *   The cell range to clear styles from
   * @return
   *   A new Sheet with styles cleared from cells in the range
   */
  def clearStylesInRange(range: CellRange): Sheet =
    // Only the range's cells are visited and rewritten; every other row is shared.
    copy(cells = cells.putAll(cells.inRange(range).map(_.copy(styleId = None)).toVector))

  /**
   * Clear comments from cells in range.
   *
   * Removes all comments from cells within the specified range. Cell contents and styles are not
   * affected.
   *
   * @param range
   *   The cell range to clear comments from
   * @return
   *   A new Sheet with comments removed from cells in the range
   */
  def clearCommentsInRange(range: CellRange): Sheet =
    copy(comments = comments.filterNot((ref, _) => range.contains(ref)))

  // ===== Edit semantics shared with the CLI (ADR-017 §2.12, W2.1) =====
  // The bodies live in SheetEdits; these are the entry points the Edit interpreter and the CLI's
  // forwarders (WriteCommands/CopyOps/GroupingOps/AppearanceOps/ColumnAutoFit) both reach.

  /**
   * Repeat `source` down or right through `target`, shifting relative references by the
   * displacement (formula text through the [[FormulaSupport]]). `Left(InvalidReference)` when the
   * direction's matching-columns/rows rule fails; `Left(UnsupportedCapability)` when a formula must
   * shift and the support cannot.
   */
  def fill(source: CellRange, target: CellRange, direction: Edit.FillDir)(using
    FormulaSupport
  ): XLResult[Sheet] =
    SheetEdits.fill(this, source, target, direction)

  /**
   * GH-628: [[fill]], also reporting every target cell whose formula gained a `#REF!` because the
   * displacement carried a reference off the grid (Excel writes the `#REF!` silently).
   */
  def fillReporting(source: CellRange, target: CellRange, direction: Edit.FillDir)(using
    FormulaSupport
  ): XLResult[(Sheet, Vector[OffGridRef])] =
    SheetEdits.fillReporting(this, source, target, direction)

  /**
   * Copy `source` onto `target` (same dimensions) within this sheet: values and styles move,
   * relative references shift by the displacement, `valuesOnly` pastes cached values. An
   * overlapping copy reads the pre-copy state.
   */
  def copyRange(source: CellRange, target: CellRange, valuesOnly: Boolean)(using
    FormulaSupport
  ): XLResult[Sheet] =
    SheetEdits.copyRange(this, this, source, target, valuesOnly)

  /** [[copyRange]] from another sheet's `source` into this sheet's `target`. */
  def copyRangeFrom(sourceSheet: Sheet, source: CellRange, target: CellRange, valuesOnly: Boolean)(
    using FormulaSupport
  ): XLResult[Sheet] =
    SheetEdits.copyRange(this, sourceSheet, source, target, valuesOnly)

  /**
   * GH-628: [[copyRangeFrom]] (`sourceSheet` may be this sheet), also reporting every target cell
   * whose formula gained a `#REF!` because the displacement carried a reference off the grid.
   */
  def copyRangeReporting(
    sourceSheet: Sheet,
    source: CellRange,
    target: CellRange,
    valuesOnly: Boolean
  )(using FormulaSupport): XLResult[(Sheet, Vector[OffGridRef])] =
    SheetEdits.copyRangeReporting(this, sourceSheet, source, target, valuesOnly)

  /**
   * Sort the rows of `range` by `keys` (stable): only cells in the range's columns move, styles and
   * comments move with their rows, moved formulas have their relative row references shifted and
   * their caches dropped. `Left(InvalidReference)` for a key outside the range.
   */
  def sort(range: CellRange, keys: Vector[Edit.SortKeySpec], hasHeader: Boolean)(using
    FormulaSupport
  ): XLResult[Sheet] =
    SheetEdits.sort(this, range, keys, hasHeader)

  /** Clear contents, styles and/or comments in `range`; a styles clear unmerges what it touches. */
  def clearRange(range: CellRange, what: ClearWhat): Sheet = SheetEdits.clear(this, range, what)

  /** The width `col` needs for its formatted content, in Excel character units (GH-156). */
  def autoFitWidth(col: Column): Double = SheetEdits.autoFitWidth(this, col)

  /** Set each column's width to its [[autoFitWidth]]. */
  def autoFit(columns: Iterable[Column]): Sheet = SheetEdits.autoFit(this, columns)

  /** [[autoFit]] over every column of the used range; identity on an empty sheet. */
  def autoFitAll: Sheet =
    usedRange.fold(this)(r => autoFit((r.colStart.index0 to r.colEnd.index0).map(Column.from0)))

  /** Outline-group rows at `level` (1-7); `collapsed` hides them and marks the summary row. */
  def groupRows(rows: RowSpan, level: Int, collapsed: Boolean): XLResult[Sheet] =
    SheetEdits.groupRows(this, rows, level, collapsed)

  def groupCols(cols: ColSpan, level: Int, collapsed: Boolean): XLResult[Sheet] =
    SheetEdits.groupCols(this, cols, level, collapsed)

  /** Clear the outline level and collapse markers (hidden members stay hidden, like Excel). */
  def ungroupRows(rows: RowSpan): Sheet = SheetEdits.ungroupRows(this, rows)

  def ungroupCols(cols: ColSpan): Sheet = SheetEdits.ungroupCols(this, cols)

  /** Merge view options into the current view settings; `Left` for a zoom outside 10-400. */
  def mergeSheetView(
    gridlines: Option[Boolean],
    zoom: Option[Int],
    tabSelected: Option[Boolean]
  ): XLResult[Sheet] =
    SheetEdits.mergeSheetView(this, gridlines, zoom, tabSelected)

  /** Merge print options into the current page setup; `Left` for values outside the schema. */
  def mergePageSetup(
    orientation: Option[String],
    scale: Option[Int],
    fitToWidth: Option[Int],
    fitToHeight: Option[Int],
    fitToPage: Option[Boolean]
  ): XLResult[Sheet] =
    SheetEdits.mergePageSetup(this, orientation, scale, fitToWidth, fitToHeight, fitToPage)

  /** Merge header/footer text into the page setup (even/first text sets the matching flag). */
  def mergeHeaderFooter(
    oddHeader: Option[String],
    oddFooter: Option[String],
    evenHeader: Option[String],
    evenFooter: Option[String],
    firstHeader: Option[String],
    firstFooter: Option[String],
    differentOddEven: Boolean,
    differentFirst: Boolean
  ): Sheet =
    SheetEdits.mergeHeaderFooter(
      this,
      oddHeader,
      oddFooter,
      evenHeader,
      evenFooter,
      firstHeader,
      firstFooter,
      differentOddEven,
      differentFirst
    )

  /** Set the sheet-level autoFilter over `range` (source filterColumn/sortState children ride). */
  def withAutoFilter(range: CellRange): Sheet =
    copy(autoFilter = Some(AutoFilterState.Ranged(range)))

  /** Actively strip the autoFilter, even one preserved from the source file (GH-429). */
  def removeAutoFilter: Sheet = copy(autoFilter = Some(AutoFilterState.Remove))

  /**
   * Apply `edits` to this sheet alone (ADR-017 §2.12): a one-sheet workbook under `Scope.of(name)`,
   * fail-fast and all-or-nothing, giving back the sheet the scope names afterwards (a rename of
   * this sheet retargets it). An edit naming another sheet fails `SheetNotFound`. Needs a
   * [[FormulaSupport]]: the scripting prelude and `import com.tjclp.xl.{*, given}` (with
   * xl-evaluator) provide the evaluator's; `FormulaSupport.textOnly` refuses what rewrites
   * formulas.
   */
  def edit(edits: Edit*)(using FormulaSupport): XLResult[Sheet] =
    Edit.applyAll(Workbook(this), edits.toVector, Scope.of(name)).flatMap { applied =>
      applied.workbook(applied.scope.defaultSheet.getOrElse(name))
    }

object Sheet extends SheetFactories:
  /**
   * The one style-merge policy for codec-inferred formats (GH-590 shares it with `rowSyntax`): the
   * existing style wins, except that a codec `NumFmt` fills in a `General` one. If the user set
   * Currency explicitly, keep it; if the cell is merely bold, apply the type-appropriate format.
   */
  private[xl] def mergeStyles(
    existing: CellStyle,
    codec: CellStyle,
    inherited: Boolean = false
  ): CellStyle =
    // withNumFmt, not copy: a style read from a file carries its numFmtId (0 for General), which
    // the writer prefers over numFmt, so a copy kept writing General (GH-1002). `inherited`: the
    // style is the row or column style a new cell starts from (see FormatHint.resolve)
    com.tjclp.xl.ops.FormatHint.Inferred(codec.numFmt).resolve(existing, inherited)

  // ----- Shared parsing for the runtime twins (GH-465) -----
  // One parser for putAt/styleAt/mergeAt/commentAt: RefType.parse (the parser behind
  // RefType.parseToXLError) understands every A1 spelling including `Sheet!A1`, so a qualified ref
  // gets a targeted refusal, while a parse failure is reported as the ref-shaped error the caller
  // expects (InvalidCellRef / InvalidRange naming the offending input) rather than the generic
  // InvalidReference wrapping that parseToXLError applies.

  private val QualifiedRefRejected: XLError = XLError.InvalidReference(
    "sheet-qualified refs are not accepted by Sheet.putAt/styleAt/mergeAt/commentAt; " +
      "use wb.update(sheet, ...)"
  )

  /** Cell → `Left(aref)`, range → `Right(range)`; qualified refs and garbage are errors. */
  private def runtimeRef(
    ref: String,
    onParseError: String => XLError
  ): XLResult[Either[ARef, CellRange]] =
    RefType.parse(ref) match
      case Right(RefType.Cell(aref)) => Right(Left(aref))
      case Right(RefType.Range(range)) => Right(Right(range))
      case Right(RefType.QualifiedCell(_, _) | RefType.QualifiedRange(_, _)) =>
        Left(QualifiedRefRejected)
      case Left(reason) => Left(onParseError(reason))

  private def runtimeCell(ref: String): XLResult[ARef] =
    runtimeRef(ref, reason => XLError.InvalidCellRef(ref, reason)).flatMap {
      case Left(aref) => Right(aref)
      case Right(_) => Left(XLError.InvalidCellRef(ref, "expected a single cell"))
    }

  private def runtimeRange(range: String): XLResult[CellRange] =
    runtimeRef(range, reason => XLError.InvalidRange(range, reason)).flatMap {
      case Right(r) => Right(r)
      case Left(_) => Left(XLError.InvalidRange(range, "expected a range like A1:B2"))
    }

  private def runtimeCellOrRange(ref: String): XLResult[Either[ARef, CellRange]] =
    runtimeRef(
      ref,
      reason =>
        if ref.contains(':') then XLError.InvalidRange(ref, reason)
        else XLError.InvalidCellRef(ref, reason)
    )

  private[xl] def shiftRange(
    range: CellRange,
    rows: Boolean,
    at: Int,
    count: Int,
    deleting: Boolean
  ): Option[CellRange] =
    if rows then
      shiftSpan(range.rowStart.index0, range.rowEnd.index0, at, count, deleting, Row.MaxIndex0)
        .map((a, b) =>
          CellRange(ARef.from0(range.colStart.index0, a), ARef.from0(range.colEnd.index0, b))
        )
    else
      shiftSpan(range.colStart.index0, range.colEnd.index0, at, count, deleting, Column.MaxIndex0)
        .map((a, b) =>
          CellRange(ARef.from0(a, range.rowStart.index0), ARef.from0(b, range.rowEnd.index0))
        )

  /**
   * Span algebra shared by every range-shaped structure a structural edit moves: merged ranges,
   * cf/dv envelopes, print areas, repeat rows, tables, autoFilter, and chart data references.
   *
   * Maps an inclusive 0-based `[s, e]` span through an insert (`deleting = false`) or delete of
   * `count` indices at `at` on one axis, clamped to the axis maximum (GH-428): an insert pins the
   * span END at `axisMax` (Excel's behavior for full-height/width ranges — an unclamped shift emits
   * rows past 1048576 / columns past XFD and Excel refuses the file); a span whose START passes the
   * edge drops. A delete drops the overlap; `None` = the span vanished. Long intermediate math so a
   * pathological `count` cannot overflow.
   */
  private[xl] def shiftSpan(
    s: Int,
    e: Int,
    at: Int,
    count: Int,
    deleting: Boolean,
    axisMax: Int
  ): Option[(Int, Int)] =
    // A range that covers the complete edited axis models a whole-column/whole-row reference
    // (A:A / 1:1). Structural edits cannot make that reference partial: it must continue to cover
    // the complete axis. Besides preserving the reference's semantics, this keeps print areas and
    // preserved sqref tokens in their full-axis shape at the two cases the generic endpoint
    // algebra cannot distinguish: inserts at index 0 and any deletion.
    if s == 0 && e == axisMax then Some((0, axisMax))
    else if !deleting then
      val ns = if s >= at then s.toLong + count else s.toLong
      val ne = if e >= at then e.toLong + count else e.toLong
      if ns > axisMax then None
      else Some((ns.toInt, math.min(ne, axisMax.toLong).toInt))
    else
      val ns = if s < at then s else if s >= at + count then s - count else at
      val ne = if e < at then e else if e >= at + count then e - count else at - 1
      if ns > ne then None else Some((ns, ne))

  /**
   * Re-derive a table's column vector for a COLUMN-axis structural edit (GH-429). `newRange` is the
   * spec's range already mapped through [[shiftSpan]] (so `TableSpec.isValid` holds by
   * construction). Returns the updated spec plus the (absolute 0-based column index, name) of every
   * SYNTHESIZED column so the caller can stamp header cells; `None` drops the table.
   *
   *   - edit outside the span / pure translation: columns untouched
   *   - delete: drop the TableColumns at absolute indices in `[at, at+count)`; drop the table when
   *     none survive
   *   - insert strictly inside: splice `count` fresh `TableColumn(maxId+i, "ColumnN")` at the edit
   *     offset, names case-insensitively unique against the existing ones (Excel's scheme)
   */
  private[xl] def retabulateColumns(
    spec: TableSpec,
    newRange: CellRange,
    at: Int,
    count: Int,
    deleting: Boolean
  ): Option[(TableSpec, Vector[(Int, String)])] =
    val oldStart = spec.range.start.col.index0
    val oldEnd = spec.range.end.col.index0
    if deleting then
      val survivors = spec.columns.zipWithIndex.collect {
        case (c, i) if oldStart + i < at || oldStart + i >= at + count => c
      }
      Option.when(survivors.nonEmpty)(
        (spec.copy(range = newRange, columns = survivors), Vector.empty)
      )
    else if at <= oldStart || at > oldEnd then
      // left of the span (pure translation) or right of it (no-op): columns untouched
      Some((spec.copy(range = newRange), Vector.empty))
    else
      def freshName(taken: Set[String]): String =
        Iterator
          .from(1)
          .map(k => s"Column$k")
          .find(nm => !taken.contains(nm.toLowerCase))
          .getOrElse(s"Column${taken.size + 1}") // unreachable: the iterator is unbounded
      val maxId = spec.columns.map(_.id).maxOption.getOrElse(0L)
      val (fresh, _) = (0 until count).foldLeft(
        (Vector.empty[TableColumn], spec.columns.map(_.name.toLowerCase).toSet)
      ) { case ((acc, taken), i) =>
        val n = freshName(taken)
        (acc :+ TableColumn(maxId + i + 1, n), taken + n.toLowerCase)
      }
      val offset = at - newRange.start.col.index0
      val spliced = spec.columns.take(offset) ++ fresh ++ spec.columns.drop(offset)
      val stamps = fresh.zipWithIndex.map((c, i) => (at + i, c.name))
      Some((spec.copy(range = newRange, columns = spliced), stamps))

  /**
   * Highest priority present across the sheet's conditional formats (0 when none): typed rules'
   * priorities ∪ parsed `CfRule.Preserved` priorities ∪ priorities text-scanned from
   * `ConditionalFormat.Preserved` payloads (GH-136). Auto-priority allocation appends above this.
   */
  private[xl] def maxCfPriority(cfs: Vector[ConditionalFormat]): Int =
    cfs.foldLeft(0) {
      case (acc, ConditionalFormat.Rules(_, rules, _)) =>
        rules.foldLeft(acc)((a, r) => math.max(a, CfRule.priorityOf(r).getOrElse(0)))
      case (acc, ConditionalFormat.Preserved(xml)) =>
        ConditionalFormat.scanPriorities(xml).foldLeft(acc)(math.max)
    }

  /**
   * Saturating successor for auto-priority allocation (shared with the OOXML emitter's safety net):
   * `current + 1`, capped at `Int.MaxValue` so an existing ceiling priority can never wrap to a
   * schema-invalid negative.
   */
  private[xl] def nextCfPriority(current: Int): Int =
    if current == Int.MaxValue then current else current + 1

  /**
   * Shift a chart's data references that point at sheet `edited` (matched case-insensitively, the
   * FormulaShifter convention) through one structural axis edit (GH-222). Same clamp algebra as
   * merged ranges. Deletion semantics (total — no `#REF!` state in the typed model):
   *   - partial overlap → clamp to the surviving span
   *   - values fully deleted → DROP the series
   *   - categories fully deleted → `categories = None` (Excel falls back to 1..N)
   *   - name cell deleted → `name = None`
   */
  private[xl] def shiftChartReferences(
    chart: Chart,
    edited: String,
    rowAxis: Boolean,
    at: Int,
    count: Int,
    deleting: Boolean
  ): Chart =
    def axisStart(r: CellRange): Int =
      if rowAxis then r.start.row.index0 else r.start.col.index0
    def axisEnd(r: CellRange): Int =
      if rowAxis then r.end.row.index0 else r.end.col.index0
    def rebuild(ref: ARef, newIdx: Int): ARef =
      if rowAxis then ARef.from0(ref.col.index0, newIdx) else ARef.from0(newIdx, ref.row.index0)
    val axisMax = if rowAxis then Row.MaxIndex0 else Column.MaxIndex0
    // The shared shiftSpan clamp algebra: shift both endpoints; collapse-to-empty = None.
    def shiftRange(range: CellRange): Option[CellRange] =
      shiftSpan(axisStart(range), axisEnd(range), at, count, deleting, axisMax)
        .map((ns, ne) => CellRange(rebuild(range.start, ns), rebuild(range.end, ne)))
    def shiftCell(ref: ARef): Option[ARef] =
      val i = if rowAxis then ref.row.index0 else ref.col.index0
      shiftSpan(i, i, at, count, deleting, axisMax).map((ni, _) => rebuild(ref, ni))
    def matches(sheet: SheetName): Boolean = sheet.value.equalsIgnoreCase(edited)
    val shiftedSeries = chart.series.flatMap { series =>
      val newValues =
        if matches(series.values.sheet) then
          shiftRange(series.values.range).map(r => series.values.copy(range = r))
        else Some(series.values)
      newValues.map { values =>
        val newCats = series.categories.flatMap { cats =>
          if matches(cats.sheet) then shiftRange(cats.range).map(r => cats.copy(range = r))
          else Some(cats)
        }
        val newName = series.name.flatMap {
          case SeriesName.FromCell(sheet, ref) if matches(sheet) =>
            shiftCell(ref).map(SeriesName.FromCell(sheet, _))
          case other => Some(other)
        }
        // copy, not reconstruct: styling (fill, pointFills) survives the structural shift
        series.copy(values = values, categories = newCats, name = newName)
      }
    }
    chart.copy(series = shiftedSeries)

/**
 * Named factories are separate from the generated case-class factory so its constructor forwarders
 * retain their individual shapes on Scala 3.9.
 */
private[sheets] trait SheetFactories:
  /**
   * Create empty sheet with name.
   *
   * When called with a string literal, the name is validated at compile time and returns `Sheet`
   * directly. When called with a runtime expression, validation occurs at runtime and returns
   * `XLResult[Sheet]`.
   *
   * Validation rules (Excel sheet name constraints):
   *   - Cannot be empty
   *   - Maximum 31 characters
   *   - Cannot contain: : \ / ? * [ ]
   *
   * Examples:
   *   - `Sheet("Sales")` → `Sheet` (compile-time validated)
   *   - `Sheet(userInput)` → `XLResult[Sheet]` (runtime validated)
   *
   * The literal-vs-dynamic specialization is invisible at the call site — nothing in `Sheet(nm)`
   * hints that the return type changed. For names computed at runtime, prefer [[named]], which
   * spells the `XLResult` in its signature (GH-420).
   */
  @annotation.targetName("applyStringLiteral")
  transparent inline def apply(inline name: String): Sheet | XLResult[Sheet] =
    ${ com.tjclp.xl.macros.SheetLiteral.sheetImpl('name) }

  /**
   * Create an empty sheet from a name computed at runtime — the documented dynamic-name factory
   * (GH-420).
   *
   * Semantically identical to the dynamic branch of the union-typed `apply` (same [[SheetName]]
   * validation, same [[com.tjclp.xl.error.XLError.InvalidSheetName]] error), but non-inline with
   * the `XLResult` spelled in the signature, so the `.map`/`.unsafe` step is expected rather than a
   * surprise:
   *
   * {{{
   * val nm: String = config.sheetName
   * val sheet: XLResult[Sheet] = Sheet.named(nm).map(_.put(ref"A1", 1))
   * }}}
   */
  def named(name: String): XLResult[Sheet] =
    SheetName(name) match
      case Right(validName) => Right(Sheet(validName))
      case Left(err) => Left(XLError.InvalidSheetName(name, err))

  /** Create empty sheet with validated name */
  @annotation.targetName("applySheetName")
  def apply(name: SheetName): Sheet =
    Sheet(
      name,
      CellStore.empty,
      Set.empty,
      Map.empty,
      Map.empty,
      None,
      None,
      StyleRegistry.default,
      Map.empty,
      Map.empty
    )
