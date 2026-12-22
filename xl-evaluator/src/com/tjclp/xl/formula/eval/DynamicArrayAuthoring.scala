package com.tjclp.xl.formula.eval

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row, SheetName}
import com.tjclp.xl.cells.{Cell, CellError, CellValue, FormulaKind}
import com.tjclp.xl.error.XLError
import com.tjclp.xl.formula.Clock
import com.tjclp.xl.formula.ast.TExpr
import com.tjclp.xl.formula.graph.DependencyGraph
import com.tjclp.xl.sheets.{CellStore, Sheet, SheetEdits}
import com.tjclp.xl.sheets.styleSyntax.{getCellStyle, withCellStyle}
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.numfmt.NumFmt
import com.tjclp.xl.workbooks.Workbook

/**
 * GH-714: author an Excel 365 dynamic-array formula — what typing `=SORT(B1:B3)` into a cell of
 * Excel 365 stores.
 *
 * The anchor holds the formula as a dynamic-array record whose `ref` is the spill extent, cached at
 * the array's top-left value; every other cell of the extent holds its element as a plain constant
 * (Excel's own on-disk shape). The extent comes from evaluating the formula as an array at the
 * anchor — a scalar result is a 1x1 record, which is how Excel stores `=SUM(A1:A10*B1:B10)` typed
 * into one cell (no implicit intersection).
 *
 * A spill Excel would block (`#SPILL!`) is refused and nothing is written: xl does not model a
 * blocked spill as a value, and a later recalculation would overwrite a written `#SPILL!` with the
 * array's top-left value. The refusal is typed ([[SpillBlocked]]), so a caller derives both its
 * message and its remedy from the blocker, never from English text. Pure and total.
 */
private[xl] object DynamicArrayAuthoring:

  /**
   * The authored sheet, the record's extent, every cell whose value the authoring changed (the old
   * extent it cleared plus the new one — the seeds of the dependent refresh), why the anchor
   * carries no cache (`failure`: the formula could not be evaluated, or it reads its own spill
   * range — a circular reference in Excel — so it is written as an uncached 1x1 record, like any
   * putf whose evaluation fails), and the parsed formula (so a caller that inspects it — the CLI's
   * date auto-format — does not parse it again).
   */
  final case class Authored(
    sheet: Sheet,
    extent: CellRange,
    touched: Set[ARef],
    failure: Option[XLError],
    expr: TExpr[?]
  ):

    /** Whether the anchor carries its array's top-left value (no [[failure]]). */
    def cached: Boolean = failure.isEmpty

    /**
     * `numFmt` merged into the style of every cell of the extent (font, fill and borders kept) —
     * the one place the CLI's date auto-format and batch's `format` cover a spill.
     */
    def withNumFmt(numFmt: NumFmt): Authored =
      copy(sheet = extent.cells.foldLeft(sheet) { (s, r) =>
        s.withCellStyle(r, s.getCellStyle(r).getOrElse(CellStyle.default).withNumFmt(numFmt))
      })

  /** What stands in a dynamic array's way, with the blockers; each is a `#SPILL!` in Excel. */
  enum SpillBlocker derives CanEqual:
    /** Cells of the extent other than the anchor that hold a value or formula. */
    case Occupied(cells: Vector[ARef])

    /** Merged ranges the extent touches. */
    case Merged(ranges: Vector[CellRange])

    /** Other array records (anchor and range) reaching into the extent. */
    case ArrayRecord(records: Vector[(ARef, CellRange)])

    /** Tables (name and range) the extent overlaps. */
    case Table(tables: Vector[(String, CellRange)])

    /** A `rows`x`cols` spill that runs past XFD1048576. */
    case OffGrid(rows: Int, cols: Int)

    /**
     * A `rows`x`cols` spill of more than `limit` cells ([[ArrayResult.MaxCells]], one full column —
     * SEQUENCE's and INDIRECT's own bound): xl's guard, not Excel's, refused rather than
     * materialise that many constants (and their styles) in memory.
     */
    case TooLarge(rows: Int, cols: Int, limit: Long)

    /**
     * A plain write into cells of an existing anchor's spill, leaving the anchor in place: Excel
     * keeps the written values and shows `#SPILL!` at the anchor. (A contents clear there is not
     * refused: it leaves those cells as they are, [[clearContents]].)
     */
    case Overwritten(cells: Vector[ARef])

  /**
   * A spill Excel would block: the dynamic array `formula` (with its `=`) at `anchor`, the extent
   * it needs (None when it runs off the grid) and why. Message and hint both derive from `blocker`.
   */
  final case class SpillBlocked(
    formula: String,
    anchor: ARef,
    extent: Option[CellRange],
    blocker: SpillBlocker
  ) derives CanEqual:
    private def span: String = extent.fold(anchor.toA1)(_.toA1)

    /** The refusal as prose: the blockers and `(Excel shows #SPILL!)`; the remedy is [[hint]]. */
    def message: String = blocker match
      case SpillBlocker.Occupied(cells) =>
        s"spill range $span is blocked by ${listed(cells.map(_.toA1))} (Excel shows #SPILL!)"
      case SpillBlocker.Merged(ranges) =>
        s"spill range $span is blocked by merged cells ${listed(ranges.map(_.toA1))} " +
          "(Excel shows #SPILL!)"
      case SpillBlocker.ArrayRecord(records) =>
        val named = records.map((ref, r) => s"${ref.toA1} (${r.toA1})")
        s"spill range $span is blocked by the array formula at ${listed(named)} " +
          "(Excel shows #SPILL!)"
      case SpillBlocker.Table(tables) =>
        val named = tables.map((name, r) => s"$name (${r.toA1})")
        s"spill range $span overlaps table ${listed(named)}; " +
          "a dynamic array cannot spill into a table (Excel shows #SPILL!)"
      case SpillBlocker.OffGrid(rows, cols) =>
        s"a ${rows}x$cols spill from ${anchor.toA1} runs past the sheet's last cell " +
          "XFD1048576 (Excel shows #SPILL!)"
      case SpillBlocker.TooLarge(rows, cols, limit) =>
        s"a ${rows}x$cols spill from ${anchor.toA1} is ${count(rows.toLong * cols)} cells; xl " +
          s"authors a dynamic array of at most ${count(limit)} cells (one full column, the " +
          "SEQUENCE and INDIRECT guard), so nothing was written"
      case SpillBlocker.Overwritten(cells) =>
        val they = if cells.size == 1 then "it is" else "they are"
        s"${listed(cells.map(_.toA1))}: $they in the spill range $span of the dynamic array " +
          s"$formula at ${anchor.toA1}; writing there would block that spill " +
          "(Excel shows #SPILL!)"

    /** The next step for this blocker, naming what to act on. */
    def hint: String = blocker match
      case SpillBlocker.Occupied(cells) =>
        s"clear ${listed(cells.map(_.toA1))} or choose another anchor"
      case SpillBlocker.Merged(ranges) =>
        s"unmerge ${listed(ranges.map(_.toA1))} or choose another anchor"
      case SpillBlocker.ArrayRecord(records) =>
        s"clear or move the array formula at ${listed(records.map(_._1.toA1))}, " +
          "or choose another anchor"
      case SpillBlocker.Table(tables) =>
        s"choose an anchor whose spill misses table ${listed(tables.map(_._1))}, " +
          "or convert the table to a range"
      case SpillBlocker.OffGrid(rows, cols) =>
        s"choose an anchor with $rows row(s) and $cols column(s) of room before XFD1048576"
      case SpillBlocker.TooLarge(_, _, _) =>
        "bound the formula's ranges to the data (A1:A1000, not A:A), or write a plain formula"
      case SpillBlocker.Overwritten(_) =>
        s"overwrite or clear ${anchor.toA1} first (its spill goes with it), " +
          s"or write outside $span"

    /** The domain error, for callers without a typed channel. */
    def toXLError: XLError = XLError.FormulaError(formula, message)

  /** Why an authoring wrote nothing: the formula does not parse, or its spill is blocked. */
  enum Refusal derives CanEqual:
    case Invalid(error: XLError)
    case Blocked(spill: SpillBlocked)

    def toXLError: XLError = this match
      case Invalid(error) => error
      case Blocked(spill) => spill.toXLError

    def message: String = toXLError.message

  private val maxListed = 10

  private def count(n: Long): String = String.format(java.util.Locale.ROOT, "%,d", n)

  /**
   * Author `formula` as a dynamic array anchored at `anchor` (see the object's doc).
   *
   * `maxCells` bounds the WRITE: the formula is evaluated first and the result's dimensions are
   * checked before a cell of the spill is built or written, so a result over the cap
   * ([[SpillBlocker.TooLarge]]) is refused without materialising its cells, constants or styles.
   * Evaluation memory is bounded by the evaluator itself (#750): a whole-axis result (`=B:C`,
   * `=A:A*2`, `=A:A*{1,2,3}`) is held as its populated box plus a fill (one value, or one per row
   * or column), never cell by cell, and an array that must be built in full (SEQUENCE, INDIRECT, a
   * box past the limit) is refused past [[ArrayResult.MaxCells]] cells.
   *
   * A formula that reads its own spill range — its anchor (`=A1:A3` at A1), or a cell the spill
   * fills — is a circular reference in Excel, which then shows 0 rather than spilling: it is
   * written as an uncached 1x1 record whose `failure` says so, and the dependent refresh reports it
   * like any formula it cannot evaluate.
   */
  def author(
    wb: Workbook,
    sheet: Sheet,
    anchor: ARef,
    formula: String,
    clock: Clock,
    maxCells: Long = ArrayResult.MaxCells
  ): Either[Refusal, Authored] =
    val text = CellValue.canonicalFormulaText(formula)
    val full = s"=$text"
    // the anchor is a write like any other ([[releaseForWrite]]): over its own anchor it releases
    // the old spill; inside another live spill it is refused as Overwritten, the refusal and hint
    // a plain putf of the same cell gets
    (for
      expr <- SheetEvaluator.parseFormula(full).left.map(Refusal.Invalid(_))
      released <- releaseForWrite(sheet, Set(anchor)).left.map(Refusal.Blocked(_))
    yield (expr, released)).flatMap { case (expr, (cleared, clearedRefs)) =>
      val single = CellRange(anchor, anchor)
      val placed =
        cleared.put(anchor, CellValue.Formula(text, None, FormulaKind.dynamicArray(single)))
      def uncached(failure: XLError) =
        Right(Authored(placed, single, clearedRefs + anchor, Some(failure), expr))
      def circular(range: CellRange) = XLError.FormulaError(
        full,
        s"circular reference: the dynamic array at ${anchor.toA1} reads its own spill range " +
          s"${range.toA1}, so it is not spilled (Excel shows 0 and warns of the circular reference)"
      )
      // the anchor's own cell first, without evaluating: a self-read never reaches the evaluator
      // the book the formula reads: its own sheet's qualifiers and defined names resolve through it
      val book = wb.put(placed)
      if readsWithin(expr, placed.name, book, single) then uncached(circular(single))
      else
        SheetEvaluator.evaluateArrayValues(
          placed,
          full,
          anchor,
          Evaluator.instance,
          clock,
          Some(book)
        ) match
          // a host failure (not an error value): an uncached 1x1 record, reported by the refresh
          case Left(error) => uncached(error)
          case Right(array0) =>
            val array =
              if array0.isEmpty then ArrayResult.single(CellValue.Error(CellError.Calc))
              else array0
            val rows = array.rows
            val cols = array.cols
            def refuse(extent: Option[CellRange], blocker: SpillBlocker) =
              Left(Refusal.Blocked(SpillBlocked(full, anchor, extent, blocker)))
            // checked from the result's dimensions, before a cell of the spill is built or
            // written (#750: a whole-axis result such as `=B:C` is held sparsely until here)
            if array.cellCount > maxCells then
              refuse(None, SpillBlocker.TooLarge(rows, cols, maxCells))
            else
              spillExtent(anchor, rows, cols) match
                case None => refuse(None, SpillBlocker.OffGrid(rows, cols))
                // a spill over cells its own formula reads is circular: Excel does not spill it
                case Some(extent) if readsWithin(expr, placed.name, book, extent) =>
                  uncached(circular(extent))
                case Some(extent) =>
                  blocked(placed, extent, _ == anchor) match
                    case Some(blocker) => refuse(Some(extent), blocker)
                    case None =>
                      val kind = FormulaKind.dynamicArray(extent)
                      // within maxCells: small enough to build cell by cell
                      val grid =
                        Vector.tabulate(rows)(r => Vector.tabulate(cols)(c => array(r, c)))
                      val written = grid.iterator.zipWithIndex.foldLeft(placed) {
                        case (s, (row, r)) =>
                          row.iterator.zipWithIndex.foldLeft(s) { case (acc, (v, c)) =>
                            if r == 0 && c == 0 then
                              acc.put(anchor, CellValue.Formula(text, Some(v), kind))
                            else acc.put(anchor.shift(c, r), v)
                          }
                      }
                      val touched = clearedRefs ++ extent.cells.toSet
                      Right(Authored(written, extent, touched, None, expr))
    }

  /**
   * A plain (non-array) write of `targets` on `sheet`, applied to its dynamic arrays as Excel 365
   * applies it. A target that is a dynamic anchor releases its spill: the other cells of its extent
   * are cleared first ([[clearOwnSpill]]; the write then fills whichever of them it covers). A
   * target inside another anchor's spill whose anchor the write does not replace would block that
   * spill — Excel keeps the value and shows `#SPILL!` at the anchor, which xl cannot write (a
   * recalculation would overwrite it) — so it is refused, the first such anchor in reading order
   * named. Returns the released sheet and the cells it cleared (seeds of the dependent refresh). A
   * contents clear follows its own rule ([[clearContents]]).
   *
   * Costs one pass over the sheet's cells; a sheet without dynamic arrays is returned unchanged.
   */
  def releaseForWrite(
    sheet: Sheet,
    targets: Set[ARef]
  ): Either[SpillBlocked, (Sheet, Set[ARef])] =
    if targets.isEmpty then Right((sheet, Set.empty))
    else releaseCells(sheet, spillsOf(sheet), targets)

  /**
   * A multi-cell dynamic-array anchor of a sheet: the anchor, its formula text (without `=`) and
   * its spill extent. A 1x1 record has no spill to release or intrude on.
   */
  final case class Spill(anchor: ARef, formula: String, extent: CellRange) derives CanEqual

  /**
   * Every [[Spill]] of `sheet`, in reading order — one pass over its cells. A caller applying many
   * writes to one sheet (a batch) computes this once and keeps it current instead of rescanning.
   */
  def spillsOf(sheet: Sheet): Vector[Spill] =
    sheet.cells.iterator
      .flatMap(cell =>
        cell.value match
          case CellValue.Formula(text, _, arr: FormulaKind.ArrayFormula)
              if arr.isDynamicArray && arr.ref.start == cell.ref && arr.ref.cellCount > 1 =>
            Some(Spill(cell.ref, text, arr.ref))
          case _ => None
      )
      .toVector
      .sortBy(s => (s.anchor.row.index0, s.anchor.col.index0))

  /** [[releaseForWrite]] against `spills` already known for `sheet` (see [[spillsOf]]). */
  def releaseCells(
    sheet: Sheet,
    spills: Vector[Spill],
    targets: Set[ARef]
  ): Either[SpillBlocked, (Sheet, Set[ARef])] =
    // the targets, not the extent, are walked: a spill can be a whole column
    release(sheet, spills, targets.contains, extent => targets.iterator.filter(extent.contains))

  /**
   * [[releaseForWrite]] for targets given as ranges, against `spills` already known for `sheet`: no
   * range is expanded into its cells unless a refusal must list them, so a batch op over a large
   * range costs a pass over the sheet's spills, not over the range.
   */
  def releaseRanges(
    sheet: Sheet,
    spills: Vector[Spill],
    targets: Vector[CellRange]
  ): Either[SpillBlocked, (Sheet, Set[ARef])] =
    release(
      sheet,
      spills,
      r => targets.exists(_.contains(r)),
      extent => targets.iterator.flatMap(overlap(_, extent)).flatMap(_.cellsRowMajor)
    )

  /**
   * A live spill a contents clear reached into without its anchor: `kept` are the parts of the
   * cleared ranges inside its extent, left exactly as they were.
   */
  final case class KeptSpill(
    anchor: ARef,
    formula: String,
    extent: CellRange,
    kept: Vector[CellRange]
  ) derives CanEqual

  /**
   * A contents clear's outcome: the cleared sheet, the cells of released spills it emptied beyond
   * the ranges themselves (seeds of a dependent refresh), and the spills it left in place.
   */
  final case class ContentsCleared(sheet: Sheet, released: Set[ARef], kept: Vector[KeptSpill])
      derives CanEqual

  /**
   * GH-935: `Sheet.merge` with the dynamic arrays of the hidden cells released first. When the
   * upper-left cell is empty, the cell Excel moves into it ([[SheetEdits.mergeWinner]]) is moved
   * before anything is released, so its own content survives; then a hidden dynamic-array anchor
   * takes its whole spill with it, as [[clearContents]] clears it, rather than leaving its spilled
   * values behind with no formula to own them. Readers of a moved cell are not rewritten here (see
   * `CellMover.merge`). A sheet with no dynamic arrays is `sheet.merge(range)`.
   */
  def merge(sheet: Sheet, range: CellRange): Sheet =
    // a merge Excel refuses (an array formula or a data table in the way) changes nothing here;
    // the XLResult paths (CellMover.merge, Edit.Merge) report the refusal
    if SheetEdits.mergeRefusal(sheet, range).isDefined || SheetEdits.mergeIsNoOp(sheet, range)
    then sheet
    else mergeChecked(sheet, range)

  private def mergeChecked(sheet: Sheet, range: CellRange): Sheet =
    // spill children are never the winner (SheetEdits.mergeWinner skips them); the hidden area is
    // the merge's real extent (absorbed merges)
    val target = SheetEdits.mergeTarget(sheet, range)
    val winner = SheetEdits.mergeWinner(sheet, range)
    // GH-935 review 3: every spill the merge will block is released BEFORE anything moves, so a
    // moved cell can never be cleared as a spill child, and a moved dynamic-array anchor leaves no
    // spilled value behind as a constant: it moves as a 1x1 anchor and evaluates to #SPILL! (its
    // spill now starts in a merged cell), as Excel shows a dynamic array in a merged cell
    val blocking = spillsOf(sheet).filter(_.extent.intersects(target))
    val preReleased = blocking.foldLeft(sheet)((acc, s) => blockSpill(acc, s))
    val moved = winner.fold(preReleased)(w => SheetEdits.moveCell(preReleased, w.ref, target.start))
    val hidden = SheetEdits.hiddenByMerge(target)
    val spills = if hidden.isEmpty then Vector.empty else spillsOf(moved)
    val released = if spills.isEmpty then moved else clearContents(moved, spills, hidden).sheet
    releaseMergedSpills(released.merge(range))

  /**
   * GH-935 review: every dynamic array on `sheet` whose spill range now holds a merged cell is
   * blocked, as Excel blocks it: the anchor shows `#SPILL!` and the spill range is EMPTY, so its
   * readers see blanks. The spilled values are cleared ([[clearValues]]) and the anchor is left a
   * 1x1 record cached at `#SPILL!`, the shape `author` gives an anchor that does not spill; the
   * evaluator keeps it at `#SPILL!` while its result would spill into a merge, and an unmerge
   * re-spills it ([[respillAfterUnmerge]]).
   */
  def releaseMergedSpills(sheet: Sheet): Sheet =
    if sheet.mergedRanges.isEmpty then sheet
    else
      spillsOf(sheet)
        .filter(s => sheet.mergedRanges.exists(_.intersects(s.extent)))
        .foldLeft(sheet)(blockSpill)

  /** `s` blocked: its spilled values cleared, its anchor a 1x1 record cached at `#SPILL!`. */
  private def blockSpill(sheet: Sheet, s: Spill): Sheet =
    val (cleared, _) = clearOwnSpill(sheet, s.anchor)
    cleared.put(
      s.anchor,
      CellValue.Formula(
        s.formula,
        Some(CellValue.Error(CellError.Spill)),
        FormulaKind.dynamicArray(CellRange(s.anchor, s.anchor))
      )
    )

  /**
   * GH-935 review: after an unmerge, re-spill every dynamic-array anchor of `sheetName` that is
   * cached at `#SPILL!`: [[author]] evaluates it again and spills it when nothing blocks it any
   * more. An anchor still blocked (or failing) is left exactly as it was. Returns the workbook and
   * the cells whose content changed (the anchors and their new spill), the seeds of a refresh.
   */
  def respillAfterUnmerge(wb: Workbook, sheetName: SheetName, clock: Clock): (Workbook, Set[ARef]) =
    respillOnSheet(wb, sheetName, clock)

  /**
   * GH-935 review 3: re-establish every truncated dynamic array of the book. An anchor stored as a
   * 1x1 record (the shape a blocked spill is left in) is evaluated again by [[author]], which
   * spills it when its result is larger and nothing blocks it any more, whatever its cached value
   * says: so ANY path that removes what blocked it (an unmerge, `clear --styles`/`--all`, a
   * streamed unmerge) followed by a recalculation restores the spill. An anchor still blocked, a
   * scalar result, or a failure leaves the record exactly as it was. Returns the book and the cells
   * whose content changed, by sheet: the seeds of a dependent refresh.
   */
  def respillTruncated(wb: Workbook, clock: Clock): (Workbook, Map[SheetName, Set[ARef]]) =
    wb.sheets.map(_.name).foldLeft((wb, Map.empty[SheetName, Set[ARef]])) {
      case ((acc, seeds), name) =>
        val (next, changed) = respillOnSheet(acc, name, clock)
        (next, if changed.isEmpty then seeds else seeds.updated(name, changed))
    }

  /** [[respillTruncated]] for one sheet: the book and the cells whose value changed. */
  def respillOnSheet(wb: Workbook, sheetName: SheetName, clock: Clock): (Workbook, Set[ARef]) =
    wb(sheetName).toOption.fold((wb, Set.empty[ARef])) { sheet =>
      val truncated = sheet.cells.iterator.collect {
        case Cell(ref, CellValue.Formula(text, _, k: FormulaKind.ArrayFormula), _, _)
            if k.isDynamicArray && k.ref.start == ref && k.ref.cellCount == 1 =>
          (ref, text)
      }.toVector
      truncated.foldLeft((wb, Set.empty[ARef])) { case ((accWb, seeds), (anchor, text)) =>
        accWb(sheetName).toOption
          .flatMap(current =>
            author(accWb, current, anchor, text, clock).toOption
              .filter(a => a.failure.isEmpty && a.extent.cellCount > 1)
              .map(a => (current, a))
          )
          .fold((accWb, seeds)) { (before, a) =>
            val changed = a.extent.cells
              .filter(r => before.cells.get(r).map(_.value) != a.sheet.cells.get(r).map(_.value))
            (accWb.put(a.sheet), seeds ++ changed)
          }
      }
    }

  /**
   * A contents clear of `ranges` on `sheet`, applied to its dynamic arrays as Excel 365 applies it:
   * every cell of the ranges is emptied, except the cells of a live spill whose anchor the clear
   * leaves in place — Excel keeps a spill's cells while its anchor stays, so clearing them changes
   * nothing, and the rest of the clear still happens ([[KeptSpill]], for the caller to report). A
   * cleared anchor takes its whole spill with it, inside the ranges or not. `spills` are the
   * sheet's ([[spillsOf]]); the ranges are matched as ranges, never expanded.
   *
   * GH-886: like Excel's Clear Contents, an emptied cell keeps its style but loses its hyperlink; a
   * cell with no style is removed, unless its row or column has a default style (GH-897): a cell
   * with no record takes that row's or column's style, so the emptied cell keeps its record, with
   * no style of its own, and stays on the default format; so does a released spill cell there. The
   * keep rule is the library's [[SheetEdits.keepsRecordWhenCleared]] (GH-908), so this and
   * `SheetEdits.clear` cannot drift apart. `keepFormatting = false` removes every emptied cell
   * outright, for a clear that drops the formatting too (`clear --all`).
   */
  def clearContents(
    sheet: Sheet,
    spills: Vector[Spill],
    ranges: Vector[CellRange],
    keepFormatting: Boolean = true
  ): ContentsCleared =
    val targeted = (r: ARef) => ranges.exists(_.contains(r))
    val (released, cleared) = spills
      .filter(s => targeted(s.anchor))
      .foldLeft((sheet, Set.empty[ARef])) { case ((current, acc), s) =>
        val (next, emptied) = clearOwnSpill(current, s.anchor)
        (next, acc ++ emptied)
      }
    val kept = spills
      .filterNot(s => targeted(s.anchor))
      .flatMap(s =>
        val parts = ranges.flatMap(overlap(_, s.extent)).distinct
        Option.when(parts.nonEmpty)(KeptSpill(s.anchor, s.formula, s.extent, parts))
      )
    val keep = (r: ARef) => kept.exists(_.kept.exists(_.contains(r)))
    val emptied = (r: ARef) => targeted(r) && !keep(r)
    val remaining =
      if keepFormatting then
        // GH-897: a released spill cell that `clearValues` dropped (no style, no hyperlink) gets
        // a bare record too when its row or column is styled, inside the ranges or not
        val pinned = cleared.iterator
          .filterNot(released.cells.contains)
          .flatMap(sheet.cells.get)
          .filter(SheetEdits.keepsRecordWhenCleared(sheet, _))
          .map(_.copy(value = CellValue.Empty))
        CellStore.from(released.cells.iterator.flatMap { cell =>
          if !emptied(cell.ref) then Some(cell)
          else
            Option.when(SheetEdits.keepsRecordWhenCleared(sheet, cell))(
              cell.copy(value = CellValue.Empty, hyperlink = None)
            )
        } ++ pinned)
      else CellStore.from(released.cells.iterator.filterNot(c => emptied(c.ref)))
    // #931: the cleared ranges lose their range hyperlinks' coverage too, as their own links
    val unlinked = ranges.foldLeft(released.copy(cells = remaining))(
      _.removeRangeHyperlinkCoverage(_)
    )
    ContentsCleared(unlinked, cleared, kept)

  /** The cells two ranges share, as a range; None when they do not meet. */
  private def overlap(a: CellRange, b: CellRange): Option[CellRange] =
    Option.when(a.intersects(b))(
      CellRange(
        ARef.from0(
          a.colStart.index0.max(b.colStart.index0),
          a.rowStart.index0.max(b.rowStart.index0)
        ),
        ARef.from0(a.colEnd.index0.min(b.colEnd.index0), a.rowEnd.index0.min(b.rowEnd.index0))
      )
    )

  private def release(
    sheet: Sheet,
    spills: Vector[Spill],
    targeted: ARef => Boolean,
    targetedIn: CellRange => Iterator[ARef]
  ): Either[SpillBlocked, (Sheet, Set[ARef])] =
    if spills.isEmpty then Right((sheet, Set.empty))
    else
      val intrusion = spills.iterator
        .filterNot(s => targeted(s.anchor))
        .flatMap { s =>
          val hit = targetedIn(s.extent)
            .filter(_ != s.anchor)
            .toVector
            .distinct
            .sortBy(r => (r.row.index0, r.col.index0))
          Option.when(hit.nonEmpty)(
            SpillBlocked(s"=${s.formula}", s.anchor, Some(s.extent), SpillBlocker.Overwritten(hit))
          )
        }
        .nextOption()
      intrusion.toLeft {
        spills
          .filter(s => targeted(s.anchor))
          .foldLeft((sheet, Set.empty[ARef])) { case ((current, acc), s) =>
            val (next, cleared) = clearOwnSpill(current, s.anchor)
            (next, acc ++ cleared)
          }
      }

  /**
   * Whether `expr`, a formula on `sheet`, reads a cell of `range` there: a reference or a range
   * meeting it, unqualified or qualified with its own sheet's name (`Sheet1!A1:A3`, `'My
   * Sheet'!A1:A3`, matched case-insensitively as Excel resolves it), or a defined name whose target
   * does ([[DependencyGraph.localReads]], the graph's own walk). Ranges are compared, never
   * expanded, so a whole-column operand costs nothing extra.
   *
   * Static reads only: a dynamic reference (`INDIRECT("A2:A4")`, `OFFSET(A1,1,0,3)`) that resolves
   * into the extent is not seen, so such a formula spills where Excel reports a circular reference.
   * Deliberately not refused wholesale: most INDIRECT/OFFSET spills read elsewhere.
   */
  private def readsWithin(
    expr: TExpr[?],
    sheet: SheetName,
    book: Workbook,
    range: CellRange
  ): Boolean =
    val (cells, ranges) = DependencyGraph.localReads(expr, sheet, Some(book))
    cells.exists(range.contains) || ranges.exists(_.intersects(range))

  /**
   * Releasing a dynamic anchor's spill clears the cells its spill filled (values only; styles
   * stay), so re-authoring a shrinking spill or overwriting the anchor leaves no stale children. A
   * legacy (CSE) extent is left alone: its cells are the user's to clear.
   */
  private def clearOwnSpill(sheet: Sheet, anchor: ARef): (Sheet, Set[ARef]) =
    sheet.cells.valueAt(anchor) match
      case CellValue.Formula(_, _, arr: FormulaKind.ArrayFormula)
          if arr.isDynamicArray && arr.ref.start == anchor =>
        val children = arr.ref.cells
          .filter(_ != anchor)
          .filter { r =>
            sheet.cells.get(r).exists(_.value != CellValue.Empty)
          }
          .toSet
        (clearValues(sheet, children), children)
      case _ => (sheet, Set.empty)

  /**
   * `refs` emptied of their values; a cell that keeps a style or hyperlink stays as an empty cell,
   * any other is removed. What releasing a spill does to its cells, for a caller that releases
   * after its own write (copy and fill read the cells a release would clear).
   */
  def clearValues(sheet: Sheet, refs: Set[ARef]): Sheet =
    val cells = refs.foldLeft(sheet.cells) { (acc, r) =>
      acc.get(r) match
        case Some(cell) if cell.styleId.isDefined || cell.hyperlink.isDefined =>
          acc.updated(cell.withValue(CellValue.Empty))
        case Some(_) => acc.removed(r)
        case None => acc
    }
    sheet.copy(cells = cells)

  /**
   * #737: a stored dynamic spill that can contribute member cells to a recalculation. Apply the
   * same write bound as authoring before expanding an extent from an untrusted workbook.
   */
  private[xl] def storedSpill(anchor: ARef, array: FormulaKind.ArrayFormula): Boolean =
    val range = array.ref
    array.isDynamicArray && range.start == anchor &&
    anchor.row.index0 >= 0 && anchor.col.index0 >= 0 &&
    range.end.row.index0 <= Row.MaxIndex0 && range.end.col.index0 <= Column.MaxIndex0 &&
    range.cellCount > 1L && range.cellCount <= ArrayResult.MaxCells

  /**
   * #737: the array-record check from [[blocked]], for all existing spills at once. Two records can
   * overlap without either anchor lying in the other range. Visit them in start-row order and keep
   * the furthest-reaching record per column. Every new intersection marks both records. An earlier
   * record hidden by a longer one has already been marked where those two met. Cost after sorting
   * is proportional to the sum of widths, with at most one entry per column.
   */
  private[eval] def overlappingRecords(sheet: Sheet): Set[ARef] =
    val records = sheet.cells.iterator.collect {
      case Cell(at, CellValue.Formula(_, _, a: FormulaKind.ArrayFormula), _, _) => at -> a.ref
      case Cell(at, CellValue.Formula(_, _, d: FormulaKind.DataTable), _, _) => at -> d.ref
    }.toVector
    if records.size < 2 then Set.empty
    else
      val furthest = scala.collection.mutable.Map.empty[Int, (Int, ARef)]
      val crossed = Set.newBuilder[ARef]
      records.sortBy(_._2.start.row.index0).foreach { (at, range) =>
        val top = range.start.row.index0
        val last = range.end.row.index0
        val left = math.max(0, range.start.col.index0)
        val right = math.min(Column.MaxIndex0, range.end.col.index0)
        (left to right).foreach { col =>
          val previous = furthest.get(col)
          previous.foreach { (end, other) =>
            if end >= top then
              crossed += at
              crossed += other
          }
          if previous.forall(_._1 < last) then furthest.update(col, last -> at)
        }
      }
      crossed.result()

  /** The extent of a `rows`x`cols` spill from `anchor`; None when it runs past XFD1048576. */
  private[formula] def spillExtent(anchor: ARef, rows: Int, cols: Int): Option[CellRange] =
    val lastCol = anchor.col.index0.toLong + cols - 1
    val lastRow = anchor.row.index0.toLong + rows - 1
    Option.when(lastCol <= Column.MaxIndex0 && lastRow <= Row.MaxIndex0)(
      CellRange(anchor, ARef.from0(lastCol.toInt, lastRow.toInt))
    )

  /**
   * Why Excel would show `#SPILL!` for `extent`, in Excel's own order of checks; None when clear.
   * `replaced` names the cells the write itself fills (the anchor; for a copied spill, every cell
   * the copy writes): their old values and array records do not block.
   */
  def blocked(sheet: Sheet, extent: CellRange, replaced: ARef => Boolean): Option[SpillBlocker] =
    val occupied = extent.cellsRowMajor
      .filterNot(replaced)
      .filter(r => sheet.cells.get(r).exists(_.value != CellValue.Empty))
      .toVector
    lazy val merges = sheet.mergedRanges.filter(_.intersects(extent)).toVector.sortBy(rowMajor)
    lazy val arrays = sheet.cells.iterator
      .filterNot(cell => replaced(cell.ref))
      .flatMap(cell =>
        cell.value match
          case CellValue.Formula(_, _, arr: FormulaKind.ArrayFormula)
              if arr.ref.intersects(extent) =>
            Some(cell.ref -> arr.ref)
          case _ => None
      )
      .toVector
      .sortBy((ref, _) => (ref.row.index0, ref.col.index0))
    lazy val tables = sheet.tables.values
      .filter(_.range.intersects(extent))
      .toVector
      .sortBy(_.name)
      .map(t => t.name -> t.range)
    if occupied.nonEmpty then Some(SpillBlocker.Occupied(occupied))
    else if merges.nonEmpty then Some(SpillBlocker.Merged(merges))
    else if arrays.nonEmpty then Some(SpillBlocker.ArrayRecord(arrays))
    else if tables.nonEmpty then Some(SpillBlocker.Table(tables))
    else None

  private def rowMajor(r: CellRange): (Int, Int) = (r.start.row.index0, r.start.col.index0)

  /** At most ten names, then `… (+N more)`. */
  private def listed(names: Vector[String]): String =
    val shown = names.take(maxListed).mkString(", ")
    if names.size > maxListed then s"$shown, … (+${names.size - maxListed} more)" else shown
