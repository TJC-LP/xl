package com.tjclp.xl.cli.helpers

import scala.annotation.tailrec

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row, SheetName}
import com.tjclp.xl.cells.{ArrayMode, CellValue, FormulaKind}
import com.tjclp.xl.cli.contract.OffGridHit
import com.tjclp.xl.formula.SheetEvaluator
import com.tjclp.xl.formula.eval.{DynamicArrayAuthoring, EvalFormulaSupport}
import com.tjclp.xl.ops.OffGridRef
import com.tjclp.xl.sheets.Sheet

/**
 * The `copy` verb and the `copy` batch op share this forwarder onto `Sheet.copyRange` /
 * `copyRangeFrom` (ADR-017 §2.12, W2.1). The pure semantics live in xl-core — source cells
 * snapshotted before any write (an overlapping same-sheet copy reads the pre-copy state),
 * cross-sheet targets, relative references shifted through the evaluator's `FormulaSupport`
 * (unparseable text copies as written), styles travelling with their cells, `valuesOnly` pasting
 * cached values. What stays here is what needs the evaluator: a `valuesOnly` paste of an UNCACHED
 * formula evaluates it against the source sheet, copied formulas are cached against the finished
 * target sheet (a fixed-point pass, so lookups over freshly copied siblings see their caches), and
 * the target sheet's transitive dependents are recalculated unless `recalcDependents` is false
 * (GH-468 `--no-recalc`, which leaves every other cache as it was). `cacheCopiedFormulas = false`
 * lets a caller own the complete post-copy evaluation and its diagnostics.
 */
object CopyOps:

  /**
   * Validate that `source` and `target` have identical dimensions.
   *
   * Returns `Left` with a user-facing message when they differ, `Right(())` when they match.
   * Extracted so both CLI and batch paths produce the same error text.
   */
  def validateDimensions(source: CellRange, target: CellRange): Either[String, Unit] =
    val srcRowCount = Row.index0(source.rowEnd) - Row.index0(source.rowStart) + 1
    val srcColCount = Column.index0(source.colEnd) - Column.index0(source.colStart) + 1
    val tgtRowCount = Row.index0(target.rowEnd) - Row.index0(target.rowStart) + 1
    val tgtColCount = Column.index0(target.colEnd) - Column.index0(target.colStart) + 1
    if srcRowCount == tgtRowCount && srcColCount == tgtColCount then Right(())
    else
      Left(
        s"Source (${srcRowCount}x${srcColCount}) and target (${tgtRowCount}x${tgtColCount}) dimensions mismatch. " +
          "Use a single target cell to auto-expand, or specify matching range."
      )

  /**
   * Copy `sourceRange` cells from `sourceSheet` into `targetSheet` at `targetRange` (same
   * dimensions — the caller validates with [[validateDimensions]]; the same sheet when the names
   * agree). Empty source cells leave their target unchanged. `Left` only when the formula support
   * refuses a shift, which the evaluator's never does; the CLI paths map it to a domain error.
   */
  def copyRange(
    wb: Workbook,
    sourceSheet: Sheet,
    sourceRange: CellRange,
    targetSheet: Sheet,
    targetRange: CellRange,
    valuesOnly: Boolean,
    recalcDependents: Boolean = true,
    cacheCopiedFormulas: Boolean = true
  ): XLResult[Workbook] =
    copyRangeReporting(
      wb,
      sourceSheet,
      sourceRange,
      targetSheet,
      targetRange,
      valuesOnly,
      recalcDependents,
      cacheCopiedFormulas
    ).map(_._1)

  /**
   * GH-714: the target cells a copy writes — those whose source cell exists (an empty source leaves
   * its target unchanged).
   */
  def writtenCells(
    sourceSheet: Sheet,
    sourceRange: CellRange,
    targetRange: CellRange
  ): Set[ARef] =
    sourceRange.cellsRowMajor
      .zip(targetRange.cellsRowMajor)
      .collect { case (source, target) if sourceSheet.cells.contains(source) => target }
      .toSet

  /**
   * GH-714: a copy onto the target sheet's dynamic arrays, by the put/putf rule
   * ([[DynamicArrayAuthoring.releaseForWrite]]): writing over an anchor releases its spill, writing
   * into a live spill is refused. Returns the cells to clear AFTER the copy — the released spill
   * cells it does not overwrite itself; clearing first could empty cells the copy still reads.
   */
  def releasedBy(
    sourceSheet: Sheet,
    sourceRange: CellRange,
    targetSheet: Sheet,
    targetRange: CellRange
  ): Either[DynamicArrayAuthoring.SpillBlocked, Set[ARef]] =
    releasedBy(
      sourceSheet,
      sourceRange,
      targetSheet,
      targetRange,
      DynamicArrayAuthoring.spillsOf(targetSheet)
    )

  /**
   * GH-714: a copy that includes a dynamic spill whole pastes it with its shifted extent
   * (`SheetEdits`), so the target extent must be one Excel can spill into: the authoring blockers
   * ([[DynamicArrayAuthoring.blocked]]) — a merge, a table, another array record, a cell the copy
   * does not overwrite — are checked on the target before anything is written. A blocked one is
   * refused, as authoring it would be: degrading it to a 1x1 record would still leave Excel a
   * `#SPILL!` (its copied constants and the merge or table would block the re-spill). A values-only
   * copy pastes no record.
   */
  def copiedSpillBlocked(
    sourceSheet: Sheet,
    sourceRange: CellRange,
    targetSheet: Sheet,
    targetRange: CellRange,
    valuesOnly: Boolean
  ): Option[DynamicArrayAuthoring.SpillBlocked] =
    if valuesOnly then None
    else
      val colDelta = Column.index0(targetRange.start.col) - Column.index0(sourceRange.start.col)
      val rowDelta = Row.index0(targetRange.start.row) - Row.index0(sourceRange.start.row)
      lazy val written = writtenCells(sourceSheet, sourceRange, targetRange)
      DynamicArrayAuthoring
        .spillsOf(sourceSheet)
        .iterator
        .filter(s => sourceRange.contains(s.extent.start) && sourceRange.contains(s.extent.end))
        .flatMap { s =>
          for
            start <- s.extent.start.tryShift(colDelta, rowDelta)
            end <- s.extent.end.tryShift(colDelta, rowDelta)
            extent = CellRange(start, end)
            blocker <- DynamicArrayAuthoring.blocked(targetSheet, extent, written.contains)
          yield DynamicArrayAuthoring.SpillBlocked(s"=${s.formula}", start, Some(extent), blocker)
        }
        .nextOption()

  /** [[releasedBy]] against the target sheet's spills already known (a batch's index). */
  def releasedBy(
    sourceSheet: Sheet,
    sourceRange: CellRange,
    targetSheet: Sheet,
    targetRange: CellRange,
    spills: Vector[DynamicArrayAuthoring.Spill]
  ): Either[DynamicArrayAuthoring.SpillBlocked, Set[ARef]] =
    if spills.isEmpty then Right(Set.empty)
    else
      val written = writtenCells(sourceSheet, sourceRange, targetRange)
      DynamicArrayAuthoring
        .releaseCells(targetSheet, spills, written)
        .map(_._2 -- written)

  /**
   * GH-628: [[copyRange]], also reporting every target cell whose formula gained a `#REF!` because
   * the displacement carried a reference off the grid — the `copy` verb's and batch op's
   * `OFF_GRID_REF` warning. `release` ([[releasedBy]]) is cleared from the target once the copy is
   * written, before caching and the dependent refresh.
   */
  def copyRangeReporting(
    wb: Workbook,
    sourceSheet: Sheet,
    sourceRange: CellRange,
    targetSheet: Sheet,
    targetRange: CellRange,
    valuesOnly: Boolean,
    recalcDependents: Boolean = true,
    cacheCopiedFormulas: Boolean = true,
    release: Set[ARef] = Set.empty
  ): XLResult[(Workbook, Vector[OffGridHit])] =
    val colDelta = Column.index0(targetRange.start.col) - Column.index0(sourceRange.start.col)
    val rowDelta = Row.index0(targetRange.start.row) - Row.index0(sourceRange.start.row)
    def targetOf(src: ARef): ARef =
      ARef.from0(Column.index0(src.col) + colDelta, Row.index0(src.row) + rowDelta)

    // The source formula cells that paste as formulas (values-only: as their value). A data-table
    // record always pastes its cached constant (GH-430) and needs no evaluator phase.
    val liveFormulas: Vector[(ARef, String, Option[CellValue])] =
      sourceRange.cells.toVector.flatMap { src =>
        sourceSheet.cells.valueAt(src) match
          case CellValue.Formula(_, _, _: FormulaKind.DataTable) => None
          case CellValue.Formula(expr, cached, _) => Some((src, expr, cached))
          case _ => None
      }

    val copied: XLResult[(Sheet, Vector[OffGridRef])] =
      targetSheet.copyRangeReporting(sourceSheet, sourceRange, targetRange, valuesOnly)(using
        EvalFormulaSupport
      )

    copied.map { (pasted, offGrid) =>
      val pure = DynamicArrayAuthoring.clearValues(pasted, release)
      val materialized =
        if valuesOnly then
          // Sheet.copyRange pastes Empty for an uncached formula; the CLI evaluates it against the
          // source sheet first and pastes the value when the evaluation succeeds.
          liveFormulas.foldLeft(pure) {
            case (s, (src, _, None)) =>
              // the source cell as it is: at its position and by its record kind
              SheetEvaluator
                .evaluateCell(sourceSheet)(src, workbook = Some(wb))
                .fold(_ => s, value => s.put(targetOf(src), value))
            case (s, _) => s
          }
        else pure
      val cached =
        if valuesOnly || !cacheCopiedFormulas || liveFormulas.isEmpty then materialized
        else populateFormulaCaches(materialized, wb, liveFormulas.map((src, _, _) => targetOf(src)))
      val wbWithCopied = wb.put(cached)
      // #891: the public after-edit seam every write ends with: the targeted pass, or on a book
      // whose calcPr iterates the full iterative recalculation (a targeted pass would strip the
      // cycle's warm caches). Its errors reach the run's end-of-edit recalculation summary.
      val result =
        if recalcDependents then
          val pasted = targetRange.cells.toSet ++ release
          keepArrayMembers(
            wbWithCopied,
            wbWithCopied.recalculateAfterEdit(cached.name, pasted, RecalcOptions()).workbook,
            cached.name,
            pasted
          )
        else wbWithCopied
      (result, OffGridHit.of(targetSheet.name, offGrid))
    }

  /**
   * #949, #737: a batch `copy`'s own recalculation leaves an array's other cells as they were
   * (unless the copy pasted them), so the batch's end-of-edit refresh sees only the cells its ops
   * wrote: it rewrites those array cells itself, and neither pins them nor refuses them on .xlsb.
   */
  private def keepArrayMembers(
    before: Workbook,
    after: Workbook,
    target: SheetName,
    pasted: Set[ARef]
  ): Workbook =
    after.sheets.foldLeft(after) { (wb, sheet) =>
      before(sheet.name).toOption.filterNot(_ eq sheet).fold(wb) { old =>
        val members = old.cells.iterator.flatMap { cell =>
          cell.value match
            case CellValue.Formula(_, _, arr: FormulaKind.ArrayFormula)
                if (arr.mode == ArrayMode.Legacy && arr.ref.cellCount > 1L) ||
                  DynamicArrayAuthoring.storedSpill(cell.ref, arr) =>
              arr.ref.cells.filter(r => r != cell.ref && !(sheet.name == target && pasted(r)))
            case _ => Iterator.empty
        }
        val kept = members.foldLeft(sheet) { (s, r) =>
          old.cells.get(r).fold(s.remove(r))(s.put)
        }
        if kept eq sheet then wb else wb.put(kept)
      }
    }

  /**
   * Populate caches for the copied formulas against the final target-sheet state.
   *
   * Some evaluator paths (notably lookup/match functions over ranges) only consult formula caches
   * rather than recursively evaluating uncached sibling formulas. We therefore iterate until the
   * copied formula caches reach a fixed point, rebuilding workbook context from the current sheet
   * state on each step so same-sheet-qualified refs like `Sheet1!A1:B2` also see freshly-populated
   * sibling caches.
   *
   * The pass count is bounded by the number of copied formulas. In the worst acyclic case, each
   * pass resolves one more layer of dependencies. Cyclic or otherwise unevaluable formulas remain
   * uncached (`None`), matching the prior best-effort behavior.
   */
  private def populateFormulaCaches(sheet: Sheet, wb: Workbook, refs: Vector[ARef]): Sheet =
    @tailrec
    def loop(currentSheet: Sheet, passesRemaining: Int): Sheet =
      val nextSheet = refs.foldLeft(currentSheet) { (s, ref) =>
        s.cells.valueAt(ref) match
          // the pasted record keeps its kind: a single-cell array formula stays one
          case formula: CellValue.Formula =>
            val cached =
              SheetEvaluator.evaluateCell(s)(ref, workbook = Some(wb.put(s))).toOption
            s.put(ref, formula.copy(cachedValue = cached))
          case _ => s
      }
      if nextSheet == currentSheet || passesRemaining <= 1 then nextSheet
      else loop(nextSheet, passesRemaining - 1)

    loop(sheet, refs.length.max(1))
