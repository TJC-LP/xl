package com.tjclp.xl.sheets

import com.tjclp.xl.addressing.CellRange

/**
 * Sheet-level `<autoFilter>` overlay state (GH-429) — the lift-and-overlay tri-state.
 *
 * The full autoFilter element (filterColumn criteria, sortState) rides the GH-232 preservedKnown
 * passthrough untyped; only its `ref` range is lifted here so structural edits can move it. On
 * write the model state is overlaid onto the preserved element: `Ranged` replaces only the `ref`
 * attribute (children verbatim; a fresh minimal element when no source exists), `Remove` deletes
 * the element, and `Sheet.autoFilter = None` is the passive default (source XML rides through
 * verbatim — the FreezePane/tabColor precedent).
 *
 * The tri-state is required: a plain `Option[CellRange]` could not distinguish "never modeled" from
 * "collapsed by a structural delete", and would resurrect a stale filter.
 *
 * Documented limitations: interior column edits misalign `filterColumn@colId` (colId is
 * range-relative, so row edits and left-of-range column edits are safe — the dominant field cases);
 * `sortState` rides stale (Excel-tolerated). The sheet's `_xlnm._FilterDatabase` name is a workbook
 * name: structural edits shift it like any name, and the CLI's `autofilter` verb and batch op
 * rewrite it to the new range as Excel does (#460).
 */
enum AutoFilterState derives CanEqual:
  /** The filter covers `ref`; structural edits shift it like every other sqref-shaped range. */
  case Ranged(ref: CellRange)

  /** Actively strip the sheet's autoFilter on write (the range collapsed into a deletion). */
  case Remove

  /** A programmatic filter with one criterion per zero-based column of the range. */
  case Filtered(ref: CellRange, columns: Vector[FilterColumn])

  def rangeOption: Option[CellRange] = this match
    case Ranged(r) => Some(r)
    case Filtered(r, _) => Some(r)
    case Remove => None
