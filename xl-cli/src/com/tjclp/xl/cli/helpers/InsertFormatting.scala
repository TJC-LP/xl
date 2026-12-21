package com.tjclp.xl.cli.helpers

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.cells.Cell
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.cli.contract.{CliError, CliException, ErrorCode}

/** Copy only formatting within the same sheet, so style IDs stay in the same registry. */
private[cli] object InsertFormatting:

  // Match the one-column materialization budget used for spill authoring. Count only
  // actual records to create, so a sparse input is never charged for its bounding box.
  private val MaxCopies = Row.MaxIndex0.toLong + 1

  def copyFrom(
    original: Sheet,
    moved: Sheet,
    isRow: Boolean,
    source: Int,
    targets: Range
  ): Either[CliException, Sheet] =
    def ref(axis: Int, cross: Int): ARef =
      if isRow then ARef.from0(cross, axis) else ARef.from0(axis, cross)

    val last = if isRow then Column.MaxIndex0 else Row.MaxIndex0
    val band = CellRange(ref(source, 0), ref(source, last))
    // An unstyled record in a styled row or column overrides the axis style with General
    // (#897). Keep that blank record, but skip ordinary unstyled cells.
    def styled = original.cells.inRange(band).filter { cell =>
      cell.styleId.isDefined || original.inheritedStyleId(cell.ref).isDefined
    }
    val copies = styled.size.toLong * targets.size
    if copies > MaxCopies then
      Left(
        CliException(
          CliError(
            ErrorCode.RESOURCE_LIMIT,
            s"--format-from would create $copies styled cells (limit $MaxCopies)",
            hint = Some("Insert fewer rows or columns at a time")
          )
        )
      )
    else
      val styles = styled.flatMap { cell =>
        val cross = if isRow then cell.col.index0 else cell.row.index0
        targets.iterator.map { axis =>
          val dest = ref(axis, cross)
          // Preserve values stamped by the structural edit, such as a new table header.
          moved.cells.get(dest).getOrElse(Cell.empty(dest)).copy(styleId = cell.styleId)
        }
      }
      val formatted = moved.copy(cells = moved.cells.putAll(styles))
      Right(copyProperties(original, formatted, isRow, source, targets))

  private def copyProperties(
    original: Sheet,
    formatted: Sheet,
    isRow: Boolean,
    source: Int,
    targets: Range
  ): Sheet =
    if isRow then
      original.rowProperties.get(Row.from0(source)).fold(formatted) { props =>
        val copied = props.copy(hidden = false, collapsed = false)
        formatted.copy(rowProperties =
          formatted.rowProperties ++ targets.iterator.map(i => Row.from0(i) -> copied)
        )
      }
    else
      original.columnProperties.get(Column.from0(source)).fold(formatted) { props =>
        val copied = props.copy(hidden = false, collapsed = false)
        formatted.copy(columnProperties =
          formatted.columnProperties ++ targets.iterator.map(i => Column.from0(i) -> copied)
        )
      }
