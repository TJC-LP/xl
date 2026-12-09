package com.tjclp.xl.cli.commands

import java.nio.file.Path

import cats.effect.IO
import cats.syntax.all.*
import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.cli.contract.{CliError, CliException, Warning, WarningCode}
import com.tjclp.xl.cli.helpers.SheetResolver
import com.tjclp.xl.cli.{MemoryGuard, WritePolicy}
import com.tjclp.xl.cli.output.Format
import com.tjclp.xl.formula.Clock
import com.tjclp.xl.formula.eval.{CellMover, DynamicArrayAuthoring}
import com.tjclp.xl.ooxml.writer.WriterConfig
import com.tjclp.xl.sheets.SheetEdits

/**
 * Cell-level command handlers.
 *
 * Commands for merge/unmerge operations. All methods accept a `stream` parameter to use the
 * SAX/StAX workbook writer.
 */
object CellCommands:

  /** Write workbook using the standard or SAX/StAX backend based on mode */
  private def writeWorkbook(
    wb: Workbook,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean
  ): IO[Unit] =
    val excel = MemoryGuard.writer
    if stream then excel.writeWorkbookStream(wb, outputPath, config)
    else excel.writeWith(wb, outputPath, config)

  /**
   * Merge cells in range, as Excel's Merge Cells does (GH-935): a non-empty upper-left cell keeps
   * its value; an empty one receives the first non-empty cell of the range (row-major), cut and
   * pasted — formula verbatim, format, and every reader pointed at the upper-left cell
   * ([[CellMover.merge]]). Every other cell is cleared like a contents `clear` (value, formula and
   * hyperlink go; its own formatting and comment stay). A hidden dynamic-array anchor releases its
   * spill first, as `clear` does. The formulas that read a cleared cell are recalculated before the
   * write (`--no-recalc` keeps every cache), so `SUM` over the merged area sees only the anchor.
   *
   * @param stream
   *   If true, uses the SAX/StAX workbook writer
   */
  def merge(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    rangeStr: String,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    policy: WritePolicy = WritePolicy.default,
    warn: Warning => IO[Unit] = _ => IO.unit
  ): IO[String] =
    for
      resolved <- SheetResolver.resolveRef(wb, sheetOpt, rangeStr, "merge")
      (targetSheet, refOrRange) = resolved
      // GH-935 review 4: a single cell (`A1`, `A1:A1`) is nothing to merge, as in Excel
      range = refOrRange.fold(ref => CellRange(ref, ref), identity)
      // GH-935: an empty upper-left cell receives the first non-empty cell, its readers following
      merged <- IO.fromEither(
        CellMover
          .merge(wb, targetSheet.name, range)
          .left
          .map(e => CliException(CliError.fromXLError(e, None)))
      )
      updatedSheet <- IO.fromEither(
        merged(targetSheet.name).left.map(e => CliException(CliError.fromXLError(e, None)))
      )
      // the seeds of the dependent refresh: every cell whose content the merge changed
      // GH-935 review: a dynamic array whose spill range the merge now covers is blocked (#SPILL!),
      // so its anchor is re-evaluated with the cells the merge changed
      blockedAnchors = updatedSheet.cells.iterator.collect {
        case Cell(ref, CellValue.Formula(_, _, k: FormulaKind.ArrayFormula), _, _)
            if k.mode != ArrayMode.Legacy &&
              updatedSheet.mergedRanges.exists(_.intersects(k.ref)) =>
          ref
      }.toSet
      modified = (targetSheet.cells.refs.toSet ++ updatedSheet.cells.refs.toSet).filter { r =>
        targetSheet.cells.get(r).map(_.value) != updatedSheet.cells.get(r).map(_.value)
      } ++ blockedAnchors
      // the range actually merged: grown over the merged areas it touched (absorbed)
      target = SheetEdits.mergeTarget(targetSheet, range)
      noOp =
        if target.start == target.end then
          Some(s"${target.start.toA1} is a single cell: nothing to merge")
        else if SheetEdits.mergeIsNoOp(targetSheet, range) then
          Some(s"${target.toA1} is already merged: nothing to merge")
        else None
      // #952: the summary says what the cut did: the value it moved and the readers it broke
      moved = SheetEdits
        .mergeWinner(targetSheet, range)
        .map(w => s"moved ${w.ref.toA1} to ${target.start.toA1}")
      broken = newRefErrors(wb, merged, targetSheet.name)
      message = noOp.getOrElse(
        (s"Merged: ${target.toA1}" +: moved.toList ++: brokenNote(broken).toList).mkString("; ")
      )
      _ <- noOp.traverse_(text => warn(Warning(WarningCode.NO_CHANGE, text)))
      // A merge that hides nothing (the usual title merge) changes no value: no refresh to run
      result <-
        if modified.isEmpty then
          writeWorkbook(merged, outputPath, config, stream)
            .as(s"$message\n${Format.saveSuffix(outputPath, stream)}")
        else
          // the cut can rewrite formulas on other sheets and in names: the whole-book refresh
          // seeds every changed cell (GH-935, Excel oracle)
          WriteCommands.writeAfterContentEdit(
            wb,
            merged,
            message,
            outputPath,
            config,
            stream,
            policy,
            warn
          )
    yield result

  /**
   * #952: the formula cells whose text gained a `#REF!` between `before` and `after` (the readers
   * of the upper-left cell a merge cut onto), each as the user would address it: bare on `home`,
   * sheet-qualified elsewhere. Cells the edit removed are not readers any more and are skipped.
   */
  private[commands] def newRefErrors(
    before: Workbook,
    after: Workbook,
    home: SheetName
  ): Vector[String] =
    def refErrors(text: String): Int = text.sliding(5).count(_ == "#REF!")
    after.sheets.toVector.flatMap { sheet =>
      val old = before(sheet.name).toOption
      sheet.cells.iterator
        .collect {
          case Cell(ref, CellValue.Formula(text, _, _), _, _)
              if refErrors(text) > old
                .flatMap(_.cells.get(ref))
                .collect { case Cell(_, CellValue.Formula(t, _, _), _, _) => refErrors(t) }
                .getOrElse(0) =>
            ref
        }
        .toVector
        .sortBy(r => (r.row.index0, r.col.index0))
        .map(r =>
          if sheet.name == home then r.toA1
          else s"${SheetName.quoteForFormula(sheet.name.value)}!${r.toA1}"
        )
    }

  /** The readers a merge broke, at most [[MaxListed]] of them named. */
  private def brokenNote(broken: Vector[String]): Option[String] =
    Option.when(broken.nonEmpty) {
      val named = broken.take(MaxListed).mkString(", ")
      val more = if broken.size > MaxListed then s" and ${broken.size - MaxListed} more" else ""
      val noun = if broken.size == 1 then "formula" else "formulas"
      s"${broken.size} $noun now read #REF!: $named$more"
    }

  private val MaxListed = 10

  /**
   * Unmerge cells in range.
   *
   * @param stream
   *   If true, uses the SAX/StAX workbook writer
   */
  def unmerge(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    rangeStr: String,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    policy: WritePolicy = WritePolicy.default,
    warn: Warning => IO[Unit] = _ => IO.unit
  ): IO[String] =
    for
      resolved <- SheetResolver.resolveRef(wb, sheetOpt, rangeStr, "unmerge")
      (targetSheet, refOrRange) = resolved
      // a single cell selects the merge it belongs to, as in Excel
      range = refOrRange.fold(ref => CellRange(ref, ref), identity)
      // GH-935 review 3: Excel's Unmerge Cells unmerges every merged area the selection touches
      unmerged = targetSheet.mergesIn(range)
      updatedSheet = targetSheet.unmerge(range)
      message =
        if unmerged.isEmpty then s"No merged cells in ${range.toA1}: nothing unmerged"
        else s"Unmerged: ${unmerged.map(_.toA1).mkString(", ")}"
      _ <- warn(Warning(WarningCode.NO_CHANGE, message)).whenA(unmerged.isEmpty)
      // a dynamic array the merge blocked (#SPILL!) spills again once nothing blocks it, and its
      // readers are refreshed (writeAfterRefresh re-spills truncated arrays of the sheet)
      result <-
        if unmerged.isEmpty then
          writeWorkbook(wb, outputPath, config, stream)
            .as(s"$message\n${Format.saveSuffix(outputPath, stream)}")
        else
          WriteCommands.writeAfterRefresh(
            wb.put(updatedSheet),
            targetSheet.name,
            Set.empty,
            message,
            outputPath,
            config,
            stream,
            policy,
            warn,
            original = wb
          )
    yield result

  /**
   * Clear cell contents, styles, or comments from range.
   *
   * Modes:
   *   - Default (no flags): Clear contents only, as Excel's Clear Contents: values, formulas and
   *     hyperlinks go; number formats, fonts, fills, borders and merges stay (GH-886)
   *   - --all: Clear contents, styles, and comments; removes the cells and unmerges any merged
   *     region the range touches
   *   - --styles: Clear styles only (reset styleId to None) and unmerge any merged region the range
   *     touches, as Excel's Clear Formats (GH-894)
   *   - --comments: Clear comments only
   *
   * Flags can be combined (e.g., --styles --comments clears both).
   *
   * @param stream
   *   If true, uses the SAX/StAX workbook writer
   */
  def clear(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    rangeStr: String,
    all: Boolean,
    styles: Boolean,
    comments: Boolean,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    warn: Warning => IO[Unit] = _ => IO.unit,
    policy: WritePolicy = WritePolicy.default
  ): IO[String] =
    for
      resolved <- SheetResolver.resolveRef(wb, sheetOpt, rangeStr, "clear")
      (targetSheet, refOrRange) = resolved
      range = refOrRange match
        case Right(r) => r
        case Left(ref) => CellRange(ref, ref) // Single cell as 1x1 range

      // Determine what to clear
      // --all means clear everything
      // if only specific flags, clear only those
      // if no flags at all, clear contents (default behavior)
      clearContents = all || (!styles && !comments)
      clearStyles = all || styles
      clearComments = all || comments

      // GH-714: clearing a dynamic anchor clears its whole spill, as in Excel; the cells of a live
      // spill whose anchor stays are left as they were (Excel keeps them) and the rest is cleared,
      // with SPILL_CELLS_SKIPPED. Styles and comments do not touch a spill: they clear everywhere.
      // GH-886: a contents clear keeps each cell's formatting, as Excel's Clear Contents does;
      // only --all drops the cell records.
      contents = Option.when(clearContents)(
        DynamicArrayAuthoring.clearContents(
          targetSheet,
          DynamicArrayAuthoring.spillsOf(targetSheet),
          Vector(range),
          keepFormatting = !all
        )
      )

      // Apply clearing operations
      sheet1 = contents.fold(targetSheet)(_.sheet)
      // GH-886/GH-894: a merge is formatting. A contents or comments clear keeps it (Excel's
      // Clear Contents does); --styles and --all unmerge every merged region the range touches,
      // as Excel's Clear Formats and Clear All do, and reset the styles of the whole merge (Excel
      // expands a selection to the merges it touches), so no unmerged cell keeps the old format.
      overlappingMerges = sheet1.mergedRanges.filter(_.intersects(range)).toVector
      sheet2 =
        if clearStyles then
          // A merge inside the range is already covered; only those crossing its edge need a pass
          val crossing =
            overlappingMerges.filterNot(m => range.contains(m.start) && range.contains(m.end))
          (range +: crossing).foldLeft(sheet1)((s, r) => s.clearStylesInRange(r))
        else sheet1
      sheet3 = if clearComments then sheet2.clearCommentsInRange(range) else sheet2
      sheet4 =
        if clearStyles then overlappingMerges.foldLeft(sheet3)((s, mr) => s.unmerge(mr))
        else sheet3

      updatedWb = wb.put(sheet4)

      // Build description of what was cleared
      clearedItems = Vector(
        if clearContents then Some("contents") else None,
        if clearStyles then Some("styles") else None,
        if clearComments then Some("comments") else None
      ).flatten
      clearedDesc = clearedItems.mkString(", ")
      message = s"Cleared $clearedDesc from ${range.toA1}"

      // Found during #935: a contents clear changes what formulas read, so their caches are
      // refreshed before the write like any other content edit (--no-recalc keeps them). The
      // seeds are the range's cells and the released spill cells whose value changed.
      candidates = targetSheet.cells.inRange(range).map(_.ref).toSet ++
        contents.fold(Set.empty[ARef])(_.released)
      modified = candidates.filter(r =>
        targetSheet.cells.get(r).map(_.value) != sheet4.cells.get(r).map(_.value)
      )
      // GH-935 review 3: a styles clear that unmerges can unblock a dynamic array the merge
      // truncated; the refresh re-spills it
      unmergedAny = clearStyles && overlappingMerges.nonEmpty
      result <-
        if modified.isEmpty && !unmergedAny then
          writeWorkbook(updatedWb, outputPath, config, stream)
            .as(s"$message\n${Format.saveSuffix(outputPath, stream)}")
        else
          WriteCommands.writeAfterRefresh(
            updatedWb,
            targetSheet.name,
            modified,
            message,
            outputPath,
            config,
            stream,
            policy,
            warn,
            original = wb
          )
      kept = contents.fold(Vector.empty)(_.kept).map(targetSheet.name -> _)
      _ <- WriteCommands.spillsKeptWarning(kept).fold(IO.unit)(warn)
    yield result
