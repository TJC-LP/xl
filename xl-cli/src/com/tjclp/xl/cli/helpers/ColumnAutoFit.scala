package com.tjclp.xl.cli.helpers

import com.tjclp.xl.addressing.{ARef, Column, SheetName}
import com.tjclp.xl.cells.{CellValue, FormulaKind}
import com.tjclp.xl.formula.Clock
import com.tjclp.xl.formula.eval.DependentRecalculation
import com.tjclp.xl.sheets.{Sheet, SheetEdits}
import com.tjclp.xl.workbooks.Workbook

/**
 * Forwarder onto `Sheet.autoFitWidth` (ADR-017 §2.12, W2.1: the GH-156 font-metric width — Calibri
 * 11 max-digit-width convention, char-count heuristic when fonts are unavailable — lives in xl-core
 * now), shared by `col --auto-fit`, `autofit` and batch `autofit` so the three cannot drift.
 */
object ColumnAutoFit:

  /** The width `col` needs for its formatted content, in Excel character units. */
  def calculateWidth(sheet: Sheet, col: Column): Double = sheet.autoFitWidth(col)

  /**
   * GH-613: the sheet to MEASURE — `sheet` with every uncached formula cell in `columns` evaluated
   * against `wb` and given its value as a cache, where evaluation succeeds. The core fits a column
   * to what it displays and an uncached formula displays nothing yet; the CLI has the evaluator, so
   * a fit that follows `putf` in one batch (the recalculation runs after the ops) sizes to the
   * values the formulas will show. The evaluation is ONE dependency-ordered pass over the uncached
   * cells and their cone (`DependentRecalculation.recalculateAfterEdit`, the machinery every write
   * ends with), so a chain of formulas evaluates each precedent once. The result is for measuring
   * only: the caller sets widths on its own sheet, and the end-of-run recalculation writes the real
   * caches.
   */
  def withEvaluatedCaches(sheet: Sheet, wb: Workbook, columns: Iterable[Column]): Sheet =
    val wanted = columns.toSet
    val uncached: Set[ARef] = sheet.cells.iterator.collect {
      case cell if wanted.contains(cell.ref.col) && isUncachedFormula(cell.value) => cell.ref
    }.toSet
    if uncached.isEmpty then sheet
    else
      DependentRecalculation
        .recalculateAfterEdit(wb.put(sheet), sheet.name, uncached, Clock.system)
        .workbook(sheet.name)
        .getOrElse(sheet)

  /** A formula with no cache that evaluation can supply one for (a data-table record cannot). */
  private def isUncachedFormula(value: CellValue): Boolean = value match
    case CellValue.Formula(_, None, _: FormulaKind.DataTable) => false
    case CellValue.Formula(_, None, _) => true
    case _ => false

  /**
   * GH-869: widen, as Excel does on entry, every never-sized column where a written cell's
   * formatted number would not fit and so would show `#####` (`SheetEdits.widenForEntries`). Run on
   * the final, recalculated workbook so a `putf` cell is measured by the value it will display.
   * Returns the workbook and one `(sheet, column, width)` per column widened.
   */
  def widenForWrites(
    wb: Workbook,
    written: Iterable[(SheetName, ARef)]
  ): (Workbook, Vector[(SheetName, Column, Double)]) =
    // grouped by the tab's own name, so `data` and `Data` are measured as the one sheet they are
    val byTab = written.groupMap((name, _) => wb(name).fold(_ => name, _.name))(_._2)
    byTab.toVector.sortBy(_._1.value).foldLeft((wb, Vector.empty)) {
      case ((acc, notes), (name, refs)) =>
        acc(name).toOption match
          case None => (acc, notes)
          case Some(sheet) =>
            val (widened, cols) = SheetEdits.widenForEntries(sheet, refs)
            if cols.isEmpty then (acc, notes)
            else (acc.put(widened), notes ++ cols.map((c, w) => (name, c, w)))
    }

  /**
   * GH-869 review: a widening changes what `CELL("width")` reads (#959), and it runs after the
   * write's dependent refresh. The formulas, by sheet, that may read a widened column's width, to
   * seed one more refresh so their caches match the saved widths: a `CELL` call whose info type is
   * `"width"` (or not a literal) and whose reference — its own cell when omitted — lies in a
   * widened column. A reference the text cannot place (a name, `INDIRECT`, a whole row) is kept, to
   * be safe. Every other `CELL` keeps its cache, as it did before the widening. Empty when nothing
   * widened.
   */
  def widthReaders(
    wb: Workbook,
    widened: Vector[(SheetName, Column, Double)]
  ): Map[SheetName, Set[ARef]] =
    if widened.isEmpty then Map.empty
    else
      val wide: Set[(String, Column)] = widened.map((s, c, _) => (s.value.toLowerCase, c)).toSet
      wb.sheets.iterator
        .map { sheet =>
          sheet.name -> sheet.cells.iterator.collect {
            case cell if readsWidenedWidth(cell.value, sheet.name, cell.ref, wide) => cell.ref
          }.toSet
        }
        .filter(_._2.nonEmpty)
        .toMap

  private val CellCall = """(?i)(?<![A-Za-z0-9_.])CELL\s*\(""".r

  // an optional sheet prefix, then a cell, a range from a cell, or whole columns; group 3 = column
  private val Target =
    """^(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_.]+))!)?\$?([A-Za-z]{1,3})(?:\$?\d+(?::.*)?|:\$?[A-Za-z]{1,3}(?:\$?\d+)?)$""".r

  private def readsWidenedWidth(
    value: CellValue,
    own: SheetName,
    at: ARef,
    wide: Set[(String, Column)]
  ): Boolean = value match
    case CellValue.Formula(text, _, _) =>
      CellCall.findAllMatchIn(text).exists { m =>
        val args = callArgs(text, m.end).map(_.trim)
        val info = args.headOption.getOrElse("")
        val widthInfo =
          !(info.startsWith("\"") && info.endsWith("\"") && info.length >= 2) ||
            info.substring(1, info.length - 1).equalsIgnoreCase("width")
        widthInfo && (args.lift(1).filter(_.nonEmpty) match
          case None => wide.contains((own.value.toLowerCase, at.col))
          case Some(ref) =>
            ref match
              case Target(quoted, plain, letters) =>
                val sheet = Option(quoted).map(_.replace("''", "'")).orElse(Option(plain))
                Column
                  .fromLetter(letters)
                  .fold(
                    _ => true,
                    col => wide.contains((sheet.getOrElse(own.value).toLowerCase, col))
                  )
              case _ => true)
      }
    case _ => false

  /** The top-level arguments of the call whose `(` ends at `from`, minding quotes and nesting. */
  private def callArgs(text: String, from: Int): Vector[String] =
    @annotation.tailrec
    def loop(
      i: Int,
      depth: Int,
      quote: Option[Char],
      cur: StringBuilder,
      acc: Vector[String]
    ): Vector[String] =
      if i >= text.length then acc :+ cur.toString
      else
        val ch = text.charAt(i)
        quote match
          case Some(q) =>
            loop(i + 1, depth, if ch == q then None else quote, cur.append(ch), acc)
          case None =>
            ch match
              case '"' | '\'' => loop(i + 1, depth, Some(ch), cur.append(ch), acc)
              case '(' | '{' => loop(i + 1, depth + 1, None, cur.append(ch), acc)
              case ')' | '}' if depth == 0 => acc :+ cur.toString
              case ')' | '}' => loop(i + 1, depth - 1, None, cur.append(ch), acc)
              case ',' if depth == 0 =>
                loop(i + 1, depth, None, new StringBuilder, acc :+ cur.toString)
              case _ => loop(i + 1, depth, None, cur.append(ch), acc)
    loop(from, 0, None, new StringBuilder, Vector.empty)

  /** The summary line for the columns [[widenForWrites]] widened; empty when there were none. */
  def widenedNote(widened: Vector[(SheetName, Column, Double)]): String =
    if widened.isEmpty then ""
    else
      val cols = widened.map((_, c, w) => f"${c.toLetter} to $w%.2f").mkString(", ")
      s"\nWidened column(s) $cols so formatted values fit (Excel would show #####)"
