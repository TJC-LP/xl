package com.tjclp.xl.formula.eval

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.cells.{CellValue, FormulaKind}
import com.tjclp.xl.formula.graph.DependencyGraph.QualifiedRef
import com.tjclp.xl.ooxml.SharedFormula
import com.tjclp.xl.sheets.Sheet

/**
 * #865: three of Excel's background error-checking rules (the green-triangle warnings), as audit
 * NOTES — each marks a likely model mistake that recalculation cannot catch, and each can be
 * intentional, so none is a finding. Every entry is a cell and one line saying what the rule saw.
 *
 *   - [[inconsistent]] — "Formula inconsistent with other formulas in the region": the formulas on
 *     both sides of the cell, in its row or its column, are the same formula (equal R1C1 text,
 *     [[SharedFormula.r1c1Key]]) and the cell's differs. Both sides must agree, so the first and
 *     last cells of a run and a total under a column of formulas are not flagged.
 *   - [[omitsAdjacent]] — "Formula omits adjacent cells": a one-column (or one-row) range the
 *     formula names on its own sheet lies in the formula's column (row), and the cell just past
 *     either end of the range — not the formula cell itself — holds a number (a constant, or a
 *     formula whose cached result is a number).
 *   - [[numbersAsText]] — "Number stored as text": a text constant that reads as a plain decimal
 *     number (sign, digits with optional thousands commas in groups of three, decimals, exponent).
 *
 * What is not modelled: the cells a workbook marks `<ignoredErrors>` (xl keeps that element as
 * written but does not read it, so a cell the author told Excel to ignore is still noted), and the
 * application-wide switches that turn a rule off (they live in Excel's settings, not the file).
 * Data-table records take part in none of the rules. Pure and total; every list is in row-major
 * order within a sheet.
 */
private[formula] object ErrorChecks:

  /** The three rules over one sheet, each as (cell, detail) pairs. */
  final case class SheetNotes(
    inconsistent: Vector[(QualifiedRef, String)],
    omitsAdjacent: Vector[(QualifiedRef, String)],
    numbersAsText: Vector[(QualifiedRef, String)]
  )

  def of(sheet: Sheet): SheetNotes =
    // One R1C1 key per ordinary formula cell, computed once: the inconsistent rule reads each
    // cell's key up to five times
    val keys: Map[ARef, String] = sheet.cells.iterator.flatMap { cell =>
      formulaText(cell.value).map(text => cell.ref -> SharedFormula.r1c1Key(text, cell.ref))
    }.toMap
    val inconsistent = Vector.newBuilder[(QualifiedRef, String)]
    val omits = Vector.newBuilder[(QualifiedRef, String)]
    val asText = Vector.newBuilder[(QualifiedRef, String)]
    // the store iterates row-major, so every list comes out in reading order
    sheet.cells.iterator.foreach { cell =>
      val ref = cell.ref
      val q = QualifiedRef(sheet.name, ref)
      keys.get(ref).foreach { key =>
        inconsistentWith(ref, key, keys).foreach(detail => inconsistent += q -> detail)
      }
      formulaText(cell.value).foreach { text =>
        omittedNext(sheet, ref, text).foreach(detail => omits += q -> detail)
      }
      cell.value match
        case CellValue.Text(t) if looksNumeric(t) => asText += q -> s"\"$t\""
        case _ => ()
    }
    SheetNotes(inconsistent.result(), omits.result(), asText.result())

  /** The text of an ordinary formula; a data-table record is a pinned value source, not one. */
  private def formulaText(value: CellValue): Option[String] = value match
    case CellValue.Formula(_, _, _: FormulaKind.DataTable) => None
    case CellValue.Formula(text, _, _) => Some(text)
    case _ => None

  /**
   * `differs from C5 and E5` when the formulas either side of `ref` in its row (else its column)
   * agree with each other and not with it.
   */
  private def inconsistentWith(ref: ARef, key: String, keys: Map[ARef, String]): Option[String] =
    def at(dc: Int, dr: Int): Option[ARef] =
      val c = ref.col.index0 + dc
      val r = ref.row.index0 + dr
      Option.when(c >= 0 && r >= 0 && c <= Column.MaxIndex0 && r <= Row.MaxIndex0)(ARef.from0(c, r))
    def pair(before: Option[ARef], after: Option[ARef]): Option[String] =
      for
        a <- before
        b <- after
        ka <- keys.get(a)
        kb <- keys.get(b)
        if ka == kb && ka != key
      yield s"differs from ${a.toA1} and ${b.toA1}"
    pair(at(-1, 0), at(1, 0)).orElse(pair(at(0, -1), at(0, 1)))

  /**
   * `SUM range B3:B5 omits B2` when a one-column range in the formula's column (or one-row range in
   * its row) stops one cell short of a number. The first such range and end is reported.
   */
  private def omittedNext(sheet: Sheet, at: ARef, text: String): Option[String] =
    SharedFormula.localRanges(text).iterator.flatMap(r => omittedBy(sheet, at, r)).nextOption()

  private def omittedBy(sheet: Sheet, at: ARef, range: CellRange): Option[String] =
    val s = range.start
    val e = range.end
    val vertical = s.col == e.col && s.row != e.row && at.col == s.col &&
      (at.row.index0 < s.row.index0 || at.row.index0 > e.row.index0)
    val horizontal = s.row == e.row && s.col != e.col && at.row == s.row &&
      (at.col.index0 < s.col.index0 || at.col.index0 > e.col.index0)
    val beyond: Vector[ARef] =
      if vertical then
        Vector(
          Option.when(s.row.index0 > 0)(ARef.from0(s.col.index0, s.row.index0 - 1)),
          Option.when(e.row.index0 < Row.MaxIndex0)(ARef.from0(e.col.index0, e.row.index0 + 1))
        ).flatten
      else if horizontal then
        Vector(
          Option.when(s.col.index0 > 0)(ARef.from0(s.col.index0 - 1, s.row.index0)),
          Option.when(e.col.index0 < Column.MaxIndex0)(ARef.from0(e.col.index0 + 1, e.row.index0))
        ).flatten
      else Vector.empty
    beyond
      .find(next => next != at && sheet.cells.get(next).exists(c => isNumber(c.value)))
      .map(next => s"range ${range.toA1} omits ${next.toA1}")

  /** A number Excel would count as data next to a range: a constant or a cached numeric result. */
  private def isNumber(value: CellValue): Boolean = value match
    case _: CellValue.Number => true
    case CellValue.Formula(_, Some(_: CellValue.Number), _: FormulaKind.DataTable) => false
    case CellValue.Formula(_, Some(_: CellValue.Number), _) => true
    case _ => false

  /**
   * A plain decimal numeral: optional sign, digits (or comma-grouped thousands), optional decimals,
   * optional exponent — `123`, `00123`, `-1,234.50`, `.5`, `1E3`. Currency, percent, dates and
   * surrounding spaces are not read as numbers here: Excel's conversion accepts some of them, but
   * whether its error check flags them is unverified, so the note stays on the unambiguous shape.
   */
  private[formula] def looksNumeric(t: String): Boolean = NumeralPattern.matches(t)

  private val NumeralPattern =
    "[+-]?(?:(?:\\d{1,3}(?:,\\d{3})+|\\d+)(?:\\.\\d*)?|\\.\\d+)(?:[eE][+-]?\\d+)?".r
