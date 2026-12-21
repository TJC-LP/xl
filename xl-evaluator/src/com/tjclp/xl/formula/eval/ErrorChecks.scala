package com.tjclp.xl.formula.eval

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.cells.{Cell, CellValue, FormulaKind}
import com.tjclp.xl.formula.graph.DependencyGraph.QualifiedRef
import com.tjclp.xl.ooxml.SharedFormula
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.styles.units.StyleId

/**
 * #865: four of Excel's background error-checking rules (the green-triangle warnings), as audit
 * NOTES — each marks a likely model mistake that recalculation cannot catch, and each can be
 * intentional, so none is a finding. Every entry is a cell and one line saying what the rule saw.
 *
 *   - `inconsistent` — "Formula inconsistent with other formulas in the region": the formulas on
 *     both sides of the cell, in its row or its column, are the same formula (equal R1C1 text,
 *     [[SharedFormula.r1c1Key]]) and the cell's differs. Both sides must agree, so the first and
 *     last cells of a run and a total under a column of formulas are not flagged.
 *   - `omitsAdjacent` — "Formula omits adjacent cells": a one-column (or one-row) range the formula
 *     names on its own sheet (unqualified, or qualified with that sheet's name) lies in the
 *     formula's column (row), and the cell just past either end of the range — not the formula cell
 *     itself — holds a number constant. A formula there (the subtotal above the next block, a
 *     running total) does not count: stacked subtotals are the common shape, and Excel shows no
 *     triangle on them.
 *   - `numbersAsText` — "Number stored as text": a text constant (plain or rich text) that reads as
 *     a plain decimal number (sign, digits with optional thousands commas in groups of three,
 *     decimals, exponent).
 *   - `unlockedFormulas` flags a formula that can be overwritten while sheet protection is enabled.
 *     An unlocked constant may be an intentional input. A data-table record is a result.
 *
 * What is not modelled: the cells a workbook marks `<ignoredErrors>` (xl keeps that element as
 * written but does not read it, so a cell the author told Excel to ignore is still noted), and the
 * application-wide switches that turn a rule off (they live in Excel's settings, not the file).
 * Formula results take part in none of the rules: data-table records, and the cells an array
 * formula (dynamic spill or legacy CSE) or a data table fills, which hold their results as plain
 * values — a spilled `"002"` is not a number stored as text, a spilled number is not data a range
 * left out. Formula text is compared in its canonical form (`CellValue.canonicalFormulaText`: a raw
 * leading `=` and surrounding spaces do not count). Pure and total; every list is in row-major
 * order within a sheet.
 */
private[formula] object ErrorChecks:

  /** The four rules over one sheet, each as (cell, detail) pairs. */
  final case class SheetNotes(
    inconsistent: Vector[(QualifiedRef, String)],
    omitsAdjacent: Vector[(QualifiedRef, String)],
    numbersAsText: Vector[(QualifiedRef, String)],
    unlockedFormulas: Vector[(QualifiedRef, String)]
  )

  /** One stored row: its index and each ordinary formula's R1C1 key by column. */
  private final case class KeyedRow(row: Int, cells: Vector[Cell], keys: Map[Int, String])

  def of(sheet: Sheet): SheetNotes =
    val results = resultCells(sheet)
    val inconsistent = Vector.newBuilder[(QualifiedRef, String)]
    val omits = Vector.newBuilder[(QualifiedRef, String)]
    val asText = Vector.newBuilder[(QualifiedRef, String)]
    val unlocked = Vector.newBuilder[(QualifiedRef, String)]
    val protectedSheet = sheet.protection.exists(_.enabled)
    // The store iterates row-major, so every list comes out in reading order. The inconsistent
    // rule reads the rows above and below, so R1C1 keys are held for a three-row window only: a
    // large book never keeps a second copy of all its formulas.
    val rows = rowsOf(sheet.cells.iterator).map { (row, cells) =>
      val keys = cells.iterator.flatMap { cell =>
        formulaText(cell.value).map { t =>
          cell.ref.col.index0 ->
            SharedFormula.r1c1Key(CellValue.canonicalFormulaText(t), cell.ref)
        }
      }.toMap
      KeyedRow(row, cells, keys)
    }
    (Iterator(None) ++ rows.map(Some(_)) ++ Iterator(None)).sliding(3).foreach {
      case Seq(above, Some(current), below) =>
        def keysAt(r: Option[KeyedRow], index: Int): Map[Int, String] =
          r.filter(_.row == index).fold(Map.empty[Int, String])(_.keys)
        val up = keysAt(above, current.row - 1)
        val down = keysAt(below, current.row + 1)
        current.cells.foreach { cell =>
          val ref = cell.ref
          val q = QualifiedRef(sheet.name, ref)
          val col = ref.col.index0
          current.keys.get(col).foreach { key =>
            inconsistentWith(ref, key, current.keys, up, down).foreach { detail =>
              inconsistent += q -> detail
            }
          }
          formulaText(cell.value).foreach { text =>
            if protectedSheet && isUnlocked(sheet, cell) then
              unlocked += q -> "formula can be overwritten while the sheet is protected"
            omittedNext(sheet, results, ref, text).foreach(detail => omits += q -> detail)
          }
          if !results(ref) then
            textOf(cell.value).filter(looksNumeric).foreach(t => asText += q -> s"\"$t\"")
        }
      case _ => ()
    }
    SheetNotes(inconsistent.result(), omits.result(), asText.result(), unlocked.result())

  /**
   * Every formula has a stored cell record. It uses its own style or the workbook's style zero
   * (GH-1003). Row and column defaults apply when creating a cell, not when reading that record.
   */
  private def isUnlocked(sheet: Sheet, cell: Cell): Boolean =
    val id = cell.styleId.getOrElse(StyleId(0))
    sheet.styleRegistry.get(id).exists(style => !style.effectiveProtection.locked)

  /**
   * Whether a cell lies in the extent an array formula or a data table fills — the cells holding a
   * formula's results rather than typed constants. The extents are indexed by row, so a lookup
   * costs the extents crossing that row, not every extent on the sheet.
   */
  private def resultCells(sheet: Sheet): ARef => Boolean =
    val extents = sheet.cells.iterator.flatMap { cell =>
      cell.value match
        case CellValue.Formula(_, _, k: FormulaKind.ArrayFormula) => Some(k.ref)
        case CellValue.Formula(_, _, k: FormulaKind.DataTable) => Some(k.ref)
        case _ => None
    }.toVector
    if extents.isEmpty then _ => false
    else
      val byRow: Map[Int, Vector[CellRange]] = extents
        .flatMap(r => (r.start.row.index0 to r.end.row.index0).map(_ -> r))
        .groupMap(_._1)(_._2)
      ref => byRow.get(ref.row.index0).exists(_.exists(_.contains(ref)))

  /** Row-major cells grouped into their rows, lazily. */
  @SuppressWarnings(Array("org.wartremover.warts.While"))
  private def rowsOf(cells: Iterator[Cell]): Iterator[(Int, Vector[Cell])] =
    val buffered = cells.buffered
    Iterator.unfold(buffered) { it =>
      it.headOption.map { first =>
        val row = first.ref.row.index0
        val builder = Vector.newBuilder[Cell]
        while it.hasNext && it.head.ref.row.index0 == row do builder += it.next()
        ((row, builder.result()), it)
      }
    }

  /** A text constant's characters: plain text, or rich text's runs joined. */
  private def textOf(value: CellValue): Option[String] = value match
    case CellValue.Text(t) => Some(t)
    case CellValue.RichText(rt) => Some(rt.toPlainText)
    case _ => None

  /** The text of an ordinary formula; a data-table record is a pinned value source, not one. */
  private def formulaText(value: CellValue): Option[String] = value match
    case CellValue.Formula(_, _, _: FormulaKind.DataTable) => None
    case CellValue.Formula(text, _, _) => Some(text)
    case _ => None

  /**
   * `differs from C5 and E5` when the formulas either side of `ref` in its row (else its column)
   * agree with each other and not with it. `row`, `up` and `down` are the keys by column of the
   * cell's row and the rows just above and below.
   */
  private def inconsistentWith(
    ref: ARef,
    key: String,
    row: Map[Int, String],
    up: Map[Int, String],
    down: Map[Int, String]
  ): Option[String] =
    val c = ref.col.index0
    val r = ref.row.index0
    def pair(ka: Option[String], kb: Option[String], a: => ARef, b: => ARef): Option[String] =
      for
        x <- ka
        y <- kb
        if x == y && x != key
      yield s"differs from ${a.toA1} and ${b.toA1}"
    pair(row.get(c - 1), row.get(c + 1), ARef.from0(c - 1, r), ARef.from0(c + 1, r))
      .orElse(pair(up.get(c), down.get(c), ARef.from0(c, r - 1), ARef.from0(c, r + 1)))

  /**
   * `range B3:B5 omits B2` when a one-column range in the formula's column (or one-row range in its
   * row) stops one cell short of a number constant that no other reference in the formula reads
   * (`=B2-SUM(B3:B5)` omits nothing). The first such range and end is reported.
   */
  private def omittedNext(
    sheet: Sheet,
    results: ARef => Boolean,
    at: ARef,
    text: String
  ): Option[String] =
    val references = SharedFormula.localReferences(text, sheet.name.value)
    def omitted(next: ARef): Boolean =
      next != at && !results(next) && !references.exists(_.contains(next)) &&
        sheet.cells.get(next).exists(c => isNumber(c.value))
    references.iterator.flatMap(r => omittedBy(at, r, omitted)).nextOption()

  private def omittedBy(at: ARef, range: CellRange, omitted: ARef => Boolean): Option[String] =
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
    beyond.find(omitted).map(next => s"range ${range.toA1} omits ${next.toA1}")

  /** A number constant: the data a range next to it may have left out. */
  private def isNumber(value: CellValue): Boolean = value match
    case _: CellValue.Number => true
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
