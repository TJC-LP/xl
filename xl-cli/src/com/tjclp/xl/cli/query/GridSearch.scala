package com.tjclp.xl.cli.query

import java.time.LocalDate

import scala.collection.immutable.TreeMap

import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.{CellValue, FormulaKind}
import com.tjclp.xl.cli.read.{CellKind, CellRecord, RecordGrid}
import com.tjclp.xl.styles.numfmt.NumFmt

/** A label cell as an answer reports it. */
final case class LabelRef(text: String, cell: String) derives CanEqual

/** The column side of an answer: the header hit, its period and the cells stacked with it. */
final case class ColumnLabel(
  text: String,
  cell: String,
  period: Option[String],
  parents: Vector[LabelRef]
) derives CanEqual

/** Where a sheet sits and the words its names contribute as context. */
final case class SheetContext(
  file: String,
  sheet: SheetName,
  sheetIndex: Int,
  sheetTokens: Vector[String],
  fileTokens: Vector[String],
  mergesKnown: Boolean,
  hiddenKnown: Boolean
) derives CanEqual

/**
 * The cell a link (`=Summary!D5`, followed through further links) reads its value from, when that
 * cell is on another sheet and holds the same value. `via` names the links in between.
 */
final case class LinkOrigin(
  sheet: SheetName,
  sheetIndex: Int,
  ref: ARef,
  record: CellRecord,
  via: Vector[String]
) derives CanEqual:
  def qualified: String = s"${SheetName.quoteForFormula(sheet.value)}!${ref.toA1}"

/** Hard limits a request puts on where answers and their labels may be. */
final case class SearchLimits(range: Option[CellRange] = None, headerRow: Option[Int] = None)
    derives CanEqual

/**
 * One cell that may answer the question. `period` is the period its labels resolve to;
 * `underspecified` marks a cell found only because the question left the period (or its year) open;
 * `unit` is the unit its own row or column states (`Revenue ($mm)`, a `$mm` header) or a unit cell
 * right of the value (`x`); `sheetUnit` is the sheet title's note (`$ in millions`), given only
 * when the cell has no unit of its own. A percent or a date (by its labels or number format) takes
 * no unit from its labels and no `sheetUnit`. `unmatched` holds the weak question words no label
 * matched (a candidate with any is used only when no candidate matches every word). `origin` is the
 * cell a link reads from; `matchedAt` is set when the reported cell is that origin and names the
 * link whose labels matched. `labelScore` is the score before any period discount (how well the
 * labels alone match).
 */
final case class Candidate(
  file: String,
  sheet: SheetName,
  sheetIndex: Int,
  ref: ARef,
  record: CellRecord,
  score: Double,
  rowLabel: Option[LabelRef],
  columnLabel: Option[ColumnLabel],
  period: Option[Period],
  underspecified: Boolean,
  hidden: Option[Boolean],
  unit: Option[String] = None,
  sheetUnit: Option[String] = None,
  unmatched: Vector[String] = Vector.empty,
  origin: Option[LinkOrigin] = None,
  matchedAt: Option[String] = None,
  labelScore: Option[Double] = None
) derives CanEqual:

  /** Every question word is matched by a label (a full match, not a near one). */
  def full: Boolean = unmatched.isEmpty

  /** `Summary!E18`, `'P&L'!E42`. */
  def qualified: String = s"${SheetName.quoteForFormula(sheet.value)}!${ref.toA1}"

  /** The ranking order after the score: file, sheet index, row, column. */
  def position: (String, Int, Int, Int) = (file, sheetIndex, ref.row.index0, ref.col.index0)

/**
 * The cell finder for one sheet (pure): label cells that cover a term of the question are seeds; a
 * row seed paired with a header seed above and to its right names the cell where they cross. Also
 * key-value rows (a label with its value to the right) and, when the question gives no period, one
 * candidate per period column of a matching row.
 */
object GridSearch:

  /** Rows at the top of a sheet read as its title (non-finance words). */
  val TitleRows: Int = 2

  /** Rows at the top of a sheet where a title row may state the sheet's unit note. */
  val UnitRows: Int = 5

  private val unitHeader = "^units?$".r

  /** How far above a row its section heading may sit. */
  val HeadingRows: Int = 60

  /** A context label (heading, parent row) that covers a question word costs this... */
  val ContextFactor: Double = 0.95

  /** ...times `1 − ContextExtraCost × hard extras / tokens` of the context label. */
  val ContextExtraCost: Double = 0.4

  /** Each weak word left unmatched multiplies the score by this (at most `MaxUnmatched`). */
  val UnmatchedFactor: Double = 0.8
  val MaxUnmatched: Int = 2

  /** A label that starts with `Consolidated` rolls up the blocks above it. */
  private val consolidatedText = "(?i)^\\s*consolidated\\b".r

  /** Words two labels may share without naming the same thing (`Total sites`, `Total hires`). */
  private val genericWords: Set[String] =
    Set("total", "subtotal", "sub", "grand", "net", "other", "adjusted")

  /** An outline mark before a heading (`II.`, `a)`, `3.`), dropped from the heading's words. */
  private val outlineMark = "(?i)^\\s*(?:[ivxlc]+|[a-z]|\\d{1,2})[.)]\\s+".r

  /** Row labels that only qualify the row above (`% Margin` under `Gross Profit`). */
  private val dependentWords: Set[String] = Set("%", "margin", "growth", "yoy")

  /** How a month column sits among its neighbours in a header row (see `cadences`). */
  private enum Cadence derives CanEqual:
    case Quarterly, Subtotal, AnnualTotal

  /** A label cell of the sheet: its normalised tokens and the period it names. */
  final private case class Lab(
    row: Int,
    col: Int,
    text: String,
    tokens: Vector[String],
    period: Option[Period],
    textual: Boolean
  ):
    def ref: ARef = ARef.from0(col, row)
    def key: String = tokens.mkString(" ") + "|" + period.fold("")(_.show)
    def labelRef: LabelRef = LabelRef(text, ref.toA1)
    def flavorOnly: Boolean = tokens.isEmpty && period.exists(p => !p.hasTime && p.flavor.isDefined)

  /** A header hit with the cells stacked on it, as one label. */
  final private case class Stack(
    head: Lab,
    others: Vector[Lab],
    period: Period,
    tokens: Vector[String]
  )

  /** The analysis of one text: tokens and period, or `None` when it is not label-like. */
  private def analyse(text: String): Option[(Vector[String], Option[Period])] =
    val cleaned = Labels.clean(text)
    Option
      .when(cleaned.nonEmpty && cleaned.length <= Labels.MaxChars) {
        val (period, rest) = Period.extract(cleaned)
        (Labels.tokensOfCleaned(rest), period)
      }
      .filter { (tokens, period) =>
        tokens.size <= Labels.MaxTokens && (tokens.nonEmpty || period.isDefined)
      }

  private val quoted = "\"[^\"]*\"|\\[[^\\]]*\\]".r

  /** Whether a number format shows a date (a `y` or `d` outside quotes and brackets). */
  private def isDateFormat(fmt: NumFmt): Boolean = fmt match
    case NumFmt.Date | NumFmt.DateTime => true
    case NumFmt.Custom(code) =>
      val bare = quoted.replaceAllIn(code, "").toLowerCase
      bare.contains('y') || bare.contains('d')
    case _ => false

  /** Whether a number format shows a percent (a `%` outside quotes and brackets). */
  private def isPercentFormat(fmt: NumFmt): Boolean = fmt match
    case NumFmt.Percent | NumFmt.PercentDecimal => true
    case NumFmt.Custom(code) => quoted.replaceAllIn(code, "").contains('%')
    case _ => false

  /** The date a cell shows, when it is a date cell. */
  private def dateOf(r: CellRecord): Option[LocalDate] = r.value match
    case CellValue.DateTime(dt) => Some(dt.toLocalDate)
    case CellValue.Number(n) if r.style.exists(s => isDateFormat(s.numFmt)) && n > 0 =>
      Some(CellValue.excelSerialToDateTime(n.toDouble).toLocalDate)
    case _ => None

  private def isNumeric(r: CellRecord): Boolean = r.value match
    case CellValue.Number(_) => true
    case _ => false

  private def isText(r: CellRecord): Boolean = r.value match
    case CellValue.Text(_) | CellValue.RichText(_) => true
    case _ => false

  private val fiscalPrefix = "^\\s*(?:fy|cy)".r

  /**
   * The year a number cell shows when its displayed text is nothing but that year (`2025`, `2025E`,
   * `FY2018B` by a number format; not `2,025.0`), or a two-digit year shown with an `FY`/`CY`
   * prefix (`FY'18B` on the number 18).
   */
  private def numberYear(n: BigDecimal, shown: String): Option[Period] =
    if Period.isYear(n) then Period.shownYear(shown).filter(_.year.contains(n.toInt))
    else if n.isWhole && n >= 0 && n <= 99 && fiscalPrefix
        .findFirstIn(Labels.clean(shown))
        .isDefined
    then Period.shownYear(shown).filter(_.year.contains(2000 + n.toInt))
    else None

  /**
   * Label cells of the grid: text (label-like), dates, and numbers shown as a year (`2025`,
   * `2025E`, `FY2018B`; not `2,025.0`). A date shown as a year (`FY'19E`, `2019`) is that year,
   * unless another date of its row shows the same year (twelve months formatted `yyyy` stay
   * months). A formula cell counts by its cached value (`=C4+1`, `=EOMONTH(…)`).
   */
  private def labels(grid: RecordGrid): Map[(Int, Int), Lab] =
    val cells = for
      (row, i) <- grid.rows.iterator.zipWithIndex
      r <- row.iterator
      if !r.isEmpty
    yield (r, grid.range.start.row.index0 + i)
    val records = cells.toVector
    val analysed = records
      .collect { case (r, _) if isText(r) => r.raw }
      .distinct
      .map(t => t -> analyse(t))
      .toMap
    // Dates shown as a year, by (row, year): one per row and year reads as that year
    val yearDates = records.flatMap { (r, row) =>
      dateOf(r).flatMap(d =>
        Period.shownYear(r.formatted).filter(_.year.contains(d.getYear)).map(p => (row, d, p, r))
      )
    }
    val shownAsYear: Map[(Int, Int), Period] = yearDates
      .groupBy((row, d, _, _) => (row, d.getYear))
      .values
      .collect { case Vector((row, _, p, r)) => (row, r.ref.col.index0) -> p }
      .toMap
    records.flatMap { (r, row) =>
      val col = r.ref.col.index0
      val lab =
        if isText(r) then
          analysed
            .get(r.raw)
            .flatten
            .map((tokens, period) => Lab(row, col, r.raw.trim, tokens, period, textual = true))
        else
          dateOf(r)
            .map { d =>
              val period = shownAsYear.getOrElse((row, col), Period.ofDate(d))
              Lab(row, col, r.formatted, Vector.empty, Some(period), textual = false)
            }
            .orElse(r.value match
              case CellValue.Number(n) =>
                numberYear(n, r.formatted)
                  .map(p => Lab(row, col, r.formatted.trim, Vector.empty, Some(p), textual = false))
              case _ => None)
      lab.map(l => (row, col) -> l)
    }.toMap

  /** Candidates for `query` on one sheet's grid. */
  def search(
    grid: RecordGrid,
    query: ParsedQuery,
    ctx: SheetContext,
    limits: SearchLimits = SearchLimits()
  ): Vector[Candidate] =
    val labs = labels(grid)
    val terms = query.terms
    val scored = query.scored
    val qPeriod = query.period.filterNot(_.isEmpty)
    val top = grid.range.start.row.index0
    val lastCol = grid.range.end.col.index0
    def inLimits(row: Int, col: Int): Boolean =
      limits.range.forall(_.contains(ARef.from0(col, row)))

    def record(row: Int, col: Int): Option[CellRecord] = grid.at(row, col).filterNot(_.isEmpty)

    /** The label at a position, or the label anchoring the merge that covers it. */
    def effective(row: Int, col: Int): Option[Lab] =
      labs.get((row, col)).orElse {
        if !ctx.mergesKnown then None
        else
          grid
            .at(row, col)
            .flatMap(_.mergedInto)
            .flatMap(m => labs.get((m.start.row.index0, m.start.col.index0)))
      }

    def covered(l: Lab): Vector[String] = terms.filter(t => Labels.matchIn(t, l.tokens) > 0.0)
    // A span (`LTM`) may come from a section heading: a header hit need not name it
    def periodHit(l: Lab): Boolean =
      qPeriod.exists { qp =>
        def fits(lp: Period) =
          Period.compat(if lp.special.isEmpty then qp.copy(special = None) else qp, lp)._1 > 0.0
        (qp.hasTime && l.period.exists(lp => lp.hasTime && fits(lp))) ||
        (qp.flavor.isDefined && l.flavorOnly && l.period.exists(_.flavor == qp.flavor))
      }
    val hits = labs.values
      .filter(l => covered(l).nonEmpty || periodHit(l))
      .toVector
      .sortBy(l => (l.row, l.col))
    val hitAt: Set[(Int, Int)] = hits.map(l => (l.row, l.col)).toSet
    def isHit(l: Lab): Boolean = hitAt.contains((l.row, l.col))

    def matches(t: String, tokens: Vector[String]): Boolean = Labels.matchIn(t, tokens) > 0.0

    /** A word that may go unmatched in a near match: a weak word or a free word of the question. */
    def soft(t: String): Boolean = Labels.weakTerms.contains(t) || query.optional.contains(t)

    /**
     * `by` / `across` ask for a breakdown: left open, the question word right after it must be in a
     * label of the cell itself (`cellWords`: row label, column stack, heading, parent row). A sheet
     * name, file name or workbook-name word does not give the breakdown.
     */
    def breakdownOpen(open: Vector[String], cellWords: Vector[String]): Boolean =
      open
        .filter(QueryText.breakdownWords.contains)
        .forall(b => query.breakdown.get(b).exists(w => matches(w, cellWords)))

    // Cells of a data table (`TABLE()`): what-if results, never answers
    val dataTables: Vector[CellRange] = grid.rows.iterator
      .flatMap(_.iterator)
      .flatMap(_.formula.map(_.kind))
      .collect { case dt: FormulaKind.DataTable => dt.ref }
      .toVector
    def inDataTable(ref: ARef): Boolean = dataTables.exists(_.contains(ref))

    // Rows that hold a number that is not a label; a heading row holds none
    val dataRows: Set[Int] = grid.rows.iterator.zipWithIndex.collect {
      case (cells, i)
          if cells.exists(r => isNumeric(r) && !labs.contains((top + i, r.ref.col.index0))) =>
        top + i
    }.toSet

    val bottom = grid.range.end.row.index0
    val firstCol = grid.range.start.col.index0
    // The filled columns of each row
    val filledCols: Map[Int, Set[Int]] = grid.rows.iterator.zipWithIndex.map { (cells, i) =>
      (top + i) -> cells.iterator.filterNot(_.isEmpty).map(_.ref.col.index0).toSet
    }.toMap
    def filled(row: Int, col: Int): Boolean = filledCols.get(row).exists(_.contains(col))

    def dataCell(row: Int, col: Int): Boolean =
      record(row, col).exists(isNumeric) && !labs.contains((row, col))

    /**
     * Whether a text label heads its own table on its row: its table is the run of columns the
     * label's row and the three rows below fill, bounded by a column all four leave empty (a
     * gutter); the label is the table's leftmost cell on the row, the table's columns are empty
     * there, and a row below holds a label in its column (or indented) with a number in the table.
     * Numbers right of the table are another table's when a text cell sits before them on the row,
     * or the period header row of the label's table names no period above them (a year block after
     * a spacer column is the same table).
     */
    def headsOwnTable(l: Lab): Boolean =
      val window = l.row to math.min(l.row + 3, bottom)
      def gutter(c: Int): Boolean = window.forall(r => !filled(r, c))
      val leftmost = ((l.col - 1) to firstCol by -1).iterator
        .takeWhile(c => !gutter(c))
        .forall(c => !filled(l.row, c))
      lazy val run = ((l.col + 1) to lastCol).find(c => !gutter(c)).map { s =>
        (s, ((s + 1) to lastCol).find(gutter).fold(lastCol)(_ - 1))
      }
      leftmost && run.exists { (s, hi) =>
        val ownEmpty = (s to hi).forall(c => !filled(l.row, c))
        val labelsBelow = window.drop(1).exists { r =>
          (l.col until s).exists(c => labs.get((r, c)).exists(_.textual)) &&
          (s to hi).exists(dataCell(r, _))
        }
        lazy val foreign = filledCols
          .getOrElse(l.row, Set.empty)
          .filter(c => c > hi && dataCell(l.row, c))
        def periodAt(r: Int, c: Int) = labs.get((r, c)).exists(_.period.exists(_.hasTime))
        lazy val headerRow = ((l.row - 1) to math.max(top, l.row - HeadingRows) by -1)
          .find(r => (s to hi).exists(periodAt(r, _)))
        lazy val sameBlock = foreign.minOption.exists { first =>
          !((hi + 1) until first).exists(c => record(l.row, c).exists(isText)) &&
          headerRow.exists(h => foreign.exists(periodAt(h, _)))
        }
        ownEmpty && labelsBelow && !sameBlock
      }

    lazy val totalsByCol: Map[Int, Vector[Set[String]]] =
      labs.values.toVector
        .filter(l => l.textual && l.tokens.contains("total"))
        .groupMap(_.col)(_.tokens.toSet)

    lazy val labsByCol: Map[Int, Vector[Lab]] =
      labs.values.toVector.filter(_.textual).groupBy(_.col)

    lazy val labsByColKey: Map[(Int, String), Vector[Lab]] =
      labs.values.toVector.groupBy(l => (l.col, l.key))

    /** How far a label is indented: leading spaces, and about three per alignment indent level. */
    def indentOf(l: Lab): Int =
      record(l.row, l.col).fold(0) { r =>
        r.raw.takeWhile(_.isWhitespace).length + 3 * r.style.fold(0)(_.align.indent)
      }

    def labelledDataRow(l: Lab): Boolean =
      l.textual && l.tokens.nonEmpty && ((l.col + 1) to lastCol).exists(dataCell(l.row, _))

    /**
     * The first row label below a label (within three rows), in its column or up to two right of
     * it: its child. Header cells (a bare period) are skipped.
     */
    def childOf(l: Lab): Option[Lab] =
      ((l.row + 1) to math.min(l.row + 3, bottom)).iterator
        .flatMap(r =>
          (l.col to math.min(l.col + 2, lastCol)).iterator
            .flatMap(c => labs.get((r, c)))
            .find(x => x.textual && x.tokens.nonEmpty)
        )
        .nextOption()

    /** A roll-up row: `Total …`, `Grand total …`, `… total`, `Subtotal`, `Consolidated …`. */
    def rollUp(l: Lab): Boolean =
      l.tokens.exists(t => t == "total" || t == "subtotal") ||
        consolidatedText.findPrefixOf(l.text).isDefined

    /** A child indented deeper than its label (or in a column right of it). */
    def deeper(child: Lab, l: Lab): Boolean =
      child.col > l.col || indentOf(child) > indentOf(l)

    /**
     * A label with no values in its table is a heading only when it opens a block: the label below
     * it is indented deeper, the cell above it is empty (a blank row, a header row), it carries an
     * outline mark (`II.`), or the label below starts a repeated block (it also sits right below
     * another label with no values and other words: `Construction / Volume` after `Overall /
     * Volume`). Otherwise it is a line item with no values inside a list of rows (`Europe` between
     * `North America` and `Asia Pacific`, `Warranty` after `Logistics`, `EMEA` after `  Canada`).
     */
    def listItem(l: Lab): Boolean =
      val below = labs.get((l.row + 1, l.col)).filter(_.textual)
      val opens = childOf(l).exists(c => deeper(c, l) && !rollUp(c)) ||
        record(l.row - 1, l.col).isEmpty ||
        outlineMark.findPrefixOf(l.text).isDefined
      val repeated = below.exists { b =>
        labsByColKey
          .getOrElse((b.col, b.key), Vector.empty)
          .exists(o =>
            o.row != b.row && o.textual &&
              labs
                .get((o.row - 1, o.col))
                .exists(h =>
                  h.textual && h.tokens.nonEmpty && h.key != l.key && !labelledDataRow(h)
                )
          )
      }
      !opens && !repeated

    def asHeading(l: Lab): Option[Lab] =
      analyse(outlineMark.replaceFirstIn(l.text, ""))
        .filter((tokens, period) => tokens.nonEmpty || period.exists(_.special.isDefined))
        .map((tokens, period) => l.copy(tokens = tokens, period = period))

    // Section headings below the title rows: the leftmost cell of a row with no number, and a
    // label that heads its own table on a row it shares with other tables (a schedule beside it,
    // a pivot to its left); a text label with words (its outline mark dropped) or one that names a
    // span (`LTM`)
    val headings: TreeMap[Int, Vector[Lab]] =
      val leftmost = grid.rows.iterator.zipWithIndex.flatMap { (cells, i) =>
        val r = top + i
        Option
          .when(r >= top + TitleRows && !dataRows.contains(r))(cells.find(!_.isEmpty))
          .flatten
          .filter(isText)
          .flatMap(x => labs.get((r, x.ref.col.index0)).filter(_.textual))
      }.toVector
      val own = labs.values.iterator
        .filter(l => l.textual && l.row >= top + TitleRows && headsOwnTable(l))
        .toVector
      TreeMap.from(
        (leftmost ++ own)
          .filterNot(listItem)
          .flatMap(asHeading)
          .groupBy(_.row)
          .view
          .mapValues(_.distinctBy(_.col).sortBy(_.col))
      )

    // Rows with no cell at all: a blank row after a block's first row ends the block
    val blankRows: Set[Int] = grid.rows.iterator.zipWithIndex.collect {
      case (cells, i) if cells.forall(_.isEmpty) => top + i
    }.toSet

    /**
     * A heading and a row label of one table: no filled cell between them on the heading's row nor
     * on the label's row (a pivot left of a report is another table).
     */
    def sameTable(h: Lab, l: Lab): Boolean =
      ((h.col + 1) to l.col).forall(c => !filled(h.row, c)) &&
        (h.col until l.col).forall(c => !filled(l.row, c))

    /**
     * The nearest heading above a row label, at or left of its column in the same table, while its
     * block lasts: a blank row after the heading's first labelled row ends it.
     */
    def headingOf(l: Lab): Option[Lab] =
      headings
        .range(math.max(top, l.row - HeadingRows), l.row)
        .values
        .toVector
        .reverseIterator
        .flatMap(_.reverseIterator.find(h => h.col <= l.col && sameTable(h, l)))
        .nextOption()
        .filter { h =>
          ((h.row + 1) until l.row)
            .dropWhile(blankRows.contains)
            .forall(r => !blankRows.contains(r))
        }
        // A heading whose children are indented stops at the first row back at its own indent
        .filter { h =>
          !childOf(h).exists(deeper(_, h)) ||
          ((h.row + 1) to l.row).forall(r =>
            labs.get((r, h.col)).filter(_.textual).forall(x => indentOf(x) > indentOf(h))
          )
        }

    /**
     * The words a heading or parent row covers: a word it names only to exclude it (`Net of Cash`,
     * `ex Halberd`) only when the question holds the excluding word too.
     */
    def excludedWords(l: Lab): Set[String] =
      Labels.negated(l.text).collect { case (neg, ws) if !scored.contains(neg) => ws }.flatten.toSet

    def coverTokens(l: Lab): Vector[String] =
      val dropped = excludedWords(l)
      if dropped.isEmpty then l.tokens else l.tokens.filterNot(dropped.contains)

    def dependent(l: Lab): Boolean =
      l.tokens.nonEmpty && l.tokens.forall(dependentWords.contains)

    /**
     * The row a dependent row qualifies: a data row label just above it in its column. A `Gross
     * Profit` parent of a margin row also covers `gross` (`gross margin`).
     */
    def parentOf(l: Lab): Option[Lab] =
      if !dependent(l) then None
      else
        ((l.row - 1) to math.max(top, l.row - 2) by -1).iterator
          .flatMap(r => labs.get((r, l.col)))
          .find(p => p.textual && p.tokens.nonEmpty && dataRows.contains(p.row) && !dependent(p))
          .map(p =>
            if l.tokens.contains("margin") && p.tokens.contains("grossprofit") &&
              !p.tokens.contains("gross")
            then p.copy(tokens = p.tokens :+ "gross")
            else p
          )

    /** A label's tokens with `gross` and `grossprofit` counted once: the one the question names. */
    def grossOnce(tokens: Vector[String]): Vector[String] =
      if tokens.contains("gross") && tokens.contains("grossprofit") then
        tokens.filterNot(_ == (if scored.contains("grossprofit") then "gross" else "grossprofit"))
      else tokens

    final case class Context(parent: Option[Lab], heading: Option[Lab]):
      def key: String = parent.fold("")(_.key) + "/" + heading.fold("")(_.key)
    val noContext = Context(None, None)
    val contexts: Map[(Int, Int), Context] = labs.collect {
      case (at, l) if l.textual => at -> Context(parentOf(l), headingOf(l))
    }
    def contextOf(l: Lab): Context = contexts.getOrElse((l.row, l.col), noContext)

    /**
     * The words a row's heading covers for it: none for a roll-up row (see `rollUp`): a total that
     * sums the blocks above it is not named by the last block's heading.
     */
    def headingCover(row: Lab, context: Context): Vector[String] =
      if rollUp(row) then Vector.empty
      else context.heading.fold(Vector.empty[String])(coverTokens)

    // How often each label text repeats in its column (a data column, not a label column)
    val repeats: Map[(Int, String), Int] =
      labs.values.groupBy(l => (l.col, l.key)).view.mapValues(_.size).toMap
    // The same for row labels, each read with its heading and parent row: `Revenue` under five
    // segment headings is five labels
    val rowRepeats: Map[(Int, String, String), Int] =
      labs.values.groupBy(l => (l.col, l.key, contextOf(l).key)).view.mapValues(_.size).toMap
    // Twice is a statement and its reconciliation (`Net Income`); three times is data
    def repeatFactor(l: Lab): Double =
      val k = rowRepeats.getOrElse((l.col, l.key, contextOf(l).key), 1)
      if k >= 3 then 1.0 / math.sqrt(k.toDouble) else 1.0

    // Month columns of a header row by their spacing: a quarter-end month right after its three
    // months is the quarter's subtotal (a further repeat is the year's total); quarter-end months
    // three apart are quarterly columns. Each is kept with the month column it is read against:
    // the month before a subtotal, the month before the subtotal for a year total. All or none: a
    // row where one quarter-end month after its two months is not repeated has no subtotal, and a
    // year total needs the four quarter subtotals of its twelve months before it; a repeat that
    // fails stays its month
    val cadences: Map[(Int, Int), (Cadence, Int)] =
      labs.values
        .flatMap(l =>
          for
            p <- l.period
            if p.quarter.isEmpty && l.tokens.isEmpty
            y <- p.year
            m <- p.month
          yield (l, y * 12 + m - 1)
        )
        .groupBy(_._1.row)
        .values
        .flatMap { inRow =>
          val seq = inRow.toVector.sortBy(_._1.col)
          def delta(i: Int): Option[Int] =
            Option.when(i >= 1 && i < seq.size)(seq(i)._2 - seq(i - 1)._2)
          def quarterEnd(i: Int): Boolean = seq(i)._2 % 3 == 2
          val subtotalsKept = seq.indices
            .filter(i => quarterEnd(i) && delta(i).contains(1) && delta(i - 1).contains(1))
            .forall(i => delta(i + 1).contains(0))
          // The four subtotals before a year total are its four quarters, the last one its own
          def wholeYear(acc: Vector[Option[Cadence]], i: Int): Boolean =
            val quarters = acc.zipWithIndex.collect { case (Some(Cadence.Subtotal), j) =>
              seq(j)._2
            }
            quarters.takeRight(4) == Vector(9, 6, 3, 0).map(seq(i)._2 - _)
          seq.indices
            .foldLeft(Vector.empty[Option[Cadence]]) { (acc, i) =>
              val kind =
                if delta(i).contains(0) && acc.lastOption.flatten.contains(Cadence.Subtotal) then
                  Option.when(wholeYear(acc, i))(Cadence.AnnualTotal)
                else if subtotalsKept && delta(i).contains(0) && delta(i - 1).contains(1) &&
                  delta(i - 2).contains(1) && quarterEnd(i)
                then Some(Cadence.Subtotal)
                else if (delta(i).contains(3) || delta(i + 1).contains(3)) &&
                  !delta(i).contains(1) && !delta(i + 1).contains(1) && quarterEnd(i)
                then Some(Cadence.Quarterly)
                else None
              acc :+ kind
            }
            .zip(seq.zipWithIndex)
            .collect { case (Some(k), ((l, _), i)) =>
              val ref = k match
                case Cadence.AnnualTotal => math.max(i - 2, 0)
                case _ => math.max(i - 1, 0)
              (l.row, l.col) -> (k, seq(ref)._1.col)
            }
        }
        .toMap

    // Plain month columns of each header row (no cadence of their own): column -> month index
    val plainMonths: Map[Int, Map[Int, Int]] =
      labs.values
        .flatMap(l =>
          for
            p <- l.period
            if p.quarter.isEmpty && l.tokens.isEmpty && !cadences.contains((l.row, l.col))
            y <- p.year
            m <- p.month
          yield (l.row, l.col, y * 12 + m - 1)
        )
        .groupBy(_._1)
        .view
        .mapValues(_.map((_, c, i) => c -> i).toMap)
        .toMap
    val sparseMemo = scala.collection.mutable.HashMap.empty[(Int, Int, Int), Boolean]

    // A title note naming a fiscal year end other than December (`Fiscal year ending June 30`,
    // `FYE July 31`): its quarters are not calendar quarters
    val offCalendarYear: Boolean =
      val note =
        "(?i)(?:year\\s+end(?:s|ed|ing)?|fy\\s+end(?:s|ed|ing)?|fye)\\s*:?\\s*(?:\\d{1,2}(?:st|nd|rd|th)?\\s+)?([a-z]+)".r
      grid.rows.iterator
        .take(UnitRows)
        .flatMap(_.iterator)
        .filter(isText)
        .flatMap(r => note.findAllMatchIn(r.raw).map(_.group(1).toLowerCase))
        .exists(m =>
          Vector("jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov")
            .exists(m.startsWith)
        )

    /**
     * Whether a row fills at least two quarter-end month columns of a monthly header row, each
     * after its two months, and no other month column of it.
     */
    def quarterEndOnly(headerRow: Int, row: Int): Boolean =
      val months = plainMonths.getOrElse(headerRow, Map.empty)
      val byIndex = months.map((c, i) => i -> c)
      val inRow = months.filter((c, _) => record(row, c).isDefined)
      inRow.count((c, _) => numberAt(row, c).isDefined) >= 2 &&
      inRow.forall((_, i) => i % 3 == 2 && Vector(i - 1, i - 2).forall(byIndex.contains))

    def numberAt(row: Int, col: Int): Option[BigDecimal] =
      record(row, col).flatMap(_.value match
        case CellValue.Number(n) => Some(n)
        case _ => None)

    /**
     * A row of quarter totals under a monthly header row (a quarterly block reusing the monthly
     * header): it fills at least two quarter-end month columns, each after its two months, and no
     * other month column of the header; each of those cells is the sum of its three months in a row
     * with the same label in the label column (a `% Margin` row: when its parent row is such a
     * row). Only for calendar quarters: the header's months start in January and no title note
     * names another fiscal year end.
     */
    def quarterTotalsRow(headerRow: Int, row: Int, labelCol: Int): Boolean =
      sparseMemo.getOrElseUpdate(
        (headerRow, row, labelCol), {
          val months = plainMonths.getOrElse(headerRow, Map.empty)
          val byIndex = months.map((c, i) => i -> c)
          def sparse(r: Int): Map[Int, Int] =
            val inRow = months.filter((c, _) => record(r, c).isDefined)
            val ok = inRow.count((c, _) => numberAt(r, c).isDefined) >= 2 &&
              inRow.forall((_, i) => i % 3 == 2 && Vector(i - 1, i - 2).forall(byIndex.contains))
            if ok then inRow else Map.empty
          def sumOfMonths(r: Int): Boolean =
            val quarters = sparse(r).filter((c, _) => numberAt(r, c).isDefined)
            // Not all zero, and the summed row shares a word with this one beyond generic words
            // (`Revenue` and `Net Revenue`): a coincidental sum (`Site count` = `New hires`,
            // `Total sites` = `Total new hires`) is no quarter total
            quarters.exists((c, _) => numberAt(r, c).exists(_ != 0)) &&
            labs.get((r, labelCol)).filter(_.textual).exists { l =>
              labsByCol.getOrElse(labelCol, Vector.empty).exists { m =>
                m.row != r && m.tokens
                  .exists(t => !genericWords.contains(t) && l.tokens.contains(t)) &&
                quarters.forall { (c, i) =>
                  val parts =
                    Vector(i - 2, i - 1, i).flatMap(byIndex.get).flatMap(numberAt(m.row, _))
                  numberAt(r, c).exists(v =>
                    parts.size == 3 && (parts.sum - v).abs <= BigDecimal("1e-6") * v.abs.max(1)
                  )
                }
              }
            }
          val calendar = !offCalendarYear && months.minByOption(_._1).exists(_._2 % 12 == 0)
          calendar && sparse(row).nonEmpty && (sumOfMonths(row) ||
            labs
              .get((row, labelCol))
              .filter(dependent)
              .flatMap(parentOf)
              .exists(p => sumOfMonths(p.row)))
        }
      )

    def hiddenAt(row: Int, col: Int): Option[Boolean] =
      Option.when(ctx.hiddenKnown)(grid.hiddenRows.contains(row) || grid.hiddenCols.contains(col))

    /** A text cell between a row label and its value that is a label of its own. */
    def blocks(row: Int, col: Int): Boolean =
      record(row, col).exists(r => isText(r) && !hiddenAt(row, col).contains(true)) &&
        labs.get((row, col)).forall { l =>
          l.tokens.exists(t => t.length >= 2 && t.forall(_.isLetter)) && !isHit(l)
        }

    /** The columns right of a row label up to the first blocking label. */
    def columnsRightOf(l: Lab): Vector[Int] =
      ((l.col + 1) to lastCol).takeWhile(c => !blocks(l.row, c)).toVector

    // Header hits per column: the effective label of each row above, if it is a hit and its
    // text does not repeat down the column (a data column is not a header)
    val headerRows: Vector[Int] = limits.headerRow.fold(grid.rowIndices)(n => Vector(n - 1))
    val headerHitsByCol: Map[Int, Vector[(Int, Lab)]] =
      grid.colIndices.map { col =>
        col -> headerRows
          .filter(r => inLimits(r, col))
          .flatMap(r => effective(r, col).filter(isHit).map(r -> _))
          .filter((_, l) => repeats.getOrElse((l.col, l.key), 1) <= 2)
      }.toMap
    def headerHits(col: Int, belowRow: Int): Vector[(Int, Lab)] =
      headerHitsByCol.getOrElse(col, Vector.empty).takeWhile(_._1 < belowRow)

    def fillRight(row: Int, col: Int, labelCol: Int): Option[Lab] =
      (col until labelCol by -1).iterator
        .find(c => record(row, c).isDefined)
        .flatMap(c => labs.get((row, c)))

    /** A label read for `col` that spans several columns (merged, or filled right). */
    def spread(l: Lab, col: Int): Boolean =
      l.col != col ||
        grid.at(l.row, l.col).flatMap(_.mergedInto).exists(m => m.start.col != m.end.col)

    /** A date in a header row (no label at or left of the row-label column). */
    def headerDate(l: Lab, labelCol: Int): Boolean =
      !l.textual && l.period.exists(_.month.isDefined) &&
        !(grid.range.start.col.index0 to labelCol).exists(c => labs.contains((l.row, c)))

    /**
     * The words, scenarios and spans of the header labels around a month row in a column (three
     * rows above it, two below while they hold no data) and of the month label itself (`Mar-25
     * Budget`).
     */
    def columnWords(monthRow: Int, col: Int, labelCol: Int, xRow: Int): Set[String] =
      val above = (math.max(top, monthRow - 3) until monthRow).toVector
      val below =
        ((monthRow + 1) to math.min(monthRow + 2, xRow - 1)).takeWhile(!dataRows.contains(_))
      (above ++ (monthRow +: below)).flatMap { r =>
        (if ctx.mergesKnown then effective(r, col) else fillRight(r, col, labelCol))
          .filter(_.col > labelCol)
          .toList
          .flatMap(l =>
            l.tokens ++ l.period.flatMap(_.flavor).map(f => s"~$f").toList ++
              l.period.flatMap(_.special).map(sp => s"#$sp").toList
          )
      }.toSet

    def stackFor(hitRow: Int, head: Lab, col: Int, labelCol: Int, xRow: Int): Option[Stack] =
      // Text under the header hit, and dates while they fit its period (a month under a merged
      // year header is that month)
      val below = ((hitRow + 1) to math.min(hitRow + 2, xRow - 1)).iterator
        .map(r => effective(r, col))
        .takeWhile(_.exists(l => l.textual || headerDate(l, labelCol)))
        .flatten
        .foldLeft((Vector.empty[Lab], head.period.getOrElse(Period.empty), false)) {
          case ((acc, p, stopped), l) =>
            val merged = l.period.fold(Option(p))(p.merge)
            if stopped then (acc, p, true)
            else if l.textual then (acc :+ l, merged.getOrElse(p), false)
            else merged.fold((acc, p, true))(m => (acc :+ l, m, false))
        }
        ._1
      val parents = ((hitRow - 1) to math.max(hitRow - 3, top) by -1).toVector.flatMap { r =>
        (if ctx.mergesKnown then effective(r, col) else fillRight(r, col, labelCol))
          .filter(_.col > labelCol)
      }
      val core = (head +: below).foldLeft(Option(Period.empty)) { (acc, l) =>
        acc.flatMap(p => l.period.fold(Option(p))(p.merge))
      }
      // A header whose own parent in its column names another period is data (`Units | 2025`)
      val contradicted = core.exists(p =>
        parents.exists(l =>
          l.col == col && l.period.exists(lp => lp.hasTime && p.merge(lp).isEmpty)
        )
      )
      core
        .filterNot(_ => contradicted)
        .map { corePeriod =>
          val all = head +: (below ++ parents)
          val merged =
            parents.foldLeft(corePeriod)((p, l) => l.period.flatMap(p.merge).getOrElse(p))
          // A quarter over its months (`Q3 2025` merged over `Jul | Aug | Sep`) is the months' group,
          // not their period: it names the column only when it is the column's own cell (`Sep-25 /
          // Q3 2025`)
          val ownQuarter = all.exists(l => l.period.exists(_.quarter.isDefined) && !spread(l, col))
          val period =
            if merged.month.isDefined && merged.quarter.isDefined && !ownQuarter then
              merged.copy(quarter = None)
            else merged
          // A month column's cadence, when no label of the stack names a quarter: a quarterly
          // column is also its quarter; a quarter subtotal is the quarter, not the month; a year
          // total is the year
          // A subtotal or year total holds nothing its month column lacks: a repeated month under
          // another scenario, span or word (`Mar-25 / Budget` after `Mar-25 / Actual`) stays its month
          // A quarter-end month column of a row of quarter totals (see `quarterTotalsRow`) is the
          // quarter, as a subtotal is
          val cadence =
            if all.exists(_.period.exists(_.quarter.isDefined)) then None
            else
              all
                .find(_.period.exists(_.month.isDefined))
                .flatMap { m =>
                  cadences
                    .get((m.row, m.col))
                    .collect {
                      case (k, refCol) if k == Cadence.Quarterly || {
                            val own = columnWords(m.row, col, labelCol, xRow)
                            own.subsetOf(columnWords(m.row, refCol, labelCol, xRow))
                          } =>
                        k
                    }
                    .orElse(
                      Option.when(
                        m.col == col && plainMonths.get(m.row).exists(_.contains(col)) &&
                          quarterTotalsRow(m.row, xRow, labelCol)
                      )(Cadence.Subtotal)
                    )
                }
          def quarterOf(p: Period): Option[Int] = p.month.map(m => (m - 1) / 3 + 1)
          val paced = cadence match
            case Some(Cadence.Quarterly) => period.copy(quarter = quarterOf(period))
            case Some(Cadence.Subtotal) => period.copy(quarter = quarterOf(period), month = None)
            case Some(Cadence.AnnualTotal) => period.copy(quarter = None, month = None)
            case None => period
          // A quarter-end-only row under a `Quarterly` heading, with a namesake row elsewhere in its
          // column (the monthly `Revenue`), that is not read as quarter totals (its months are not
          // calendar quarters, or it sums no row) names neither its month nor a quarter: the column
          // is no answer for it
          val unreadQuarter = cadence.isEmpty && all
            .find(_.period.exists(_.month.isDefined))
            .exists(m => m.col == col && quarterEndOnly(m.row, xRow)) &&
            labs.get((xRow, labelCol)).filter(_.textual).exists { l =>
              labsByColKey.getOrElse((l.col, l.key), Vector.empty).exists(_.row != l.row) &&
              contextOf(l).heading
                .exists(h => h.tokens.exists(t => t == "quarterly" || t == "quarter"))
            }
          Option.unless(unreadQuarter)(
            Stack(head, below ++ parents, paced, all.flatMap(_.tokens).distinct)
          )
        }
        .flatten

    // Title rows: they cover non-finance words (`Acme Robotics`)
    val titleRecords =
      grid.rows.iterator.take(TitleRows).flatMap(_.iterator).filter(isText).toVector
    val titleTokens = titleRecords.flatMap(r => Labels.tokens(r.raw)).distinct
    // The sheet's unit note, from a row with no number: a title row (one text cell, not a bare
    // period such as `FY2024 ($mm)`) as a parenthetical (`Income Statement ($ in millions)`) or
    // the whole cell; in another row a cell that is nothing but the unit, leftmost or in a row
    // with no period label
    def barePeriod(r: CellRecord): Boolean =
      labs
        .get((r.ref.row.index0, r.ref.col.index0))
        .exists(l => l.tokens.isEmpty && l.period.exists(_.hasTime))
    val sheetUnit = grid.rows.iterator
      .take(UnitRows)
      .filterNot(_.exists(isNumeric))
      .flatMap { row =>
        val cells = row.iterator.filterNot(_.isEmpty).toVector
        val title = cells.count(isText) == 1 && !cells.exists(barePeriod)
        val periodRow = cells
          .exists(r => labs.get((r.ref.row.index0, r.ref.col.index0)).exists(_.period.isDefined))
        cells.zipWithIndex.collect {
          case (r, i) if isText(r) =>
            Labels
              .unitOf(r.raw)
              .filter(u =>
                if title then i == 0 || r.raw.contains(s"($u")
                else (i == 0 || !periodRow) && Labels.clean(r.raw).isEmpty
              )
        }.flatten
      }
      .nextOption()
    // A budget or forecast workbook (by sheet or file name) flavours its unlabeled columns
    val contextFlavor: Option[Char] =
      Vector(ctx.sheetTokens, ctx.fileTokens).iterator
        .map(ts => ts.flatMap(t => Period.extract(t)._1.flatMap(_.flavor)).distinct)
        .collectFirst { case Vector(f) => f }

    // Scenarios a header row names on their own (`Actual | Budget | Var`), by row and column
    val scenariosByRow: Map[Int, Vector[(Int, Char)]] =
      labs.values
        .filter(l => l.textual && l.flavorOnly)
        .groupBy(_.row)
        .view
        .mapValues(_.toVector.flatMap(l => l.period.flatMap(_.flavor).map(l.col -> _)))
        .toMap

    /** The columns a spread header covers for `col` (its merge, or up to the next cell right). */
    def spanOf(l: Lab, col: Int): Option[(Int, Int)] =
      if !spread(l, col) then None
      else
        grid
          .at(l.row, l.col)
          .flatMap(_.mergedInto)
          .filter(m => m.start.col != m.end.col)
          .map(m => (m.start.col.index0, m.end.col.index0))
          .orElse {
            val next = ((l.col + 1) to lastCol).find(c => record(l.row, c).isDefined)
            Some((l.col, next.fold(lastCol)(_ - 1)))
          }
          .filter((lo, hi) => lo <= col && col <= hi)

    /**
     * The scenarios a variance column compares: those its header rows name in its own group, the
     * narrowest spread header above it (`Q1 2026` merged over `Actual | Budget | Var`), or with no
     * such header the cells left of it back to the previous variance column.
     */
    def groupScenarios(s: Stack, col: Int): Set[Char] =
      val all = s.head +: s.others
      all
        .map(_.row)
        .distinct
        .flatMap { r =>
          val span = all
            .filter(_.row < r)
            .flatMap(l => spanOf(l, col))
            .minByOption((lo, hi) => hi - lo)
            .getOrElse {
              val prevVar = (col - 1 to 0 by -1)
                .find(c => labs.get((r, c)).exists(_.tokens.contains("variance")))
              (prevVar.fold(0)(_ + 1), col)
            }
          scenariosByRow
            .getOrElse(r, Vector.empty)
            .collect { case (c, f) if span._1 <= c && c <= span._2 => f }
        }
        .toSet

    def candidate(
      row: Lab,
      stack: Option[Stack],
      x: CellRecord,
      forcedUnder: Boolean
    ): Option[Candidate] =
      val stackTokens = stack.fold(Vector.empty[String])(_.tokens)
      // Words the row label and the column stack leave open may be covered by the row's parent
      // row, then its section heading, then the sheet or file names
      val context = contextOf(row)
      val open = terms.filter(t => !matches(t, row.tokens) && !matches(t, stackTokens))
      val parentWords = context.parent.fold(Vector.empty[String])(coverTokens)
      val headingWords = headingCover(row, context)
      val byParent = open.filter(matches(_, parentWords))
      val byHeading = open.filterNot(byParent.contains).filter(matches(_, headingWords))
      val uncovered = open.filterNot(t => byParent.contains(t) || byHeading.contains(t))
      val bySheet = uncovered.filter(t =>
        Labels.matchIn(t, ctx.sheetTokens) > 0.0 ||
          (!Labels.lexicon.contains(t) && titleTokens.contains(t))
      )
      val byFile =
        uncovered.filterNot(bySheet.contains).filter(t => Labels.matchIn(t, ctx.fileTokens) > 0.0)
      val unmatched = uncovered.filterNot(t => bySheet.contains(t) || byFile.contains(t))
      // A near match: only weak or free words open, and labels that hold nothing the question did
      // not ask. A free word left open (`by store`) needs every other word in a label: a sheet or
      // file name (`Store KPIs`) does not give the breakdown it asks for
      val freeOpen = unmatched.exists(query.optional.contains)
      val cellWords = row.tokens ++ stackTokens ++ parentWords ++ headingWords
      // A row its heading names only to exclude (`Less: Cash` under `Net of Cash`) is no near match
      val excluded =
        (context.parent.toList ++ context.heading.toList).flatMap(excludedWords).toVector
      val excludedRow = terms.exists(t => matches(t, row.tokens) && matches(t, excluded))
      // `total` left open is no near match when a `Total …` row of the same words sits in the
      // label's column (`Revenue` under `Software` beside `Total revenue`)
      val totalSibling = unmatched.contains("total") && totalsByCol
        .getOrElse(row.col, Vector.empty)
        .exists(t => row.tokens.forall(t.contains))
      val near = unmatched.nonEmpty && unmatched.size <= MaxUnmatched && !excludedRow &&
        !totalSibling &&
        unmatched.forall(soft) && !(freeOpen && (bySheet.nonEmpty || byFile.nonEmpty)) &&
        breakdownOpen(unmatched, cellWords) &&
        Labels.hardExtras(scored, row.tokens).isEmpty &&
        stack.forall(s => Labels.hardExtras(scored, s.tokens).isEmpty)
      // A period column whose stack also names what it holds (`Q3 2026 / Var`) is not flavoured
      val selfNamed = stack.exists(s => s.period.hasTime && s.tokens.nonEmpty)
      // A heading that names a span (`Rolling LTM`) gives it to the rows under it
      val headingSpan = context.heading.flatMap(_.period).flatMap(_.special)
      val merged = stack
        .fold(Option(row.period.getOrElse(Period.empty)))(s =>
          row.period.fold(Option(s.period))(s.period.merge)
        )
        .map(p => if p.flavor.isEmpty && !selfNamed then p.copy(flavor = contextFlavor) else p)
        .map(p => if p.special.isEmpty then p.copy(special = headingSpan) else p)
      val xRow = x.ref.row.index0
      val xCol = x.ref.col.index0
      for
        period <- merged
        if unmatched.isEmpty || near
        (periodFactor, under) <- qPeriod match
          case Some(qp) =>
            // A variance column (`Q3 2026 / Var`) compares the scenarios beside it in its group
            // (`Actual | Budget | Var`), or the workbook's when the group names none: each fits
            // it at 0.8, and a scenario its group does not name does not fit it at all
            val group = stack
              .filter(_.tokens.contains("variance"))
              .map(s => groupScenarios(s, xCol))
            val compared = group.exists(g =>
              qp.flavor.exists(f => if g.nonEmpty then g.contains(f) else contextFlavor.contains(f))
            )
            val outsideGroup =
              group.exists(g => g.nonEmpty && qp.flavor.exists(f => !g.contains(f)))
            val (q, cost) =
              if selfNamed && compared && period.flavor.isEmpty then (qp.copy(flavor = None), 0.8)
              else (qp, 1.0)
            if (q.hasTime && !period.hasTime) || (outsideGroup && period.flavor.isEmpty) then None
            else
              Some(Period.compat(q, period))
                .map((f, u) => (f * cost, u))
                .filter(_._1 > 0.0)
          case None => Some(if period.hasTime then (0.9, true) else (1.0, false))
      yield
        val hidden = hiddenAt(xRow, xCol)
        // A percent (`YoY %` column, `Margin %` row, percent format) or a date has no money unit
        val unitless = row.tokens.contains("%") || stackTokens.contains("%") ||
          x.style.exists(st => isPercentFormat(st.numFmt)) || dateOf(x).isDefined
        // A unit-only cell right of the value: the first text cell along the row, in a column whose
        // header is empty or says `Unit` (a key-value row: the cell next to the value)
        def unitColumn(c: Int): Boolean = stack.exists { s =>
          (s.head +: s.others).map(_.row).distinct.forall { r =>
            record(r, c).forall(h => isText(h) && unitHeader.matches(Labels.clean(h.raw)))
          }
        }
        val unitEnd = if stack.isEmpty then math.min(xCol + 1, lastCol) else lastCol
        val unitCell = ((xCol + 1) to unitEnd).iterator
          .flatMap(c => record(xRow, c).map(c -> _))
          .find((_, r) => isText(r))
          .filter((c, _) => stack.isEmpty || unitColumn(c))
          .flatMap((_, r) => Labels.unitCell(r.raw))
        // The unit of the cell's own row label or column stack, else its unit cell
        val labelUnit =
          if unitless then None
          else
            Labels
              .unitOf(row.text)
              .orElse(
                stack
                  .flatMap(s => (s.head +: s.others).flatMap(l => Labels.unitOf(l.text)).headOption)
              )
        val ownUnit = labelUnit.orElse(unitCell)
        val structure = (if isText(x) then 0.5 else 1.0) *
          (if hidden.contains(true) then 0.7 else 1.0) * repeatFactor(row)
        val names =
          (if bySheet.nonEmpty then 0.95 else 1.0) * (if byFile.nonEmpty then 0.8 else 1.0)
        // Each context label used costs a little, more when it holds words not asked for
        val contextUsed = context.parent.filter(_ => byParent.nonEmpty).toList ++
          context.heading.filter(_ => byHeading.nonEmpty).toList
        val contextFactor = contextUsed.map { l =>
          val ts = grossOnce(l.tokens)
          ContextFactor * (1.0 - ContextExtraCost * Labels.hardExtras(scored, ts).size / ts.size)
        }.product
        val labelScore = Labels.score(scored, row.tokens) *
          stack.fold(1.0)(s => Labels.score(scored, s.tokens)) * structure * names *
          contextFactor * math.pow(UnmatchedFactor, unmatched.size.toDouble)
        val score = labelScore * periodFactor
        Candidate(
          file = ctx.file,
          sheet = ctx.sheet,
          sheetIndex = ctx.sheetIndex,
          ref = x.ref,
          record = x,
          score = score,
          rowLabel = Some(row.labelRef),
          columnLabel = stack.map(s =>
            ColumnLabel(
              s.head.text,
              s.head.ref.toA1,
              Option.when(s.period.hasTime)(s.period.show),
              s.others.map(_.labelRef)
            )
          ),
          // A quarter question reads the quarter of a `Sep-25 / Q3 2025` column
          period = Option
            .unless(period.isEmpty)(period)
            .map(p =>
              if qPeriod
                  .exists(qp => qp.quarter.isDefined && qp.month.isEmpty) && p.quarter.isDefined
              then p.copy(month = None)
              else p
            ),
          underspecified = under || forcedUnder,
          hidden = hidden,
          unit = ownUnit,
          sheetUnit = Option.unless(ownUnit.isDefined || unitless)(sheetUnit).flatten,
          unmatched = unmatched,
          labelScore = Some(labelScore)
        )

    // A text cell that is itself a hit or names a period (`Actual`, `Var`) is a header
    def headerCell(row: Int, col: Int): Boolean =
      labs.get((row, col)).exists(l => l.textual && (isHit(l) || l.period.isDefined))

    // 1. Row hit x header hit
    val paired = for
      row <- hits
      if inLimits(row.row, row.col)
      col <- columnsRightOf(row)
      x <- record(row.row, col).toList
      if inLimits(row.row, col) && !headerCell(row.row, col)
      (hitRow, head) <- headerHits(col, row.row)
      stack <- stackFor(hitRow, head, col, row.col, row.row).toList
      c <- candidate(row, Some(stack), x, forcedUnder = false).toList
    yield c

    // 2. Rows whose label (with its parent row and heading) covers every term, or all but one or
    //    two weak words: key-value, or one cell per period column
    def rowCovers(l: Lab): Boolean =
      val context = contextOf(l)
      val cellWords = l.tokens ++ context.parent.fold(Vector.empty[String])(coverTokens) ++
        headingCover(l, context)
      val open = terms.filter(t => !matches(t, cellWords))
      open.isEmpty || (open.size <= MaxUnmatched && open.forall(soft) &&
        breakdownOpen(open, cellWords) && Labels.hardExtras(scored, l.tokens).isEmpty)
    val fullRows = hits.filter(l => terms.nonEmpty && covered(l).nonEmpty && rowCovers(l))
    val rowOnly = fullRows.flatMap { row =>
      val rowPeriodOk = qPeriod.forall(qp =>
        !qp.hasTime || row.period.exists(rp => rp.hasTime && Period.compat(qp, rp)._1 > 0.0)
      )
      val periodCells =
        if qPeriod.exists(_.hasTime) then Vector.empty
        else
          columnsRightOf(row).flatMap { col =>
            record(row.row, col).filter(isNumeric).toList.flatMap { x =>
              headerRows.reverse
                .filter(r => r < row.row)
                .iterator
                .flatMap(r => effective(r, col).filter(_.period.exists(_.hasTime)).map(r -> _))
                .nextOption()
                .flatMap((r, head) => stackFor(r, head, col, row.col, row.row))
                .filter(_.period.hasTime)
                .map(x -> _)
                .toList
            }
          }
      val distinctPeriods = periodCells.map(_._2.period.resolved).distinct
      if distinctPeriods.size >= 2 then
        periodCells.flatMap((x, stack) =>
          candidate(row, Some(stack), x, forcedUnder = true).map(c => c.copy(score = c.score * 0.9))
        )
      else if !rowPeriodOk then Vector.empty
      else
        val value = ((row.col + 1) to math.min(row.col + 6, lastCol)).iterator
          .map(col => record(row.row, col).map(col -> _))
          .collect { case Some(found) => found }
          .takeWhile((col, r) => !(isText(r) && !hiddenAt(row.row, col).contains(true)))
          .find((_, r) => isNumeric(r))
        value.toList.flatMap((col, x) =>
          Option
            .when(inLimits(row.row, col))(x)
            .flatMap(candidate(row, None, _, forcedUnder = false))
        )
    }

    // Several labels reaching one cell: keep the best (a full match before a near one)
    (paired ++ rowOnly)
      .filterNot(c => inDataTable(c.ref))
      .groupBy(_.ref)
      .values
      .flatMap(_.sortBy(c => (if c.full then 0 else 1, -c.score)).headOption)
      .toVector
      .sortBy(c => (-c.score, c.ref.row.index0, c.ref.col.index0))
