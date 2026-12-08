package com.tjclp.xl.cli.query

import java.time.LocalDate

import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.CellValue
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

/** Hard limits a request puts on where answers and their labels may be. */
final case class SearchLimits(range: Option[CellRange] = None, headerRow: Option[Int] = None)
    derives CanEqual

/**
 * One cell that may answer the question. `period` is the period its labels resolve to;
 * `underspecified` marks a cell found only because the question left the period (or its year) open;
 * `unit` is the unit its own row or column states (`Revenue ($mm)`, a `$mm` header) or a unit cell
 * right of the value (`x`); `sheetUnit` is the sheet title's note (`$ in millions`), given only
 * when the cell has no unit of its own. A percent or a date (by its labels or number format) takes
 * no unit from its labels and no `sheetUnit`.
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
  sheetUnit: Option[String] = None
) derives CanEqual:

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

  private val yearShown = "^(?:19|20)\\d{2}[a-zA-Z]?$".r

  /**
   * Label cells of the grid: text (label-like), dates, and numbers shown as a year (`2025`,
   * `2025E`; not `2,025.0`). A formula cell counts by its cached value (`=C4+1`, `=EOMONTH(…)`).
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
            .map(d =>
              Lab(row, col, r.formatted, Vector.empty, Some(Period.ofDate(d)), textual = false)
            )
            .orElse(r.value match
              case CellValue.Number(n) if Period.isYear(n) && yearShown.matches(r.formatted.trim) =>
                val shown = Period.extract(Labels.clean(r.formatted))._1
                val period =
                  shown.filter(_.year.contains(n.toInt)).getOrElse(Period.ofYear(n.toInt))
                Some(Lab(row, col, r.formatted.trim, Vector.empty, Some(period), textual = false))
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
    def periodHit(l: Lab): Boolean =
      qPeriod.exists { qp =>
        (qp.hasTime && l.period.exists(lp => lp.hasTime && Period.compat(qp, lp)._1 > 0.0)) ||
        (qp.flavor.isDefined && l.flavorOnly && l.period.exists(_.flavor == qp.flavor))
      }
    val hits = labs.values
      .filter(l => covered(l).nonEmpty || periodHit(l))
      .toVector
      .sortBy(l => (l.row, l.col))
    val hitAt: Set[(Int, Int)] = hits.map(l => (l.row, l.col)).toSet
    def isHit(l: Lab): Boolean = hitAt.contains((l.row, l.col))

    // How often each label text repeats in its column (a data column, not a label column)
    val repeats: Map[(Int, String), Int] =
      labs.values.groupBy(l => (l.col, l.key)).view.mapValues(_.size).toMap
    // Twice is a statement and its reconciliation (`Net Income`); three times is data
    def repeatFactor(l: Lab): Double =
      val k = repeats.getOrElse((l.col, l.key), 1)
      if k >= 3 then 1.0 / math.sqrt(k.toDouble) else 1.0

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

    def stackFor(hitRow: Int, head: Lab, col: Int, labelCol: Int, xRow: Int): Option[Stack] =
      val below = ((hitRow + 1) to math.min(hitRow + 2, xRow - 1)).iterator
        .map(r => effective(r, col))
        .takeWhile(_.exists(_.textual))
        .flatten
        .toVector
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
      core.filterNot(_ => contradicted).map { corePeriod =>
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
        Stack(head, below ++ parents, period, all.flatMap(_.tokens).distinct)
      }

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
      val uncovered = terms.filter(t =>
        Labels.matchIn(t, row.tokens) == 0.0 && Labels.matchIn(t, stackTokens) == 0.0
      )
      val bySheet = uncovered.filter(t =>
        Labels.matchIn(t, ctx.sheetTokens) > 0.0 ||
          (!Labels.lexicon.contains(t) && titleTokens.contains(t))
      )
      val byFile =
        uncovered.filterNot(bySheet.contains).filter(t => Labels.matchIn(t, ctx.fileTokens) > 0.0)
      // A period column whose stack also names what it holds (`Q3 2026 / Var`) is not flavoured
      val selfNamed = stack.exists(s => s.period.hasTime && s.tokens.nonEmpty)
      val merged = stack
        .fold(Option(row.period.getOrElse(Period.empty)))(s =>
          row.period.fold(Option(s.period))(s.period.merge)
        )
        .map(p => if p.flavor.isEmpty && !selfNamed then p.copy(flavor = contextFlavor) else p)
      val xRow = x.ref.row.index0
      val xCol = x.ref.col.index0
      for
        period <- merged
        if uncovered.size == bySheet.size + byFile.size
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
        val context =
          (if bySheet.nonEmpty then 0.95 else 1.0) * (if byFile.nonEmpty then 0.8 else 1.0)
        val score = Labels.score(terms, row.tokens) *
          stack.fold(1.0)(s => Labels.score(terms, s.tokens)) * periodFactor * structure * context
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
          sheetUnit = Option.unless(ownUnit.isDefined || unitless)(sheetUnit).flatten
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

    // 2. Rows whose label alone covers every term: key-value, or one cell per period column
    val fullRows = hits.filter(l => terms.nonEmpty && covered(l).size == terms.size)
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

    // Several labels reaching one cell: keep the best
    (paired ++ rowOnly)
      .groupBy(_.ref)
      .values
      .flatMap(_.sortBy(c => -c.score).headOption)
      .toVector
      .sortBy(c => (-c.score, c.ref.row.index0, c.ref.col.index0))
