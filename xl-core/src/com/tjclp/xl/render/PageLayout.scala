package com.tjclp.xl.render

import scala.annotation.tailrec

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.sheets.{PageMargins, PageSetup, PaperSize, PrintOptions, Sheet}

/**
 * Headless page planning at 96 dpi. Wrapped rows use estimated text widths and may differ from
 * renderers that measure installed fonts.
 */
object PageLayout:
  enum Order derives CanEqual:
    case DownThenOver, OverThenDown

  /**
   * At fixed scale, breaks follow the named row or column across the entire sheet. Supply them and
   * the page order explicitly until they are modeled on PageSetup. Header/footer heights are
   * measured content in points, inside the corresponding margin where it fits.
   */
  final case class Options(
    area: Option[CellRange] = None,
    breakAfterRows: Set[Row] = Set.empty,
    breakAfterColumns: Set[Column] = Set.empty,
    order: Order = Order.DownThenOver,
    headerHeight: Double = 0,
    footerHeight: Double = 0
  )

  /** All coordinates in points from the top left of the paper. */
  final case class Box(x: Double, y: Double, width: Double, height: Double)

  /**
   * The body range excludes the additional titles. Both use inclusive sheet coordinates. Hidden
   * coordinates inside a range occupy zero space. Content includes headings and titles.
   */
  final case class Page(
    number: Int,
    range: CellRange,
    titleRows: Option[(Row, Row)],
    titleColumns: Option[(Column, Column)],
    content: Box
  )

  final case class Plan(
    paper: Box,
    printable: Box,
    scalePercent: Int,
    printOptions: PrintOptions,
    pages: Vector[Page]
  )

  private val PointsPerInch = 72.0
  private val PointsPerPixel = PointsPerInch / 96.0
  private val MaxPages = 65536

  private def paperSize(setup: PageSetup): Box =
    def mm(value: Double): Double = value / 25.4
    val (w, h) = setup.paperSize.getOrElse(PaperSize.Letter) match
      case PaperSize.Letter => (8.5, 11.0)
      case PaperSize.Tabloid => (11.0, 17.0)
      case PaperSize.Ledger => (17.0, 11.0)
      case PaperSize.Legal => (8.5, 14.0)
      case PaperSize.Executive => (7.25, 10.5)
      case PaperSize.A3 => (mm(297), mm(420))
      case PaperSize.A4 => (mm(210), mm(297))
      case PaperSize.A5 => (mm(148), mm(210))
    val (width, height) = setup.orientation match
      case Some("landscape") => (w.max(h), w.min(h))
      case _ => (w.min(h), w.max(h))
    Box(0, 0, width * PointsPerInch, height * PointsPerInch)

  private def printable(paper: Box, margins: PageMargins, options: Options): XLResult[Box] =
    def reserve(edge: Double, offset: Double, height: Double): Double =
      val margin = edge * PointsPerInch
      if height == 0 then margin else margin.max(offset * PointsPerInch + height)
    val left = margins.left * PointsPerInch
    val top = reserve(margins.top, margins.header, options.headerHeight)
    val bottom = reserve(margins.bottom, margins.footer, options.footerHeight)
    val width = paper.width - left - margins.right * PointsPerInch
    val height = paper.height - top - bottom
    Either.cond(
      width > 0 && height > 0 && options.headerHeight >= 0 && options.footerHeight >= 0,
      Box(left, top, width, height),
      XLError.InvalidReference("Invalid margins or header/footer dimensions for this paper")
    )

  private final case class Band(first: Int, last: Int, titles: Option[(Int, Int)], size: Double)

  /**
   * Measure each axis once, including preceding print titles. Fit trials reuse those measurements
   * and never visit the Cartesian product of cells. A title inside the body contributes only once.
   */
  private final case class Axis(
    origin: Int,
    first: Int,
    pixels: IndexedSeq[Int],
    titles: Option[(Int, Int)],
    breaks: Set[Int],
    heading: Int,
    available: Double
  ):
    private val start = first - origin
    private val initialTitles = titles.fold(0.0) { case (_, last) =>
      pixels.iterator.take(start.min(last - origin + 1)).map(_.toDouble).sum
    }
    val visible: Boolean = pixels.iterator.drop(start).exists(_ > 0)

    def partition(percent: Int, limit: Int, clip: Boolean): Option[Vector[Band]] =
      val factor = PointsPerPixel * percent / 100
      // Work in points. Dividing 540 by 0.54 would reject an exact 1000-pixel fit.
      def fits(pixels: Double): Boolean =
        (heading + pixels) * factor <= available + 1e-9

      // Fill a single band. Keep the last visible coordinate even when a break falls on a hidden
      // row or column. Only the following bands need the newly encountered titles.
      @tailrec
      def fill(i: Int, last: Int, size: Double, repeated: Double): (Int, Double, Double) =
        if i >= pixels.length || !fits(size + pixels(i)) then (last, size, repeated)
        else
          val index = origin + i
          val length = pixels(i)
          val end = if length > 0 then i else last
          val total = size + length
          val nextTitles =
            if titles.exists((lo, hi) => lo <= index && index <= hi) then repeated + length
            else repeated
          if breaks.contains(index) then (end, total, nextTitles)
          else fill(i + 1, end, total, nextTitles)

      @tailrec
      def collect(i: Int, preceding: Double, bands: Vector[Band]): Option[Vector[Band]] =
        if i >= pixels.length then Option.when(bands.nonEmpty)(bands)
        else if pixels(i) == 0 then collect(i + 1, preceding, bands)
        else if bands.size >= limit then None
        else
          val (last, size, repeated) = fill(i, i - 1, preceding, preceding)
          val from = origin + i
          val extra = titles.filter(_ => preceding > 0).map((lo, hi) => (lo, hi.min(from - 1)))
          if last >= i then
            val band = Band(from, origin + last, extra, (heading + size) * factor)
            collect(last + 1, repeated, bands :+ band)
          else if !clip || (heading + preceding) * factor >= available then None
          else
            // A clipped title must still reserve its full size on subsequent bands.
            val next =
              if titles.exists((lo, hi) => lo <= from && from <= hi) then preceding + pixels(i)
              else preceding
            collect(i + 1, next, bands :+ Band(from, from, extra, available))

      collect(start, initialTitles, Vector.empty)

  // Reject invalid physical dimensions before converting to whole pixels. Double.toInt silently
  // converts NaN to zero, and a negative repeated title would give the body extra space.
  private def validDimensions(sheet: Sheet): Boolean =
    def valid(size: Double): Boolean = size.isFinite && size >= 0
    sheet.defaultColumnWidth.forall(valid) && sheet.defaultRowHeight.forall(valid) &&
    sheet.columnProperties.valuesIterator.forall(_.width.forall(valid)) &&
    sheet.rowProperties.valuesIterator.forall(_.height.forall(valid))

  private def validArea(area: CellRange): Boolean =
    area.colStart.index0 >= 0 && area.colEnd.index0 <= Column.MaxIndex0 &&
      area.rowStart.index0 >= 0 && area.rowEnd.index0 <= Row.MaxIndex0 &&
      area.colStart.index0 <= area.colEnd.index0 && area.rowStart.index0 <= area.rowEnd.index0

  /**
   * The area comes from Options, then PageSetup, then the used range. This sheet-only API cannot
   * see print areas kept in workbook names. Supply a resolved area when needed. Missing paper
   * defaults to Letter. An unknown paper code requires an explicit paper selection.
   *
   * An explicit fitToPage flag wins. Otherwise either fit count enables Fit To, which ignores
   * manual breaks and chooses the largest whole percent in 10..100 satisfying both axes. An omitted
   * count defaults to one page. Zero leaves that axis unconstrained. Fixed scale honors breaks.
   *
   * Wrapped cells use the built-in text width estimate so installed fonts cannot change the plan.
   * At the 10% floor additional pages are allowed. At fixed scale or the floor, a single oversized
   * cell is clipped to the remaining space. Titles must leave room for the body. An empty or fully
   * hidden area has no pages. Plans are limited to 65,536 pages.
   */
  def plan(sheet: Sheet, options: Options = Options()): XLResult[Plan] =
    val setup = sheet.pageSetup.getOrElse(PageSetup.default)
    val paper = paperSize(setup)
    val range = options.area.orElse(setup.printArea).orElse(sheet.usedRange)
    for
      _ <- Either.cond(
        setup.paperSize.isDefined || setup.unmodeledPaperCode.isEmpty,
        (),
        XLError.InvalidReference(
          s"Unsupported paper size code ${setup.unmodeledPaperCode.getOrElse(0)}. Select a supported paper size."
        )
      )
      box <- printable(paper, setup.margins.getOrElse(PageMargins.default), options)
      _ <- Either.cond(
        validDimensions(sheet),
        (),
        XLError.InvalidReference("Row heights and column widths must be finite and non-negative")
      )
      _ <- Either.cond(
        range.forall(validArea) &&
          options.breakAfterRows.forall(r => r.index0 >= 0 && r.index0 <= Row.MaxIndex0) &&
          options.breakAfterColumns.forall(c => c.index0 >= 0 && c.index0 <= Column.MaxIndex0) &&
          setup.fitToWidth.forall(_ >= 0) && setup.fitToHeight.forall(_ >= 0),
        (),
        XLError.InvalidReference("Invalid print area, page break or fit count")
      )
      empty = Plan(paper, box, setup.scale, setup.printOptions, Vector.empty)
      result <- range match
        case None => Right(empty)
        case Some(area) => layout(sheet, setup, area, options, empty)
    yield result

  private def layout(
    sheet: Sheet,
    setup: PageSetup,
    area: CellRange,
    options: Options,
    empty: Plan
  ): XLResult[Plan] =
    val titleRows = setup.repeatRows.map((lo, hi) => (lo - 1, hi - 1))
    val titleCols = setup.repeatColumns.map(span => (span.start.index0, span.end.index0))
    val row = area.rowStart.index0
    val col = area.colStart.index0
    val top = titleRows.fold(row)(_._1.min(row))
    val left = titleCols.fold(col)(_._1.min(col))
    val whole = CellRange(ARef.from0(left, top), area.end)
    val headings = setup.printOptions.headings.contains(true)
    val box = empty.printable
    // Match the XLSX and XLSB writers. A zero count also activates fit when the flag is absent.
    val fit = setup.fitToPage.getOrElse(setup.fitToWidth.isDefined || setup.fitToHeight.isDefined)
    def limit(value: Option[Int]): Int =
      value.getOrElse(1) match
        case 0 => MaxPages
        case n => n.min(MaxPages)

    val cols = Axis(
      left,
      col,
      RenderUtils.plannedColumnWidths(sheet, whole),
      titleCols,
      if fit then Set.empty else options.breakAfterColumns.map(_.index0),
      if headings then RenderUtils.HeaderWidth else 0,
      box.width
    )
    val rows = Axis(
      top,
      row,
      RenderUtils.plannedRowHeights(sheet, whole),
      titleRows,
      if fit then Set.empty else options.breakAfterRows.map(_.index0),
      if headings then RenderUtils.HeaderHeight else 0,
      box.height
    )

    def trial(percent: Int, overflow: Boolean = false): Option[(Int, Vector[Band], Vector[Band])] =
      val across = if overflow then MaxPages else limit(setup.fitToWidth)
      val down = if overflow then MaxPages else limit(setup.fitToHeight)
      for
        x <- cols.partition(percent, across, overflow)
        y <- rows.partition(percent, down.min(MaxPages / x.size), overflow)
      yield (percent, x, y)

    @tailrec
    def best(
      lo: Int,
      hi: Int,
      found: Option[(Int, Vector[Band], Vector[Band])]
    ): Option[(Int, Vector[Band], Vector[Band])] =
      if lo > hi then found
      else
        val mid = (lo + hi) / 2
        trial(mid) match
          case None => best(lo, mid - 1, found)
          case result => best(mid + 1, hi, result)

    if !cols.visible || !rows.visible then Right(empty)
    else
      val selected =
        if fit then best(10, 100, None).orElse(trial(10, overflow = true))
        else trial(setup.scale, overflow = true)
      selected
        .toRight(
          XLError.InvalidReference(
            "No page plan fits the paper, scale, titles and breaks within the 65536-page limit"
          )
        )
        .map { case (percent, across, down) =>
          val pages = Vector.tabulate(across.size * down.size) { i =>
            val (x, y) = options.order match
              case Order.DownThenOver => (across(i / down.size), down(i % down.size))
              case Order.OverThenDown => (across(i % across.size), down(i / across.size))
            val dx =
              if setup.printOptions.horizontalCentered.contains(true) then (box.width - x.size) / 2
              else 0.0
            val dy =
              if setup.printOptions.verticalCentered.contains(true) then (box.height - y.size) / 2
              else 0.0
            Page(
              i + 1,
              CellRange(ARef.from0(x.first, y.first), ARef.from0(x.last, y.last)),
              y.titles.map((a, b) => (Row.from0(a), Row.from0(b))),
              x.titles.map((a, b) => (Column.from0(a), Column.from0(b))),
              Box(box.x + dx, box.y + dy, x.size, y.size)
            )
          }
          empty.copy(scalePercent = percent, pages = pages)
        }
