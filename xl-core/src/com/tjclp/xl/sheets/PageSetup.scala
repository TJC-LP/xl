package com.tjclp.xl.sheets

import scala.annotation.{experimental, unroll}

import com.tjclp.xl.addressing.{CellRange, Column, Row}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ops.ColSpan

/**
 * Print header/footer text for a sheet, serialized to the worksheet's `<headerFooter>` element.
 *
 * Strings support Excel's formatting codes: `&P` (page number), `&N` (total pages), `&D` (date),
 * `&T` (time), `&F` (file name), `&A` (sheet name), plus the `&L`/`&C`/`&R` section markers for
 * left/center/right placement (e.g. `"&LTHE JORDAN COMPANY&RPage &P of &N"`).
 *
 * Even-page text only takes effect when `differentOddEven` is set, and first-page text only when
 * `differentFirst` is set — mirroring Excel, which keeps the text but ignores it while the
 * corresponding flag is off.
 *
 * @param oddHeader
 *   Header text for odd pages (all pages unless differentOddEven is set)
 * @param oddFooter
 *   Footer text for odd pages
 * @param evenHeader
 *   Header text for even pages (used when differentOddEven is set)
 * @param evenFooter
 *   Footer text for even pages (used when differentOddEven is set)
 * @param firstHeader
 *   Header text for the first page (used when differentFirst is set)
 * @param firstFooter
 *   Footer text for the first page (used when differentFirst is set)
 * @param differentOddEven
 *   Whether even pages use evenHeader/evenFooter instead of the odd text
 * @param differentFirst
 *   Whether the first page uses firstHeader/firstFooter instead of the odd text
 */
final case class HeaderFooter(
  oddHeader: Option[String] = None,
  oddFooter: Option[String] = None,
  evenHeader: Option[String] = None,
  evenFooter: Option[String] = None,
  firstHeader: Option[String] = None,
  firstFooter: Option[String] = None,
  differentOddEven: Boolean = false,
  differentFirst: Boolean = false
)

/**
 * Page margins in inches, serialized to the worksheet's `<pageMargins>` element.
 *
 * Defaults match Excel's "Normal" margin preset.
 *
 * @param left
 *   Left margin (default 0.7")
 * @param right
 *   Right margin (default 0.7")
 * @param top
 *   Top margin (default 0.75")
 * @param bottom
 *   Bottom margin (default 0.75")
 * @param header
 *   Distance from page top to header (default 0.3")
 * @param footer
 *   Distance from page bottom to footer (default 0.3")
 */
final case class PageMargins(
  left: Double = 0.7,
  right: Double = 0.7,
  top: Double = 0.75,
  bottom: Double = 0.75,
  header: Double = 0.3,
  footer: Double = 0.3
):
  require(
    left >= 0 && right >= 0 && top >= 0 && bottom >= 0 && header >= 0 && footer >= 0,
    s"Margins must be non-negative, got: left=$left right=$right top=$top bottom=$bottom header=$header footer=$footer"
  )

object PageMargins:
  val default: PageMargins = PageMargins()

/** Common Excel paper IDs. Other printer-specific codes stay in the source worksheet. */
enum PaperSize(val code: Int) derives CanEqual:
  case Letter extends PaperSize(1)
  case Tabloid extends PaperSize(3)
  case Ledger extends PaperSize(4)
  case Legal extends PaperSize(5)
  case Executive extends PaperSize(7)
  case A3 extends PaperSize(8)
  case A4 extends PaperSize(9)
  case A5 extends PaperSize(11)

object PaperSize:
  def fromCode(code: Int): Option[PaperSize] = values.find(_.code == code)

/**
 * Printed worksheet options, independent of the on-screen SheetView. An unspecified option
 * preserves its source attribute. Use Some(false) to turn a setting off.
 */
final case class PrintOptions(
  gridLines: Option[Boolean] = None,
  headings: Option[Boolean] = None,
  horizontalCentered: Option[Boolean] = None,
  verticalCentered: Option[Boolean] = None
)

/** A checked, inclusive column span repeated at the left of each printed page. */
opaque type RepeatColumns <: ColSpan = ColSpan

object RepeatColumns:
  /** Check programmatically constructed spans too: Column.from0 accepts off-grid indices. */
  def from(span: ColSpan): XLResult[RepeatColumns] =
    Either.cond(
      span.start.index0 >= 0 && span.start.index0 <= span.end.index0 && span.end.index0 <= Column.MaxIndex0,
      span,
      XLError.InvalidReference("Repeated columns must form a span within A:XFD")
    )

  /** Parse a single column or a span, e.g. `A` or `B:D`. */
  def parse(text: String): XLResult[RepeatColumns] =
    // Bound the letters before numeric conversion and accept only whole-column syntax.
    if text.trim.matches("[A-Za-z]{1,3}(:[A-Za-z]{1,3})?") then ColSpan.parse(text).flatMap(from)
    else Left(XLError.InvalidReference("Expected a column or a column span such as A:B"))

/**
 * Page setup settings for printing/PDF export.
 *
 * Scale/orientation/fit map to the worksheet's `<pageSetup>` element, margins to `<pageMargins>`,
 * header/footer to `<headerFooter>`. Print area and repeat titles are serialized as sheet-scoped
 * workbook defined names (`_xlnm.Print_Area` / `_xlnm.Print_Titles`).
 *
 * @param scale
 *   Print scale percentage (10-400, default 100)
 * @param orientation
 *   Page orientation: "portrait" or "landscape"
 * @param fitToWidth
 *   Fit to N pages wide (None = no fit)
 * @param fitToHeight
 *   Fit to N pages tall (None = no fit)
 * @param headerFooter
 *   Print header/footer text with Excel codes (None = no header/footer)
 * @param margins
 *   Page margins in inches (None = Excel defaults / preserve existing)
 * @param printArea
 *   Range to print (`_xlnm.Print_Area`); None prints the used range
 * @param repeatRows
 *   1-based inclusive row span repeated at the top of every printed page (`_xlnm.Print_Titles`),
 *   e.g. `Some((1, 2))` repeats rows 1-2
 * @param fitToPage
 *   Write-only tri-state override for the `sheetPr/pageSetUpPr fitToPage` flag (GH-284, the
 *   freezePane precedent — the reader never populates it). None (default) derives the flag from
 *   fitToWidth/fitToHeight and otherwise preserves whatever the source file carries; Some(true)
 *   forces the flag even without fitTo* fields; Some(false) actively strips it from preserved
 *   sheetPr XML (the only way to CLEAR a flag that arrived with the file). An explicit value wins
 *   over the fitToWidth/fitToHeight derivation.
 * @param paperSize
 *   Printer paper size. None leaves the original printer selection unchanged.
 * @param printOptions
 *   Printed gridlines, headings and centering. Omitted settings preserve existing values.
 * @param repeatColumns
 *   Columns to repeat at the left of every printed page. Together with repeatRows they form one
 *   sheet-local `_xlnm.Print_Titles` name.
 */
final case class PageSetup(
  scale: Int = 100,
  orientation: Option[String] = None,
  fitToWidth: Option[Int] = None,
  fitToHeight: Option[Int] = None,
  headerFooter: Option[HeaderFooter] = None,
  margins: Option[PageMargins] = None,
  printArea: Option[CellRange] = None,
  repeatRows: Option[(Int, Int)] = None,
  fitToPage: Option[Boolean] = None,
  @experimental @unroll paperSize: Option[PaperSize] = None,
  @experimental @unroll printOptions: PrintOptions = PrintOptions(),
  @experimental @unroll repeatColumns: Option[RepeatColumns] = None
):
  private[xl] def hasPrintTitles: Boolean = repeatRows.isDefined || repeatColumns.isDefined

  require(scale >= 10 && scale <= 400, s"Scale must be 10-400, got: $scale")
  require(
    orientation.forall(o => o == "portrait" || o == "landscape"),
    s"Orientation must be 'portrait' or 'landscape', got: ${orientation.getOrElse("None")}"
  )
  require(
    repeatRows.forall((start, end) => start >= 1 && start <= end && end <= Row.MaxIndex0 + 1),
    s"Repeat rows must be a 1-based span within 1-${Row.MaxIndex0 + 1}, got: ${repeatRows.fold("None")(_.toString)}"
  )

object PageSetup:
  val default: PageSetup = PageSetup()
