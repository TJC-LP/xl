package com.tjclp.xl.ooxml.lint

import java.io.{ByteArrayInputStream, InputStream}
import java.nio.charset.StandardCharsets
import java.nio.file.{Path, Paths}
import java.util.zip.{ZipFile, ZipInputStream}

import scala.collection.immutable.BitSet
import scala.xml.Elem

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.cells.FormulaKind
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{
  ContentTypes,
  FormulaKindCodec,
  FormulaStorage,
  OoxmlWorkbook,
  Relationships,
  SharedStringIndex,
  SheetKinds,
  XmlSecurity,
  XmlUtil
}
import com.tjclp.xl.ooxml.worksheet.worksheetCanonicalOrder

/**
 * Category of a structural lint finding (GH-397).
 *
 * These are the Excel-repair classes every lenient reader (xl included) accepts silently: Excel
 * shows the repair dialog and strips the offending structure, so a deliverable carrying one of
 * these reads as "corrupt file" to the recipient even though library round-trips look fine.
 */
enum LintCategory derives CanEqual:
  case BinaryStructure, WorksheetIndex

  /** A part's child-element sequence violates its CT schema order (ECMA-376 Part 1). */
  case ChildOrder

  /** An `r:id` reference has no matching `<Relationship>` in the part's paired `.rels`. */
  case UnresolvedRelId

  /** An `r:id` reference resolves to a relationship (or part content) of the wrong type. */
  case WrongRelType

  /** A resolved internal relationship targets a part that is absent from the package. */
  case MissingPart

  /** A present-and-referenced part has no Override and no extension Default in [Content_Types]. */
  case MissingContentType

  /** A ref/sqref/dimension token lies past row 1048576 or column XFD (GH-428 corruption class). */
  case RefOutOfBounds

  /** A `<f t="dataTable">` record whose grid no longer holds together (GH-442). */
  case DataTableTorn

  /** An uncached data-table interior in a `calcMode="autoNoTable"` book — opens BLANK (GH-442). */
  case DataTableUnseeded

  /**
   * `<f>` text stored with the display form's leading '=' — non-spec, misreads in strict tools
   * (GH-456).
   */
  case FormulaLeadingEquals

  /**
   * A cell `<f>` whose text the formula oracle (the CLI passes the evaluator's parser) rejects —
   * `SUM(A1:A2` — so Excel shows the repair prompt on open and drops the formula (GH-663). Judged
   * only when the caller supplies a [[WorkbookLint.FormulaCheck]]: xl-ooxml itself carries no
   * parser.
   */
  case FormulaUnparseable

  /**
   * A formula or defined name references external workbook `[N]` with no N-th `<externalReference>`
   * entry in workbook.xml — Excel repairs the file by removing every such formula (GH-525).
   */
  case ExternalRefDangling

  /**
   * A defined name Excel refuses: two names in the same scope colliding under Excel's case-, width-
   * and kana-size-insensitive comparison, or a name that is over-long or carries whitespace /
   * control characters — Excel repairs the file by removing the named range (GH-528).
   */
  case DefinedNameInvalid

  /**
   * An `xl/calcChain.xml` entry names a cell that holds no formula, or a sheet id workbook.xml does
   * not declare — Excel repairs the file on open (GH-555).
   */
  case CalcChainStale

  /**
   * A post-2007 function stored bare — `IFS(` instead of `_xlfn.IFS(` — or a LET / LAMBDA whose
   * parameters lack `_xlpm.` in a cell `<f>`, a conditional-formatting `<formula>` / cfvo, a
   * data-validation `<formula1>`/`<formula2>` or a `<definedName>`: an undefined name to Excel and
   * LibreOffice, `#NAME?` on the first recalculation even though the cached value was right
   * (GH-556, GH-577). The rule is [[FormulaStorage.bareFutureCalls]] — whatever the writer would
   * still prefix.
   */
  case XlfnMissing

  /**
   * A data-validation `<formula1>`/`<formula2>` (or x14's `<xm:f>` inside one) that uses a
   * reference operator (union, intersection, or `:` with an operand that is not a cell reference)
   * or an array constant: Excel refuses these in validation criteria and removes the validation on
   * open (GH-1175). The rule is the caller's [[WorkbookLint.ValidationFormulaCheck]]; the CLI and
   * `Excel.lint` pass the evaluator's `ValidationFormula.check`.
   */
  case DataValidationFormulaRejected

  /**
   * A `t="inlineStr"` / `t="str"` cell with neither an `<is>` nor a `<v>` — openpyxl's
   * serialization of `value=""`; off-spec, so strict readers reject the sheet (GH-460).
   */
  case EmptyInlineStr

  /**
   * An `mc:Ignorable` list naming a prefix declared on neither the element nor an ancestor — the
   * ElementTree re-serialization class Excel opens as a blank tab (GH-460) — or a root element
   * binding the main namespace to a generated `nsN` prefix, the signature of the same round-trip.
   * The prefixed root alone is a compatibility smell, not a repair: Excel and LibreOffice open a
   * namespace-correct prefixed root with every cell intact (verified), but no mainstream producer
   * writes it and prefix-naive tooling (regexes, XPath on the default-namespace spelling) misreads
   * it.
   */
  case IgnorableUndeclared

  /**
   * A `dxfId`-family attribute (cfRule, table, tableColumn, sortCondition) indexing past the
   * `<dxfs>` table of xl/styles.xml — Excel repairs the file and the formatting is lost (GH-460).
   */
  case DxfIdOutOfRange

  /**
   * A zip entry no relationship reaches from `_rels/.rels` — dead weight a producer left behind
   * (GH-460). Not a repair class: Excel ignores it, but the bytes travel with every copy.
   */
  case UnreferencedPart

  /**
   * A shared-string entry no `t="s"` cell references — its text still rides in the package, the
   * scrubbing hazard of GH-567 — or a `t="s"` value that names no entry: an index past the table, a
   * negative index, or a value SharedStringIndex does not read as an index (the reader shows #REF!
   * or #VALUE!, and desktop Excel repairs the file). The orphan half is a hygiene/privacy signal,
   * not a repair class.
   */
  case SharedStringOrphan

  /**
   * A sheet's hidden `_xlnm._FilterDatabase` name (scoped by `localSheetId` to the sheet's
   * position) naming a range, sheet or `#REF!` other than the sheet's own `<autoFilter ref>` — the
   * stale name a range edit leaves behind (#460). Hygiene, not a repair: Excel opens the file with
   * the filter intact and re-saves the stale name verbatim, LibreOffice re-derives it from the
   * autoFilter (both verified). A missing name (Excel re-saves the book without one) and a leftover
   * name with no autoFilter (Excel's own output after a filter is cleared) are not findings.
   */
  case AutoFilterNameMismatch

  /**
   * `_xlfn.ANCHORARRAY(<qualifier>!)` — a spill operator applied to a bare sheet qualifier — in a
   * cell `<f>`, a CF `<formula>`, a DV `<formula1>`/`<formula2>` or a `<definedName>`: xl
   * 0.23.0–0.23.1's rewrite of Excel's `Sheet!#REF!` (a deleted target) into
   * `_xlfn.ANCHORARRAY(Sheet!)REF!` on every in-memory write (GH-687). `ANCHORARRAY` takes a
   * reference and a bare qualifier is none, so the text is not a formula Excel can parse:
   * unparseable formula text is Excel's repair class (the formula or name is removed on open) —
   * inferred, not verified in Excel; LibreOffice keeps the text as an unparsed formula and shows
   * `#VALUE!` (verified). The rule is [[FormulaStorage.corruptSpillQualifiers]] — exactly what the
   * reader heals back to `Sheet!#`, so any in-memory write that regenerates the part restores
   * Excel's spelling.
   */
  case AnchorArrayQualifierCorrupt

  /** Presence of an Excel 4.0 macro sheet, with any associated open-time entry point (GH-788). */
  case MacroSheet

  /** Stable kebab-case identifier used in CLI text and JSON output. */
  def slug: String = this match
    case LintCategory.MacroSheet => "macro-sheet"
    case LintCategory.BinaryStructure => "binary-structure"
    case LintCategory.WorksheetIndex => "worksheet-index"
    case LintCategory.ChildOrder => "child-order"
    case LintCategory.UnresolvedRelId => "unresolved-rel-id"
    case LintCategory.WrongRelType => "wrong-rel-type"
    case LintCategory.MissingPart => "missing-part"
    case LintCategory.MissingContentType => "missing-content-type"
    case LintCategory.RefOutOfBounds => "ref-out-of-bounds"
    case LintCategory.DataTableTorn => "data-table-torn"
    case LintCategory.DataTableUnseeded => "data-table-unseeded"
    case LintCategory.FormulaLeadingEquals => "formula-leading-equals"
    case LintCategory.FormulaUnparseable => "formula-unparseable"
    case LintCategory.ExternalRefDangling => "external-ref-dangling"
    case LintCategory.DefinedNameInvalid => "defined-name-invalid"
    case LintCategory.CalcChainStale => "calc-chain-stale"
    case LintCategory.XlfnMissing => "xlfn-missing"
    case LintCategory.DataValidationFormulaRejected => "dv-formula-rejected"
    case LintCategory.EmptyInlineStr => "empty-inline-str"
    case LintCategory.IgnorableUndeclared => "mc-ignorable-undeclared"
    case LintCategory.DxfIdOutOfRange => "dxf-id-out-of-range"
    case LintCategory.UnreferencedPart => "unreferenced-part"
    case LintCategory.SharedStringOrphan => "shared-string-orphan"
    case LintCategory.AutoFilterNameMismatch => "autofilter-name-mismatch"
    case LintCategory.AnchorArrayQualifierCorrupt => "anchorarray-qualifier-corrupt"

/**
 * How much a finding matters to the recipient of the file (PR #659 review).
 *
 *   - [[Info]]: presence worth inspecting, such as an Excel 4.0 macro sheet. Reported, but the gate
 *     passes unless the caller asks for strictness.
 *   - [[Repair]]: Excel repairs or refuses the file, or a reader misreads a value — the class `xl
 *     lint` exists for. Fails the lint gate (exit 1).
 *   - [[Hygiene]]: the file is valid and opens intact everywhere; the finding is dead weight or a
 *     privacy hazard the package still carries (an unreferenced part, a shared-string entry no cell
 *     references). Reported, but the gate passes unless the caller asks for strictness.
 */
enum LintSeverity derives CanEqual:
  case Repair
  case Hygiene

  /** Informational presence signal; never claims the package needs repair. */
  case Info

  /** Stable lower-case identifier used in CLI text and JSON output. */
  def slug: String = this match
    case LintSeverity.Repair => "repair"
    case LintSeverity.Hygiene => "hygiene"
    case LintSeverity.Info => "info"

/**
 * A single structural lint finding.
 *
 * @param part
 *   zip entry path of the offending part (e.g. "xl/workbook.xml")
 * @param category
 *   the finding class (see [[LintCategory]])
 * @param locator
 *   the offending element with its identifying attributes (e.g. `<sheet name="Q1" r:id="rId99">`)
 *   so the finding can be located and acted on without re-deriving it
 * @param message
 *   human-readable explanation naming expected vs actual
 * @param severity
 *   the tier (see [[LintSeverity]]); a rule that does not say otherwise reports a repair
 */
final case class Finding(
  part: String,
  category: LintCategory,
  locator: String,
  message: String,
  severity: LintSeverity = LintSeverity.Repair
) derives CanEqual

/**
 * Structural validation of an XLSX package against the corruption classes Excel repairs loudly
 * (GH-397, extended by GH-413):
 *
 *   - CT_Workbook / CT_Worksheet / CT_Chartsheet / CT_Dialogsheet child-order violations
 *   - `r:id` references that do not resolve in the paired `.rels` (or resolve to the wrong
 *     relationship/part type), including the externalLink part's own `<externalBook r:id>` hop
 *   - present-and-referenced parts missing their [Content_Types].xml registration (a part covered
 *     only by a generic extension Default is treated as registered — content-type correctness is
 *     out of scope)
 *   - ref/sqref/dimension tokens past row 1048576 / column XFD (the GH-428 overflow class Excel
 *     refuses as corrupt)
 *   - `<f t="dataTable">` records whose grid is torn or whose interior is uncached in a book that
 *     never recomputes tables (GH-442) — the only checks here that are silently WRONG output rather
 *     than an Excel repair: Excel refuses these edits in the UI, so a file carrying one was written
 *     past its own guards
 *   - `<f>` text stored with the display form's leading '=' (GH-456) — non-spec; Excel tolerates it
 *     but strict readers (openpyxl) misread it, and re-writing the file with xl heals it.
 *     Aggregated to ONE finding per sheet part (first-5 cell sample + total count) so a legacy book
 *     where every formula offends stays bounded
 *   - formulas and defined names referencing external workbook `[N]` beyond the workbook's
 *     `<externalReference>` count (GH-525) — the cross-workbook sheet-transplant class: ordinals
 *     index the SOURCE book's table, so a sheet adopted verbatim carries danglers and Excel repairs
 *     the file by removing every such formula (plus calcChain). One finding per part per dangling
 *     ordinal
 *   - post-2007 functions stored bare (GH-577) — `IFS(` where Excel stores `_xlfn.IFS(`, or a LET /
 *     LAMBDA without `_xlpm.` on its parameters — in a cell `<f>` (or x14's `<xm:f>`), a CF
 *     `<formula>`, a DV `<formula1>`/`<formula2>` or a `<definedName>`: not a repair class but a
 *     silent `#NAME?` on the first recalculation, which no cached value reveals. The rule is the
 *     writer's own (`FormulaStorage.bareFutureCalls`: whatever `toStored` would still change).
 *     Aggregated to ONE finding per part (first-5 site sample, total count, the bare names) like
 *     the leading-'=' check
 *   - string-typed cells with nothing to read (GH-460) — `<c t="inlineStr"/>` / `<c t="str"/>` with
 *     neither an `<is>` nor a `<v>`: openpyxl's serialization of `value=""`, off-spec, rejected by
 *     strict readers (and by xl's own in-memory reader before GH-460; an `<is/>` without text is
 *     the empty STRING to every reader and is not the class). ONE finding per part (first-5 sample
 *     + count)
 *   - `mc:Ignorable` lists naming a prefix no ancestor declares (GH-460) — the ElementTree
 *     re-serialization class: the declarations are re-prefixed to `nsN`, the Ignorable list keeps
 *     the old names, and Excel opens the part blank. A root that binds the main namespace to a
 *     generated `nsN` prefix is reported as the signature of the same round-trip — on its own a
 *     compatibility smell, not a repair: Excel and LibreOffice open a namespace-correct prefixed
 *     root intact. An UNBOUND element prefix is a well-formedness error and stays a `Left`, like
 *     any malformed part
 *   - `dxfId`-family attributes indexing past the `<dxfs>` table (GH-460) — `<cfRule dxfId>`,
 *     `<sortCondition dxfId>`, table `dataDxfId` / `headerRowDxfId` / `totalsRowDxfId` (+ border
 *     variants), on sheet-class and table parts; the count is the actual `<dxf>` children of
 *     xl/styles.xml, never its `count` attribute (Excel does the same)
 *   - zip entries no relationship reaches (GH-460) — the closure from `_rels/.rels` over every
 *     `.rels` in the package, complemented against the entry list (`.rels`, [Content_Types].xml and
 *     Excel's own `[trash]/` leftovers are never findings); one finding per orphan part
 *   - shared-string entries no `t="s"` cell references (GH-567) — ONE finding on the SST part with
 *     the orphan count and first-5 INDICES (never the text: scrubbed content must not reappear in a
 *     lint log), plus `t="s"` values that name no entry (SharedStringIndex). xl's fresh writes lint
 *     clean; a surgical edit of a foreign SST book that replaces text leaves the old entry behind,
 *     which this finding reports (no compaction on write)
 *   - a sheet-scoped `_xlnm._FilterDatabase` name disagreeing with the sheet's own `<autoFilter
 *     ref>` (#460) — a hygiene finding on workbook.xml per stale name; see
 *     [[LintCategory.AutoFilterNameMismatch]] for the Excel/LibreOffice evidence behind the tier
 *   - xl 0.23.0–0.23.1's `_xlfn.ANCHORARRAY(Sheet!)REF!` in place of Excel's `Sheet!#REF!` (GH-687)
 *     over the same formula-text sites as the bare-call check (`<f>`, CF, DV, `<definedName>`) —
 *     the rule is the reader's heal (`FormulaStorage.corruptSpillQualifiers`); ONE finding per part
 *   - data-validation formulas with a reference operator or an array constant (GH-1175) — Excel
 *     removes the validation on open; the rule is the caller's [[ValidationFormulaCheck]], applied
 *     to DV `<formula1>`/`<formula2>` and x14's `<xm:f>` inside them; ONE finding per part
 *
 * Lint runs on the RAW ZIP PARTS, never on the parsed domain model — a full read would
 * repair/normalize the very structure lint inspects (the reader silently falls back on unresolved
 * sheet r:ids and drops dangling hyperlink r:ids). Total: package-level failures (unreadable zip,
 * missing/malformed core part) surface as `Left`, never as a throw; structural problems in a
 * parseable package surface as findings.
 *
 * Two scanning modes produce IDENTICAL findings (pinned by the parity suite): the default DOM mode
 * parses each sheet part with [[XmlSecurity.parseSafe]]; the streaming mode ([[lintStream]])
 * SAX-scans sheet-class and table parts so memory stays O(1) in the row count (GH-413 item 4).
 * Workbook, rels, [Content_Types].xml and externalLink parts are always DOM-parsed — they are
 * bounded-size regardless of data volume.
 */
object WorkbookLint:

  private val workbookPart = "xl/workbook.xml"
  private val workbookRelsPart = "xl/_rels/workbook.xml.rels"
  private val rootRelsPart = "_rels/.rels"
  private val contentTypesPart = "[Content_Types].xml"
  // The conventional locations the reader and writer use when no relationship names the part
  private val sharedStringsPart = "xl/sharedStrings.xml"
  private val stylesPart = "xl/styles.xml"

  /** Access to package parts by zip entry name. */
  private trait PartSource:
    def has(name: String): Boolean
    def read(name: String): XLResult[Option[String]]
    def openStream(name: String): XLResult[Option[InputStream]]

    /** Every non-directory entry name in the package — the reachability check's universe. */
    def entryNames: Vector[String]

  private final class ZipFilePartSource(zip: ZipFile) extends PartSource:
    def entryNames: Vector[String] =
      import scala.jdk.CollectionConverters.*
      zip.entries().asScala.filterNot(_.isDirectory).map(_.getName).toVector
    def has(name: String): Boolean = Option(zip.getEntry(name)).isDefined
    def read(name: String): XLResult[Option[String]] =
      Option(zip.getEntry(name)) match
        case None => Right(None)
        case Some(entry) =>
          try
            val is = zip.getInputStream(entry)
            try Right(Some(new String(is.readAllBytes(), StandardCharsets.UTF_8)))
            finally is.close()
          catch
            case e: Exception =>
              Left(XLError.IOError(s"Failed to read zip entry $name: ${e.getMessage}"))
    def openStream(name: String): XLResult[Option[InputStream]] =
      Option(zip.getEntry(name)) match
        case None => Right(None)
        case Some(entry) =>
          try Right(Some(zip.getInputStream(entry)))
          catch
            case e: Exception =>
              Left(XLError.IOError(s"Failed to open zip entry $name: ${e.getMessage}"))

  private final class MapPartSource(names: Set[String], parts: Map[String, String])
      extends PartSource:
    def entryNames: Vector[String] = names.toVector
    def has(name: String): Boolean = names.contains(name)
    def read(name: String): XLResult[Option[String]] = Right(parts.get(name))
    def openStream(name: String): XLResult[Option[InputStream]] =
      Right(parts.get(name).map(s => ByteArrayInputStream(s.getBytes(StandardCharsets.UTF_8))))

  /**
   * GH-663: the formula-syntax oracle behind [[LintCategory.FormulaUnparseable]] — given a cell
   * `<f>`'s stored text (file form, any leading '=' already removed), the diagnostic when the text
   * does not parse, `None` when it does. xl-ooxml has no formula parser (that is xl-evaluator's),
   * so the caller supplies one; the CLI and the aggregate module's `Excel.lint` pass the
   * evaluator's (`UnparseableFormula.check`, GH-674). [[noFormulaCheck]] disables the rule, and the
   * oracle is never shown an empty `<f>` (a shared-formula dependent) or a data-table record's
   * text.
   */
  type FormulaCheck = String => Option[String]

  /** The oracle that accepts every formula: the rule is off (the default). */
  val noFormulaCheck: FormulaCheck = _ => None

  /**
   * GH-1175: the oracle behind [[LintCategory.DataValidationFormulaRejected]] — given a DV
   * `<formula1>`/`<formula2>` text (file form, no leading '='), the construct Excel refuses in
   * validation criteria, `None` when there is none. Like [[FormulaCheck]], the parser is
   * xl-evaluator's, so the caller supplies it (`ValidationFormula.check`); the CLI and `Excel.lint`
   * pass it. [[noValidationCheck]] disables the rule.
   */
  type ValidationFormulaCheck = String => Option[String]

  /** The validation oracle that accepts every formula: the rule is off (the default). */
  val noValidationCheck: ValidationFormulaCheck = _ => None

  /**
   * Lint an XLSX file on disk. Only the structural parts are read (workbook, worksheets, rels). The
   * `formula-unparseable` rule is off: pass an oracle to the two-argument form, or use `Excel.lint`
   * from the aggregate `xl` module (GH-674), which supplies the parser the CLI uses.
   */
  def lint(path: Path): XLResult[Vector[Finding]] = lint(path, noFormulaCheck)

  /** [[lint]] with a formula oracle for the `formula-unparseable` rule (GH-663). */
  def lint(path: Path, formulaCheck: FormulaCheck): XLResult[Vector[Finding]] =
    lint(path, formulaCheck, noValidationCheck)

  /** [[lint]] with both oracles: `formula-unparseable` and `dv-formula-rejected` (GH-1175). */
  def lint(
    path: Path,
    formulaCheck: FormulaCheck,
    validationCheck: ValidationFormulaCheck
  ): XLResult[Vector[Finding]] =
    openZipFile(path).flatMap { zip =>
      try lintSource(ZipFilePartSource(zip), streaming = false, formulaCheck, validationCheck)
      finally zip.close()
    }

  /** Lint an XLSX package from raw bytes. */
  def lintBytes(bytes: Array[Byte]): XLResult[Vector[Finding]] = lintBytes(bytes, noFormulaCheck)

  /** [[lintBytes]] with a formula oracle for the `formula-unparseable` rule (GH-663). */
  def lintBytes(bytes: Array[Byte], formulaCheck: FormulaCheck): XLResult[Vector[Finding]] =
    lintBytes(bytes, formulaCheck, noValidationCheck)

  /** [[lintBytes]] with both oracles (GH-1175). */
  def lintBytes(
    bytes: Array[Byte],
    formulaCheck: FormulaCheck,
    validationCheck: ValidationFormulaCheck
  ): XLResult[Vector[Finding]] =
    readEntries(bytes).flatMap(lintSource(_, streaming = false, formulaCheck, validationCheck))

  /**
   * Streaming lint (GH-413 item 4): sheet-class and table parts are SAX-scanned instead of
   * DOM-parsed, so memory stays O(1) in the row count — use for 100k+-row files. Findings are
   * identical to [[lint]] (pinned by the parity suite).
   */
  def lintStream(path: Path): XLResult[Vector[Finding]] = lintStream(path, noFormulaCheck)

  /** [[lintStream]] with a formula oracle for the `formula-unparseable` rule (GH-663). */
  def lintStream(path: Path, formulaCheck: FormulaCheck): XLResult[Vector[Finding]] =
    lintStream(path, formulaCheck, noValidationCheck)

  /** [[lintStream]] with both oracles (GH-1175). */
  def lintStream(
    path: Path,
    formulaCheck: FormulaCheck,
    validationCheck: ValidationFormulaCheck
  ): XLResult[Vector[Finding]] =
    openZipFile(path).flatMap { zip =>
      try lintSource(ZipFilePartSource(zip), streaming = true, formulaCheck, validationCheck)
      finally zip.close()
    }

  /**
   * Streaming lint over raw bytes — the parity entry point for [[lintStream]]. The bytes are
   * already in memory, so this mode saves only the DOM allocation, not the input buffer.
   */
  def lintStreamBytes(bytes: Array[Byte]): XLResult[Vector[Finding]] =
    lintStreamBytes(bytes, noFormulaCheck)

  /** [[lintStreamBytes]] with a formula oracle for the `formula-unparseable` rule (GH-663). */
  def lintStreamBytes(bytes: Array[Byte], formulaCheck: FormulaCheck): XLResult[Vector[Finding]] =
    lintStreamBytes(bytes, formulaCheck, noValidationCheck)

  /** [[lintStreamBytes]] with both oracles (GH-1175). */
  def lintStreamBytes(
    bytes: Array[Byte],
    formulaCheck: FormulaCheck,
    validationCheck: ValidationFormulaCheck
  ): XLResult[Vector[Finding]] =
    readEntries(bytes).flatMap(lintSource(_, streaming = true, formulaCheck, validationCheck))

  /** Safely open a ZIP file, converting exceptions to XLResult errors (metadata-reader pattern). */
  private def openZipFile(path: Path): XLResult[ZipFile] =
    try Right(new ZipFile(path.toFile))
    catch
      case e: java.util.zip.ZipException =>
        Left(XLError.ParseError(path.toString, s"Invalid ZIP file: ${e.getMessage}"))
      case e: java.nio.file.NoSuchFileException =>
        Left(XLError.IOError(s"no such file: ${Option(e.getFile).getOrElse(path.toString)}"))
      case e: java.io.IOException =>
        Left(XLError.IOError(Option(e.getMessage).getOrElse(e.toString)))

  /**
   * Index a zip from bytes: all entry names, plus content for the XML/rels parts lint may inspect
   * (media and other binary payloads are never loaded).
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def readEntries(bytes: Array[Byte]): XLResult[MapPartSource] =
    try
      val zip = new ZipInputStream(new ByteArrayInputStream(bytes))
      val names = Set.newBuilder[String]
      val parts = Map.newBuilder[String, String]
      try
        var entry = zip.getNextEntry
        var sawEntry = false
        while entry != null do
          if !entry.isDirectory then
            sawEntry = true
            val name = entry.getName
            names += name
            if name.endsWith(".xml") || name.endsWith(".rels") then
              parts += name -> new String(zip.readAllBytes(), StandardCharsets.UTF_8)
          entry = zip.getNextEntry
        // ZipInputStream yields zero entries (not an error) for non-zip bytes — reject explicitly
        if !sawEntry then Left(XLError.ParseError("package", "Not a ZIP archive (no entries)"))
        else Right(MapPartSource(names.result(), parts.result()))
      finally zip.close()
    catch case e: Exception => Left(XLError.IOError(s"Failed to read ZIP bytes: ${e.getMessage}"))

  // ===== Pipeline =====

  private def lintSource(
    parts: PartSource,
    streaming: Boolean,
    formulaCheck: FormulaCheck,
    validationCheck: ValidationFormulaCheck
  ): XLResult[Vector[Finding]] =
    for
      wbXmlOpt <- parts.read(workbookPart)
      wbXml <- wbXmlOpt.toRight(
        XLError.ParseError(workbookPart, s"Missing required part: $workbookPart")
      )
      wbElem <- XmlSecurity.parseSafe(wbXml, workbookPart)
      _ <- Either.cond(
        wbElem.label == "workbook",
        (),
        XLError.ParseError(workbookPart, s"Root element is <${wbElem.label}>, expected <workbook>")
      )
      wbRels <- readRelationships(parts, workbookRelsPart)
      rootRels <- readRelationships(parts, rootRelsPart)
      chain <- calcChainFacts(wbElem, wbRels, parts)
      // GH-460 / GH-567: the two bounded tables the per-cell scans index into, read once before
      // the sheets (the calcChain pattern: absent → a zero-sized table, malformed → one finding)
      sst <- sharedStringFacts(wbRels, parts)
      styles <- stylesFacts(wbRels, parts)
      sheetResult <- lintSheets(
        wbElem,
        wbRels,
        parts,
        streaming,
        autoNoTableOf(wbElem),
        chain.candidatesByPath(parts),
        ScanContext(Set.empty, sst.table, styles.dxfTable, formulaCheck, validationCheck)
      )
      externalResult <- lintExternalLinks(wbElem, wbRels, parts)
      referenced =
        presentInternalTargets(rootRels, "", rootRelsPart, parts) ++
          presentInternalTargets(wbRels, "xl", workbookRelsPart, parts) ++
          sheetResult.referenced ++ externalResult._2
      ctFindings <- checkContentTypes(parts, referenced)
    yield checkChildOrder(
      workbookPart,
      mainChildLabelsOf(wbElem),
      OoxmlWorkbook.canonicalChildOrder,
      "CT_Workbook"
    ) ++
      checkRelRefs(workbookPart, workbookRelRefs(wbElem), wbRels, workbookRelsPart, parts, "xl") ++
      ignorableFindingsOf(workbookPart, wbElem) ++
      definedNameExternalRefFindings(wbElem) ++
      definedNameValidityFindings(wbElem) ++
      macroSheetFindings(wbElem, wbRels) ++
      definedNameXlfnFindings(wbElem) ++
      definedNameCorruptSpillFindings(wbElem) ++
      sheetResult.findings ++ externalResult._1 ++
      calcChainFindings(chain, sheetResult.facts.view.mapValues(_.chain).toMap, parts) ++
      autoFilterNameFindings(
        wbElem,
        wbRels,
        sheetResult.facts.view.mapValues(_.autoFilterRef).toMap
      ) ++
      styles.findings ++
      sharedStringFindings(sst, sheetResult.facts.values.map(_.sst)) ++
      ctFindings ++
      reachabilityFindings(parts, rootRels)

  /**
   * True when the book declares `calcMode="autoNoTable"` — the house dialect in which Excel never
   * recomputes data tables, so an uncached interior opens BLANK (the GH-419 calc-mode doctrine).
   */
  private def autoNoTableOf(wbElem: Elem): Boolean =
    childElems(wbElem, "calcPr")
      .exists(e => XmlUtil.getAttrOpt(e, "calcMode").exists(_.trim == "autoNoTable"))

  /** Parse a `.rels` part; absent part means no relationships (every r:id is then unresolved). */
  private def readRelationships(parts: PartSource, relsPath: String): XLResult[Relationships] =
    parts.read(relsPath).flatMap {
      case None => Right(Relationships.empty)
      case Some(xml) =>
        XmlSecurity
          .parseSafe(xml, relsPath)
          .flatMap { elem =>
            Relationships.fromXml(elem).left.map(err => XLError.ParseError(relsPath, err))
          }
    }

  // ===== Sheet-class parts (worksheet / chartsheet / dialogsheet) =====

  /** One sheet-part flavor: its rel type, expected root, order table, and checked r:id specs. */
  private final case class SheetKind(
    relType: String,
    expectedRoot: String,
    schemaName: String,
    canonical: Vector[String],
    refSpecs: Vector[RefSpec]
  )

  /** An r:id-bearing element class to verify against the part's paired `.rels`. */
  private final case class RefSpec(
    label: String,
    relIdRequired: Boolean,
    expectedTypes: Set[String],
    expectedDesc: String
  )

  private val drawingSpec = RefSpec("drawing", true, Set(XmlUtil.relTypeDrawing), "drawing")
  private val legacyDrawingSpec =
    RefSpec("legacyDrawing", true, Set(XmlUtil.relTypeVmlDrawing), "vmlDrawing")
  private val legacyDrawingHFSpec =
    RefSpec("legacyDrawingHF", true, Set(XmlUtil.relTypeVmlDrawing), "vmlDrawing")
  private val pictureSpec = RefSpec("picture", true, Set(XmlUtil.relTypeImage), "image")
  // hyperlink r:id is OPTIONAL — internal links carry location only (GH-235)
  private val hyperlinkSpec =
    RefSpec("hyperlink", false, Set(XmlUtil.relTypeHyperlink), "hyperlink")
  private val tablePartSpec = RefSpec("tablePart", true, Set(XmlUtil.relTypeTable), "table")

  private val worksheetKind = SheetKind(
    XmlUtil.relTypeWorksheet,
    "worksheet",
    "CT_Worksheet",
    worksheetCanonicalOrder,
    Vector(
      drawingSpec,
      legacyDrawingSpec,
      legacyDrawingHFSpec,
      pictureSpec,
      hyperlinkSpec,
      tablePartSpec
    )
  )

  /** CT_Chartsheet child sequence (ECMA-376 Part 1 §18.3.1.12, transitional sml.xsd). */
  private val chartsheetCanonicalOrder: Vector[String] = Vector(
    "sheetPr",
    "sheetViews",
    "sheetProtection",
    "customSheetViews",
    "pageMargins",
    "pageSetup",
    "headerFooter",
    "drawing",
    "legacyDrawing",
    "legacyDrawingHF",
    "drawingHF",
    "picture",
    "webPublishItems",
    "extLst"
  )

  private val chartsheetKind = SheetKind(
    XmlUtil.relTypeChartsheet,
    "chartsheet",
    "CT_Chartsheet",
    chartsheetCanonicalOrder,
    Vector(drawingSpec, legacyDrawingSpec, legacyDrawingHFSpec, pictureSpec)
  )

  /** CT_Dialogsheet child sequence (ECMA-376 Part 1 §18.3.1.34, transitional sml.xsd). */
  private val dialogsheetCanonicalOrder: Vector[String] = Vector(
    "sheetPr",
    "sheetViews",
    "sheetFormatPr",
    "sheetProtection",
    "customSheetViews",
    "printOptions",
    "pageMargins",
    "pageSetup",
    "headerFooter",
    "drawing",
    "legacyDrawing",
    "legacyDrawingHF",
    "drawingHF",
    "oleObjects",
    "controls",
    "extLst"
  )

  private val dialogsheetKind = SheetKind(
    XmlUtil.relTypeDialogsheet,
    "dialogsheet",
    "CT_Dialogsheet",
    dialogsheetCanonicalOrder,
    Vector(drawingSpec, legacyDrawingSpec, legacyDrawingHFSpec)
  )

  /**
   * CT_Macrosheet child sequence (Excel 2006 main schema, `xm` namespace): the Excel 4.0 macro
   * sheet Excel writes to `xl/macrosheets/sheetN.xml` under an `<xm:macrosheet>` root whose
   * children are main-namespace elements. A `<sheet>` may target one (rel type `xlMacrosheet`) and
   * its cells hold `t="s"` strings like any worksheet, so it is scanned as a sheet kind of its own
   * (PR #659 review) — before, the rel read as wrong-typed and its shared strings as orphans.
   */
  private val macrosheetCanonicalOrder: Vector[String] = Vector(
    "sheetPr",
    "dimension",
    "sheetViews",
    "sheetFormatPr",
    "cols",
    "sheetData",
    "sheetProtection",
    "autoFilter",
    "sortState",
    "dataConsolidate",
    "customSheetViews",
    "phoneticPr",
    "conditionalFormatting",
    "printOptions",
    "pageMargins",
    "pageSetup",
    "headerFooter",
    "rowBreaks",
    "colBreaks",
    "customProperties",
    "drawing",
    "legacyDrawing",
    "legacyDrawingHF",
    "drawingHF",
    "picture",
    "oleObjects",
    "extLst"
  )

  private val macrosheetKind = SheetKind(
    XmlUtil.relTypeMacrosheet,
    "macrosheet",
    "CT_Macrosheet",
    macrosheetCanonicalOrder,
    Vector(drawingSpec, legacyDrawingSpec, legacyDrawingHFSpec, pictureSpec)
  )

  /**
   * The international macro sheet (rel type `xlIntlMacrosheet`, [MS-XLSX]) has the same
   * `<xm:macrosheet>` part as the plain one; only the relationship differs (GH-791).
   */
  private val intlMacrosheetKind =
    macrosheetKind.copy(relType = SheetKinds.relTypeIntlMacrosheet)

  private val sheetKinds: Vector[SheetKind] =
    Vector(worksheetKind, chartsheetKind, dialogsheetKind, macrosheetKind, intlMacrosheetKind)

  /** A `<sheet>` may target a worksheet, chartsheet, dialogsheet or (intl) macrosheet part. */
  private val sheetRelTypes: Set[String] = sheetKinds.map(_.relType).toSet

  /**
   * Lint every sheet-class part reachable from a sheet rel: CT child order, the part-level r:id
   * references against the part's own `.rels`, ref/sqref bounds, data-table record integrity, and
   * the bounds of any referenced table parts. Sheets whose rel is unresolved / wrong-typed /
   * missing are already reported at workbook level and skipped here. Also returns the internal rel
   * targets seen (for the [Content_Types].xml registration check).
   */
  private def lintSheets(
    wbElem: Elem,
    wbRels: Relationships,
    parts: PartSource,
    streaming: Boolean,
    autoNoTable: Boolean,
    chainCandidates: Map[String, Set[String]],
    base: ScanContext
  ): XLResult[SheetsResult] =
    val declaredExternalRefs = externalReferenceCount(wbElem)
    val targets: Vector[(String, SheetKind)] = nestedElems(wbElem, "sheets", "sheet")
      .flatMap { e =>
        for
          id <- relIdOf(e)
          rel <- wbRels.findById(id)
          kind <- sheetKinds.find(_.relType == rel.`type`)
        yield (Relationships.resolveWorkbookTarget(rel.target), kind)
      }
      .distinctBy(_._1)
      .filter((path, _) => parts.has(path))

    targets
      .foldLeft[XLResult[
        (Vector[Finding], Vector[(String, String)], Set[String], Map[String, SheetFacts])
      ]](
        Right((Vector.empty, Vector.empty, Set.empty, Map.empty))
      ) { case (acc, (path, kind)) =>
        val ctx = base.copy(chainCandidates = chainCandidates.getOrElse(path, Set.empty))
        for
          found <- acc
          scan <- scanPart(parts, path, streaming, ctx)
          relsPath = siblingRelsPath(path)
          rels <- readRelationships(parts, relsPath)
          rootMatches = scan.rootLabel == kind.expectedRoot
          tableResult <-
            if rootMatches then
              scanTableParts(parts, rels, parentDir(path), streaming, found._3, base)
            else Right((Vector.empty[Finding], found._3))
        yield
          // A sheet-typed rel pointing at other CONTENT (root is <styleSheet>, ...) is the zip-patch
          // renumber class: the rel Type lies about what the target actually is.
          val findings =
            if !rootMatches then
              Vector(
                Finding(
                  path,
                  LintCategory.WrongRelType,
                  s"<${scan.rootLabel}>",
                  s"Part is the target of a ${kind.expectedRoot}-typed relationship but its root element is <${scan.rootLabel}>, expected <${kind.expectedRoot}>"
                )
              )
            else
              checkChildOrder(path, scan.mainChildLabels, kind.canonical, kind.schemaName) ++
                checkRelRefs(
                  path,
                  relRefsFor(kind, scan.captures),
                  rels,
                  relsPath,
                  parts,
                  parentDir(path)
                ) ++
                scan.boundsFindings ++ scan.formulaFindings ++ scan.xlfnFindings ++
                scan.corruptSpillFindings ++ scan.dvFormulaFindings ++ scan.emptyInlineFindings ++ scan.ignorableFindings ++ scan.dxfFindings ++
                sstIndexFindings(path, scan.sstRefs, base.sst) ++
                externalRefFindings(path, scan.externalRefs, declaredExternalRefs) ++
                dataTableFindings(path, scan.dataTables, autoNoTable) ++ tableResult._1
          (
            found._1 ++ findings,
            found._2 ++ presentInternalTargets(rels, parentDir(path), relsPath, parts),
            tableResult._2,
            found._4 + (path -> SheetFacts(scan.chain, scan.sstRefs, scan.autoFilterRef))
          )
      }
      .map(acc => SheetsResult(acc._1, acc._2, acc._4))

  /** What [[lintSheets]] hands back: findings, rel targets seen, and per-part facts. */
  private final case class SheetsResult(
    findings: Vector[Finding],
    referenced: Vector[(String, String)],
    facts: Map[String, SheetFacts]
  )

  /**
   * The per-sheet facts consumed at workbook level (calc chain, shared-string references, the
   * sheet's own autoFilter range for the `_xlnm._FilterDatabase` check).
   */
  private final case class SheetFacts(
    chain: ChainSheetFacts,
    sst: SstRefFacts,
    autoFilterRef: Option[String]
  )

  /**
   * Scan referenced table parts for out-of-bounds refs (`<table ref>`, nested autoFilter), dangling
   * dxfIds and undeclared `mc:Ignorable` prefixes. Parts in `alreadyScanned` are skipped — a table
   * shared by two sheets' rels is reported once — and the returned set carries every target scanned
   * so far.
   */
  private def scanTableParts(
    parts: PartSource,
    rels: Relationships,
    baseDir: String,
    streaming: Boolean,
    alreadyScanned: Set[String],
    ctx: ScanContext
  ): XLResult[(Vector[Finding], Set[String])] =
    val targets = rels.relationships.toVector
      .filter(r => r.`type` == XmlUtil.relTypeTable && !r.targetMode.contains("External"))
      .map(r => resolveTarget(baseDir, r.target))
      .distinct
      .filterNot(alreadyScanned.contains)
      .filter(parts.has)
    targets.foldLeft[XLResult[(Vector[Finding], Set[String])]](
      Right((Vector.empty, alreadyScanned))
    ) { (acc, target) =>
      for
        found <- acc
        scan <- scanPart(parts, target, streaming, ctx)
      yield (
        found._1 ++ scan.boundsFindings ++ scan.ignorableFindings ++ scan.dxfFindings,
        found._2 + target
      )
    }

  /** Inspect workbook declarations even if a macro part is absent or cannot be scanned. */
  private def macroSheetFindings(wb: Elem, rels: Relationships): Vector[Finding] =
    val autoNames = nestedElems(wb, "definedNames", "definedName").filter { dn =>
      val name = (dn \ "@name").text
      name.equalsIgnoreCase("Auto_Open") || name.equalsIgnoreCase("_xlnm.Auto_Open")
    }
    nestedElems(wb, "sheets", "sheet").zipWithIndex.flatMap { (sheet, idx) =>
      val kind = relIdOf(sheet)
        .flatMap(rels.findById)
        .flatMap(rel => com.tjclp.xl.ooxml.SheetKinds.preservedKind(rel.`type`))
      kind.filter(_.isMacro).map { k =>
        val name = (sheet \ "@name").text
        val state = sheet.attribute("state").map(_.text).getOrElse("visible")
        val entryPoints = autoNames
          .filter { dn =>
            dn.attribute("localSheetId").flatMap(_.text.toIntOption).contains(idx) ||
            referencesSheet(dn.text, name)
          }
          .map(dn => (dn \ "@name").text)
          .distinct
        val entry =
          if entryPoints.isEmpty then ""
          else
            s"; open-time entry point(s): ${entryPoints.mkString(", ")} (scoped to or referencing this sheet)"
        Finding(
          workbookPart,
          LintCategory.MacroSheet,
          s"<sheet name=\"$name\">",
          s"""Excel 4.0 ${k.slug} sheet "$name" (state: $state)$entry""",
          LintSeverity.Info
        )
      }
    }

  /** Match local qualifiers, ignoring Excel string literals and external workbook qualifiers. */
  private def referencesSheet(formula: String, name: String): Boolean =
    val tokens =
      """"(?:[^"]|"")*"|\[[^\]]*\]|'((?:[^']|'')+)'!|(?<![\p{L}\p{N}_.\]'])((?:[\p{L}_\\][\p{L}\p{N}_.\\]*))!""".r
    tokens.findAllMatchIn(formula).exists { m =>
      Option(m.group(1))
        .map(_.replace("''", "'"))
        .orElse(Option(m.group(2)))
        .exists(_.equalsIgnoreCase(name))
    }

  // ===== externalLink parts (GH-413 item 2) =====

  /**
   * Valid `<externalBook r:id>` target types: the ECMA externalLinkPath plus the Microsoft
   * xlExternalLinkPath variants Excel itself writes for broken/special external-book paths (GH-458)
   * — a real in-the-wild state, not a corruption class. The expectedTypes membership test fires
   * before the TargetMode=External bail-out, so the set must carry all of them.
   */
  private val externalLinkPathTypes: Set[String] = Set(
    XmlUtil.relTypeExternalLinkPath,
    XmlUtil.relTypeXlPathMissing,
    XmlUtil.relTypeXlLibraryPath,
    XmlUtil.relTypeXlStartupPath,
    XmlUtil.relTypeXlAltStartupPath,
    XmlUtil.relTypeXlStartup,
    XmlUtil.relTypeXlLibrary,
    XmlUtil.relTypeXlAltStartup
  )

  /**
   * Lint each externalLink part reachable from a resolved workbook `externalReference`: the part's
   * own `<externalBook r:id>` must resolve in its sibling `.rels` to an externalLinkPath-typed
   * relationship — the one-more-hop of the workbook-level check. Parts are tiny (no data rows), so
   * both scanning modes DOM-parse them.
   */
  private def lintExternalLinks(
    wbElem: Elem,
    wbRels: Relationships,
    parts: PartSource
  ): XLResult[(Vector[Finding], Vector[(String, String)])] =
    val targets = nestedElems(wbElem, "externalReferences", "externalReference")
      .flatMap(e => relIdOf(e).flatMap(wbRels.findById))
      .filter(rel =>
        rel.`type` == XmlUtil.relTypeExternalLink && !rel.targetMode.contains("External")
      )
      .map(rel => Relationships.resolveWorkbookTarget(rel.target))
      .distinct
      .filter(parts.has)

    targets.foldLeft[XLResult[(Vector[Finding], Vector[(String, String)])]](
      Right((Vector.empty, Vector.empty))
    ) { (acc, path) =>
      for
        found <- acc
        xmlOpt <- parts.read(path)
        xml <- xmlOpt.toRight(XLError.ParseError(path, s"Missing part: $path"))
        elem <- XmlSecurity.parseSafe(xml, path)
        relsPath = siblingRelsPath(path)
        rels <- readRelationships(parts, relsPath)
      yield
        val findings =
          if elem.label != "externalLink" then
            Vector(
              Finding(
                path,
                LintCategory.WrongRelType,
                s"<${elem.label}>",
                s"Part is the target of an externalLink-typed relationship but its root element is <${elem.label}>, expected <externalLink>"
              )
            )
          else
            val refs = childElems(elem, "externalBook").map { book =>
              RelRef(
                "externalBook",
                relIdOf(book),
                None,
                relIdRequired = true,
                externalLinkPathTypes,
                "externalLinkPath (or a Microsoft xlExternalLinkPath variant)"
              )
            }
            checkRelRefs(path, refs, rels, relsPath, parts, parentDir(path))
        (
          found._1 ++ findings,
          found._2 ++ presentInternalTargets(rels, parentDir(path), relsPath, parts)
        )
    }

  // ===== [Content_Types].xml registration (GH-413 item 3) =====

  /** Internal-mode rel targets that exist in the package, tagged with the rels part naming them. */
  private def presentInternalTargets(
    rels: Relationships,
    baseDir: String,
    relsPath: String,
    parts: PartSource
  ): Vector[(String, String)] =
    rels.relationships.toVector
      .filterNot(_.targetMode.contains("External"))
      .map(rel => resolveTarget(baseDir, rel.target))
      .filter(parts.has)
      .map(target => (target, relsPath))

  /**
   * Every present-and-referenced part must be registered in [Content_Types].xml — an Override for
   * its exact part name or a Default for its extension (case-insensitive). A part covered only by a
   * generic Default (e.g. `xml` -> application/xml) counts as registered: content-type CORRECTNESS
   * is out of scope, absence is the Excel-repair class (GH-413 item 3). An absent
   * [Content_Types].xml yields a single finding — the rest of the package is still lintable.
   */
  private def checkContentTypes(
    parts: PartSource,
    referenced: Vector[(String, String)]
  ): XLResult[Vector[Finding]] =
    parts.read(contentTypesPart).flatMap {
      case None =>
        Right(
          Vector(
            Finding(
              contentTypesPart,
              LintCategory.MissingContentType,
              "<Types>",
              s"Package has no $contentTypesPart part — Excel cannot open the file"
            )
          )
        )
      case Some(xml) =>
        for
          elem <- XmlSecurity.parseSafe(xml, contentTypesPart)
          _ <- Either.cond(
            elem.label == "Types",
            (),
            XLError.ParseError(
              contentTypesPart,
              s"Root element is <${elem.label}>, expected <Types>"
            )
          )
          ct <- ContentTypes
            .fromXml(elem)
            .left
            .map(err => XLError.ParseError(contentTypesPart, err))
        yield referenced.distinctBy(_._1).flatMap { (path, via) =>
          if registeredIn(ct, path) then Vector.empty
          else
            Vector(
              Finding(
                contentTypesPart,
                LintCategory.MissingContentType,
                s"""<Override PartName="/$path">""",
                s"""Part "$path" is present and referenced ($via) but $contentTypesPart has no Override for "/$path" and no Default for its extension (Excel repairs this)"""
              )
            )
        }
    }

  private def registeredIn(ct: ContentTypes, path: String): Boolean =
    ct.overrides.contains(s"/$path") ||
      ContentTypes
        .extensionOf(path)
        .exists(ext => ct.defaults.keysIterator.exists(_.equalsIgnoreCase(ext)))

  // ===== Child-order check =====

  /**
   * The observed sequence of RECOGNIZED child labels must be non-decreasing in canonical-order
   * index (repeats allowed: cols, conditionalFormatting, fileRecoveryPr are maxOccurs>1). Unknown
   * labels — mc:AlternateContent, xr:revisionPtr, vendor extensions — are position-transparent.
   * Each adjacent inversion yields one finding naming the misordered pair.
   *
   * @param childLabels
   *   the root's main-namespace child labels with their 1-based position among ALL child elements
   */
  private def checkChildOrder(
    part: String,
    childLabels: Vector[(String, Int)],
    canonical: Vector[String],
    schemaName: String
  ): Vector[Finding] =
    val index: Map[String, Int] = canonical.zipWithIndex.toMap
    val recognized = childLabels.filter((label, _) => index.contains(label))
    recognized.zip(recognized.drop(1)).collect {
      case ((prevLabel, _), (label, pos)) if index(label) < index(prevLabel) =>
        Finding(
          part,
          LintCategory.ChildOrder,
          s"<$label> (element #$pos)",
          s"$schemaName schema order requires <$label> before <$prevLabel>, but it appears after it (Excel repairs this)"
        )
    }

  /** Main-namespace child labels with 1-based positions among all child elements. */
  private def mainChildLabelsOf(root: Elem): Vector[(String, Int)] =
    root.child.toVector
      .collect { case e: Elem => e }
      .zipWithIndex
      .collect { case (e, i) if inMainNamespace(e) => (e.label, i + 1) }

  /** True when the element is in the main SpreadsheetML namespace (or none — lenient). */
  private def inMainNamespace(e: Elem): Boolean =
    Option(e.namespace).forall(ns => ns.isEmpty || ns == XmlUtil.nsSpreadsheetML)

  // ===== Part scanning (shared DOM / SAX substrate) =====

  /** Attributes that carry A1-style range tokens (dimension/autoFilter/mergeCell/CF/DV/...). */
  private val refAttrNames = Vector("ref", "sqref")

  /** Direct-child element labels whose r:id the sheet-level check verifies. */
  private val topLevelRefLabels: Set[String] =
    Set("drawing", "legacyDrawing", "legacyDrawingHF", "picture")

  /** An r:id-bearing element observed while scanning a sheet part. */
  private final case class CapturedRef(label: String, relId: Option[String])

  /**
   * Everything the per-part checks need, produced identically by the DOM and SAX scanners: root
   * label, ordered main-namespace top-level labels (with positions among all top-level elements),
   * the captured r:id-bearing elements, the ref/sqref bounds findings, the aggregated leading-'='
   * formula finding (GH-456), the aggregated bare-post-2007-function finding over every
   * formula-text element (GH-577) and the aggregated xl 0.23.x `ANCHORARRAY(Sheet!)` finding over
   * the same elements (GH-687), the external-workbook ordinal usage (GH-525 — findings need the
   * workbook-level `<externalReference>` count, so the scan carries facts, not findings), and the
   * data-table record state accumulated over sheetData (GH-442).
   */
  private final case class SheetScan(
    rootLabel: String,
    mainChildLabels: Vector[(String, Int)],
    captures: Vector[CapturedRef],
    boundsFindings: Vector[Finding],
    formulaFindings: Vector[Finding],
    xlfnFindings: Vector[Finding],
    corruptSpillFindings: Vector[Finding],
    dvFormulaFindings: Vector[Finding],
    externalRefs: ExternalRefFacts,
    dataTables: Vector[RecordFacts],
    chain: ChainSheetFacts,
    emptyInlineFindings: Vector[Finding],
    ignorableFindings: Vector[Finding],
    dxfFindings: Vector[Finding],
    sstRefs: SstRefFacts,
    autoFilterRef: Option[String]
  )

  /**
   * What a part scan needs from the workbook level: the calcChain entries attributed to this part
   * (upper-case A1, so the scan can confirm which are formula cells without a second pass —
   * GH-555), the shared-string table size (GH-567) and the `<dxfs>` size (GH-460); `None` for a
   * table means it was unreadable, and the rule that indexes it stays silent — and the formula
   * oracle (GH-663).
   */
  private final case class ScanContext(
    chainCandidates: Set[String],
    sst: Option[SstTableFacts],
    dxf: Option[DxfTableFacts],
    formulaCheck: FormulaCheck,
    validationCheck: ValidationFormulaCheck
  )

  private def scanPart(
    parts: PartSource,
    path: String,
    streaming: Boolean,
    ctx: ScanContext
  ): XLResult[SheetScan] =
    if streaming then
      parts.openStream(path).flatMap {
        case None => Left(XLError.ParseError(path, s"Missing part: $path"))
        case Some(stream) =>
          try SheetStreamScanner.scan(path, stream, ctx)
          finally stream.close()
      }
    else
      for
        xmlOpt <- parts.read(path)
        xml <- xmlOpt.toRight(XLError.ParseError(path, s"Missing part: $path"))
        elem <- XmlSecurity.parseSafe(xml, path)
      yield scanElem(path, elem, ctx)

  /** DOM scanner: same observation rules as [[SheetStreamScanner]] (parity-pinned). */
  private def scanElem(part: String, root: Elem, ctx: ScanContext): SheetScan =
    val chainCandidates = ctx.chainCandidates
    val children = root.child.toVector.collect { case e: Elem => e }
    val captures = children.flatMap { e =>
      val own =
        if topLevelRefLabels.contains(e.label) then Vector(CapturedRef(e.label, relIdOf(e)))
        else Vector.empty
      val nested = e.label match
        case "hyperlinks" =>
          childElems(e, "hyperlink").map(h => CapturedRef("hyperlink", relIdOf(h)))
        case "tableParts" =>
          childElems(e, "tablePart").map(t => CapturedRef("tablePart", relIdOf(t)))
        case _ => Vector.empty
      own ++ nested
    }
    val everyElem = root.descendant_or_self.toVector.collect { case e: Elem => e }
    val bounds = everyElem.flatMap { e =>
      refAttrNames.flatMap { attr =>
        XmlUtil.getAttrOpt(e, attr).toList.flatMap(refBoundsFindings(part, e.label, attr, _))
      }
    }
    val dxfs = everyElem.filter(e => dxfBearingLabels.contains(e.label)).flatMap { e =>
      dxfAttrNames.flatMap { attr =>
        XmlUtil.getAttrOpt(e, attr).flatMap(dxfFinding(part, e.label, attr, _, ctx.dxf))
      }
    }
    val cellObs = nestedElems(root, "sheetData", "row")
      .flatMap(childElems(_, "c"))
      .map(domCellObs(_, ctx.formulaCheck))
    val dataTables = cellObs.foldLeft(Vector.empty[RecordFacts])(observeCell)
    val formulaEq = formulaEqualsFindings(
      part,
      cellObs.foldLeft(LeadingEqualsFacts.empty)(_.add(_))
    ) ++ formulaUnparseableFindings(
      part,
      cellObs.foldLeft(UnparseableFacts.empty)(_.add(_))
    )
    val extRefs = cellObs.foldLeft(ExternalRefFacts.empty)(_.add(_))
    val chain = cellObs.foldLeft(ChainSheetFacts.empty)(_.add(_, chainCandidates))
    val sstRefs = new SstRefBuilder(ctx.sst)
    cellObs.foreach(sstRefs.add)
    val textFacts = formulaTextFactsOf(root, ctx)
    SheetScan(
      root.label,
      mainChildLabelsOf(root),
      captures,
      bounds,
      formulaEq,
      xlfnFindings(part, textFacts.xlfn, "formula"),
      corruptSpillFindings(part, textFacts.corruptSpill, "formula"),
      dvFormulaFindings(part, textFacts.dvRejected),
      extRefs,
      dataTables,
      chain,
      emptyInlineFindings(part, cellObs.foldLeft(EmptyInlineFacts.empty)(_.add(_))),
      ignorableFindingsOf(part, root),
      dxfs,
      sstRefs.result(),
      autoFilterRefOf(children.find(e => e.label == "autoFilter" && inMainNamespace(e)))
    )

  /**
   * #460: the `ref` of a sheet's FIRST direct-child main-namespace `<autoFilter>` — the sheet's own
   * filter, never a table part's. The SAX scanner observes the same element (parity-pinned).
   */
  private def autoFilterRefOf(autoFilter: Option[Elem]): Option[String] =
    autoFilter.flatMap(XmlUtil.getAttrOpt(_, "ref"))

  /**
   * The bare-call facts of a part, folded over its formula-text elements in document order: an
   * element in [[formulaTextLabels]] with no element children and a parent (the root of a part is
   * never a site). One WITH element children (x14's `<x14:formula1><xm:f>…</xm:f></x14:formula1>`)
   * is a container — the inner element is the site. Each site's text is reduced to its bare names
   * on the spot, so the walk never holds more than one formula's text (like the sibling `CellObs`
   * scanners, which fold derived facts). The SAX scanner observes exactly the same set
   * (parity-pinned). The same sites feed the GH-687 corrupt-qualifier facts.
   */
  private def formulaTextFactsOf(root: Elem, ctx: ScanContext): FormulaTextFacts =
    def walk(acc: FormulaTextFacts, e: Elem, parent: Option[Elem]): FormulaTextFacts =
      val children = e.child.toVector.collect { case c: Elem => c }
      parent match
        case Some(p) if formulaTextLabels.contains(e.label) && children.isEmpty =>
          val (site, locator) = xlfnSite(e.label, p.label, XmlUtil.getAttrOpt(p, "r"))
          acc.add(site, locator, e.text, validationCheckAt(e.label, p.label, ctx))
        case _ => children.foldLeft(acc)(walk(_, _, Some(e)))
    walk(FormulaTextFacts.empty, root, None)

  /** One `<c>` element's per-cell facts (DOM side of the parity pair). */
  private def domCellObs(cell: Elem, formulaCheck: FormulaCheck): CellObs =
    val formula = childElems(cell, "f").headOption
    val formulaText = formula.map(_.text)
    val cellType = XmlUtil.getAttrOpt(cell, "t")
    val firstV = childElems(cell, "v").headOption
    val firstIs = childElems(cell, "is").headOption
    val record =
      formula.flatMap(f => dataTableKindOf(XmlUtil.getAttrOpt(f, "t"), XmlUtil.getAttrOpt(f, _)))
    CellObs(
      ref = XmlUtil.getAttrOpt(cell, "r").flatMap(ARef.parse(_).toOption),
      cellType = cellType,
      record = record,
      hasFormula = formula.isDefined,
      hasV = firstV.isDefined,
      hasIs = firstIs.isDefined,
      sstValue = if cellType.contains("s") then firstV.map(v => sstValueOf(v.text)) else None,
      leadingEquals = formulaText.exists(_.startsWith("=")),
      extOrdinals = formulaText.fold(Set.empty[Int])(externalOrdinals),
      arrayRef =
        formula.flatMap(f => arrayRefOf(XmlUtil.getAttrOpt(f, "t"), XmlUtil.getAttrOpt(f, _))),
      rejected = formulaText.flatMap(rejectedFormula(_, record, formulaCheck))
    )

  /**
   * SAX scanner: O(1) memory in the row count — state is the top-level label list, the captured
   * r:id elements, any bounds findings, and one [[RecordFacts]] per data-table record (counters
   * only, never a materialized interior); sheetData rows/cells are otherwise folded and dropped. No
   * early abort: the full parse also validates well-formedness, matching the DOM mode's Left on
   * malformed parts.
   */
  private object SheetStreamScanner:
    import org.xml.sax.{Attributes, InputSource, SAXException}
    import org.xml.sax.helpers.DefaultHandler

    def scan(part: String, stream: InputStream, ctx: ScanContext): XLResult[SheetScan] =
      try
        // GH-350: shared XXE hardening + benign-doctype strip, matching the parseSafe path
        val parser = XmlSecurity.secureSaxParserFactory().newSAXParser()
        val handler = new ScanHandler(part, ctx)
        parser.parse(InputSource(XmlSecurity.stripLeadingDoctypeStream(stream)), handler)
        handler.result.toRight(XLError.ParseError(part, "Empty document (no root element)"))
      catch
        case e: SAXException =>
          Left(XLError.ParseError(part, s"Malformed XML: ${e.getMessage}"))
        case e: java.io.IOException =>
          Left(XLError.IOError(s"Failed to read $part: ${e.getMessage}"))

    @SuppressWarnings(Array("org.wartremover.warts.Var"))
    private final class ScanHandler(part: String, ctx: ScanContext) extends DefaultHandler:
      private val chainCandidates = ctx.chainCandidates
      private var rootLabel: Option[String] = None
      private var depth = 0
      private var parents: List[String] = Nil
      private var topPos = 0
      private val labels = Vector.newBuilder[(String, Int)]
      private val captures = Vector.newBuilder[CapturedRef]
      private val bounds = Vector.newBuilder[Finding]
      private val dxfs = Vector.newBuilder[Finding]
      private val ignorable = Vector.newBuilder[Finding]
      private var leadingEq: LeadingEqualsFacts = LeadingEqualsFacts.empty
      private var unparseable: UnparseableFacts = UnparseableFacts.empty
      private var extRefs: ExternalRefFacts = ExternalRefFacts.empty
      private var dataTables: Vector[RecordFacts] = Vector.empty
      private var chain: ChainSheetFacts = ChainSheetFacts.empty
      private var emptyInline: EmptyInlineFacts = EmptyInlineFacts.empty
      private val sstRefs = new SstRefBuilder(ctx.sst)
      private var cell: Option[CellObs] = None
      // GH-567: the current t="s" cell's FIRST <v>, read by SharedStringIndex's accumulator, plus
      // its first characters for the finding — both bounded, so the mode stays O(1) in rows
      private var sstValueText: Option[(SharedStringIndex.Accumulator, java.lang.StringBuilder)] =
        None
      // GH-460: prefix → the URIs bound to it by the open elements (innermost first), maintained
      // from the parser's prefix-mapping events — the SAX side of the DOM scope chain
      private var prefixScopes: Map[String, List[String]] = Map.empty
      // Accumulates the current cell's FIRST <f> text across characters() chunks; the formula's
      // end-element finalizes leadingEquals (GH-456) and extOrdinals (GH-525) from the full text,
      // matching the DOM scanner's Elem.text. Bounded by Excel's formula-length limit, so the
      // streaming mode stays O(1) in the row count.
      private var formulaText: Option[java.lang.StringBuilder] = None
      // GH-577: the open formula-text element (any <f>/<formula>/<formula1>/<formula2>, at any
      // depth) whose text is being accumulated; the `r` of the innermost open <c> names a cell site.
      private var xlfnCapture: Option[XlfnCapture] = None
      private var cellR: Option[String] = None
      private var textFacts: FormulaTextFacts = FormulaTextFacts.empty
      // #460: the first depth-1 main-namespace <autoFilter> decides, with or without a ref
      private var autoFilterSeen = false
      private var autoFilterRef: Option[String] = None

      def result: Option[SheetScan] =
        rootLabel.map(
          SheetScan(
            _,
            labels.result(),
            captures.result(),
            bounds.result(),
            formulaEqualsFindings(part, leadingEq) ++ formulaUnparseableFindings(part, unparseable),
            xlfnFindings(part, textFacts.xlfn, "formula"),
            corruptSpillFindings(part, textFacts.corruptSpill, "formula"),
            dvFormulaFindings(part, textFacts.dvRejected),
            extRefs,
            dataTables,
            chain,
            emptyInlineFindings(part, emptyInline),
            ignorable.result(),
            dxfs.result(),
            sstRefs.result(),
            autoFilterRef
          )
        )

      override def startPrefixMapping(prefix: String, uri: String): Unit =
        prefixScopes = prefixScopes.updated(prefix, uri :: prefixScopes.getOrElse(prefix, Nil))

      override def endPrefixMapping(prefix: String): Unit =
        prefixScopes = prefixScopes.get(prefix).map(_.drop(1)) match
          case Some(rest) if rest.nonEmpty => prefixScopes.updated(prefix, rest)
          case _ => prefixScopes - prefix

      override def startElement(
        uri: String,
        localName: String,
        qName: String,
        atts: Attributes
      ): Unit =
        val label = if localName.nonEmpty then localName else qName
        // GH-460: a root whose main namespace hangs off a generated prefix (`ns0:worksheet`)
        if depth == 0 && uri == XmlUtil.nsSpreadsheetML then
          generatedPrefixOf(qName).foreach(_ => ignorable += rootPrefixFinding(part, qName))
        // GH-460: every mc:Ignorable token must be a prefix some open element declared; the DOM
        // walk asks the element's scope chain, this asks the prefix-mapping stack — same answer
        Option(atts.getValue(XmlUtil.nsMarkupCompatibility, "Ignorable")).foreach { value =>
          val undeclared =
            ignorableTokens(value).filterNot(tok => prefixScopes.get(tok).exists(_.nonEmpty))
          if undeclared.nonEmpty then ignorable += ignorableFinding(part, label, value, undeclared)
        }
        if depth == 0 then rootLabel = Some(label)
        else if depth == 1 then
          topPos += 1
          if uri.isEmpty || uri == XmlUtil.nsSpreadsheetML then labels += ((label, topPos))
          if topLevelRefLabels.contains(label) then captures += CapturedRef(label, relIdIn(atts))
          if label == "autoFilter" && !autoFilterSeen &&
            (uri.isEmpty || uri == XmlUtil.nsSpreadsheetML)
          then
            autoFilterSeen = true
            autoFilterRef = Option(atts.getValue("", "ref"))
        else if depth == 2 then
          val parent = parents.headOption.getOrElse("")
          if (parent == "hyperlinks" && label == "hyperlink") ||
            (parent == "tableParts" && label == "tablePart")
          then captures += CapturedRef(label, relIdIn(atts))
        // GH-442: sheetData cells — <c> sits at depth 3 under <row>, its <f>/<v> at depth 4.
        // The grandparent check keeps the observed set identical to the DOM walk's sheetData/row/c.
        if depth == 3 && label == "c" && parents.take(2) == List("row", "sheetData") then
          cell = Some(
            CellObs(
              ref = Option(atts.getValue("", "r")).flatMap(ARef.parse(_).toOption),
              cellType = Option(atts.getValue("", "t")),
              record = None,
              hasFormula = false,
              hasV = false,
              hasIs = false,
              sstValue = None,
              leadingEquals = false,
              extOrdinals = Set.empty,
              arrayRef = None,
              rejected = None
            )
          )
        else if depth == 4 && parents.headOption.contains("c") then
          // GH-456: only the cell's first <f> is observed, matching domCellObs's headOption
          if label == "f" && cell.exists(!_.hasFormula) then
            formulaText = Some(new java.lang.StringBuilder)
          // GH-567: the first <v> of a t="s" cell carries the shared-string index
          if label == "v" && cell.exists(c => c.cellType.contains("s") && !c.hasV) then
            sstValueText = Some((new SharedStringIndex.Accumulator, new java.lang.StringBuilder))
          cell = cell.map { open =>
            if label == "f" && !open.hasFormula then
              open.copy(
                record = dataTableKindOf(
                  Option(atts.getValue("", "t")),
                  name => Option(atts.getValue("", name))
                ),
                hasFormula = true,
                arrayRef = arrayRefOf(
                  Option(atts.getValue("", "t")),
                  name => Option(atts.getValue("", name))
                )
              )
            else if label == "v" then open.copy(hasV = true)
            else if label == "is" then open.copy(hasIs = true)
            else open
          }
        refAttrNames.foreach { attr =>
          Option(atts.getValue("", attr)).foreach { value =>
            bounds ++= refBoundsFindings(part, label, attr, value)
          }
        }
        // PR #659 review: probe the dxf attributes only where the schema puts one, so the hot cell
        // path (<row>/<c>/<v>/<f> of a million-row sheet) does no attribute lookups here
        if dxfBearingLabels.contains(label) then
          dxfAttrNames.foreach { attr =>
            Option(atts.getValue("", attr)).foreach { value =>
              dxfs ++= dxfFinding(part, label, attr, value, ctx.dxf)
            }
          }
        // GH-577: a child element inside an open formula-text element makes it a container (the
        // DOM scanner skips elements with element children); a nested formula-text element opens
        // its own capture in its place. The root element is never a site (the DOM walk needs a
        // parent to name one), so a part whose root is `<f>` records nothing in either mode.
        xlfnCapture.foreach(_.sawChild = true)
        if label == "c" then cellR = Option(atts.getValue("", "r"))
        parents match
          case parentLabel :: _ if formulaTextLabels.contains(label) =>
            val (site, locator) =
              xlfnSite(label, parentLabel, if parentLabel == "c" then cellR else None)
            xlfnCapture = Some(
              new XlfnCapture(depth, site, locator, validationCheckAt(label, parentLabel, ctx))
            )
          case _ => ()
        parents = label :: parents
        depth += 1

      override def characters(ch: Array[Char], start: Int, length: Int): Unit =
        formulaText.foreach(_.append(ch, start, length))
        sstValueText.foreach { (acc, sb) =>
          acc.append(ch, start, length)
          sb.append(ch, start, math.min(length, math.max(0, sstShownLength + 1 - sb.length)))
        }
        xlfnCapture.foreach(_.text.append(ch, start, length))

      override def endElement(uri: String, localName: String, qName: String): Unit =
        val label = if localName.nonEmpty then localName else qName
        parents = parents.drop(1)
        depth -= 1
        xlfnCapture match
          case Some(open) if open.depth == depth =>
            if !open.sawChild then
              textFacts =
                textFacts.add(open.site, open.locator, open.text.toString, open.validationCheck)
            xlfnCapture = None
          case _ => ()
        if label == "c" then cellR = None
        if label == "f" then
          formulaText.foreach { sb =>
            val text = sb.toString
            cell = cell.map(c =>
              c.copy(
                leadingEquals = text.startsWith("="),
                extOrdinals = externalOrdinals(text),
                rejected = rejectedFormula(text, c.record, ctx.formulaCheck)
              )
            )
          }
          formulaText = None
        if label == "v" then
          sstValueText.foreach { (acc, sb) =>
            val value = acc.result.toRight(shownSstValue(sb.toString))
            cell = cell.map(_.copy(sstValue = Some(value)))
          }
          sstValueText = None
        if depth == 3 && label == "c" then
          cell.foreach { obs =>
            dataTables = observeCell(dataTables, obs)
            leadingEq = leadingEq.add(obs)
            unparseable = unparseable.add(obs)
            extRefs = extRefs.add(obs)
            chain = chain.add(obs, chainCandidates)
            emptyInline = emptyInline.add(obs)
            sstRefs.add(obs)
          }
          cell = None

      private def relIdIn(atts: Attributes): Option[String] =
        Option(atts.getValue(XmlUtil.nsRelationships, "id"))

  // ===== Data-table record integrity (GH-442) =====

  /**
   * One `<c>` element's facts, produced identically by both scanners and folded in DOCUMENT ORDER
   * so each mode sees the same record state at every cell: the data-table record (GH-442), the
   * first `<f>`'s text-derived facts (GH-456, GH-525, GH-555), the `t` type with the presence of a
   * `<v>` / `<is>` (GH-460), and the shared-string index of a `t="s"` cell (GH-567).
   */
  private final case class CellObs(
    ref: Option[ARef],
    cellType: Option[String],
    record: Option[FormulaKind.DataTable],
    hasFormula: Boolean,
    hasV: Boolean,
    hasIs: Boolean,
    sstValue: Option[Either[String, Int]],
    leadingEquals: Boolean,
    extOrdinals: Set[Int],
    arrayRef: Option[CellRange],
    rejected: Option[RejectedFormula]
  ):
    def hasValue: Boolean = hasV || hasIs

    /**
     * GH-460: a string-typed cell with nothing to read — no `<is>` and no `<v>`. An `<is/>` with no
     * text is NOT the class: it is an inline string that is present but empty, the empty string to
     * every reader. A formula cell is never the class (its `<v>` is legitimately optional).
     */
    def emptyInline: Boolean =
      cellType.exists(t => t == "inlineStr" || t == "str") && !hasFormula && !hasV && !hasIs

  /** Sample size for the aggregated leading-'=' finding: the first N offending cells (GH-456). */
  private val leadingEqualsSampleSize = 5

  /**
   * Accumulated leading-'=' facts for ONE sheet part (GH-456): the total offender count plus the
   * first [[leadingEqualsSampleSize]] offending cells in document order. Aggregation is bounded by
   * construction — a legacy book where EVERY formula carries '=' (the exact population the rule
   * targets) yields one finding per part, never one per cell. Folded identically by both scanners
   * for parity. A `<c>` without `r` still counts; its sample slot renders as a bare `<f>`.
   */
  private final case class LeadingEqualsFacts(sample: Vector[Option[ARef]], count: Long):
    def add(obs: CellObs): LeadingEqualsFacts =
      if !obs.leadingEquals then this
      else
        LeadingEqualsFacts(
          if sample.sizeIs < leadingEqualsSampleSize then sample :+ obs.ref else sample,
          count + 1
        )

  private object LeadingEqualsFacts:
    val empty: LeadingEqualsFacts = LeadingEqualsFacts(Vector.empty, 0L)

  /**
   * GH-456: `<f>` text beginning with '=' — the display form leaked into the store. Excel/LO
   * tolerate it, but strict readers (openpyxl) read the formula back doubled ("==B4*2") and
   * formula-text diff tooling sees phantom differences. ONE finding per part carrying the first
   * [[leadingEqualsSampleSize]] cell refs and the total count; the locator names the first
   * offending cell so the finding stays actionable without re-deriving it.
   */
  private def formulaEqualsFindings(part: String, facts: LeadingEqualsFacts): Vector[Finding] =
    if facts.count == 0L then Vector.empty
    else
      val shown = facts.sample.map(_.fold("<f>")(_.toA1))
      val cells =
        if facts.count > shown.size then s"first ${shown.size}: ${shown.mkString(", ")}, …"
        else shown.mkString(", ")
      Vector(
        Finding(
          part,
          LintCategory.FormulaLeadingEquals,
          facts.sample.headOption.flatten.fold("<f>")(r => s"""<c r="${r.toA1}"><f>"""),
          s"${facts.count} formula(s) stored with a leading '=' ($cells) — OOXML carries the " +
            "expression without it, and strict readers (openpyxl) see a doubled '=' formula; " +
            "re-writing the file with xl heals it"
        )
      )

  // ===== GH-663: <f> text the formula oracle rejects =====

  /** A cell `<f>`'s stored text (leading '=' removed) with the oracle's diagnostic for it. */
  private final case class RejectedFormula(text: String, message: String)

  /**
   * The oracle's verdict on one `<f>`, or `None` when the text is not the oracle's to judge: a
   * data-table record (its text is display, never a formula — GH-430), or an empty `<f>` (a
   * shared-formula dependent, `<f t="shared" si="0"/>`). A leading '=' (GH-456's class) is removed
   * first so the display form is judged as the formula it is, not doubly reported.
   */
  private def rejectedFormula(
    text: String,
    record: Option[FormulaKind.DataTable],
    check: FormulaCheck
  ): Option[RejectedFormula] =
    if record.isDefined then None
    else
      val body = if text.startsWith("=") then text.drop(1) else text
      if body.trim.isEmpty then None else check(body).map(RejectedFormula(body, _))

  /** Sample size for the aggregated unparseable finding: the first N offending cells. */
  private val unparseableSampleSize = 5

  /**
   * Cap on the stored `<f>` text quoted into the finding. A FormulaTooLong rejection is >8192 chars
   * by definition and a deep nest is a page of parens; the finding stays one readable line and the
   * diagnostic carries the length.
   */
  private val unparseableTextSample = 80

  /**
   * Accumulated oracle rejections for ONE sheet part: the total count plus the first
   * [[unparseableSampleSize]] offending cells in document order, bounded by construction like
   * [[LeadingEqualsFacts]]; folded identically by both scanners for parity.
   */
  private final case class UnparseableFacts(
    sample: Vector[(Option[ARef], RejectedFormula)],
    count: Long
  ):
    def add(obs: CellObs): UnparseableFacts =
      obs.rejected match
        case None => this
        case Some(rejected) =>
          UnparseableFacts(
            if sample.sizeIs < unparseableSampleSize then sample :+ (obs.ref, rejected)
            else sample,
            count + 1
          )

  private object UnparseableFacts:
    val empty: UnparseableFacts = UnparseableFacts(Vector.empty, 0L)

  /**
   * GH-663: `<f>` text the oracle rejects — `SUM(A1:A2` — the class Excel repairs on open by
   * dropping the formula. ONE finding per part with the first [[unparseableSampleSize]] cell refs,
   * the total count, and the first site's stored text (capped at [[unparseableTextSample]] chars)
   * with its diagnostic; the locator names the first offending cell.
   */
  private def formulaUnparseableFindings(part: String, facts: UnparseableFacts): Vector[Finding] =
    facts.sample.headOption match
      case None => Vector.empty
      case Some((firstRef, first)) =>
        // #676: a formula typed with Alt+Enter carries line breaks in <f>; flatten them (and tabs)
        // to spaces before the cap so the finding stays one line — the audit's unparseable entry
        // flattens the same way, so the two tools quote one formula identically
        val flat = first.text.replaceAll("\\r\\n|[\\r\\n\\t]", " ")
        val shownText =
          if flat.length > unparseableTextSample then flat.take(unparseableTextSample) + "…"
          else flat
        val shown = facts.sample.map(_._1.fold("<f>")(_.toA1))
        val cells =
          if facts.count > shown.size then s"first ${shown.size}: ${shown.mkString(", ")}, …"
          else shown.mkString(", ")
        val firstSite = firstRef.fold("<f>")(_.toA1)
        Vector(
          Finding(
            part,
            LintCategory.FormulaUnparseable,
            firstRef.fold("<f>")(r => s"""<c r="${r.toA1}"><f>"""),
            s"${facts.count} formula(s) do not parse ($cells) — $firstSite <f>$shownText</f>: " +
              s"${first.message}; Excel shows the repair prompt on open and drops the formula"
          )
        )

  // ===== Post-2007 functions stored bare (GH-577) =====

  /**
   * Local names of the elements whose text is formula text: a cell `<f>` (x14's `<xm:f>` shares the
   * local name), a CF `<formula>`, a DV `<formula1>` / `<formula2>`.
   */
  private val formulaTextLabels: Set[String] = Set("f", "formula", "formula1", "formula2")

  /** Sample size for the aggregated xlfn-missing finding: the first N offending sites (GH-577). */
  private val xlfnSampleSize = 5

  /**
   * The two spellings of a formula-text site: the short name for the sample list (`B1` for a cell,
   * `<cfRule><formula>` elsewhere) and the locator the finding carries for the first site.
   */
  private def xlfnSite(
    label: String,
    parentLabel: String,
    cellRef: Option[String]
  ): (String, String) =
    if parentLabel == "c" then
      (cellRef.getOrElse("<c><f>"), cellRef.fold("<c><f>")(r => s"""<c r="$r"><f>"""))
    else
      val site = s"<$parentLabel><$label>"
      (site, site)

  /**
   * One open formula-text element in the SAX scanner (GH-577); see [[xlfnSitesOf]] for the rule.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private final class XlfnCapture(
    val depth: Int,
    val site: String,
    val locator: String,
    val validationCheck: Option[ValidationFormulaCheck]
  ):
    val text: java.lang.StringBuilder = new java.lang.StringBuilder
    var sawChild: Boolean = false

  /**
   * Accumulated bare-call facts for ONE part (GH-577): the count of offending formula-text sites,
   * the first [[xlfnSampleSize]] of them in document order, the first site's locator, and the
   * distinct bare names seen (bounded by [[FormulaStorage.FutureFunctions]] plus LET / LAMBDA,
   * never by the cell count). Folded identically by both scanners for parity.
   */
  private final case class XlfnFacts(
    sample: Vector[String],
    firstLocator: Option[String],
    count: Long,
    functions: Set[String]
  ):
    def add(site: String, locator: String, bare: Vector[String]): XlfnFacts =
      if bare.isEmpty then this
      else
        XlfnFacts(
          if sample.sizeIs < xlfnSampleSize then sample :+ site else sample,
          firstLocator.orElse(Some(locator)),
          count + 1,
          functions ++ bare
        )

  private object XlfnFacts:
    val empty: XlfnFacts = XlfnFacts(Vector.empty, None, 0L, Set.empty)

  /**
   * GH-577: ONE finding per part for the formula-text sites (`noun` = "formula" on a sheet part,
   * "defined name" on workbook.xml) that call a post-2007 function without `_xlfn.`: the bare
   * names, the first-[[xlfnSampleSize]] site sample and the total count; the locator names the
   * first offending site so the finding is actionable without re-deriving it.
   */
  private def xlfnFindings(part: String, facts: XlfnFacts, noun: String): Vector[Finding] =
    if facts.count == 0L then Vector.empty
    else
      val sites =
        if facts.count > facts.sample.size then
          s"first ${facts.sample.size}: ${facts.sample.mkString(", ")}, …"
        else facts.sample.mkString(", ")
      // GH-654/GH-655: a bare `@` or `x#` is its own fact — the file holds the formula-bar
      // spelling where Excel stores `_xlfn.SINGLE(x)` / `_xlfn.ANCHORARRAY(x)`, and Excel repairs
      // such a formula away on open rather than showing #NAME? — so the message names the token in
      // the file, not a call that is not there
      val bareOperators = Vector(
        Option.when(facts.functions.contains("@"))(
          ("a bare @", "_xlfn.SINGLE", "implicit intersection")
        ),
        Option.when(facts.functions.contains("#"))(
          ("a bare x#", "_xlfn.ANCHORARRAY", "a spill reference")
        )
      ).flatten
      val calls = facts.functions.toVector.filterNot(t => t == "@" || t == "#").sorted
      val names = calls ++ bareOperators.map { case (bare, stored, _) =>
        s"${bare.stripPrefix("a bare ")} → $stored"
      }
      val what =
        if calls.isEmpty then
          val stores = bareOperators
            .map { case (bare, stored, meaning) =>
              s"store $meaning as $bare where Excel writes $stored"
            }
            .mkString(" and ")
          s"$stores ($sites)"
        else
          val also = bareOperators.map { case (bare, _, meaning) =>
            s" or store $meaning as $bare"
          }.mkString
          "call post-2007 function(s) without Excel's _xlfn. (or _xlpm.) storage prefix" +
            s"$also (${names.mkString(", ")}; $sites)"
      val consequence = Vector(
        Option.when(calls.nonEmpty)("Excel shows #NAME? on the first recalculation"),
        Option.when(bareOperators.nonEmpty)(
          s"Excel repairs ${bareOperators.map(_._1).mkString(" and ")} away on open"
        )
      ).flatten.mkString(" and ")
      Vector(
        Finding(
          part,
          LintCategory.XlfnMissing,
          facts.firstLocator.getOrElse(""),
          s"${facts.count} $noun(s) $what — $consequence; any in-memory write regenerating the " +
            "worksheet (CF/DV) or workbook.xml (names) heals it, see xl lint in " +
            "docs/reference/cli.md"
        )
      )

  /** GH-577 at workbook level: `<definedName>` bodies are formula text and go bare the same way. */
  private def definedNameXlfnFindings(wbElem: Elem): Vector[Finding] =
    val facts = nestedElems(wbElem, "definedNames", "definedName").foldLeft(XlfnFacts.empty) {
      (acc, dn) =>
        val name = XmlUtil.getAttrOpt(dn, "name").getOrElse("")
        acc.add(
          s""""$name"""",
          s"""<definedName name="$name">""",
          FormulaStorage.bareFutureCalls(dn.text)
        )
    }
    xlfnFindings(workbookPart, facts, "defined name")

  // ===== xl 0.23.x's ANCHORARRAY(Sheet!) corruption (GH-687) =====

  /**
   * The facts both formula-text rules fold over ONE site, so the DOM and SAX scanners feed them
   * through one `add` and cannot disagree: the GH-577 bare calls
   * ([[FormulaStorage.bareFutureCalls]]) and the GH-687 corrupt qualifiers
   * ([[FormulaStorage.corruptSpillQualifiers]] — the names slot of the second [[XlfnFacts]] holds
   * the qualifiers, bounded by the distinct sheet names).
   */
  private final case class FormulaTextFacts(
    xlfn: XlfnFacts,
    corruptSpill: XlfnFacts,
    dvRejected: XlfnFacts
  ):
    def add(
      site: String,
      locator: String,
      text: String,
      validationCheck: Option[ValidationFormulaCheck]
    ): FormulaTextFacts =
      FormulaTextFacts(
        xlfn.add(site, locator, FormulaStorage.bareFutureCalls(text)),
        corruptSpill.add(site, locator, FormulaStorage.corruptSpillQualifiers(text)),
        dvRejected.add(site, locator, validationCheck.flatMap(_(text)).toList.toVector)
      )

  private object FormulaTextFacts:
    val empty: FormulaTextFacts =
      FormulaTextFacts(XlfnFacts.empty, XlfnFacts.empty, XlfnFacts.empty)

  // ===== Data-validation formulas Excel refuses (GH-1175) =====

  /**
   * The validation oracle for a formula-text site, `Some` only at a DV formula: a `<formula1>` /
   * `<formula2>` directly under `<dataValidation>`, or x14's `<xm:f>` inside an `<x14:formula1>` /
   * `<x14:formula2>` (local names: `f` under `formula1` / `formula2`). Both scanners call it with
   * the site's local name and its parent's, so they agree.
   */
  private def validationCheckAt(
    label: String,
    parentLabel: String,
    ctx: ScanContext
  ): Option[ValidationFormulaCheck] =
    val dvSlot = label == "formula1" || label == "formula2"
    val x14Slot = parentLabel == "formula1" || parentLabel == "formula2"
    Option.when((dvSlot && parentLabel == "dataValidation") || (label == "f" && x14Slot))(
      ctx.validationCheck
    )

  /**
   * GH-1175: ONE repair finding per part for the DV formulas Excel refuses: the constructs found,
   * the first-[[xlfnSampleSize]] site sample and the total count; the locator names the first site.
   */
  private def dvFormulaFindings(part: String, facts: XlfnFacts): Vector[Finding] =
    if facts.count == 0L then Vector.empty
    else
      val sites =
        if facts.count > facts.sample.size then
          s"first ${facts.sample.size}: ${facts.sample.mkString(", ")}, …"
        else facts.sample.mkString(", ")
      val constructs = facts.functions.toVector.sorted.mkString("; ")
      Vector(
        Finding(
          part,
          LintCategory.DataValidationFormulaRejected,
          facts.firstLocator.getOrElse(""),
          s"${facts.count} data-validation formula(s) use $constructs ($sites). Excel refuses " +
            "reference operators (union, intersection, ':' with an operand that is not a cell " +
            "reference) and array constants in validation criteria and removes the validation " +
            "on open. Put the range in a defined name and point the validation at the name"
        )
      )

  /**
   * GH-687: ONE repair finding per part for the formula-text sites carrying xl 0.23.0–0.23.1's
   * `_xlfn.ANCHORARRAY(<qualifier>!)` in place of Excel's `<qualifier>#REF!`: the qualifiers, the
   * first-[[xlfnSampleSize]] site sample and the total count; the locator names the first site. The
   * remedy is what the reader's heal makes true: an in-memory edit regenerates workbook.xml (names)
   * and every worksheet it edits (cells, CF, DV); an unedited worksheet, a write with no
   * modification at all (the clean verbatim copy — `xl recalc` when every cache is already current)
   * and a `--stream` write copy the part verbatim, so the finding says so.
   */
  private def corruptSpillFindings(part: String, facts: XlfnFacts, noun: String): Vector[Finding] =
    if facts.count == 0L then Vector.empty
    else
      val sites =
        if facts.count > facts.sample.size then
          s"first ${facts.sample.size}: ${facts.sample.mkString(", ")}, …"
        else facts.sample.mkString(", ")
      val qualifiers = facts.functions.toVector.sorted.mkString(", ")
      Vector(
        Finding(
          part,
          LintCategory.AnchorArrayQualifierCorrupt,
          facts.firstLocator.getOrElse(""),
          s"${facts.count} $noun(s) store a sheet-qualified error literal (Sheet!#REF!, " +
            s"Sheet!#N/A, …) as _xlfn.ANCHORARRAY(Sheet!)REF! ($qualifiers; $sites) — a spill " +
            "of a bare sheet qualifier, which Excel cannot parse. Written by xl 0.23.0–0.23.1; " +
            "any in-memory xl edit (e.g. `xl -f f.xlsx -s <sheet> -o f.xlsx put …`) restores " +
            "the literal in workbook.xml and in the formulas and the rules xl models of each " +
            "worksheet it edits; an unedited worksheet, a rule xl carries verbatim, a write that " +
            "changes nothing (`xl recalc` with every cache current) and a --stream write keep it"
        )
      )

  /** GH-687 at workbook level: `<definedName>` bodies carry the corruption the same way. */
  private def definedNameCorruptSpillFindings(wbElem: Elem): Vector[Finding] =
    val facts = nestedElems(wbElem, "definedNames", "definedName").foldLeft(XlfnFacts.empty) {
      (acc, dn) =>
        val name = XmlUtil.getAttrOpt(dn, "name").getOrElse("")
        acc.add(
          s""""$name"""",
          s"""<definedName name="$name">""",
          FormulaStorage.corruptSpillQualifiers(dn.text)
        )
    }
    corruptSpillFindings(workbookPart, facts, "defined name")

  // ===== Dangling external-workbook ordinals (GH-525) =====

  /**
   * Per-ordinal usage of external-workbook references `[N]` accumulated over ONE sheet part in
   * document order (GH-525): for each ordinal, how many formula cells reference it and the first
   * offending cell. Bounded by the number of DISTINCT ordinals, never the cell count, and folded
   * identically by both scanners for parity. Findings are produced at workbook level where the
   * `<externalReference>` count is known.
   */
  private final case class ExternalRefFacts(uses: Map[Int, (Long, Option[ARef])]):
    def add(obs: CellObs): ExternalRefFacts =
      if obs.extOrdinals.isEmpty then this
      else
        ExternalRefFacts(obs.extOrdinals.foldLeft(uses) { (acc, ordinal) =>
          val (count, first) = acc.getOrElse(ordinal, (0L, None))
          acc.updated(ordinal, (count + 1, first.orElse(obs.ref)))
        })

  private object ExternalRefFacts:
    val empty: ExternalRefFacts = ExternalRefFacts(Map.empty)

  /** The number of `<externalReference>` entries — the range formula ordinals may index. */
  private def externalReferenceCount(wbElem: Elem): Int =
    nestedElems(wbElem, "externalReferences", "externalReference").size

  private def declaredPhrase(declared: Int): String =
    if declared == 0 then "no <externalReference> entries"
    else if declared == 1 then "only 1 <externalReference> entry"
    else s"only $declared <externalReference> entries"

  /**
   * GH-525: formulas referencing external workbook `[N]` with no N-th `<externalReference>` entry —
   * the cross-workbook sheet-transplant class (the ordinals index the SOURCE book's table). Excel
   * repairs the file by removing every such formula plus calcChain. One finding per dangling
   * ordinal, ordinal-ascending, carrying the formula count and first offending cell.
   */
  private def externalRefFindings(
    part: String,
    facts: ExternalRefFacts,
    declared: Int
  ): Vector[Finding] =
    facts.uses.toVector
      .filter((ordinal, _) => ordinal > declared)
      .sortBy(_._1)
      .map { case (ordinal, (count, first)) =>
        Finding(
          part,
          LintCategory.ExternalRefDangling,
          first.fold("<f>")(r => s"""<c r="${r.toA1}"><f>"""),
          s"$count formula(s) reference external workbook [$ordinal] " +
            s"(first at ${first.fold("<f>")(_.toA1)}) but workbook.xml declares " +
            s"${declaredPhrase(declared)} — Excel repairs the file by removing every such formula"
        )
      }

  /**
   * GH-525 at workbook level: `<definedName>` bodies carry formula text and dangle the same way.
   */
  private def definedNameExternalRefFindings(wbElem: Elem): Vector[Finding] =
    val declared = externalReferenceCount(wbElem)
    nestedElems(wbElem, "definedNames", "definedName").flatMap { dn =>
      val name = XmlUtil.getAttrOpt(dn, "name").getOrElse("")
      externalOrdinals(dn.text).toVector.filter(_ > declared).sorted.map { ordinal =>
        Finding(
          workbookPart,
          LintCategory.ExternalRefDangling,
          s"""<definedName name="$name">""",
          s"""Defined name "$name" references external workbook [$ordinal] but workbook.xml """ +
            s"declares ${declaredPhrase(declared)} — Excel repairs the file by removing it"
        )
      }
    }

  // ===== Defined-name validity (GH-528) =====

  /** Small-kana -> base-kana pairs for Excel's kana-size-insensitive name comparison (GH-528). */
  private val kanaBaseFold: Map[Char, Char] =
    "ぁあぃいぅうぇえぉおっつゃやゅゆょよゎわゕかゖけァアィイゥウェエォオッツャヤュユョヨヮワヵカヶケ".grouped(2).map(p => p(0) -> p(1)).toMap

  /**
   * Excel's defined-name equality: case-insensitive, width-insensitive (fullwidth `ＨＴＭＬ` == `html`)
   * and kana-size-insensitive (`ぁ` == `あ`). NFKC supplies the width folding, ROOT lowercase the
   * case folding, and the explicit table the kana-size folding. Names equal under this fold are
   * duplicates to Excel — the incident file's Excel-repaired copy holds exactly zero such groups
   * (GH-528).
   */
  private def definedNameFold(name: String): String =
    java.text.Normalizer
      .normalize(name, java.text.Normalizer.Form.NFKC)
      .toLowerCase(java.util.Locale.ROOT)
      .map(c => kanaBaseFold.getOrElse(c, c))

  /** Excel's hard cap on a defined name's length. */
  private val maxDefinedNameLength = 255

  /**
   * GH-528: defined names Excel repairs the file over. Two checks, both false-positive-averse:
   *
   *   - names in the SAME scope that collide under [[definedNameFold]] — Excel removes one of each
   *     group (the incident: `g`/`ｇ`, `html`/`ＨＴＭＬ`, `ぁ`/`あ`)
   *   - definitely-illegal names: longer than 255 characters, or carrying whitespace / control
   *     characters
   *
   * Excel's full name-character table is deliberately NOT emulated: it is legacy Windows NLS
   * classification, not Unicode categories — the incident corpus has SURVIVING names carrying `¤`,
   * `・` and `–` while Excel rejects `†` and `€`. A category-based rule would flag real books; the
   * fold-duplicate rule already fails any file carrying the removal class.
   */
  private def definedNameValidityFindings(wbElem: Elem): Vector[Finding] =
    val entries = nestedElems(wbElem, "definedNames", "definedName").map { dn =>
      (XmlUtil.getAttrOpt(dn, "name").getOrElse(""), XmlUtil.getAttrOpt(dn, "localSheetId"))
    }
    definedNameValidityFindings(workbookPart, entries)

  private[xl] def definedNameValidityFindings(
    part: String,
    entries: Vector[(String, Option[String])]
  ): Vector[Finding] =
    val collisions = entries
      .groupBy((name, scope) => (definedNameFold(name), scope))
      .toVector
      .collect { case ((_, scope), group) if group.sizeIs > 1 => (group.map(_._1), scope) }
      .sortBy((names, _) => names.headOption.getOrElse(""))
      .map { (names, scope) =>
        val shown = names.map(n => s""""$n"""").mkString(", ")
        val where = scope.fold("workbook scope")(id => s"sheet scope localSheetId=$id")
        Finding(
          part,
          LintCategory.DefinedNameInvalid,
          s"""<definedName name="${names.headOption.getOrElse("")}">""",
          s"${names.size} defined names collide under Excel's case/width/kana-insensitive " +
            s"name comparison ($shown, $where) — Excel repairs the file by removing the named range"
        )
      }
    val illegal = entries.flatMap { (name, _) =>
      val problems = Vector(
        Option.when(name.length > maxDefinedNameLength)(
          s"is ${name.length} characters long (Excel's limit is $maxDefinedNameLength)"
        ),
        Option.when(name.exists(_.isWhitespace))("contains whitespace"),
        Option.when(name.exists(_.isControl))("contains control characters")
      ).flatten
      problems.map { problem =>
        Finding(
          part,
          LintCategory.DefinedNameInvalid,
          s"""<definedName name="${name.take(40)}">""",
          s"""Defined name "${name.take(40)}" $problem — Excel repairs the file by removing it"""
        )
      }
    }
    collisions ++ illegal

  // ===== #460 item 5: <autoFilter ref> vs the sheet-scoped _xlnm._FilterDatabase =====

  private val filterDatabaseName = "_xlnm._FilterDatabase"

  /**
   * #460: for every sheet whose own `<autoFilter ref>` was scanned, the sheet-scoped
   * `_xlnm._FilterDatabase` (`localSheetId` = the sheet's 0-based position in `<sheets>`) must name
   * that range on that sheet. One hygiene finding per disagreeing name, in sheet order. Nothing is
   * reported where the rule has no evidence of a problem: a sheet with no name (Excel re-saves the
   * book so), a name whose sheet has no autoFilter (Excel leaves one behind when a filter is
   * cleared), or a name or ref the range parser cannot read.
   */
  private def autoFilterNameFindings(
    wbElem: Elem,
    wbRels: Relationships,
    autoFilterByPath: Map[String, Option[String]]
  ): Vector[Finding] =
    val names: Map[Int, String] = nestedElems(wbElem, "definedNames", "definedName")
      .filter(dn => XmlUtil.getAttrOpt(dn, "name").exists(_.equalsIgnoreCase(filterDatabaseName)))
      .flatMap(dn =>
        XmlUtil.getAttrOpt(dn, "localSheetId").flatMap(_.trim.toIntOption).map(_ -> dn.text.trim)
      )
      .reverse // the first name for a position wins, as for the rest of the table
      .toMap
    nestedElems(wbElem, "sheets", "sheet").zipWithIndex.flatMap { (sheet, position) =>
      val sheetName = XmlUtil.getAttrOpt(sheet, "name").getOrElse("")
      val autoFilter = relIdOf(sheet)
        .flatMap(wbRels.findById)
        .flatMap(rel => autoFilterByPath.get(Relationships.resolveWorkbookTarget(rel.target)))
        .flatten
      for
        filterRef <- autoFilter
        body <- names.get(position)
        reason <- filterNameDisagreement(body, sheetName, filterRef)
      yield Finding(
        workbookPart,
        LintCategory.AutoFilterNameMismatch,
        s"""<definedName name="$filterDatabaseName" localSheetId="$position">""",
        s"""The hidden $filterDatabaseName name for sheet "$sheetName" $reason, but the """ +
          s"sheet's <autoFilter> covers $filterRef — a stale name a range edit left behind; " +
          "Excel opens the file with the filter intact and keeps the name as it is, so tools " +
          "that locate the filtered range by the name see the wrong one",
        LintSeverity.Hygiene
      )
    }

  /**
   * Why a `_xlnm._FilterDatabase` body does not describe `filterRef` on `sheetName`, or `None` when
   * it does — or when either side is a spelling the range parser cannot read (never a guess). Sheet
   * names compare case-insensitively, as Excel's do; `$` anchors are immaterial.
   */
  private def filterNameDisagreement(
    body: String,
    sheetName: String,
    filterRef: String
  ): Option[String] =
    val (qualifier, rangeText) = splitSheetQualifier(body)
    if rangeText.toUpperCase(java.util.Locale.ROOT).contains("#REF!") then Some(s"is $body (#REF!)")
    else if qualifier.exists(q => !q.equalsIgnoreCase(sheetName)) then
      Some(s"""names sheet "${qualifier.getOrElse("")}" ($body)""")
    else
      def parsed(text: String) = CellRange.parse(text.replace("$", "")).toOption
      (parsed(rangeText), parsed(filterRef)) match
        case (Some(named), Some(filtered))
            if named.start != filtered.start || named.end != filtered.end =>
          Some(s"covers ${named.toA1} ($body)")
        case _ => None

  /**
   * `'It''s'!$A$1:$B$2` → (Some("It's"), "$A$1:$B$2"); `Sheet1!A1` → (Some("Sheet1"), "A1");
   * `#REF!` → (None, "#REF!"). The qualifier is everything before the last `!` outside quotes, so
   * an error literal's own `!` is never read as one.
   */
  private def splitSheetQualifier(body: String): (Option[String], String) =
    if body.startsWith("'") then
      val close = quotedNameEnd(body, 1)
      if close + 1 < body.length && body.charAt(close + 1) == '!' then
        (Some(body.substring(1, close).replace("''", "'")), body.substring(close + 2))
      else (None, body)
    else
      body.indexOf('!') match
        case bang if bang > 0 && !body.substring(0, bang).contains('#') =>
          (Some(body.substring(0, bang)), body.substring(bang + 1))
        case _ => (None, body)

  /** Index of the `'` closing a quoted sheet name that opens before `from` (`''` escapes one). */
  @scala.annotation.tailrec
  private def quotedNameEnd(body: String, from: Int): Int =
    body.indexOf('\'', from) match
      case -1 => body.length
      case i if i + 1 < body.length && body.charAt(i + 1) == '\'' => quotedNameEnd(body, i + 2)
      case i => i

  // ===== GH-555: stale calculation chain =====

  /**
   * What the sheet scan learned for the chain check (GH-555): which of the part's chain entries are
   * formula cells, and the `<f t="array" ref>` ranges, whose non-anchor cells hold no `<f>` of
   * their own. Both scanners fold it identically (parity-pinned); memory is bounded by the chain
   * entries and the array-formula count, never the row count.
   */
  private final case class ChainSheetFacts(
    formulaCells: Set[String],
    arrayRanges: Vector[CellRange]
  ):
    def add(obs: CellObs, candidates: Set[String]): ChainSheetFacts =
      val cells = obs.ref.map(_.toA1).filter(r => obs.hasFormula && candidates.contains(r))
      ChainSheetFacts(formulaCells ++ cells, arrayRanges ++ obs.arrayRef)

    /** A chain entry inside an array-formula range names a cell Excel treats as a formula cell. */
    def covers(ref: String): Boolean =
      formulaCells.contains(ref) ||
        ARef.parse(ref).toOption.exists(a => arrayRanges.exists(_.contains(a)))

  private object ChainSheetFacts:
    val empty: ChainSheetFacts = ChainSheetFacts(Set.empty, Vector.empty)

  /** The `ref` of a `<f t="array" ref="A1:B3">` record; None for every other formula. */
  private def arrayRefOf(t: Option[String], get: String => Option[String]): Option[CellRange] =
    if t.contains("array") then get("ref").flatMap(CellRange.parse(_).toOption) else None

  /**
   * `xl/calcChain.xml` as read: unreadable (with the parser's message), or its entries grouped by
   * sheet id in document order, plus the `sheetId` → worksheet-part map from workbook.xml.
   */
  private final case class CalcChainFacts(
    unreadable: Option[String],
    entries: Vector[(Int, Vector[String])],
    sheetPartById: Map[Int, String]
  ):
    /** Chain entries per declared, present worksheet part — the candidates handed to the scan. */
    def candidatesByPath(parts: PartSource): Map[String, Set[String]] =
      entries
        .flatMap { case (sheetId, refs) =>
          sheetPartById.get(sheetId).filter(parts.has).map(_ -> refs.toSet)
        }
        .groupMapReduce(_._1)(_._2)(_ ++ _)

  private object CalcChainFacts:
    val absent: CalcChainFacts = CalcChainFacts(None, Vector.empty, Map.empty)

  /**
   * Read the chain once, before the sheets are scanned. A chain that is not well-formed XML is
   * recorded as unreadable rather than failing the lint: the part is optional, so a broken one is
   * itself a finding (drop it) and every other check still runs.
   */
  private def calcChainFacts(
    wbElem: Elem,
    wbRels: Relationships,
    parts: PartSource
  ): XLResult[CalcChainFacts] =
    if !parts.has(XmlUtil.calcChainPath) then Right(CalcChainFacts.absent)
    else
      val sheetPartById: Map[Int, String] = nestedElems(wbElem, "sheets", "sheet").flatMap { e =>
        for
          sheetId <- XmlUtil.getAttrOpt(e, "sheetId").flatMap(_.toIntOption)
          relId <- relIdOf(e)
          rel <- wbRels.findById(relId)
        yield sheetId -> Relationships.resolveWorkbookTarget(rel.target)
      }.toMap
      for
        xmlOpt <- parts.read(XmlUtil.calcChainPath)
        xml <- xmlOpt.toRight(
          XLError.ParseError(XmlUtil.calcChainPath, s"Missing part: ${XmlUtil.calcChainPath}")
        )
      yield XmlSecurity.parseSafe(xml, XmlUtil.calcChainPath) match
        case Left(err) => CalcChainFacts(Some(err.message), Vector.empty, sheetPartById)
        case Right(chain) =>
          CalcChainFacts(
            None,
            calcChainEntries(chain).groupMap(_._1)(_._2).toVector.sortBy(_._1),
            sheetPartById
          )

  /**
   * Excel checks `xl/calcChain.xml` on open: each `<c r= i=>` entry must name a formula cell on the
   * worksheet whose `sheetId` is `i`; `i` carries forward to following entries that omit it
   * (ECMA-376 Part 1, 18.6.2). An entry naming a cell without `<f>` (outside any array-formula
   * range), or a sheet id workbook.xml does not declare, triggers the repair prompt. One finding
   * per sheet id (count plus a first-5 sample). Formula cells absent from the chain are not
   * findings: Excel tolerates an incomplete chain and rebuilds it on save. An entry for a declared
   * sheet whose part is missing is left to `missing-part`.
   */
  private def calcChainFindings(
    facts: CalcChainFacts,
    scanned: Map[String, ChainSheetFacts],
    parts: PartSource
  ): Vector[Finding] =
    val unreadable = facts.unreadable.toList.toVector.map { detail =>
      Finding(
        XmlUtil.calcChainPath,
        LintCategory.CalcChainStale,
        "<calcChain>",
        s"${XmlUtil.calcChainPath} is not well-formed XML ($detail) — $calcChainRemedy"
      )
    }
    val stale = facts.entries.flatMap { case (sheetId, refs) =>
      facts.sheetPartById.get(sheetId) match
        case None =>
          Vector(
            calcChainFinding(
              sheetId,
              refs,
              s"${refs.size} ${entryWord(refs.size)} name sheetId $sheetId, which " +
                s"workbook.xml does not declare (first: ${sample(refs)}) — $calcChainRemedy"
            )
          )
        case Some(path) if !parts.has(path) => Vector.empty
        case Some(path) =>
          val sheet = scanned.getOrElse(path, ChainSheetFacts.empty)
          val missing = refs.filterNot(sheet.covers)
          if missing.isEmpty then Vector.empty
          else
            Vector(
              calcChainFinding(
                sheetId,
                missing,
                s"${missing.size} of ${refs.size} ${entryWord(refs.size)} for $path name cells " +
                  s"that hold no formula (first: ${sample(missing)}) — $calcChainRemedy"
              )
            )
    }
    unreadable ++ stale

  private val calcChainRemedy =
    s"Excel repairs the file on open; drop ${XmlUtil.calcChainPath} together with its " +
      "[Content_Types].xml Override and workbook.xml.rels Relationship, or rebuild the chain"

  private def entryWord(n: Int): String = if n == 1 then "entry" else "entries"

  private def sample(refs: Vector[String]): String = refs.take(5).mkString(", ")

  private def calcChainFinding(sheetId: Int, refs: Vector[String], message: String): Finding =
    Finding(
      XmlUtil.calcChainPath,
      LintCategory.CalcChainStale,
      s"""<c r="${refs.headOption.getOrElse("")}" i="$sheetId">""",
      message
    )

  /**
   * `(sheetId, A1 ref)` per `<c>` entry, refs normalized through `ARef.parse`; `i` carries forward.
   * Entries before any `i`, or with an unparseable `r`, are skipped.
   */
  private[lint] def calcChainEntries(chain: Elem): Vector[(Int, String)] =
    childElems(chain, "c")
      .foldLeft((Option.empty[Int], Vector.empty[(Int, String)])) { case ((current, acc), c) =>
        val sheetId = XmlUtil.getAttrOpt(c, "i").flatMap(_.toIntOption).orElse(current)
        val entry =
          for
            id <- sheetId
            r <- XmlUtil.getAttrOpt(c, "r").flatMap(ARef.parse(_).toOption)
          yield id -> r.toA1
        (sheetId, acc ++ entry)
      }
      ._2

  /** Shared lexical external-reference scanner (GH-525, GH-526). */
  private[lint] def externalOrdinals(formula: String): Set[Int] =
    FormulaStorage.externalOrdinals(formula)

  /**
   * Accumulated facts for one data-table record, keyed by the record's own `ref`. Every field is a
   * counter: the interior is never materialized, so a crafted `ref="B2:XFD1048576"` (~1.7e10 cells)
   * costs the same as a 3x2 sensitivity grid.
   */
  private final case class RecordFacts(
    kind: FormulaKind.DataTable,
    cornerRecord: Boolean,
    cachedCells: Long,
    tornFirst: Option[ARef],
    tornCells: Long
  )

  /** The `<f>` attributes as a data-table record, via the shared CT_CellFormula codec (GH-430). */
  private def dataTableKindOf(
    t: Option[String],
    get: String => Option[String]
  ): Option[FormulaKind.DataTable] =
    FormulaKindCodec.fromAttrs(t, get).collect { case dt: FormulaKind.DataTable => dt }

  /**
   * Fold one cell into a sheet part's record state.
   *
   * A record is registered when its `<f>` is first seen, so interior accounting covers the cells at
   * or after it. Both the corner-only dialect Excel writes and the every-interior dialect found in
   * the field put a record on the ref's top-left, which is the first interior cell in document
   * order; a ref whose top-left carries no record is reported torn, so no tear can hide in the
   * cells that streamed before registration.
   */
  private def observeCell(facts: Vector[RecordFacts], obs: CellObs): Vector[RecordFacts] =
    val registered = obs.record match
      case Some(dt) if !facts.exists(_.kind.ref == dt.ref) =>
        facts :+ RecordFacts(dt, obs.ref.contains(dt.ref.start), 0L, None, 0L)
      case Some(dt) =>
        facts.map(f =>
          if f.kind.ref == dt.ref && obs.ref.contains(dt.ref.start) then f.copy(cornerRecord = true)
          else f
        )
      case None => facts
    // A `<c>` without `r` is positionally addressed; lint is not a syntax validator and skips it.
    obs.ref match
      case None => registered
      case Some(cellRef) =>
        registered.map { f =>
          if !f.kind.ref.contains(cellRef) then f
          else if obs.record.isEmpty && obs.hasFormula then
            f.copy(tornFirst = f.tornFirst.orElse(Some(cellRef)), tornCells = f.tornCells + 1)
          else if obs.hasValue then f.copy(cachedCells = f.cachedCells + 1)
          else f
        }

  /**
   * Findings for the records observed in one sheet part, in row-major record order.
   *
   * `data-table-torn` reports each way the grid stopped holding together. `data-table-unseeded`
   * reports an interior that opens blank, and is suppressed for records seeding cannot fix — the
   * skip conditions of `DataTableSeeder` (del flags, no room for the corner/axes, missing inputs) —
   * so the finding never advises seeding a record that cannot be seeded.
   */
  private def dataTableFindings(
    part: String,
    facts: Vector[RecordFacts],
    autoNoTable: Boolean
  ): Vector[Finding] =
    facts
      .sortBy(f => (f.kind.ref.start.row.index0, f.kind.ref.start.col.index0))
      .flatMap { f =>
        val locator = recordLocator(f.kind)
        tornMessages(f).map(Finding(part, LintCategory.DataTableTorn, locator, _)) ++
          unseededMessage(f, autoNoTable)
            .map(Finding(part, LintCategory.DataTableUnseeded, locator, _))
      }

  /**
   * The record's `<f>` element as the file carries it (bare ref on a 1x1 interior, per the codec).
   */
  private def recordLocator(kind: FormulaKind.DataTable): String =
    val refA1 = if kind.ref.start == kind.ref.end then kind.ref.start.toA1 else kind.ref.toA1
    s"""<f t="dataTable" ref="$refA1">"""

  /** Room for the corner formula one-up-one-left plus both axes (the GH-419 V1 geometry). */
  private def hasRoom(kind: FormulaKind.DataTable): Boolean =
    kind.ref.start.row.index0 >= 1 && kind.ref.start.col.index0 >= 1

  /** Mirrors the skip conditions of `DataTableSeeder` — a record it skips cannot be seeded. */
  private def seedable(kind: FormulaKind.DataTable): Boolean =
    !kind.del1 && !kind.del2 && hasRoom(kind) &&
      kind.r1.isDefined && (!kind.dt2D || kind.r2.isDefined)

  private def tornMessages(f: RecordFacts): Vector[String] =
    val ref = f.kind.ref.toA1
    val deleted = Vector(
      Option.when(f.kind.del1)("del1=\"1\""),
      Option.when(f.kind.del2)("del2=\"1\"")
    ).flatten
    // A del flag legitimately omits its input cell, so only an un-flagged absence is a loss.
    val missing = Vector(
      Option.when(f.kind.r1.isEmpty && !f.kind.del1)("r1"),
      Option.when(f.kind.dt2D && f.kind.r2.isEmpty && !f.kind.del2)("r2")
    ).flatten
    Vector(
      Option.when(!hasRoom(f.kind))(
        s"Data table record $ref leaves no room for its corner formula and axes (an interior " +
          "cannot start in row 1 or column A) — its axis row/column was structurally removed and " +
          "the grid can no longer recalculate"
      ),
      Option.when(deleted.nonEmpty)(
        s"Data table record $ref lost an input cell to a structural delete " +
          s"(${deleted.mkString(", ")}) — the grid can no longer recalculate"
      ),
      Option.when(missing.nonEmpty)(
        s"Data table record $ref is missing its required input reference " +
          s"(${missing.mkString(", ")}) — the grid can no longer recalculate"
      ),
      Option.when(!f.cornerRecord)(
        s"Data table record $ref has no record cell at its top-left ${f.kind.ref.start.toA1} — " +
          "the corner record was overwritten and the grid is torn"
      ),
      Option.when(f.tornCells > 0)(
        s"Data table record $ref has ${f.tornCells} formula cell(s) inside its interior (first " +
          s"${f.tornFirst.fold("unknown")(_.toA1)}) — a formula overwrite tore the record grid; " +
          "Excel refuses this edit (cannot change part of a data table)"
      )
    ).flatten

  private def unseededMessage(f: RecordFacts, autoNoTable: Boolean): Option[String] =
    val area = f.kind.ref.width.toLong * f.kind.ref.height.toLong
    val uncached = math.max(0L, area - f.cachedCells)
    Option.when(autoNoTable && seedable(f.kind) && uncached > 0)(
      s"Data table record ${f.kind.ref.toA1} has $uncached of $area interior cell(s) with no " +
        "cached value and the book is calcMode=\"autoNoTable\", which never recomputes data " +
        "tables — the table opens BLANK (seed it with: xl recalc --tables)"
    )

  // ===== ref/sqref bounds check (GH-428 corruption class) =====

  private val maxRow1Based: Long = Row.MaxIndex0.toLong + 1
  private val maxCol0Based: Long = Column.MaxIndex0.toLong

  /**
   * Flag every whitespace-separated `ref`/`sqref` token whose row exceeds 1048576 or whose column
   * lies beyond XFD — the GH-428 overflow class (a range ending at the sheet edge shifted past it
   * by a structural insert). Excel refuses such files as corrupt; LibreOffice opens them silently.
   * Tokens that are not plain A1-style cells/ranges (row/column spans, anchored refs) are ignored —
   * lint is not a syntax validator.
   */
  private def refBoundsFindings(
    part: String,
    elemLabel: String,
    attrName: String,
    value: String
  ): Vector[Finding] =
    value.split("\\s+").toVector.filter(_.nonEmpty).flatMap { token =>
      val cells = token.split(":", -1).toVector
      val parsed = if cells.sizeIs <= 2 then cells.map(cellTokenBounds) else Vector(None)
      if parsed.exists(_.isEmpty) then Vector.empty
      else
        val bounds = parsed.flatten
        val maxRow = bounds.map(_._2).maxOption.getOrElse(0L)
        val maxCol = bounds.map(_._1).maxOption.getOrElse(0L)
        val problems = Vector(
          Option.when(maxRow > maxRow1Based)(s"row $maxRow > $maxRow1Based"),
          Option.when(maxCol > maxCol0Based)(s"column ${columnName(maxCol)} > XFD")
        ).flatten
        if problems.isEmpty then Vector.empty
        else
          Vector(
            Finding(
              part,
              LintCategory.RefOutOfBounds,
              s"""<$elemLabel $attrName="$token">""",
              s"""$attrName "$token" lies outside the sheet's addressable range (${problems
                  .mkString(", ")}) — Excel refuses the file as corrupt"""
            )
          )
    }

  /** Lenient A1-token parse to (col0, row1) WITHOUT bounds validation — that is the whole point. */
  private def cellTokenBounds(token: String): Option[(Long, Long)] =
    val letters = token.takeWhile(c => (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z'))
    val digits = token.drop(letters.length)
    if letters.isEmpty || letters.length > 4 || digits.isEmpty || digits.length > 9 ||
      !digits.forall(c => c >= '0' && c <= '9')
    then None
    else
      val col0 = letters.foldLeft(0L)((acc, c) => acc * 26 + (c.toUpper - 'A' + 1)) - 1
      digits.toLongOption.map(row1 => (col0, row1))

  /** 0-based column index to letters (16383 -> "XFD", 16384 -> "XFE"). */
  private def columnName(col0: Long): String =
    @annotation.tailrec
    def loop(n: Long, acc: List[Char]): List[Char] =
      if n < 0 then acc
      else loop(n / 26 - 1, ('A' + (n % 26).toInt).toChar :: acc)
    loop(col0, Nil).mkString

  // ===== GH-460: string-typed cells with nothing to read (openpyxl's value="") =====

  /** Sample size shared by the GH-460 / GH-567 aggregated findings: the first N offenders. */
  private val offenderSampleSize = 5

  /** `first N: a, b, …` when the count exceeds the sample, else the whole sample. */
  private def sampled(shown: Vector[String], count: Long): String =
    if count > shown.size then s"first ${shown.size}: ${shown.mkString(", ")}, …"
    else shown.mkString(", ")

  /**
   * Accumulated empty-inline facts for ONE part (GH-460): the offender count plus the first
   * [[offenderSampleSize]] cells (ref and `t`) in document order — bounded by construction, like
   * [[LeadingEqualsFacts]]. Folded identically by both scanners for parity.
   */
  private final case class EmptyInlineFacts(sample: Vector[(Option[ARef], String)], count: Long):
    def add(obs: CellObs): EmptyInlineFacts =
      if !obs.emptyInline then this
      else
        EmptyInlineFacts(
          if sample.sizeIs < offenderSampleSize then
            sample :+ (obs.ref, obs.cellType.getOrElse("inlineStr"))
          else sample,
          count + 1
        )

  private object EmptyInlineFacts:
    val empty: EmptyInlineFacts = EmptyInlineFacts(Vector.empty, 0L)

  /**
   * GH-460: ONE finding per part for the `t="inlineStr"` / `t="str"` cells that carry neither an
   * `<is>` nor a `<v>` — the shape openpyxl writes for `value=""`. Off-spec (an inlineStr's value
   * lives in `<is>`), so strict readers reject the sheet; xl's in-memory reader used to be one of
   * them and now reads the cell as blank, and any write that regenerates the sheet emits the blank
   * without a `t`, healing the shape.
   */
  private def emptyInlineFindings(part: String, facts: EmptyInlineFacts): Vector[Finding] =
    if facts.count == 0L then Vector.empty
    else
      val shown = facts.sample.map((r, _) => r.fold("<c>")(_.toA1))
      val locator = facts.sample.headOption match
        case Some((Some(r), t)) => s"""<c r="${r.toA1}" t="$t"/>"""
        case Some((None, t)) => s"""<c t="$t"/>"""
        case None => """<c t="inlineStr"/>"""
      Vector(
        Finding(
          part,
          LintCategory.EmptyInlineStr,
          locator,
          s"${facts.count} inlineStr/str cell(s) carry neither an <is> nor a <v> " +
            s"(${sampled(shown, facts.count)}) — openpyxl writes this for value=\"\"; off-spec, " +
            "so strict readers reject the sheet; xl reads such a cell as blank, and a write " +
            "that regenerates the sheet heals the shape"
        )
      )

  // ===== GH-460: mc:Ignorable prefixes declared on no ancestor =====

  /**
   * A serializer-generated prefix (`ns0`, `ns12`): ElementTree's default when none is registered.
   */
  private val generatedPrefix = "ns\\d+".r

  /** The `nsN` prefix of a qualified name, if that is what it carries. */
  private def generatedPrefixOf(qName: String): Option[String] =
    val idx = qName.indexOf(':')
    Option.when(idx > 0)(qName.substring(0, idx)).filter(generatedPrefix.matches)

  private def ignorableTokens(value: String): Vector[String] =
    value.split("\\s+").toVector.filter(_.nonEmpty).distinct

  /**
   * DOM side of the check (parity-pinned with the SAX prefix stack): every element carrying
   * `mc:Ignorable` must find each listed prefix in its scope chain, and a root binding the main
   * namespace to a generated prefix is the same signature. Used for workbook.xml and styles.xml
   * (always DOM) and by [[scanElem]] for sheet-class and table parts.
   */
  private def ignorableFindingsOf(part: String, root: Elem): Vector[Finding] =
    val rootFinding = Option(root.prefix)
      .filter { p =>
        generatedPrefix.matches(p) && Option(root.namespace).contains(XmlUtil.nsSpreadsheetML)
      }
      .map(p => rootPrefixFinding(part, s"$p:${root.label}"))
      .toList
    val undeclared = root.descendant_or_self.toVector.collect { case e: Elem => e }.flatMap { e =>
      e.attribute(XmlUtil.nsMarkupCompatibility, "Ignorable").map(_.text).toList.flatMap { value =>
        val missing = ignorableTokens(value).filter(tok => Option(e.scope.getURI(tok)).isEmpty)
        Option.when(missing.nonEmpty)(ignorableFinding(part, e.label, value, missing))
      }
    }
    rootFinding.toVector ++ undeclared

  private def ignorableFinding(
    part: String,
    label: String,
    value: String,
    undeclared: Vector[String]
  ): Finding =
    Finding(
      part,
      LintCategory.IgnorableUndeclared,
      s"""<$label mc:Ignorable="$value">""",
      s"mc:Ignorable names prefix(es) declared on neither <$label> nor an ancestor " +
        s"(${undeclared.mkString(", ")}) — the ElementTree re-serialization class: the " +
        "declarations were re-prefixed away while the Ignorable list kept the old names; Excel " +
        "cannot apply the compatibility rule and opens the part blank (the blank-tab class); " +
        "declare each prefix on the element or drop it from the list"
    )

  private def rootPrefixFinding(part: String, qName: String): Finding =
    Finding(
      part,
      LintCategory.IgnorableUndeclared,
      s"<$qName>",
      s"root element <$qName> binds the main SpreadsheetML namespace to a generated prefix — " +
        "the ElementTree re-serialization signature (no register_namespace), the same " +
        "round-trip that strips the declarations mc:Ignorable relies on. Excel and LibreOffice " +
        "open a namespace-correct prefixed root intact (no repair), but no mainstream producer " +
        "writes it and prefix-naive tooling misreads it; re-serialize with the default namespace " +
        "Excel writes",
      // a valid file every consumer opens intact: hygiene, not repair (the undeclared-Ignorable
      // half above, which blanks the tab, stays a repair)
      LintSeverity.Hygiene
    )

  // ===== GH-460: dxfId-family attributes past the <dxfs> table =====

  /**
   * The elements the schema gives a dxf attribute — `<cfRule dxfId>`, `<sortCondition dxfId>`,
   * `<table …DxfId>`, `<tableColumn …DxfId>`. Both scanners probe [[dxfAttrNames]] on these only: a
   * sheet's cells never carry one, and a lookup per cell element is measurable on a million-row
   * sheet (PR #659 review).
   */
  private val dxfBearingLabels: Set[String] = Set("cfRule", "sortCondition", "table", "tableColumn")

  /** Attributes indexing xl/styles.xml `<dxfs>`: CF rules, sort conditions, table styling. */
  private val dxfAttrNames = Vector(
    "dxfId",
    "dataDxfId",
    "headerRowDxfId",
    "totalsRowDxfId",
    "headerRowBorderDxfId",
    "totalsRowBorderDxfId",
    "tableBorderDxfId"
  )

  /** The `<dxfs>` table as read: its actual `<dxf>` child count and a phrase describing it. */
  private final case class DxfTableFacts(count: Int, phrase: String)

  /**
   * xl/styles.xml as read for the dxfId rule (and the mc:Ignorable walk of its elements): the table
   * when the part is absent (zero entries) or well-formed; `None` — with one finding — when it is
   * not well-formed, so the rule stays silent rather than guessing (never a `Left`: the reader
   * reports styles.xml parse errors on its own).
   */
  private final case class StylesFacts(
    path: String,
    dxfTable: Option[DxfTableFacts],
    findings: Vector[Finding]
  )

  private def stylesFacts(wbRels: Relationships, parts: PartSource): XLResult[StylesFacts] =
    val path = wbRels
      .findByType(XmlUtil.relTypeStyles)
      .map(rel => Relationships.resolveWorkbookTarget(rel.target))
      .filter(parts.has)
      .getOrElse(stylesPart)
    parts.read(path).map {
      case None =>
        StylesFacts(path, Some(DxfTableFacts(0, "the package has no styles part")), Vector.empty)
      case Some(xml) =>
        XmlSecurity.parseSafe(xml, path) match
          case Left(err) =>
            StylesFacts(
              path,
              None,
              Vector(
                Finding(
                  path,
                  LintCategory.DxfIdOutOfRange,
                  "<styleSheet>",
                  s"$path is not well-formed XML (${err.message}) — dxfId references could not " +
                    "be checked, and no reader can open the styles"
                )
              )
            )
          case Right(root) =>
            val dxfs = childElems(root, "dxfs")
            val count = dxfs.flatMap(childElems(_, "dxf")).size
            val phrase =
              if dxfs.isEmpty then s"$path has no <dxfs> table"
              else s"$path <dxfs> holds $count <dxf> ${entryWord(count)}"
            StylesFacts(path, Some(DxfTableFacts(count, phrase)), ignorableFindingsOf(path, root))
    }

  /**
   * GH-460: a dxfId-family attribute whose value is not a valid index into the `<dxfs>` table — the
   * class a writer produces when it carries conditional formatting across a fresh write without
   * carrying the differential formats. Excel repairs the file on open and the rule's formatting is
   * lost. Unknown table (malformed styles.xml) → no finding.
   */
  private def dxfFinding(
    part: String,
    elemLabel: String,
    attrName: String,
    value: String,
    table: Option[DxfTableFacts]
  ): Option[Finding] =
    for
      t <- table
      id <- value.trim.toIntOption
      if id < 0 || id >= t.count
    yield
      val valid = if t.count == 0 then "none" else s"0..${t.count - 1}"
      Finding(
        part,
        LintCategory.DxfIdOutOfRange,
        s"""<$elemLabel $attrName="$value">""",
        s"""$attrName="$value" on <$elemLabel> indexes past the differential-format table — """ +
          s"${t.phrase} (valid ids: $valid); Excel repairs the file on open and the formatting " +
          "is lost"
      )

  // ===== GH-460: package reachability =====

  /**
   * Every zip entry must be reachable from `_rels/.rels` through the chain of `.rels` parts — the
   * closure the writer's own removal GC walks, made generic over every rels in the package and
   * complemented against the entry list. `.rels` parts, [Content_Types].xml and Excel's own
   * `[trash]/` leftovers are never findings. A `.rels` in the closure that is not well-formed is
   * ONE finding on that rels (its targets cannot be resolved), and the orphan report is withheld
   * rather than flooding with everything behind it; a malformed root/workbook/sheet rels is a
   * `Left` before this runs, as it always was.
   */
  private def reachabilityFindings(parts: PartSource, rootRels: Relationships): Vector[Finding] =
    def internalTargets(rels: Relationships, baseDir: String): List[String] =
      rels.relationships.toList
        .filterNot(_.targetMode.contains("External"))
        .map(rel => resolveTarget(baseDir, rel.target))

    def brokenRels(relsPath: String, detail: String): Finding =
      Finding(
        relsPath,
        LintCategory.UnreferencedPart,
        "<Relationships>",
        s"$relsPath is not well-formed XML ($detail) — its targets cannot be resolved, so " +
          "package reachability was not checked; Excel cannot open the file"
      )

    @annotation.tailrec
    def closure(
      frontier: List[String],
      reached: Set[String],
      broken: Vector[Finding]
    ): (Set[String], Vector[Finding]) =
      frontier match
        case Nil => (reached, broken)
        case part :: rest if reached.contains(part) => closure(rest, reached, broken)
        case part :: rest =>
          val relsPath = siblingRelsPath(part)
          val parsed = parts.read(relsPath).flatMap {
            case None => Right(Relationships.empty)
            case Some(xml) =>
              XmlSecurity
                .parseSafe(xml, relsPath)
                .flatMap(e => Relationships.fromXml(e).left.map(XLError.ParseError(relsPath, _)))
          }
          parsed match
            case Right(rels) =>
              closure(internalTargets(rels, parentDir(part)) ++ rest, reached + part, broken)
            case Left(err) =>
              closure(rest, reached + part, broken :+ brokenRels(relsPath, err.message))

    val (reached, broken) = closure(internalTargets(rootRels, ""), Set.empty, Vector.empty)
    if broken.nonEmpty then broken
    else
      parts.entryNames.sorted
        .filterNot { name =>
          reached.contains(name) || name.endsWith(".rels") || name == contentTypesPart ||
          name.startsWith("[trash]/")
        }
        .map { orphan =>
          Finding(
            orphan,
            LintCategory.UnreferencedPart,
            s"""<Relationship Target="/$orphan">""",
            s"""part "$orphan" is present in the package but reachable from no relationship — """ +
              "dead weight a producer left behind (or a forgotten Relationship); Excel ignores " +
              "it, and its bytes travel with every copy of the file",
            LintSeverity.Hygiene
          )
        }

  // ===== GH-567: shared-string entries referenced by no cell =====

  /**
   * The shared-string table as counted: its `<si>` entries, a phrase describing it, and the entries
   * that hold no text (GH-768: the empty `<si>` xl writes in place of a removed string, so that
   * untouched sheets keep their positions).
   */
  private final case class SstTableFacts(count: Int, phrase: String, blank: BitSet = BitSet.empty)

  /**
   * xl/sharedStrings.xml as read once before the sheets: the part path, whether it is present, its
   * table (zero entries when absent; `None` when not well-formed, which is one finding), and the
   * unreadable detail. Counting is a SAX pass in BOTH lint modes — the table is the one part
   * `--stream` already holds in memory elsewhere, and lint needs only its size.
   */
  private final case class SstFacts(
    path: String,
    present: Boolean,
    table: Option[SstTableFacts],
    unreadable: Option[String]
  )

  private def sharedStringFacts(wbRels: Relationships, parts: PartSource): XLResult[SstFacts] =
    val path = wbRels
      .findByType(XmlUtil.relTypeSharedStrings)
      .map(rel => Relationships.resolveWorkbookTarget(rel.target))
      .filter(parts.has)
      .getOrElse(sharedStringsPart)
    val absent = SstFacts(
      path,
      present = false,
      Some(SstTableFacts(0, "the package has no shared-string part")),
      None
    )
    if !parts.has(path) then Right(absent)
    else
      parts.openStream(path).flatMap {
        case None => Right(absent)
        case Some(stream) =>
          val counted =
            try SharedStringCounter.count(path, stream)
            finally stream.close()
          counted.map {
            case Right((count, blank)) =>
              SstFacts(
                path,
                present = true,
                Some(SstTableFacts(count, s"$path holds $count <si> ${entryWord(count)}", blank)),
                None
              )
            case Left(detail) => SstFacts(path, present = true, None, Some(detail))
          }
      }

  /**
   * SAX count of the `<si>` children of `<sst>`, with the positions of those holding no text (one
   * bit per position at most; the text itself is never kept).
   */
  private object SharedStringCounter:
    import org.xml.sax.{Attributes, InputSource, SAXException}
    import org.xml.sax.helpers.DefaultHandler

    /**
     * `Right(Right((n, blank)))` counted, `Right(Left(detail))` not well-formed, `Left` an I/O
     * failure.
     */
    def count(part: String, stream: InputStream): XLResult[Either[String, (Int, BitSet)]] =
      try
        val parser = XmlSecurity.secureSaxParserFactory().newSAXParser()
        val handler = new Counter
        parser.parse(InputSource(XmlSecurity.stripLeadingDoctypeStream(stream)), handler)
        Right(Right((handler.total, handler.blankEntries)))
      catch
        case e: SAXException => Right(Left(s"Malformed XML: ${e.getMessage}"))
        case e: java.io.IOException =>
          Left(XLError.IOError(s"Failed to read $part: ${e.getMessage}"))

    @SuppressWarnings(Array("org.wartremover.warts.Var"))
    private final class Counter extends DefaultHandler:
      private var depth = 0
      private var count = 0
      private var inText = false
      private var hasText = false
      private val blank = BitSet.newBuilder
      def total: Int = count
      def blankEntries: BitSet = blank.result()
      private def label(localName: String, qName: String): String =
        if localName.nonEmpty then localName else qName
      override def startElement(
        uri: String,
        localName: String,
        qName: String,
        atts: Attributes
      ): Unit =
        val name = label(localName, qName)
        if depth == 1 && name == "si" then
          count += 1
          hasText = false
        else if depth >= 2 && name == "t" then inText = true
        depth += 1
      override def characters(ch: Array[Char], start: Int, length: Int): Unit =
        if inText && length > 0 then hasText = true
      override def endElement(uri: String, localName: String, qName: String): Unit =
        depth -= 1
        val name = label(localName, qName)
        if name == "t" then inText = false
        else if depth == 1 && name == "si" && !hasText then blank += count - 1

  /**
   * Per-part shared-string reference facts (GH-567), collected identically by both scanners: the
   * indices referenced by `t="s"` cells (a bit set bounded by the TABLE size, never the row count —
   * a value naming no entry is counted, not stored), plus the first [[offenderSampleSize]] cells
   * whose value names no entry, with that value, their total, and whether any of them is not empty
   * (desktop Excel repairs such a value and opens an empty one as a blank cell). Unioned at
   * workbook level for the orphan report. With an unreadable table nothing is recorded.
   */
  private final case class SstRefFacts(
    referenced: BitSet,
    unnamedSample: Vector[(Option[ARef], Either[String, Int])],
    unnamedCount: Long,
    excelRepairs: Boolean
  )

  /** At most this many characters of a value that names no entry appear in a finding. */
  private val sstShownLength = 16

  /** The cell value as a finding shows it: cut to [[sstShownLength]] characters. */
  private def shownSstValue(text: String): String =
    if text.length > sstShownLength then text.take(sstShownLength) + "…" else text

  /**
   * GH-567: a `t="s"` cell's first `<v>` as SharedStringIndex reads it — the position (Right), or
   * the value as shown in a finding when it names none (Left). The rule the readers and the
   * writer's reference scan use, so the lint reports exactly the cells they resolve to nothing.
   */
  private def sstValueOf(text: String): Either[String, Int] =
    SharedStringIndex.parse(text).toRight(shownSstValue(text))

  /**
   * Scan-local accumulator: building the bit set copies its backing words only at capacity growth,
   * not for each new index. Repeated immutable `BitSet + index` made a scan of U distinct strings
   * allocate O(U²) bytes. Neither scanner publishes the builder; the completed scan carries only
   * its immutable result. Invalid indices never enter the builder, so even Int.MaxValue cannot
   * enlarge its storage beyond the shared-string table.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private final class SstRefBuilder(table: Option[SstTableFacts]):
    private val referenced = BitSet.newBuilder
    private val unnamedSample = Vector.newBuilder[(Option[ARef], Either[String, Int])]
    private var unnamedCount = 0L
    private var excelRepairs = false

    def add(obs: CellObs): Unit =
      (obs.sstValue, table) match
        case (Some(Right(idx)), Some(t)) if idx < t.count =>
          referenced += idx
        case (Some(value), Some(_)) =>
          if unnamedCount < offenderSampleSize then unnamedSample += ((obs.ref, value))
          unnamedCount += 1
          if value.fold(_.nonEmpty, _ => true) then excelRepairs = true
        case _ => ()

    def result(): SstRefFacts =
      SstRefFacts(referenced.result(), unnamedSample.result(), unnamedCount, excelRepairs)

  /**
   * GH-567, per sheet part: `t="s"` values that name no entry of the table (SharedStringIndex: an
   * index at or past its size, a negative index, or a value that is not an index). XlsxReader reads
   * such a cell as #REF! (an index past the table) or #VALUE! (any other value); desktop Excel
   * repairs the file, except for an empty value, which it opens as a blank cell — so a part whose
   * only such values are empty is a hygiene finding. ONE finding per part.
   */
  private def sstIndexFindings(
    part: String,
    facts: SstRefFacts,
    table: Option[SstTableFacts]
  ): Vector[Finding] =
    table match
      case Some(t) if facts.unnamedCount > 0L =>
        val shown = facts.unnamedSample.map { (r, value) =>
          s"${r.fold("<c>")(_.toA1)} → ${value.fold(v => s"\"$v\"", _.toString)}"
        }
        val (firstRef, firstValue) =
          facts.unnamedSample.headOption.getOrElse((None, Left("")))
        Vector(
          Finding(
            part,
            LintCategory.SharedStringOrphan,
            s"""<c r="${firstRef.fold("")(_.toA1)}" t="s"><v>${firstValue
                .fold(identity, _.toString)}</v>""",
            s"${facts.unnamedCount} cell(s) hold a shared-string value that names no entry " +
              s"(${sampled(shown, facts.unnamedCount)}) — ${t.phrase}; xl reads an index past " +
              "the table as #REF! and any other such value as #VALUE!, and Excel repairs the " +
              "file (an empty value excepted)",
            if facts.excelRepairs then LintSeverity.Repair else LintSeverity.Hygiene
          )
        )
      case _ => Vector.empty

  /**
   * GH-567, at workbook level: the table's entries no scanned sheet references, as ONE finding on
   * the shared-string part carrying the orphan count and the first [[offenderSampleSize]] INDICES —
   * never the text: a value scrubbed from every cell must not resurface in a lint log. A table that
   * is not well-formed is one finding of the same category instead (nothing else about it can be
   * checked). Not a repair class: Excel ignores orphans; the point is that the package still
   * carries them.
   */
  private def sharedStringFindings(
    sst: SstFacts,
    perSheet: Iterable[SstRefFacts]
  ): Vector[Finding] =
    val unreadable = sst.unreadable.toList.toVector.map { detail =>
      Finding(
        sst.path,
        LintCategory.SharedStringOrphan,
        "<sst>",
        s"${sst.path} is not well-formed XML ($detail) — every t=\"s\" cell is unreadable, and " +
          "the shared-string checks did not run"
      )
    }
    val orphans = sst.table.filter(_ => sst.present).toList.toVector.flatMap { t =>
      // GH-768: an entry with no text carries nothing to leak, so it is never an orphan (xl writes
      // one in place of a removed string when untouched sheets reference later positions)
      val referenced = perSheet.foldLeft(BitSet.empty)(_ | _.referenced) | t.blank
      // the bit sets only ever hold indices below the count, so the size is the exact usage
      val orphanCount = t.count - referenced.size
      if orphanCount <= 0 then Vector.empty
      else
        val sample =
          (0 until t.count).iterator
            .filterNot(referenced.contains)
            .take(offenderSampleSize)
            .toVector
        val where =
          if orphanCount == 1 then s"index: ${sample.mkString}"
          else if orphanCount > sample.size then
            s"first ${sample.size} indices: ${sample.mkString(", ")}, …"
          else s"indices: ${sample.mkString(", ")}"
        Vector(
          Finding(
            sst.path,
            LintCategory.SharedStringOrphan,
            s"<si> #${sample.headOption.getOrElse(0)}",
            s"$orphanCount of ${t.count} shared string(s) are referenced by no cell ($where) — " +
              "the text still rides in the package for every recipient (a value scrubbed from " +
              "the cells survives here); an xl write drops the strings its own edit removes, " +
              "and --compact-strings (WriterConfig.compactSharedStrings) drops the rest",
            LintSeverity.Hygiene
          )
        )
    }
    unreadable ++ orphans

  // ===== r:id resolution checks =====

  /** One r:id-bearing element occurrence to verify against its part's paired `.rels`. */
  private final case class RelRef(
    label: String,
    relId: Option[String],
    name: Option[String],
    relIdRequired: Boolean,
    expectedTypes: Set[String],
    expectedDesc: String
  )

  private def workbookRelRefs(wbElem: Elem): Vector[RelRef] =
    def relRef(e: Elem, label: String, types: Set[String], desc: String): RelRef =
      RelRef(label, relIdOf(e), XmlUtil.getAttrOpt(e, "name"), relIdRequired = true, types, desc)
    nestedElems(wbElem, "sheets", "sheet").map(relRef(_, "sheet", sheetRelTypes, "worksheet")) ++
      nestedElems(wbElem, "externalReferences", "externalReference").map(
        relRef(_, "externalReference", Set(XmlUtil.relTypeExternalLink), "externalLink")
      ) ++
      nestedElems(wbElem, "pivotCaches", "pivotCache").map(
        relRef(_, "pivotCache", Set(XmlUtil.relTypePivotCacheDefinition), "pivotCacheDefinition")
      )

  /**
   * Captured sheet-part elements resolved through the kind's spec table (grouped by spec order).
   */
  private def relRefsFor(kind: SheetKind, captures: Vector[CapturedRef]): Vector[RelRef] =
    kind.refSpecs.flatMap { spec =>
      captures.collect {
        case c if c.label == spec.label =>
          RelRef(
            spec.label,
            c.relId,
            None,
            spec.relIdRequired,
            spec.expectedTypes,
            spec.expectedDesc
          )
      }
    }

  /**
   * Resolve each reference in the paired `.rels`: the id must exist (UnresolvedRelId), the
   * relationship Type must match the referencing element (WrongRelType), and an internal-mode
   * target must exist in the package (MissingPart). External-mode targets are never checked for
   * existence.
   */
  private def checkRelRefs(
    part: String,
    refs: Vector[RelRef],
    rels: Relationships,
    relsPath: String,
    parts: PartSource,
    baseDir: String
  ): Vector[Finding] =
    refs.flatMap { ref =>
      val nameAttr = ref.name.fold("")(n => s""" name="$n"""")
      val idAttr = ref.relId.fold("")(id => s""" r:id="$id"""")
      val locator = s"<${ref.label}$nameAttr$idAttr>"
      ref.relId match
        case None if ref.relIdRequired =>
          Vector(
            Finding(
              part,
              LintCategory.UnresolvedRelId,
              locator,
              s"<${ref.label}> has no r:id attribute, so it cannot resolve in $relsPath"
            )
          )
        case None => Vector.empty
        case Some(id) =>
          rels.findById(id) match
            case None =>
              Vector(
                Finding(
                  part,
                  LintCategory.UnresolvedRelId,
                  locator,
                  s"""r:id "$id" does not resolve: no Relationship with that Id in $relsPath"""
                )
              )
            case Some(rel) if !ref.expectedTypes.contains(rel.`type`) =>
              Vector(
                Finding(
                  part,
                  LintCategory.WrongRelType,
                  locator,
                  s"""r:id "$id" resolves to a ${shortType(
                      rel.`type`
                    )}-typed relationship (target "${rel.target}"), expected ${ref.expectedDesc}"""
                )
              )
            case Some(rel) if rel.targetMode.contains("External") => Vector.empty
            case Some(rel) =>
              val target = resolveTarget(baseDir, rel.target)
              if parts.has(target) then Vector.empty
              else
                Vector(
                  Finding(
                    part,
                    LintCategory.MissingPart,
                    locator,
                    s"""r:id "$id" resolves to target "${rel.target}" but part "$target" is not in the package"""
                  )
                )
    }

  // ===== Small helpers =====

  private def relIdOf(e: Elem): Option[String] =
    e.attribute(XmlUtil.nsRelationships, "id").map(_.text)

  /** Direct child elements with the given label (namespace-lenient, label match). */
  private def childElems(parent: Elem, label: String): Vector[Elem] =
    parent.child.toVector.collect { case e: Elem if e.label == label => e }

  /** Grandchild elements: children of `containerLabel` children with `childLabel`. */
  private def nestedElems(parent: Elem, containerLabel: String, childLabel: String): Vector[Elem] =
    childElems(parent, containerLabel).flatMap(childElems(_, childLabel))

  /** Last path segment of a relationship type URI, for readable messages ("styles", "table"). */
  private def shortType(relType: String): String =
    relType.split('/').lastOption.getOrElse(relType)

  /**
   * `_rels` sibling path for a part: xl/worksheets/sheet1.xml ->
   * xl/worksheets/_rels/sheet1.xml.rels
   */
  private def siblingRelsPath(partPath: String): String =
    val idx = partPath.lastIndexOf('/')
    if idx < 0 then s"_rels/$partPath.rels"
    else s"${partPath.substring(0, idx)}/_rels/${partPath.substring(idx + 1)}.rels"

  private def parentDir(partPath: String): String =
    val idx = partPath.lastIndexOf('/')
    if idx < 0 then "" else partPath.substring(0, idx)

  /**
   * Resolve a rels target to a package path against the referencing part's directory. A leading
   * slash is package-absolute; `..` segments are normalized (sheet rels use `../drawings/...`).
   */
  private def resolveTarget(baseDir: String, target: String): String =
    val resolved =
      if target.startsWith("/") then Paths.get(target.drop(1))
      else Paths.get(baseDir).resolve(target)
    resolved.normalize().toString.replace('\\', '/')
