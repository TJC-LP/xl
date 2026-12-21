package com.tjclp.xl.cli

import java.nio.file.Path

import com.tjclp.xl.addressing.RefType
import com.tjclp.xl.cli.contract.OutputMode
import com.tjclp.xl.formula.{DependencyGraph, FormulaParser}

/**
 * Sheets subcommand actions.
 *
 * Supports list, hide, and show operations on sheets.
 */
sealed trait SheetsAction derives CanEqual
object SheetsAction:
  /** List all sheets (instant by default, --stats for cell counts) */
  case class List(stats: Boolean) extends SheetsAction

  /** Hide a sheet from the sheet tabs */
  case class Hide(name: String, veryHide: Boolean) extends SheetsAction

  /** Show a hidden sheet (make it visible) */
  case class Show(name: String) extends SheetsAction

/** `deps --direction`: which side of the cell's graph to walk (default `Both`). */
enum Direction derives CanEqual:
  case Precedents, Dependents, Both

  /** The flag value as the agent typed it, and as `--json` echoes it. */
  def flag: String = this match
    case Precedents => "precedents"
    case Dependents => "dependents"
    case Both => "both"

/**
 * `deps --depth`: a hop budget (`Hops(1)` when the flag is absent) or the whole reachable graph.
 */
enum Depth derives CanEqual:
  case Hops(n: Int)
  case All

/** Formatting source relative to the new band. Before means above or left. */
enum InsertFormat derives CanEqual:
  case None, Before, After

/** Named-range (defined name) operations: add/replace and remove. */
sealed trait NameAction derives CanEqual
object NameAction:
  /** Add or replace a workbook-scoped named range. */
  case class Add(name: String, refersTo: String) extends NameAction

  /** Remove a workbook-scoped named range. */
  case class Remove(name: String) extends NameAction

/**
 * Command ADT representing all CLI operations.
 *
 * Named CliCommand to avoid conflict with com.monovore.decline.Command. The pass-through verbs
 * (`view`, `filter`, `diff`, `lint`) carry their `--format` as given — `None` when the user did not
 * choose one — so the runner can pick the JSON payload format under `--json`
 * ([[CliCommand.viewFormat]] and friends, ADR-017 §2.4).
 */
enum CliCommand derives CanEqual:
  // Read-only (workbook-level)
  case Sheets(action: SheetsAction)
  case Names
  // Mutation (workbook-level)
  case Name(action: NameAction)
  // Read-only (sheet-level)
  case Bounds(scan: Boolean) // scan=false: instant (dimension element), scan=true: full scan
  case View(
    ranges: List[String], // Empty selects the used range. Preserve order and duplicate requests.
    showFormulas: Boolean,
    evalFormulas: Boolean,
    strict: Boolean,
    limit: Int,
    offset: Int, // rows skipped from the top of the range
    maxCols: Int, // columns kept from the left (0 = all)
    format: Option[ViewFormat], // Default to JSON with --json or several ranges, otherwise markdown
    printScale: Boolean,
    showGridlines: Boolean,
    showLabels: Boolean,
    dpi: Int,
    quality: Int,
    rasterOutput: Option[Path],
    skipEmpty: Boolean,
    headerRow: Option[Int],
    rasterizer: Option[String],
    // GH-474: omit hidden rows/columns (default false — an explicitly requested range renders
    // them, marked, so `view` can never look empty where `search`/`cell` find a value)
    skipHidden: Boolean
  )
  case Cell(ref: String, noStyle: Boolean)
  // GH-637: `exactTotal` (--total) scans every cell for the exact match total; by default the
  // scan stops one match past `limit` and reports the total as a lower bound
  case Search(pattern: String, limit: Int, sheetsFilter: Option[String], exactTotal: Boolean)
  case Stats(ref: String)
  // Row filtering with a --where predicate (GH-134, phase 1 — read-only, in-memory)
  case Filter(
    where: String,
    columns: Option[String],
    limit: Int,
    format: Option[FilterFormat], // None: markdown, or JSON under --json
    header: Boolean
  )
  // Inspect (ADR-017 §2.10, read-only): orient, find every reason a number is wrong, trace one
  case Describe(full: Boolean) // metadata only unless --full (then the loaded WorkbookSummary)
  // exit 1 AUDIT_FINDINGS when asked and the book is dirty; #891: skipDataTables drops the
  // stale-data-table note (it re-evaluates each table's corner) and the report says so
  case Audit(failOnFindings: Boolean, skipDataTables: Boolean = false)
  // deps <ref> [--direction] [--depth] [--expand]; expand lists a precedent range's cells
  case Deps(ref: String, direction: Direction, depth: Depth, expand: Boolean)
  // Analyze
  // at (GH-715): evaluate as the plain cell there; None evaluates positionless (array mode)
  case Eval(formula: String, at: Option[String], overrides: List[String])
  case EvalArray(formula: String, targetRef: Option[String], overrides: List[String])
  // Mutate (require -o)
  case Put(
    ref: String,
    values: List[String],
    csvSplit: Boolean = false,
    detect: Boolean = true
  )
  case PutFormula(ref: String, formulas: List[String], array: Boolean = false)
  case Style(
    range: String,
    bold: Boolean,
    italic: Boolean,
    underline: Boolean,
    bg: Option[String],
    fg: Option[String],
    fontSize: Option[Double],
    fontName: Option[String],
    align: Option[String],
    valign: Option[String],
    wrap: Boolean,
    numFormat: Option[String],
    border: Option[String],
    borderTop: Option[String],
    borderRight: Option[String],
    borderBottom: Option[String],
    borderLeft: Option[String],
    borderColor: Option[String],
    replace: Boolean,
    indent: Option[Int] = None
  )
  case RowOp(row: Int, height: Option[Double], hide: Boolean, show: Boolean)
  case ColOp(col: String, width: Option[Double], hide: Boolean, show: Boolean, autoFit: Boolean)
  // Row/column outline grouping (GH-421, require -o)
  case GroupRows(rows: String, level: Int, collapsed: Boolean)
  case GroupCols(cols: String, level: Int, collapsed: Boolean)
  case UngroupRows(rows: String)
  case UngroupCols(cols: String)
  // "-" for stdin or file path; --dry-run validates without writing, --schema prints the
  // document's JSON Schema (ADR-017 §2.13) — both skip the read and the write
  case Batch(source: String, dryRun: Boolean = false, schema: Boolean = false)
  // Whole-workbook recalculation: cache every formula's value (GH-352).
  // `tables` additionally seeds data-table interior caches (GH-442); default stays pinned-cache.
  // `parallel` evaluates independent formula regions on N threads (GH-520); None = sequential.
  case Recalc(tables: Boolean, parallel: Option[Int])
  case Import(
    csvPath: String,
    startRef: Option[String],
    delimiter: Char,
    skipHeader: Boolean,
    encoding: String,
    newSheet: Option[String],
    noTypeInference: Boolean
  )
  case ImportMarkdown(
    mdPath: String, // "-" for stdin or file path
    startRef: Option[String],
    skipHeader: Boolean,
    newSheet: Option[String],
    noTypeInference: Boolean
  )
  // Sheet management
  case AddSheet(name: String, after: Option[String], before: Option[String])
  case RemoveSheet(name: String)
  case RenameSheet(oldName: String, newName: String)
  case MoveSheet(name: String, toIndex: Option[Int], after: Option[String], before: Option[String])
  case CopySheet(sourceName: String, targetName: String, template: Option[Path] = None)
  // Cell operations
  case Merge(range: String)
  case Unmerge(range: String)
  case AddComment(ref: String, text: String, author: Option[String])
  case RemoveComment(ref: String)
  case Clear(range: String, all: Boolean, styles: Boolean, comments: Boolean)
  case Fill(source: String, target: String, direction: FillDirection)
  case AutoFit(columns: Option[String]) // None = all used columns, Some("A:F") = specific range
  case Sort(range: String, sortKeys: List[SortKey], hasHeader: Boolean)
  // Freeze pane operations (require -o)
  case Freeze(ref: String) // Freeze panes at ref (rows above + columns left)
  case Unfreeze // Remove freeze panes
  // Sheet appearance & print setup (GH-358, require -o)
  case SheetViewOp(gridlines: Option[Boolean], zoom: Option[Int], tabSelected: Option[Boolean])
  case TabColorOp(color: Option[String], clear: Boolean)
  // Sheet-level autoFilter authoring (GH-432, requires -o)
  case AutoFilterOp(range: Option[String], clear: Boolean)
  case PageSetupOp(
    orientation: Option[String],
    scale: Option[Int],
    fitToWidth: Option[Int],
    fitToHeight: Option[Int],
    fitToPage: Option[Boolean] // tri-state: None derives/preserves (GH-284)
  )
  case HeaderFooterOp(
    oddHeader: Option[String],
    oddFooter: Option[String],
    evenHeader: Option[String],
    evenFooter: Option[String],
    firstHeader: Option[String],
    firstFooter: Option[String],
    differentOddEven: Boolean,
    differentFirst: Boolean
  )
  // Conditional formatting (GH-324): add requires -o; list is read-only
  case CfAdd(
    range: String,
    rule: String,
    bold: Boolean,
    italic: Boolean,
    underline: Boolean,
    strike: Boolean,
    bg: Option[String],
    fg: Option[String]
  )
  case CfList
  // Drawing layer (GH-221/GH-222, require -o)
  case ChartAdd(
    chartType: String, // column | bar | line | pie
    grouping: Option[String], // clustered | stacked | percent-stacked (column/bar only)
    data: String, // values range, e.g. B2:D10 (qualified accepted)
    categories: Option[String], // categories vector, e.g. A2:A10
    seriesNames: Option[String], // comma-separated literal names, positional
    seriesColors: Option[String], // comma-separated colors (hex/named), positional (GH-407)
    title: Option[String],
    legend: Option[String], // right | left | top | bottom | top-right | none
    at: String // placement: range -> two-cell anchor, single cell -> default extent
  )
  case AddImage(
    imagePath: Path,
    at: String, // single cell (natural size or --size) or range (stretch over)
    size: Option[String] // WxH in pixels, e.g. 320x240
  )
  // Range operations (require -o)
  case Copy(source: String, target: String, valuesOnly: Boolean)
  // Structural editing: insert/delete rows & columns with formula rewriting (require -o)
  case InsertRows(
    at: Int,
    count: Int,
    formatFrom: InsertFormat = InsertFormat.None
  ) // Insert `count` rows before 1-based row `at`
  case DeleteRows(at: Int, count: Int) // Delete `count` rows starting at 1-based row `at`
  case InsertColumns(
    col: String,
    count: Int,
    formatFrom: InsertFormat = InsertFormat.None
  ) // Insert `count` columns before column `col`
  case DeleteColumns(col: String, count: Int) // Delete `count` columns starting at column `col`
  // Compare two workbooks (-f vs -g); exit code 0 = identical, 1 = differs, 3 = error
  // format None: markdown, or JSON under --json; formulasOnly (GH-607) keeps the text-only formula
  // comparison, cached values ignored; cellsOnly skips the sheet-structure comparison
  case Diff(file2: Path, format: Option[DiffFormat], formulasOnly: Boolean, cellsOnly: Boolean)
  // Validate package structure on the raw zip (GH-397); exit 0 = clean, 1 = findings, 3 = error
  case Lint(format: Option[LintFormat]) // None: text, or JSON under --json

  /**
   * Whether the verb works on ONE sheet, so THE sheet rule's step 3 applies (ADR-017 §2.5: a
   * single-sheet book auto-selects). False for the AllSheets verbs — `search` (without `-s`),
   * `sheets`, `names`, `diff`, `lint`, `describe`, `audit` — and for the verbs that need no sheet
   * at all: `recalc`, the sheet-structure verbs and `name`.
   */
  def takesSheet: Boolean = this match
    case Sheets(_) | Names | Search(_, _, _, _) | Describe(_) | Audit(_, _) | Recalc(_, _) |
        AddSheet(_, _, _) | RemoveSheet(_) | RenameSheet(_, _) | MoveSheet(_, _, _, _) |
        CopySheet(_, _, _) | Name(_) | Diff(_, _, _, _) | Lint(_) =>
      false
    case _ => true

  /**
   * The ref strings the verb targets — what THE sheet rule's step 1 reads for a qualifier. `Nil`
   * for a verb with no ref argument (`bounds`, `row`, `unfreeze`, …) or a formula one (`eval`
   * without `--at`).
   */
  def targetRefs: List[String] = this match
    case v: View => v.ranges
    case Cell(ref, _) => List(ref)
    case Stats(ref) => List(ref)
    case Deps(ref, _, _, _) => List(ref)
    case p: Put => List(p.ref)
    case PutFormula(ref, _, _) => List(ref)
    case s: Style => List(s.range)
    case Merge(range) => List(range)
    case Unmerge(range) => List(range)
    case AddComment(ref, _, _) => List(ref)
    case RemoveComment(ref) => List(ref)
    case Clear(range, _, _, _) => List(range)
    case Fill(source, target, _) => List(source, target)
    case Sort(range, _, _) => List(range)
    case Freeze(ref) => List(ref)
    case AutoFilterOp(range, _) => range.toList
    case c: CfAdd => List(c.range)
    case c: ChartAdd => c.data :: c.at :: c.categories.toList
    case AddImage(_, at, _) => List(at)
    case Copy(source, target, _) => List(source, target)
    case Eval(_, at, _) => at.toList
    case _ => Nil

  /**
   * Whether the run's default sheet (THE sheet rule's steps 2–3) can matter for this verb: it takes
   * a sheet ([[takesSheet]]) and does not name its own — every target ref qualified, an `import`
   * into `--new-sheet`, an `eval --at` at a qualified cell, or a positionless `eval` whose formula
   * references only qualified cells needs none, so a single-sheet book's auto-select is not
   * announced for them.
   */
  def usesDefaultSheet: Boolean = this match
    // #952: whether a batch uses the default sheet depends on its ops; the batch announces it
    // itself once they are parsed (BatchParser.usesDefaultSheet)
    case _: Batch => false
    case i: Import => i.newSheet.isEmpty
    case i: ImportMarkdown => i.newSheet.isEmpty
    case Eval(formula, None, overrides) =>
      overrides.nonEmpty || FormulaParser
        .parse(formula)
        .toOption
        .forall(DependencyGraph.containsUnqualifiedCellReferences)
    case _ =>
      takesSheet && (targetRefs.isEmpty || targetRefs.exists(ref =>
        RefType.parse(ref).toOption.exists {
          case RefType.Cell(_) | RefType.Range(_) => true
          case _ => false
        }
      ))

  /**
   * The subcommand path as typed, joined by a space (`"sheets hide"`, `"cf add"`): the `verb` of
   * the `--json` envelope (ADR-017 §2.4). `sheets list` and the bare `sheets` are both `"sheets"`.
   */
  def verb: String = this match
    case Sheets(SheetsAction.List(_)) => "sheets"
    case Sheets(SheetsAction.Hide(_, _)) => "sheets hide"
    case Sheets(SheetsAction.Show(_)) => "sheets show"
    case Names => "names"
    case Name(NameAction.Add(_, _)) => "name add"
    case Name(NameAction.Remove(_)) => "name rm"
    case Bounds(_) => "bounds"
    case _: View => "view"
    case Cell(_, _) => "cell"
    case Search(_, _, _, _) => "search"
    case Stats(_) => "stats"
    case _: Filter => "filter"
    case Describe(_) => "describe"
    case Audit(_, _) => "audit"
    case Deps(_, _, _, _) => "deps"
    case Eval(_, _, _) => "eval"
    case EvalArray(_, _, _) => "evala"
    case _: Put => "put"
    case PutFormula(_, _, _) => "putf"
    case _: Style => "style"
    case _: RowOp => "row"
    case _: ColOp => "col"
    case GroupRows(_, _, _) => "group-rows"
    case GroupCols(_, _, _) => "group-cols"
    case UngroupRows(_) => "ungroup-rows"
    case UngroupCols(_) => "ungroup-cols"
    case _: Batch => "batch"
    case Recalc(_, _) => "recalc"
    case _: Import => "import"
    case _: ImportMarkdown => "import-md"
    case AddSheet(_, _, _) => "add-sheet"
    case RemoveSheet(_) => "remove-sheet"
    case RenameSheet(_, _) => "rename-sheet"
    case MoveSheet(_, _, _, _) => "move-sheet"
    case CopySheet(_, _, _) => "copy-sheet"
    case Merge(_) => "merge"
    case Unmerge(_) => "unmerge"
    case AddComment(_, _, _) => "comment"
    case RemoveComment(_) => "remove-comment"
    case Clear(_, _, _, _) => "clear"
    case Fill(_, _, _) => "fill"
    case AutoFit(_) => "autofit"
    case Sort(_, _, _) => "sort"
    case Freeze(_) => "freeze"
    case Unfreeze => "unfreeze"
    case SheetViewOp(_, _, _) => "sheet-view"
    case TabColorOp(_, _) => "tab-color"
    case AutoFilterOp(_, _) => "autofilter"
    case _: PageSetupOp => "page-setup"
    case _: HeaderFooterOp => "header-footer"
    case _: CfAdd => "cf add"
    case CfList => "cf list"
    case _: ChartAdd => "chart add"
    case AddImage(_, _, _) => "add-image"
    case Copy(_, _, _) => "copy"
    case InsertRows(_, _, _) => "insert-rows"
    case DeleteRows(_, _) => "delete-rows"
    case InsertColumns(_, _, _) => "insert-cols"
    case DeleteColumns(_, _) => "delete-cols"
    case Diff(_, _, _, _) => "diff"
    case Lint(_) => "lint"

object CliCommand:

  /**
   * ADR-017 §2.4: the payload format of a pass-through verb when no `--format` was given — its JSON
   * shape under `--json`, so `data` is structured rather than a table inside `data.text`, and its
   * text default otherwise. An explicit `--format` always wins: `--json view --format csv` still
   * rides as `data.text`.
   */
  def viewFormat(chosen: Option[ViewFormat], mode: OutputMode): ViewFormat =
    chosen.getOrElse(byMode(mode, ViewFormat.Json, ViewFormat.Markdown))

  /** [[viewFormat]] for `filter`. */
  def filterFormat(chosen: Option[FilterFormat], mode: OutputMode): FilterFormat =
    chosen.getOrElse(byMode(mode, FilterFormat.Json, FilterFormat.Markdown))

  /** [[viewFormat]] for `diff`. */
  def diffFormat(chosen: Option[DiffFormat], mode: OutputMode): DiffFormat =
    chosen.getOrElse(byMode(mode, DiffFormat.Json, DiffFormat.Markdown))

  /** [[viewFormat]] for `lint`. */
  def lintFormat(chosen: Option[LintFormat], mode: OutputMode): LintFormat =
    chosen.getOrElse(byMode(mode, LintFormat.Json, LintFormat.Text))

  private def byMode[A](mode: OutputMode, json: A, text: A): A = mode match
    case OutputMode.Json => json
    case OutputMode.Text => text

/** Fill direction for the fill command */
enum FillDirection derives CanEqual:
  case Down // Fill downward (default)
  case Right // Fill rightward

/** Output format for the diff command */
enum DiffFormat derives CanEqual:
  case Markdown // Human-readable, grouped by sheet (default)
  case Json // Stable machine-readable schema

/** Output format for the lint command */
enum LintFormat derives CanEqual:
  case Text // Human-readable findings list (default)
  case Json // Stable machine-readable schema

/** Output format for the filter command */
enum FilterFormat derives CanEqual:
  case Markdown // Table with Row column (default)
  case Csv // RFC 4180 with a label header line
  case Json // Array of {row, cells} objects with typed values

/** Sort direction for the sort command */
enum SortDirection derives CanEqual:
  case Ascending
  case Descending

/** Sort mode for the sort command */
enum SortMode derives CanEqual:
  case Alphanumeric // Case-insensitive string comparison (default)
  case Numeric // Force numeric comparison

/** Sort key specifying column, direction, and mode */
final case class SortKey(column: String, direction: SortDirection, mode: SortMode) derives CanEqual
