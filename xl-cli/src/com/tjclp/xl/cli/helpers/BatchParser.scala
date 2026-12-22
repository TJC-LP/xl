package com.tjclp.xl.cli.helpers

import cats.effect.{IO, Resource}
import cats.syntax.all.*
import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, CellRange, Column, RefType, Row, SheetName}
import com.tjclp.xl.cells.{CellValue, Comment}
import com.tjclp.xl.cli.CliIO
import com.tjclp.xl.cli.batch.{FormatHint, OpRegistry, OpSpec, ScopedOp}
import com.tjclp.xl.cli.commands.{SheetCommands, WriteCommands}
import com.tjclp.xl.cli.contract.{
  CliError,
  CliException,
  ErrorCode,
  Location,
  OffGridHit,
  Warning,
  WarningCode
}
import com.tjclp.xl.formatted.{Formatted, FormattedParsers}
import com.tjclp.xl.formula.{
  FormulaParser,
  FormulaPrinter,
  FormulaShifter,
  ParseError,
  SheetEvaluator,
  TExpr
}
import com.tjclp.xl.formula.Clock
import com.tjclp.xl.formula.eval.{
  CellMover,
  DynamicArrayAuthoring,
  ImplicitIntersection,
  StructuralEditor
}
import com.tjclp.xl.formula.printer.FormulaOps
import com.tjclp.xl.sheets.SheetEdits
import com.tjclp.xl.ops.{Edit, OffGridRef}
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.numfmt.NumFmt
import com.tjclp.xl.text.Suggest

/**
 * Batch operation parsing and execution for CLI.
 *
 * Handles parsing JSON batch input and applying operations to workbooks. Uses uPickle for robust
 * JSON parsing that handles all edge cases (nested braces, escaping, unicode).
 */
object BatchParser:

  /**
   * Style properties for batch style operations.
   *
   * All fields are optional - only specified properties are applied. When `replace` is false
   * (default), styles are merged with existing cell styles.
   */
  final case class StyleProps(
    bold: Boolean = false,
    italic: Boolean = false,
    underline: Boolean = false,
    bg: Option[String] = None,
    fg: Option[String] = None,
    fontSize: Option[Double] = None,
    fontName: Option[String] = None,
    align: Option[String] = None,
    valign: Option[String] = None,
    wrap: Boolean = false,
    numFormat: Option[String] = None,
    border: Option[String] = None,
    borderTop: Option[String] = None,
    borderRight: Option[String] = None,
    borderBottom: Option[String] = None,
    borderLeft: Option[String] = None,
    borderColor: Option[String] = None,
    replace: Boolean = false,
    indent: Option[Int] = None
  )

  /**
   * Parsed value with optional explicit format.
   *
   * Used for typed JSON values (native numbers, booleans) and smart-detected strings (currency,
   * percent, dates).
   */
  final case class ParsedValue(cellValue: CellValue, format: Option[NumFmt])

  /** Sheet selection belongs to ScopedOp until the batch runs, including earlier renames. */
  type StructuralEdit = Edit.InsertRows | Edit.DeleteRows | Edit.InsertCols | Edit.DeleteCols

  /**
   * Batch operation ADT.
   */
  enum BatchOp:
    /** Put a single value to a cell with optional format */
    case Put(ref: String, value: CellValue, format: Option[NumFmt])

    /**
     * Put a formula to a single cell with optional number format (GH-356). `array` (GH-714) writes
     * an Excel 365 dynamic-array anchor at `ref` instead of a plain (legacy) formula.
     */
    case PutFormula(
      ref: String,
      formula: String,
      format: Option[NumFmt] = None,
      array: Boolean = false
    )

    /** Put a formula to a range with dragging (from anchor cell) */
    case PutFormulaDragging(
      range: String,
      formula: String,
      from: String,
      format: Option[NumFmt] = None
    )

    /** Put explicit formulas to a range (no dragging) */
    case PutFormulas(range: String, formulas: Vector[String], format: Option[NumFmt] = None)

    /** Put explicit values to a range (row-major order) */
    case PutValues(range: String, values: Vector[ParsedValue])
    case Style(range: String, props: StyleProps)
    case Merge(range: String)
    case Unmerge(range: String)
    case ColWidth(col: String, width: Double)
    case RowHeight(row: Int, height: Double)
    case AddComment(ref: String, text: String, author: Option[String])
    case RemoveComment(ref: String)
    case Clear(range: String, all: Boolean, styles: Boolean, comments: Boolean)
    case ColHide(col: String)
    case ColShow(col: String)
    case RowHide(row: Int)
    case RowShow(row: Int)
    // Row/column outline grouping (GH-421)
    case GroupRows(rows: String, level: Int, collapsed: Boolean)
    case GroupCols(cols: String, level: Int, collapsed: Boolean)
    case UngroupRows(rows: String)
    case UngroupCols(cols: String)
    case Structural(edit: StructuralEdit)
    case AutoFit(columns: Option[String])
    case AddSheet(name: String, after: Option[String])
    case RenameSheet(from: String, to: String)
    // Defined names (GH-462): the twins of `name add` / `name rm`. `scope` is the sheet the name
    // is local to — EditSchema's define-name / remove-name field shape, so the #583 collapse onto
    // `Edit.DefineName` / `Edit.RemoveName` is mechanical.
    case DefineName(name: String, refersTo: String, scope: Option[String])
    case RemoveName(name: String, scope: Option[String])
    case Freeze(ref: String)
    case Unfreeze
    case CopyRange(source: String, target: String, valuesOnly: Boolean)
    case Hyperlink(ref: String, target: Option[String]) // GH-235: target None clears
    // Chart authoring (GH-407): mirrors the `chart add` CLI params
    case AddChart(
      chartType: String, // column | bar | line | pie
      grouping: Option[String], // clustered | stacked | percent-stacked (column/bar only)
      data: String, // values range (qualified accepted)
      categories: Option[String], // categories vector
      seriesNames: Option[String], // comma-separated literal names, positional
      seriesColors: Option[String], // comma-separated colors, positional
      title: Option[String],
      legend: Option[String], // right | left | top | bottom | top-right | none
      at: String // placement: range or single cell
    )
    // Sheet appearance & print setup (GH-358)
    case SetSheetView(gridlines: Option[Boolean], zoom: Option[Int], tabSelected: Option[Boolean])
    case SetTabColor(color: Option[String], clear: Boolean)
    // Sheet-level autoFilter authoring (GH-432); range accepts qualified refs
    case SetAutoFilter(range: Option[String], clear: Boolean)
    case SetPageSetup(
      orientation: Option[String],
      scale: Option[Int],
      fitToWidth: Option[Int],
      fitToHeight: Option[Int],
      fitToPage: Option[Boolean]
    )
    case SetHeaderFooter(
      oddHeader: Option[String],
      oddFooter: Option[String],
      evenHeader: Option[String],
      evenFooter: Option[String],
      firstHeader: Option[String],
      firstFooter: Option[String],
      differentOddEven: Boolean,
      differentFirst: Boolean
    )
    // Conditional formatting (GH-324): rule is the cf add colon DSL, flags build the dxf
    case AddConditionalFormat(
      range: String,
      rule: String,
      bold: Boolean,
      italic: Boolean,
      underline: Boolean,
      strike: Boolean,
      bg: Option[String],
      fg: Option[String]
    )

  /**
   * Result of batch parsing with optional warnings.
   *
   * @param ops
   *   Parsed batch operations
   * @param warnings
   *   Non-fatal conditions (ADR-017 §2.3): `UNKNOWN_PROPERTY` for keys the op does not know,
   *   `FORMAT_HINT_IGNORED` for a `format`/`numFormat` that is neither a name nor a code. Each
   *   carries the op's 1-based index as its location and a message starting `Object N (op): …`; the
   *   run's warning sink renders them (`Warning[CODE]: …` on stderr, `warnings[]` under `--json`)
   * @param scoped
   *   The same ops with their `sheet` key, 1-based index and format hint (ADR-017 §2.6);
   *   `ops == scoped.map(_.op)` always
   */
  final case class ParseResult(
    ops: Vector[BatchOp],
    warnings: Vector[Warning],
    scoped: Vector[ScopedOp] = Vector.empty
  )

  /** Render an optional format suffix like " (Currency)" / " (#,##0.0)". */
  private def formatSuffix(fmt: Option[NumFmt]): String =
    fmt
      .map {
        case NumFmt.Custom(code) => s" ($code)"
        case f => s" ($f)"
      }
      .getOrElse("")

  /** Format a human-readable summary of batch operations. */
  def formatSummary(ops: Vector[BatchOp]): String = ops.map(summaryLine).mkString("\n")

  /**
   * The same summary for scoped ops: a line whose op carries a `sheet` key is prefixed with
   * `[sheet]`, so the summary names where the op landed; a line without one is byte-identical to
   * [[formatSummary]]'s.
   */
  def formatScopedSummary(scoped: Vector[ScopedOp]): String =
    scoped
      .map { s =>
        val line = summaryLine(s.op)
        s.sheet.fold(line)(sheet => s"  [${sheet.value}] ${line.stripPrefix("  ")}")
      }
      .mkString("\n")

  /** One two-space-indented summary line. */
  private def summaryLine(op: BatchOp): String =
    op match
      case BatchOp.Put(ref, value, fmt) =>
        s"  PUT $ref = $value${formatSuffix(fmt)}"
      case BatchOp.PutFormula(ref, formula, fmt, array) =>
        val kind = if array then " (dynamic array)" else ""
        s"  PUTF $ref = $formula$kind${formatSuffix(fmt)}"
      case BatchOp.PutFormulaDragging(range, formula, from, fmt) =>
        s"  PUTF $range = $formula (from $from)${formatSuffix(fmt)}"
      case BatchOp.PutFormulas(range, formulas, fmt) =>
        s"  PUTF $range = [${formulas.length} formulas]${formatSuffix(fmt)}"
      case BatchOp.PutValues(range, values) =>
        s"  PUT $range = [${values.length} values]"
      case BatchOp.Style(range, _) => s"  STYLE $range"
      // GH-935 review 5/6: the note the streamed batch prints for a single cell (qualified or
      // not), a no-op
      case BatchOp.Merge(range) if singleCell(range) =>
        s"  MERGE $range (a single cell: nothing to merge)"
      case BatchOp.Merge(range) => s"  MERGE $range"
      case BatchOp.Unmerge(range) => s"  UNMERGE $range"
      case BatchOp.ColWidth(col, width) => s"  COLWIDTH $col = $width"
      case BatchOp.RowHeight(row, height) => s"  ROWHEIGHT $row = $height"
      case BatchOp.AddComment(ref, text, _) => s"  COMMENT $ref = \"$text\""
      case BatchOp.RemoveComment(ref) => s"  REMOVE-COMMENT $ref"
      case BatchOp.Hyperlink(ref, target) => s"  HYPERLINK $ref = ${target.getOrElse("(clear)")}"
      case BatchOp.Clear(range, _, _, _) => s"  CLEAR $range"
      case BatchOp.ColHide(col) => s"  COL-HIDE $col"
      case BatchOp.ColShow(col) => s"  COL-SHOW $col"
      case BatchOp.RowHide(row) => s"  ROW-HIDE $row"
      case BatchOp.RowShow(row) => s"  ROW-SHOW $row"
      case BatchOp.GroupRows(rows, level, collapsed) =>
        s"  GROUP-ROWS $rows level=$level${if collapsed then " (collapsed)" else ""}"
      case BatchOp.GroupCols(cols, level, collapsed) =>
        s"  GROUP-COLS $cols level=$level${if collapsed then " (collapsed)" else ""}"
      case BatchOp.UngroupRows(rows) => s"  UNGROUP-ROWS $rows"
      case BatchOp.UngroupCols(cols) => s"  UNGROUP-COLS $cols"
      case BatchOp.Structural(Edit.InsertRows(_, at, n)) => s"  INSERT-ROWS ${at.index1} $n"
      case BatchOp.Structural(Edit.DeleteRows(_, at, n)) => s"  DELETE-ROWS ${at.index1} $n"
      case BatchOp.Structural(Edit.InsertCols(_, at, n)) => s"  INSERT-COLS ${at.toLetter} $n"
      case BatchOp.Structural(Edit.DeleteCols(_, at, n)) => s"  DELETE-COLS ${at.toLetter} $n"
      case BatchOp.AutoFit(cols) => s"  AUTOFIT ${cols.getOrElse("all")}"
      case BatchOp.AddSheet(name, _) => s"  ADD-SHEET $name"
      case BatchOp.RenameSheet(from, to) => s"  RENAME-SHEET $from -> $to"
      case BatchOp.DefineName(name, refersTo, scope) =>
        s"  DEFINE-NAME $name -> $refersTo${scope.fold("")(s => s" (scope: $s)")}"
      case BatchOp.RemoveName(name, scope) =>
        s"  REMOVE-NAME $name${scope.fold("")(s => s" (scope: $s)")}"
      case BatchOp.Freeze(ref) => s"  FREEZE $ref"
      case BatchOp.Unfreeze => "  UNFREEZE"
      case BatchOp.CopyRange(src, tgt, vo) =>
        s"  COPY $src -> $tgt${if vo then " (values-only)" else ""}"
      case BatchOp.AddChart(chartType, _, data, _, _, _, _, _, at) =>
        s"  CHART $chartType $data at $at"
      case BatchOp.SetSheetView(gridlines, zoom, tabSelected) =>
        val desc = AppearanceOps.describe(
          "gridlines" -> gridlines.map(g => if g then "on" else "off"),
          "zoom" -> zoom.map(_.toString),
          "tabSelected" -> tabSelected.map(_.toString)
        )
        s"  SHEET-VIEW $desc"
      case BatchOp.SetTabColor(color, clear) =>
        s"  TAB-COLOR ${color.getOrElse(if clear then "(clear)" else "")}"
      case BatchOp.SetAutoFilter(range, clear) =>
        s"  AUTOFILTER ${range.getOrElse(if clear then "(clear)" else "")}"
      case BatchOp.SetPageSetup(orientation, scale, fitToWidth, fitToHeight, fitToPage) =>
        val desc = AppearanceOps.describe(
          "orientation" -> orientation,
          "scale" -> scale.map(_.toString),
          "fitToWidth" -> fitToWidth.map(_.toString),
          "fitToHeight" -> fitToHeight.map(_.toString),
          "fitToPage" -> fitToPage.map(_.toString)
        )
        s"  PAGE-SETUP $desc"
      case _: BatchOp.SetHeaderFooter => "  HEADER-FOOTER"
      case BatchOp.AddConditionalFormat(range, rule, _, _, _, _, _, _) =>
        s"  CF $range $rule"

  /**
   * Read batch input from file or the process's stdin.
   *
   * @param source
   *   File path or "-" for stdin
   * @return
   *   IO containing input string
   */
  def readBatchInput(source: String): IO[String] =
    readBatchInput(source, CliIO.system.stdin)

  /**
   * Read batch input from file or the given stdin — which is consumed only when `source` is "-".
   * The CLI passes its [[CliIO]]'s stdin so the contract harness can feed `batch -` in-process.
   */
  def readBatchInput(source: String, stdin: IO[String]): IO[String] =
    if source == "-" then stdin
    else
      Resource
        .fromAutoCloseable(IO.blocking(scala.io.Source.fromFile(source)))
        .use(src => IO.blocking(src.mkString))

  /**
   * Parse batch JSON input. Expects format:
   * {{{
   * [
   *   {"op": "put", "ref": "A1", "value": "Hello"},
   *   {"op": "putf", "ref": "B1", "value": "=A1*2"}
   * ]
   * }}}
   *
   * @param input
   *   JSON string
   * @return
   *   IO containing parsed result with operations and warnings
   */
  def parseBatchOperations(input: String): IO[ParseResult] =
    IO.fromEither {
      val trimmed = input.trim
      if !trimmed.startsWith("[") then Left(notAnArray)
      else parseBatchJson(trimmed)
    }

  /**
   * Parse batch JSON using uPickle.
   *
   * Handles all JSON edge cases: nested braces, escaping, unicode, multi-line values.
   *
   * Supported operations:
   *   - `put`: {"op": "put", "ref": "A1", "value": "Hello"}
   *   - `putf`: {"op": "putf", "ref": "A1", "value": "=SUM(A1:A10)"}
   *   - `style`: {"op": "style", "range": "A1:B2", "bold": true, "bg": "#FFFF00"}
   *   - `merge`: {"op": "merge", "range": "A1:D1"}
   *   - `unmerge`: {"op": "unmerge", "range": "A1:D1"}
   *   - `colwidth`: {"op": "colwidth", "col": "A", "width": 15.5}
   *   - `rowheight`: {"op": "rowheight", "row": 1, "height": 30}
   *   - `comment`: {"op": "comment", "ref": "A1", "text": "Note", "author": "User"}
   *   - `remove-comment`: {"op": "remove-comment", "ref": "A1"}
   *   - `hyperlink`: {"op": "hyperlink", "ref": "A1", "target": "https://example.com"} (omit target
   *     to clear)
   *   - `clear`: {"op": "clear", "range": "A1:B10", "all": true}
   *   - `col-hide`: {"op": "col-hide", "col": "C"}
   *   - `col-show`: {"op": "col-show", "col": "C"}
   *   - `row-hide`: {"op": "row-hide", "row": 5}
   *   - `row-show`: {"op": "row-show", "row": 5}
   *   - `group-rows`: {"op": "group-rows", "rows": "10:20", "level": 1, "collapsed": false}
   *     (GH-421; `group-cols` takes "cols": "E:H"; `ungroup-rows`/`ungroup-cols` clear the outline
   *     level and collapse markers)
   *   - `autofit`: {"op": "autofit", "columns": "A:F"}
   *   - `add-sheet`: {"op": "add-sheet", "name": "New Sheet", "after": "Sheet1"}
   *   - `rename-sheet`: {"op": "rename-sheet", "from": "Old", "to": "New"}
   *   - `define-name`: {"op": "define-name", "name": "Tax", "refersTo": "Sheet1!$A$1", "scope":
   *     "Sheet1"} (GH-462; `scope` optional — the twin of `name add`, `-s` = scope)
   *   - `remove-name`: {"op": "remove-name", "name": "Tax", "scope": "Sheet1"} (`scope` optional)
   *   - `freeze`: {"op": "freeze", "ref": "B2"}
   *   - `unfreeze`: {"op": "unfreeze"}
   *   - `autofilter`: {"op": "autofilter", "range": "A1:M29"} (or {"op": "autofilter", "clear":
   *     true} to strip the sheet's autoFilter — GH-432)
   *   - `copy`: {"op": "copy", "source": "A1:B2", "target": "D1", "valuesOnly": false}
   *   - `chart`: {"op": "chart", "type": "column", "data": "B2:C4", "categories": "A2:A4",
   *     "seriesNames": "N,S", "seriesColors": "#307FE2,#005670", "title": "T", "legend": "right",
   *     "at": "E2:K15"} (GH-407 — mirrors `chart add`)
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  def parseBatchJson(json: String): Either[Exception, ParseResult] =
    try
      val parsed = ujson.read(json)
      val arr = parsed.arrOpt.getOrElse(throw notAnArray)

      // Collect warnings during parsing
      val warnings = scala.collection.mutable.ListBuffer[Warning]()

      val scoped = arr.value.toVector.zipWithIndex.map { case (obj, idx) =>
        val rawMap = obj.objOpt.getOrElse(
          throw invalid(idx, s"Expected JSON object, got ${obj.getClass.getSimpleName}")
        )

        val opName = rawMap
          .get("op")
          .flatMap(_.strOpt)
          .getOrElse(throw invalid(idx, "Missing or invalid 'op' field"))

        val spec = OpRegistry.find(opName).getOrElse(throw unknownOp(idx, opName))

        // Aliases and kebab/camel spellings resolve to their canonical key; unknown keys survive
        // for the warning, which the registry's field table drives instead of per-arm key sets.
        val objMap = canonicalize(rawMap, spec)
        collectUnknownPropsWarning(objMap, spec, idx).foreach(warnings += _)

        val sheet = parseSheetKey(objMap, spec, idx)

        // GH-560: an op-level `format` that parses is an Explicit hint; anything else is Inferred
        val hint =
          if objMap.get("format").flatMap(_.strOpt).flatMap(parseFormatName).isDefined then
            FormatHint.Explicit
          else FormatHint.Inferred

        val op = spec.name match
          case "put" =>
            collectFormatHintWarning(objMap, "put", idx).foreach(warnings += _)
            val ref = requireString(objMap, "ref", idx)
            rejectValueAndValues(objMap, "put", idx)
            // detect defaults to true; set to false to disable smart detection
            val detect = objMap.get("detect").flatMap(_.boolOpt).getOrElse(true)
            // Check for explicit values array first (like putf's "values" support)
            objMap.get("values") match
              case Some(arr) if arr.arrOpt.isDefined =>
                // GH-416: the op-level format threads into every element exactly as the
                // single-value arm applies it (numbers/strings get it; bool/null stay bare)
                val format = objMap.get("format").flatMap(_.strOpt).flatMap(parseFormatName)
                val values = arr.arr.toVector.zipWithIndex.map { case (v, i) =>
                  parseJsonValue(v, idx, i, detect, format)
                }
                BatchOp.PutValues(ref, values)
              case _ =>
                val parsed = parseTypedValue(objMap, idx, detect)
                BatchOp.Put(ref, parsed.cellValue, parsed.format)

          case "putf" =>
            collectFormatHintWarning(objMap, "putf", idx).foreach(warnings += _)
            val ref = requireString(objMap, "ref", idx)
            rejectValueAndValues(objMap, "putf", idx)
            // Optional number format applied to the formula cell(s) — parity with put (GH-356)
            val format = objMap.get("format").flatMap(_.strOpt).flatMap(parseFormatName)
            // GH-430: TABLE(...) is a data-table record's display text, not a writable formula;
            // #1103: a CELL with no cell reference is a file Excel will not open
            def rejectDataTable(formula: String): String =
              ValueParser.unwritableFormulaError(formula) match
                case Some(msg) => throw invalid(idx, msg)
                case None => formula
            // GH-663: the putf verb's gate, applied to every shape as the document is parsed, so
            // `--dry-run` refuses the same text the write would
            def parseable(formula: String, slot: Option[String]): String =
              val fullFormula = s"=${CellValue.canonicalFormulaText(formula)}"
              ValueParser.storedFormulaLengthError(formula).foreach { error =>
                throw unparseableFormula(idx, slot, error, fullFormula)
              }
              FormulaParser.parse(fullFormula) match
                case Right(_) => formula
                case Left(e) => throw unparseableFormula(idx, slot, e, fullFormula)
            // GH-663: the ONLY constructor of the three putf ops is this branch, so parsing here
            // is the invariant — no apply-time re-parse (PR #679 review: a second gate was
            // unreachable, cost a parse per formula, and would have reported the wrong code)
            // GH-714: `array` writes one dynamic-array anchor; its spill extent comes from
            // evaluation, so it never combines with a range, `values` or a `from` drag
            val array = objMap.get("array") match
              case None => false
              case Some(v) =>
                v.boolOpt.getOrElse(throw invalid(idx, "'array' must be true or false"))
            if array then
              if objMap.contains("values") || objMap.contains("from") then
                throw invalid(
                  idx,
                  "'array' anchors one cell: it cannot combine with 'values' or 'from' " +
                    "(the spill extent comes from evaluation)"
                )
              RefType.parse(ref) match
                case Right(RefType.Range(_)) | Right(RefType.QualifiedRange(_, _)) =>
                  throw invalid(
                    idx,
                    s"'array' anchors one cell, not a range: $ref (the spill extent comes from " +
                      "evaluation)"
                  )
                case _ => ()
            objMap.get("values") match
              case Some(arr) if arr.arrOpt.isDefined =>
                val formulas = arr.arr.toVector.zipWithIndex.map { case (v, i) =>
                  parseable(
                    rejectDataTable(
                      v.strOpt.getOrElse(
                        throw invalid(idx, s"'values[$i]' must be a string formula")
                      )
                    ),
                    Some(s"values[$i]")
                  )
                }
                BatchOp.PutFormulas(ref, formulas, format)
              case _ =>
                val formula = parseable(rejectDataTable(requireStringValue(objMap, idx)), None)
                // Check for 'from' field for formula dragging
                objMap.get("from").flatMap(_.strOpt) match
                  case Some(fromRef) => BatchOp.PutFormulaDragging(ref, formula, fromRef, format)
                  case None => BatchOp.PutFormula(ref, formula, format, array)

          case "style" =>
            collectStyleNumFmtWarning(objMap, idx).foreach(warnings += _)
            val range = requireString(objMap, "range", idx)
            val props = parseStyleProps(objMap, idx)
            BatchOp.Style(range, props)

          case "merge" =>
            val range = requireString(objMap, "range", idx)
            // #952: the no-op carries its code under --json, as the `merge` verb's does
            if singleCell(range) then
              warnings += warning(
                WarningCode.NO_CHANGE,
                idx,
                "merge",
                s"$range is a single cell: nothing to merge"
              )
            BatchOp.Merge(range)

          case "unmerge" =>
            val range = requireString(objMap, "range", idx)
            BatchOp.Unmerge(range)

          case "colwidth" =>
            val col = requireString(objMap, "col", idx)
            val width = requireNumber(objMap, "width", idx)
            BatchOp.ColWidth(col, width)

          case "rowheight" =>
            val row = requireInt(objMap, "row", idx)
            val height = requireNumber(objMap, "height", idx)
            BatchOp.RowHeight(row, height)

          case "comment" =>
            val ref = requireString(objMap, "ref", idx)
            val text = requireString(objMap, "text", idx)
            val author = objMap.get("author").flatMap(_.strOpt)
            BatchOp.AddComment(ref, text, author)

          case "remove-comment" =>
            val ref = requireString(objMap, "ref", idx)
            BatchOp.RemoveComment(ref)

          case "hyperlink" =>
            val ref = requireString(objMap, "ref", idx)
            val target = objMap.get("target").flatMap(_.strOpt)
            BatchOp.Hyperlink(ref, target)

          case "clear" =>
            val range = requireString(objMap, "range", idx)
            val all = objMap.get("all").flatMap(_.boolOpt).getOrElse(false)
            val stylesFlag = objMap.get("styles").flatMap(_.boolOpt).getOrElse(false)
            val commentsFlag = objMap.get("comments").flatMap(_.boolOpt).getOrElse(false)
            BatchOp.Clear(range, all, stylesFlag, commentsFlag)

          case "col-hide" =>
            val col = requireString(objMap, "col", idx)
            BatchOp.ColHide(col)

          case "col-show" =>
            val col = requireString(objMap, "col", idx)
            BatchOp.ColShow(col)

          case "row-hide" =>
            val row = requireInt(objMap, "row", idx)
            BatchOp.RowHide(row)

          case "row-show" =>
            val row = requireInt(objMap, "row", idx)
            BatchOp.RowShow(row)

          case "group-rows" =>
            BatchOp.GroupRows(
              rows = requireString(objMap, "rows", idx),
              level = objMap.get("level").flatMap(_.numOpt).map(_.toInt).getOrElse(1),
              collapsed = objMap.get("collapsed").flatMap(_.boolOpt).getOrElse(false)
            )

          case "group-cols" =>
            BatchOp.GroupCols(
              cols = requireString(objMap, "cols", idx),
              level = objMap.get("level").flatMap(_.numOpt).map(_.toInt).getOrElse(1),
              collapsed = objMap.get("collapsed").flatMap(_.boolOpt).getOrElse(false)
            )

          case "ungroup-rows" =>
            BatchOp.UngroupRows(requireString(objMap, "rows", idx))

          case "ungroup-cols" =>
            BatchOp.UngroupCols(requireString(objMap, "cols", idx))

          case "insert-rows" | "delete-rows" | "insert-cols" | "delete-cols" =>
            BatchOp.Structural(parseStructural(objMap, spec.name, idx))

          case "autofit" =>
            val columns = objMap.get("columns").flatMap(_.strOpt)
            BatchOp.AutoFit(columns)

          case "add-sheet" =>
            val name = requireString(objMap, "name", idx)
            val after = objMap.get("after").flatMap(_.strOpt)
            BatchOp.AddSheet(name, after)

          case "rename-sheet" =>
            val from = requireString(objMap, "from", idx)
            val to = requireString(objMap, "to", idx)
            BatchOp.RenameSheet(from, to)

          case "define-name" =>
            BatchOp.DefineName(
              requireString(objMap, "name", idx),
              requireString(objMap, "refersTo", idx),
              objMap.get("scope").flatMap(_.strOpt)
            )

          case "remove-name" =>
            BatchOp.RemoveName(
              requireString(objMap, "name", idx),
              objMap.get("scope").flatMap(_.strOpt)
            )

          case "freeze" =>
            val ref = requireString(objMap, "ref", idx)
            BatchOp.Freeze(ref)

          case "unfreeze" =>
            BatchOp.Unfreeze

          case "copy" =>
            val source = requireString(objMap, "source", idx)
            val target = requireString(objMap, "target", idx)
            val valuesOnly = objMap.get("valuesOnly").flatMap(_.boolOpt).getOrElse(false)
            BatchOp.CopyRange(source, target, valuesOnly)

          case "chart" =>
            BatchOp.AddChart(
              chartType = requireString(objMap, "type", idx),
              grouping = objMap.get("grouping").flatMap(_.strOpt),
              data = requireString(objMap, "data", idx),
              categories = objMap.get("categories").flatMap(_.strOpt),
              seriesNames = objMap.get("seriesNames").flatMap(_.strOpt),
              seriesColors = objMap.get("seriesColors").flatMap(_.strOpt),
              title = objMap.get("title").flatMap(_.strOpt),
              legend = objMap.get("legend").flatMap(_.strOpt),
              at = requireString(objMap, "at", idx)
            )

          case "sheet-view" =>
            BatchOp.SetSheetView(
              gridlines = objMap.get("gridlines").flatMap(_.boolOpt),
              zoom = objMap.get("zoom").flatMap(_.numOpt).map(_.toInt),
              tabSelected = objMap.get("tabSelected").flatMap(_.boolOpt)
            )

          case "tab-color" =>
            BatchOp.SetTabColor(
              color = objMap.get("color").flatMap(_.strOpt),
              clear = objMap.get("clear").flatMap(_.boolOpt).getOrElse(false)
            )

          case "autofilter" =>
            BatchOp.SetAutoFilter(
              range = objMap.get("range").flatMap(_.strOpt),
              clear = objMap.get("clear").flatMap(_.boolOpt).getOrElse(false)
            )

          case "page-setup" =>
            BatchOp.SetPageSetup(
              orientation = objMap.get("orientation").flatMap(_.strOpt),
              scale = objMap.get("scale").flatMap(_.numOpt).map(_.toInt),
              fitToWidth = objMap.get("fitToWidth").flatMap(_.numOpt).map(_.toInt),
              fitToHeight = objMap.get("fitToHeight").flatMap(_.numOpt).map(_.toInt),
              fitToPage = objMap.get("fitToPage").flatMap(_.boolOpt)
            )

          case "header-footer" =>
            BatchOp.SetHeaderFooter(
              oddHeader = objMap.get("oddHeader").flatMap(_.strOpt),
              oddFooter = objMap.get("oddFooter").flatMap(_.strOpt),
              evenHeader = objMap.get("evenHeader").flatMap(_.strOpt),
              evenFooter = objMap.get("evenFooter").flatMap(_.strOpt),
              firstHeader = objMap.get("firstHeader").flatMap(_.strOpt),
              firstFooter = objMap.get("firstFooter").flatMap(_.strOpt),
              differentOddEven = objMap.get("differentOddEven").flatMap(_.boolOpt).getOrElse(false),
              differentFirst = objMap.get("differentFirst").flatMap(_.boolOpt).getOrElse(false)
            )

          case "cf" =>
            BatchOp.AddConditionalFormat(
              range = requireString(objMap, "range", idx),
              rule = requireString(objMap, "rule", idx),
              bold = objMap.get("bold").flatMap(_.boolOpt).getOrElse(false),
              italic = objMap.get("italic").flatMap(_.boolOpt).getOrElse(false),
              underline = objMap.get("underline").flatMap(_.boolOpt).getOrElse(false),
              strike = objMap.get("strike").flatMap(_.boolOpt).getOrElse(false),
              bg = objMap.get("bg").flatMap(_.strOpt),
              fg = objMap.get("fg").flatMap(_.strOpt)
            )

          // `spec.name` is always a registered name; this arm only keeps the String match total.
          case other => throw unknownOp(idx, other)

        checkSheetAgreement(op, sheet, idx, spec.name)
        ScopedOp(op, sheet, idx + 1, hint)
      }

      Right(ParseResult(scoped.map(_.op), warnings.toVector, scoped))
    catch
      case e: ujson.ParseException =>
        Left(jsonInvalid(s"JSON parse error: ${e.getMessage}"))
      case e: ujson.IncompleteParseException =>
        Left(jsonInvalid(s"JSON parse error: ${e.getMessage}"))
      case e: upickle.core.TraceVisitor.TraceException =>
        // ujson traces the failing path (`$[0]`) and carries the real parse error as the cause
        val cause = Option(e.getCause).flatMap(c => Option(c.getMessage)).getOrElse("")
        Left(jsonInvalid(s"JSON parse error at ${e.getMessage}: $cause".stripSuffix(": ")))
      case e: Exception =>
        Left(e)

  /** Type alias for uPickle's LinkedHashMap. */
  private type ObjMap = upickle.core.LinkedHashMap[String, ujson.Value]

  // ========== Registry-backed key resolution and typed errors (ADR-017 §2.3, §2.6) ==========

  private def at(idx: Int): Option[Location] = Some(Location.none.copy(opIndex = Some(idx + 1)))

  /** A document that is not a JSON array, or not JSON at all (`BATCH_JSON_INVALID`, exit 2). */
  private def jsonInvalid(message: String): CliException =
    CliException(CliError(ErrorCode.BATCH_JSON_INVALID, message))

  private def notAnArray: CliException = jsonInvalid("Batch input must be a JSON array")

  /** A malformed op object (`BATCH_OP_INVALID`, exit 2) with the historical `Object N: …` text. */
  private def invalid(idx: Int, message: String): CliException =
    CliException(
      CliError(ErrorCode.BATCH_OP_INVALID, s"Object ${idx + 1}: $message", location = at(idx))
    )

  /** The same, naming the op: `Object N (op): …`. */
  private def invalidOp(idx: Int, opName: String, message: String): CliException =
    CliException(
      CliError(
        ErrorCode.BATCH_OP_INVALID,
        s"Object ${idx + 1} ($opName): $message",
        location = at(idx)
      )
    )

  /**
   * GH-663: a putf formula the parser rejects — `BATCH_OP_INVALID` (exit 2) carrying the verb's own
   * diagnostic ([[FormulaEcho.diagnostic]]: the formula capped at 80 characters, the caret, the
   * reason — GH-681) on its own lines under the `Object N (putf)` line, `slot` naming the element
   * of a `values` list. The block is never indented or shifted: the CLI renderer prefixes only the
   * first line (`Error: `), so any padding computed here would misplace the caret (PR #679 review).
   * An unknown function's suggestions ride as `candidates`, as the verb's do.
   */
  private def unparseableFormula(
    idx: Int,
    slot: Option[String],
    error: ParseError,
    fullFormula: String
  ): CliException =
    val prefix = s"Object ${idx + 1} (putf)${slot.fold("")(" " + _)}: "
    val diagnostic = WriteCommands.unparseableFormula(error, fullFormula, prefix)
    val candidates = error match
      case ParseError.UnknownFunction(_, _, suggestions) => suggestions.toVector
      case _ => Vector.empty
    CliException(
      CliError(
        ErrorCode.BATCH_OP_INVALID,
        diagnostic,
        candidates = candidates,
        location = at(idx)
      )
    )

  /**
   * `value` and `values` are the schema's `oneOf` for put and putf (ADR-017 §2.6): an op carrying
   * both is malformed, and the parser refuses it as the schema does rather than silently preferring
   * one — with `formula` already canonicalised to `value`, a `{"formula": …, "values": […]}` lands
   * here too.
   */
  private def rejectValueAndValues(objMap: ObjMap, opName: String, idx: Int): Unit =
    if objMap.contains("value") && objMap.contains("values") then
      throw invalidOp(idx, opName, "give value or values, not both")

  /**
   * `BATCH_OP_UNKNOWN` (exit 2): the historical text — the valid names in their historical order —
   * with `Did you mean: …` appended when a registered name is within edit distance.
   */
  private def unknownOp(idx: Int, name: String): CliException =
    val valid = OpRegistry.all.map(_.name)
    val candidates = Suggest.closest(name, valid)
    val base = s"Object ${idx + 1}: Unknown operation '$name'. Valid: ${valid.mkString(", ")}"
    val message =
      if candidates.isEmpty then base else s"$base. Did you mean: ${candidates.mkString(", ")}?"
    CliException(
      CliError(ErrorCode.BATCH_OP_UNKNOWN, message, candidates = candidates, location = at(idx))
    )

  /**
   * Rewrite alias and kebab/camel keys to the spec's canonical names. The canonical key wins when
   * it and an alias are both present; among aliases the first wins; unknown keys survive so the
   * warning can name them.
   */
  private def canonicalize(objMap: ObjMap, spec: OpSpec): ObjMap =
    val entries = objMap.toVector
    val canonicalPresent = entries.map(_._1).filter(k => spec.canonicalName(k).contains(k)).toSet
    def shadowedAlias(key: String): Boolean =
      spec.canonicalName(key).exists(c => c != key && canonicalPresent.contains(c))
    val rewritten = entries.collect {
      case (key, value) if !shadowedAlias(key) => spec.canonicalName(key).getOrElse(key) -> value
    }
    ujson.Obj.from(rewritten.distinctBy(_._1)).value

  /** The op's `sheet` key as a validated name; None when absent or the op is not sheet-scoped. */
  private def parseSheetKey(objMap: ObjMap, spec: OpSpec, idx: Int): Option[SheetName] =
    objMap.get("sheet").filter(_ => spec.sheetScoped).map { value =>
      val name = value.strOpt.getOrElse(throw invalid(idx, "'sheet' must be a string"))
      SheetName(name) match
        case Right(sheetName) => sheetName
        case Left(reason) => throw invalid(idx, s"invalid 'sheet' '$name': $reason")
    }

  /**
   * A target ref qualified with a sheet other than the op's `sheet` key is a contradiction, refused
   * at parse time (ADR-017 §2.5: qualified ref > `sheet` > default — they may not disagree). The
   * rule is [[Resolve.opSheetAgreement]]'s; this only feeds it each target ref.
   */
  private def checkSheetAgreement(
    op: BatchOp,
    sheet: Option[SheetName],
    idx: Int,
    opName: String
  ): Unit =
    OpRegistry.targetRefs(op).foreach { refStr =>
      Resolve
        .opSheetAgreement(
          idx + 1,
          opName,
          s"ref '$refStr'",
          OpRegistry.qualifiedSheet(refStr),
          sheet
        )
        .left
        .foreach(error => throw CliException(error))
    }

  /** A parse warning located at the op: `Object N (op): <text>`. */
  /**
   * #952: whether any op of the batch can land on the run's default sheet (THE sheet rule's steps
   * 2–3), so a single-sheet book's auto-select is announced only then: an op with no `sheet` key
   * that is not a workbook op (`add-sheet`, `rename-sheet`, `define-name`, `remove-name` — a name's
   * `scope` is its own key) and that has an unqualified target, or none at all (`colwidth`,
   * `unfreeze`, …). `copy` and `chart` judge each of their sides.
   */
  def usesDefaultSheet(scoped: Vector[ScopedOp]): Boolean =
    // #952 review: any ref that names no sheet lands on the default one, whole columns and rows
    // (`A:A`, `3:3`) included
    def unqualified(ref: String): Boolean = OpRegistry.qualifiedSheet(ref).isEmpty
    scoped.exists { s =>
      s.sheet.isEmpty && (s.op match
        case _: BatchOp.AddSheet | _: BatchOp.RenameSheet | _: BatchOp.DefineName |
            _: BatchOp.RemoveName =>
          false
        case BatchOp.CopyRange(source, target, _) => unqualified(source) || unqualified(target)
        case c: BatchOp.AddChart =>
          (c.data :: c.at :: c.categories.toList).exists(unqualified)
        case op =>
          val refs = OpRegistry.targetRefs(op)
          refs.isEmpty || refs.exists(unqualified))
    }

  /** A merge range naming one cell (`A1`, `A1:A1`, qualified or not): nothing to merge. */
  private[cli] def singleCell(range: String): Boolean =
    RefType.parse(range).toOption.exists {
      case RefType.Cell(_) | RefType.QualifiedCell(_, _) => true
      case RefType.Range(r) => r.start == r.end
      case RefType.QualifiedRange(_, r) => r.start == r.end
      case _ => false
    }

  private def warning(code: String, idx: Int, opName: String, text: String): Warning =
    Warning(code, s"Object ${idx + 1} ($opName): $text", at(idx))

  /**
   * GH-475: warn when a put/putf `format` hint is neither a known name nor an Excel format code —
   * such a string is DROPPED (a value hint must not become a garbage code), and dropping it in
   * silence is how `"curency"` shipped as General with exit 0. A non-string `format` (`1`, `true`,
   * an object) is dropped the same way and warns the same way: the schema types the key as a
   * string, so the parser must not accept it in silence either.
   */
  private def collectFormatHintWarning(
    objMap: ObjMap,
    opType: String,
    idx: Int
  ): Option[Warning] =
    val known = s"Known names: ${StyleBuilder.numFmtNames.mkString(", ")}."
    objMap.get("format").flatMap { json =>
      json.strOpt match
        case Some(s) if parseFormatName(s).isDefined => None
        case Some(s) =>
          Some(
            warning(
              WarningCode.FORMAT_HINT_IGNORED,
              idx,
              opType,
              s"format '$s' is neither a known format name nor an Excel format code — ignored. $known"
            )
          )
        case None =>
          Some(
            warning(
              WarningCode.FORMAT_HINT_IGNORED,
              idx,
              opType,
              s"format must be a string (a format name or an Excel format code), got ${ujson.write(json)} — ignored. $known"
            )
          )
    }

  /**
   * GH-475: warn when a style op's `numFormat` is neither a known name nor code-shaped. Unlike the
   * put/putf hint this one IS applied (as a custom code), so the message says so; the code is the
   * vocabulary's format-hint code all the same, because that is the condition an agent keys on.
   */
  private def collectStyleNumFmtWarning(
    objMap: ObjMap,
    idx: Int
  ): Option[Warning] =
    objMap
      .get("numFormat")
      .flatMap(_.strOpt)
      .flatMap(StyleBuilder.numFmtWarning)
      .map(w => warning(WarningCode.FORMAT_HINT_IGNORED, idx, "style", w.stripPrefix("Warning: ")))

  /**
   * Warn about keys the op's spec does not know (after alias resolution, so an alias never warns),
   * listing the canonical properties the op does accept.
   */
  private def collectUnknownPropsWarning(objMap: ObjMap, spec: OpSpec, idx: Int): Option[Warning] =
    val unknown = objMap.keys.toVector.filterNot(key => spec.canonicalName(key).isDefined)
    Option.when(unknown.nonEmpty)(
      warning(
        WarningCode.UNKNOWN_PROPERTY,
        idx,
        spec.name,
        s"unknown properties ignored: ${unknown.mkString(", ")}. " +
          s"Known: ${spec.knownProperties.mkString(", ")}"
      )
    )

  // ========== Format Name Parsing ==========

  /**
   * Parse format name string to NumFmt.
   *
   * Supports named formats (currency, percent, date, etc.) and custom Excel format codes.
   *
   * GH-475: the code test lives in [[StyleBuilder.looksLikeFormatCode]] so the put/putf `format`
   * field, the batch style op and the CLI `style` command agree on what a code is — the old inline
   * "contains # 0 @ yy mm dd hh" test silently dropped quoted-literal/semicolon codes like
   * `"Yes ";;"No "`. Strings that are neither a name nor code-shaped are still dropped here (a
   * value's format hint must not become a garbage code), but the caller warns.
   */
  private def parseFormatName(name: String): Option[NumFmt] =
    StyleBuilder
      .parseNumFmtName(name)
      .orElse(Option.when(StyleBuilder.looksLikeFormatCode(name))(NumFmt.Custom(name)))

  // ========== Typed Value Parsing ==========

  /**
   * Parse a JSON value with optional explicit format.
   *
   * Handles:
   *   - Native JSON numbers → Number CellValue
   *   - Native JSON booleans → Bool CellValue
   *   - JSON null → Empty CellValue
   *   - Strings with explicit format → parsed according to format
   *   - Strings without format → smart detection (currency, percent, date, number, text)
   *
   * @param detect
   *   If true (default), auto-detect currency/percent/date from strings. If false, treat strings as
   *   plain text unless explicit format is provided.
   */
  private def parseTypedValue(objMap: ObjMap, idx: Int, detect: Boolean = true): ParsedValue =
    val explicitFormat = objMap.get("format").flatMap(_.strOpt).flatMap(parseFormatName)

    objMap
      .get("value")
      .map { json =>
        // Handle native JSON types
        json.numOpt match
          case Some(num) =>
            // Native JSON number - use explicit format if provided
            ParsedValue(CellValue.Number(BigDecimal(num)), explicitFormat)
          case None =>
            json.boolOpt match
              case Some(b) =>
                // Native JSON boolean
                ParsedValue(CellValue.Bool(b), None)
              case None =>
                if json.isNull then
                  // JSON null → Empty
                  ParsedValue(CellValue.Empty, None)
                else
                  json.strOpt match
                    case Some(s) =>
                      // String value - use explicit format or smart detection
                      parseStringValue(s, explicitFormat, idx, detect)
                    case None =>
                      throw invalid(idx, "'value' must be string, number, boolean, or null")
      }
      .getOrElse(throw invalid(idx, "Missing 'value' field"))

  /**
   * Parse a string value with optional explicit format.
   *
   * With explicit format: parse according to format (currency strings become numbers, etc.) Without
   * explicit format: smart detection for currency, percent, dates (if detect=true).
   *
   * @param detect
   *   If true, auto-detect currency/percent/date patterns. If false, treat as plain text.
   */
  private def parseStringValue(
    s: String,
    explicitFormat: Option[NumFmt],
    idx: Int,
    detect: Boolean = true
  ): ParsedValue =
    explicitFormat match
      case Some(fmt) =>
        // Explicit format - parse string to appropriate type
        fmt match
          case NumFmt.Currency =>
            FormattedParsers
              .parseMoney(s)
              .orElse(FormattedParsers.parseAccounting(s))
              .map(f => ParsedValue(f.value, Some(f.numFmt)))
              .getOrElse {
                // If string doesn't parse as money, try as number with currency format
                scala.util
                  .Try(BigDecimal(s))
                  .toOption
                  .map(n => ParsedValue(CellValue.Number(n), Some(fmt)))
                  .getOrElse(ParsedValue(CellValue.Text(s), Some(fmt)))
              }
          case NumFmt.Percent | NumFmt.PercentDecimal =>
            FormattedParsers
              .parsePercent(s)
              .map(f => ParsedValue(f.value, Some(fmt)))
              .getOrElse {
                // Try as plain number (user wants percent display)
                scala.util
                  .Try(BigDecimal(s))
                  .toOption
                  .map(n => ParsedValue(CellValue.Number(n), Some(fmt)))
                  .getOrElse(ParsedValue(CellValue.Text(s), Some(fmt)))
              }
          case NumFmt.Date | NumFmt.DateTime | NumFmt.Time =>
            FormattedParsers.parseDate(s) match
              case Right(f) => ParsedValue(f.value, Some(fmt))
              case Left(error) =>
                throw invalid(
                  idx,
                  s"value '$s' is invalid for explicit format '$fmt': ${error.message}"
                )
          case NumFmt.Integer | NumFmt.Decimal | NumFmt.General =>
            // Try to parse as number
            scala.util
              .Try(BigDecimal(s))
              .toOption
              .map(n => ParsedValue(CellValue.Number(n), Some(fmt)))
              .getOrElse(ParsedValue(CellValue.Text(s), Some(fmt)))
          case _ =>
            // Custom format - try number; a date/time code (m/d, yyyy-mm-dd) also reads a date
            // string as a date, as the Date branch does (GH-999); else text
            val asDate = fmt match
              case NumFmt.Custom(code) if StyleBuilder.isDateFormatCode(code) =>
                FormattedParsers.parseDate(s).toOption.map(f => ParsedValue(f.value, Some(fmt)))
              case _ => None
            scala.util
              .Try(BigDecimal(s))
              .toOption
              .map(n => ParsedValue(CellValue.Number(n), Some(fmt)))
              .orElse(asDate)
              .getOrElse(ParsedValue(CellValue.Text(s), Some(fmt)))

      case None =>
        // No explicit format
        if detect then
          // Smart detection enabled - detect currency, percent, dates
          detectAndParse(s)
        else
          // Smart detection disabled - treat as plain text
          ParsedValue(CellValue.Text(s), None)

  /**
   * Smart detection for string values without explicit format.
   *
   * Detects:
   *   - Currency: $1,234.56 or ($1,234.56)
   *   - Percent: 59.4%
   *   - ISO Date: 2025-11-10
   *   - Number: 123.45
   *   - Boolean: true/false
   *   - Text: everything else
   */
  private def detectAndParse(s: String): ParsedValue =
    // Delegates to the core's total detection (one source of truth); the CLI adds JSON-specific
    // quote-stripping for text results and maps NumFmt.General to "no explicit format".
    FormattedParsers.detect(s) match
      case Formatted(CellValue.Text(_), _) =>
        val trimmed = s.trim
        val text =
          if trimmed.startsWith("\"") && trimmed.endsWith("\"") then trimmed.drop(1).dropRight(1)
          else s
        ParsedValue(CellValue.Text(text), None)
      case Formatted(value, NumFmt.General) => ParsedValue(value, None)
      case Formatted(value, numFmt) => ParsedValue(value, Some(numFmt))

  /**
   * Parse a single JSON value element (from a "values" array).
   *
   * Handles native JSON types and smart string detection, mirroring parseTypedValue but operating
   * on a bare ujson.Value instead of an ObjMap with a "value" key. The op-level explicit format
   * follows single-put semantics (GH-416): numbers carry it directly, strings are parsed according
   * to it, booleans and nulls never take a format.
   */
  private def parseJsonValue(
    json: ujson.Value,
    objIdx: Int,
    elemIdx: Int,
    detect: Boolean,
    explicitFormat: Option[NumFmt]
  ): ParsedValue =
    json.numOpt match
      case Some(num) =>
        ParsedValue(CellValue.Number(BigDecimal(num)), explicitFormat)
      case None =>
        json.boolOpt match
          case Some(b) => ParsedValue(CellValue.Bool(b), None)
          case None =>
            if json.isNull then ParsedValue(CellValue.Empty, None)
            else
              json.strOpt match
                case Some(s) =>
                  parseStringValue(s, explicitFormat, objIdx, detect)
                case None =>
                  throw invalid(
                    objIdx,
                    s"'values[$elemIdx]' must be string, number, boolean, or null"
                  )

  /** Extract required string field from JSON object. */
  private def requireString(objMap: ObjMap, field: String, idx: Int): String =
    objMap
      .get(field)
      .flatMap(_.strOpt)
      .getOrElse(throw invalid(idx, s"Missing or invalid '$field' field"))

  /** A fractional or out-of-grid coordinate must never be truncated into a different edit. */
  private def parseStructural(obj: ObjMap, name: String, idx: Int): StructuralEdit =
    def positive(key: String, max: Int): Int =
      obj
        .get(key)
        .flatMap(_.numOpt)
        .filter(n => n.isValidInt && n > 0 && n <= max)
        .map(_.toInt)
        .getOrElse(throw invalidOp(idx, name, s"'$key' must be an integer from 1 to $max"))
    def count(max: Int): Int = if obj.contains("count") then positive("count", max) else 1
    if name.endsWith("-rows") then
      val at = Row.from1(positive("at", Row.MaxIndex0 + 1))
      val n = count(Row.MaxIndex0 + 1)
      if name == "insert-rows" then Edit.InsertRows(None, at, n) else Edit.DeleteRows(None, at, n)
    else
      val at = obj
        .get("at")
        .flatMap(_.strOpt)
        .map(_.trim)
        .filter(_.length <= 3)
        .flatMap(s => Column.fromLetter(s).toOption)
        .getOrElse(throw invalidOp(idx, name, "'at' must be a column letter from A to XFD"))
      val n = count(Column.MaxIndex0 + 1)
      if name == "insert-cols" then Edit.InsertCols(None, at, n) else Edit.DeleteCols(None, at, n)

  /** Extract required numeric field from JSON object. */
  private def requireNumber(objMap: ObjMap, field: String, idx: Int): Double =
    objMap
      .get(field)
      .flatMap(_.numOpt)
      .getOrElse(throw invalid(idx, s"Missing or invalid '$field' field (expected number)"))

  /** Extract required integer field from JSON object. */
  private def requireInt(objMap: ObjMap, field: String, idx: Int): Int =
    objMap
      .get(field)
      .flatMap(_.numOpt)
      .map(_.toInt)
      .getOrElse(throw invalid(idx, s"Missing or invalid '$field' field (expected integer)"))

  /**
   * Extract value field as string (for formulas). `formula` is an alias of `value`, so after
   * [[canonicalize]] only the canonical key is present.
   */
  private def requireStringValue(objMap: ObjMap, idx: Int): String =
    objMap
      .get("value")
      .map {
        case v if v.strOpt.isDefined => v.str
        case v if v.numOpt.isDefined => v.num.toString
        case v if v.boolOpt.isDefined => v.bool.toString
        case v if v.isNull => ""
        case _ => throw invalid(idx, "Unsupported value type for 'value'")
      }
      .getOrElse(throw invalid(idx, "Missing 'value' (or 'formula') field"))

  /** Parse style properties from JSON object. */
  private def parseStyleProps(objMap: ObjMap, idx: Int): StyleProps =
    StyleProps(
      bold = objMap.get("bold").flatMap(_.boolOpt).getOrElse(false),
      italic = objMap.get("italic").flatMap(_.boolOpt).getOrElse(false),
      underline = objMap.get("underline").flatMap(_.boolOpt).getOrElse(false),
      bg = objMap.get("bg").flatMap(_.strOpt),
      fg = objMap.get("fg").flatMap(_.strOpt),
      fontSize = objMap.get("fontSize").flatMap(_.numOpt),
      fontName = objMap.get("fontName").flatMap(_.strOpt),
      align = objMap.get("align").flatMap(_.strOpt),
      valign = objMap.get("valign").flatMap(_.strOpt),
      wrap = objMap.get("wrap").flatMap(_.boolOpt).getOrElse(false),
      indent = objMap.get("indent").map { value =>
        value.numOpt
          .filter(_.isValidInt)
          .map(_.toInt)
          .filter(StyleBuilder.validIndent)
          .getOrElse(
            throw invalidOp(
              idx,
              "style",
              s"'indent' must be an integer from 0 to ${StyleBuilder.maxIndent}"
            )
          )
      },
      numFormat = objMap.get("numFormat").flatMap(_.strOpt),
      border = objMap.get("border").flatMap(_.strOpt),
      borderTop = objMap.get("borderTop").flatMap(_.strOpt),
      borderRight = objMap.get("borderRight").flatMap(_.strOpt),
      borderBottom = objMap.get("borderBottom").flatMap(_.strOpt),
      borderLeft = objMap.get("borderLeft").flatMap(_.strOpt),
      borderColor = objMap.get("borderColor").flatMap(_.strOpt),
      replace = objMap.get("replace").flatMap(_.boolOpt).getOrElse(false)
    )

  /**
   * Apply batch operations to a workbook.
   *
   * Operations are applied **in order** for deterministic results. This ensures that sequences like
   * put → style → merge work correctly.
   *
   * @param wb
   *   Workbook to modify
   * @param defaultSheetOpt
   *   Default sheet for unqualified refs
   * @param ops
   *   Operations to apply
   * @param recalcDependents
   *   GH-468: false under `--no-recalc` — the only op that recalculates while applying is `copy`
   *   (its target-sheet dependents), and it must leave every cache alone too.
   * @return
   *   IO containing updated workbook
   */
  def applyBatchOperations(
    wb: Workbook,
    defaultSheetOpt: Option[Sheet],
    ops: Vector[BatchOp],
    recalcDependents: Boolean = true
  ): IO[Workbook] =
    applyScoped(
      wb,
      defaultSheetOpt,
      ops.zipWithIndex.map((op, i) => ScopedOp(op, None, i + 1)),
      recalcDependents
    )

  /**
   * Apply scoped operations in order (ADR-017 §2.6). The sheet for an op is: a sheet-qualified ref
   * (each applier honours it) > the op's `sheet` key > the batch default; a `rename-sheet` of the
   * default retargets the ops after it. Every failure is `BATCH_OP_FAILED` (exit 3) naming the op's
   * 1-based index and op name, with the cause's own text as a suffix.
   */
  def applyScoped(
    wb: Workbook,
    defaultSheetOpt: Option[Sheet],
    scoped: Vector[ScopedOp],
    recalcDependents: Boolean = true
  ): IO[Workbook] =
    applyScopedReporting(wb, defaultSheetOpt, scoped, recalcDependents).map(_._1)

  /**
   * GH-628: [[applyScoped]], also reporting every cell a `putf … from` drag or a `copy` wrote
   * `#REF!` into for a reference that left the grid — the batch verb's `OFF_GRID_REF` warning and
   * `--strict` reason — and (GH-714) every live spill a contents `clear` left in place, for its
   * `SPILL_CELLS_SKIPPED` warning.
   */
  def applyScopedReporting(
    wb: Workbook,
    defaultSheetOpt: Option[Sheet],
    scoped: Vector[ScopedOp],
    recalcDependents: Boolean = true,
    scanSpills: Sheet => Vector[DynamicArrayAuthoring.Spill] = DynamicArrayAuthoring.spillsOf,
    clock: Clock = Clock.system
  ): IO[(Workbook, Vector[OffGridHit], Vector[(SheetName, DynamicArrayAuthoring.KeptSpill)])] =
    val start = (
      wb,
      defaultSheetOpt.map(_.name),
      Vector.empty[OffGridHit],
      SpillIndex.empty,
      Vector.empty[(SheetName, DynamicArrayAuthoring.KeptSpill)]
    )
    scoped
      .foldLeft(IO.pure(start)) { (stateIO, op) =>
        stateIO.flatMap { (currentWb, default, offGrid, spills, kept) =>
          applyOne(currentWb, default, op, recalcDependents, spills, scanSpills, clock)
            .handleErrorWith(cause => IO.raiseError(opFailed(op, cause)))
            .map { (next, hits, index, skipped) =>
              val (priorHits, priorSpills) = moveReports(currentWb, default, op, offGrid, kept)
              (
                next,
                retarget(currentWb, default, op.op),
                priorHits ++ hits,
                index,
                priorSpills ++ skipped
              )
            }
        }
      }
      .map((book, _, offGrid, _, kept) => (book, offGrid, kept))

  /** Keep warning locations in the same coordinates as the surviving writes (#583). */
  private def moveReports(
    wb: Workbook,
    default: Option[SheetName],
    scoped: ScopedOp,
    hits: Vector[OffGridHit],
    kept: Vector[(SheetName, DynamicArrayAuthoring.KeptSpill)]
  ): (Vector[OffGridHit], Vector[(SheetName, DynamicArrayAuthoring.KeptSpill)]) =
    if hits.isEmpty && kept.isEmpty then (hits, kept)
    else
      scoped.op match
        case BatchOp.RenameSheet(from, to) =>
          (SheetName(from).toOption.map(tab(wb, _)), SheetName(to).toOption) match
            case (Some(old), Some(name)) =>
              (
                hits.map(h => if h.sheet == old.value then h.copy(sheet = name.value) else h),
                kept.map((s, k) => (if s == old then name else s) -> k)
              )
            case _ => (hits, kept)
        case BatchOp.Structural(edit) =>
          val target = opSheet(wb, default, scoped).toOption.flatten.map(tab(wb, _))
          def move(cell: ARef): Option[ARef] =
            shiftTarget(CellRange(cell, cell), edit, array = false).nextOption().map(_.start)
          val movedHits = hits.flatMap { h =>
            if target.exists(_.value == h.sheet) then
              move(h.cell).map(cell => h.copy(hit = h.hit.copy(cell = cell)))
            else Some(h)
          }
          val movedSpills = kept.flatMap { (sheet, k) =>
            if !target.contains(sheet) then Some(sheet -> k)
            else
              for
                anchor <- move(k.anchor)
                extent <- shiftTarget(k.extent, edit, array = true).nextOption()
                parts = k.kept.flatMap(shiftTarget(_, edit, array = false, rowMajor = false))
                if parts.nonEmpty
              yield sheet -> k.copy(anchor = anchor, extent = extent, kept = parts)
          }
          (movedHits, movedSpills)
        case _ => (hits, kept)

  /**
   * GH-714: a batch's dynamic spills by sheet ([[DynamicArrayAuthoring.spillsOf]]), so the spill
   * guard does not rescan a sheet for every op. A sheet is scanned the first time an op needs it,
   * then kept current: a plain write or contents clear removes the anchors it overwrites (it can
   * create none), an op that touches no cell value keeps the index, an op that can change the
   * anchors on its own sheets (an `"array": true` putf, a `copy`, a merge, a rename) drops just
   * those sheets, to be rescanned on next need, and any other op drops the whole index.
   */
  private type SpillIndex = Map[SheetName, Vector[DynamicArrayAuthoring.Spill]]

  private object SpillIndex:
    val empty: SpillIndex = Map.empty

  /**
   * The areas a plain write or a contents clear targets, each on its sheet (never expanded into
   * cells), and whether it is a clear; None for every other op.
   */
  private def releaseAreas(
    sheetName: Option[SheetName],
    op: BatchOp
  ): Option[(Vector[(SheetName, CellRange)], Boolean)] =
    def areas = targetAreas(sheetName, OpRegistry.targetRefs(op))
    op match
      case BatchOp.PutFormula(_, _, _, true) => None
      case _: BatchOp.Put | _: BatchOp.PutFormula | _: BatchOp.PutFormulaDragging |
          _: BatchOp.PutFormulas | _: BatchOp.PutValues =>
        Some((areas, false))
      case BatchOp.Clear(_, all, styles, comments) if all || (!styles && !comments) =>
        Some((areas, true))
      case _ => None

  /**
   * The sheets whose anchors `op` can change without being a plain write or clear, when they are
   * known from the op itself; None when they are not (the whole index is then dropped).
   */
  private def touchedSheets(sheetName: Option[SheetName], op: BatchOp): Option[Set[SheetName]] =
    def sheetsOf(refs: Vector[String]): Option[Set[SheetName]] =
      val areas = targetAreas(sheetName, refs)
      Option.when(areas.nonEmpty)(areas.map(_._1).toSet ++ sheetName)
    op match
      case BatchOp.CopyRange(_, target, _) => sheetsOf(Vector(target))
      case _: BatchOp.PutFormula | _: BatchOp.Merge | _: BatchOp.Unmerge =>
        sheetsOf(OpRegistry.targetRefs(op))
      // a new sheet has no spills; a renamed one is rescanned under its new name
      case _: BatchOp.AddSheet => Some(Set.empty)
      case BatchOp.RenameSheet(from, to) =>
        Some(Set(from, to).flatMap(n => SheetName(n).toOption))
      case _ => None

  /** The index after `op` on `sheetName` (see [[SpillIndex]]). */
  private def nextSpills(
    spills: SpillIndex,
    sheetName: Option[SheetName],
    op: BatchOp,
    released: Option[(Vector[(SheetName, CellRange)], Boolean)],
    tabOf: SheetName => SheetName
  ): SpillIndex =
    released match
      case Some((areas, _)) =>
        areas.groupMap(_._1)(_._2).foldLeft(spills) { case (ix, (name, ranges)) =>
          ix.get(name).fold(ix) { known =>
            ix.updated(name, known.filterNot(s => ranges.exists(_.contains(s.anchor))))
          }
        }
      case None =>
        op match
          case _: BatchOp.Style | _: BatchOp.ColWidth | _: BatchOp.RowHeight |
              _: BatchOp.AddComment | _: BatchOp.RemoveComment | _: BatchOp.Hyperlink |
              _: BatchOp.ColHide | _: BatchOp.ColShow | _: BatchOp.RowHide | _: BatchOp.RowShow |
              _: BatchOp.GroupRows | _: BatchOp.GroupCols | _: BatchOp.UngroupRows |
              _: BatchOp.UngroupCols | _: BatchOp.AutoFit | _: BatchOp.DefineName |
              _: BatchOp.RemoveName | _: BatchOp.Freeze | BatchOp.Unfreeze | _: BatchOp.AddChart |
              _: BatchOp.SetSheetView | _: BatchOp.SetTabColor | _: BatchOp.SetAutoFilter |
              _: BatchOp.SetPageSetup | _: BatchOp.SetHeaderFooter |
              _: BatchOp.AddConditionalFormat | _: BatchOp.Clear =>
            spills
          case _ => touchedSheets(sheetName, op).fold(SpillIndex.empty)(spills -- _.map(tabOf))

  /**
   * GH-714: a plain value or formula write applied to the dynamic arrays it touches, before the
   * op's applier runs ([[DynamicArrayAuthoring.releaseForWrite]], the putf/put verbs' rule): a
   * write over an anchor clears the rest of its spill, and a write into a spill whose anchor stays
   * — one an earlier op of this batch authored included — fails the op with the `#SPILL!` refusal
   * (`BATCH_OP_FAILED`, the blockers in the message, the remedy as the hint). `"array": true`
   * re-authors its own anchor, and a ref that does not resolve is left for the applier to report. A
   * contents `clear` follows the clear verb instead ([[applyClear]]), and `copy` applies the rule
   * itself ([[CopyOps.releasedBy]]). The spills come from the batch's [[SpillIndex]], so a sheet
   * with none costs nothing, and the target ranges are matched against them as ranges
   * ([[DynamicArrayAuthoring.releaseRanges]]).
   */
  private def releaseSpills(
    wb: Workbook,
    areas: Vector[(SheetName, CellRange)],
    spills: SpillIndex
  ): IO[Workbook] =
    areas.groupMap(_._1)(_._2).toVector.foldLeft(IO.pure(wb)) { case (acc, (name, ranges)) =>
      acc.flatMap { current =>
        val known = spills.getOrElse(name, Vector.empty)
        sheetNamed(current, name).filter(_ => known.nonEmpty).fold(IO.pure(current)) { sheet =>
          IO.fromEither(
            DynamicArrayAuthoring
              .releaseRanges(sheet, known, ranges)
              .map((released, _) => current.put(released))
              .left
              .map(spill => CliException(CliError.fromSpillBlocked(spill)))
          )
        }
      }
    }

  /**
   * The areas named by an op's target ref strings: a qualified ref on its own sheet, an unqualified
   * one on `sheet`; a cell is a 1x1 range. A ref that does not parse names none.
   */
  private def targetAreas(
    sheet: Option[SheetName],
    refs: Vector[String]
  ): Vector[(SheetName, CellRange)] =
    refs.flatMap { r =>
      RefType.parse(r).toOption.toList.toVector.flatMap {
        case RefType.Cell(ref) => sheet.map(_ -> CellRange(ref, ref)).toList.toVector
        case RefType.QualifiedCell(name, ref) => Vector(name -> CellRange(ref, ref))
        case RefType.Range(range) => sheet.map(_ -> range).toList.toVector
        case RefType.QualifiedRange(name, range) => Vector(name -> range)
      }
    }

  /**
   * A `rename-sheet` of the batch's default sheet moves the default with it; `from` names the
   * default when it resolves to that tab in `before`, the workbook the rename ran on (#752).
   */
  private def retarget(
    before: Workbook,
    default: Option[SheetName],
    op: BatchOp
  ): Option[SheetName] =
    op match
      case BatchOp.RenameSheet(from, to) =>
        default.map { current =>
          val renamed =
            SheetName(from).toOption.exists(f => sheetNamed(before, f).exists(_.name == current))
          if renamed then SheetName(to).getOrElse(current) else current
        }
      case _ => default

  /**
   * `BATCH_OP_FAILED`: `Object N (op): <cause>`, keeping the cause's hint, candidates and domain
   * `cause`. `location` merges the two: `opIndex` is always the op's, `sheet` the cause's when it
   * named one else the op's, `ref`/`file` the cause's (the cell a `rename-sheet` could not rewrite,
   * GH-608). Shared with the streaming writer so an apply-time failure carries the same code,
   * prefix and `location.opIndex` on both paths (ADR-017 invariant 2).
   */
  def opFailed(scoped: ScopedOp, cause: Throwable): CliException =
    val inner = CliError.fromThrowable(cause)
    val at = inner.location.getOrElse(Location.none)
    CliException(
      CliError(
        ErrorCode.BATCH_OP_FAILED,
        s"Object ${scoped.index} (${OpRegistry.nameOf(scoped.op)}): ${inner.message}",
        hint = inner.hint,
        candidates = inner.candidates,
        location = Some(
          at.copy(
            sheet = at.sheet.orElse(scoped.sheet.map(_.value)),
            opIndex = Some(scoped.index)
          )
        ),
        cause = inner.cause
      )
    )

  /**
   * One op against the current workbook: THE sheet rule first ([[opSheet]]), then its applier —
   * with the off-grid report of the two ops that shift formulas (GH-628). When the batch can meet a
   * dynamic spill (`spills`), a plain write first goes through [[releaseSpills]], and a contents
   * clear reports the spills it left in place (GH-714).
   */
  private def applyOne(
    wb: Workbook,
    default: Option[SheetName],
    requested: ScopedOp,
    recalcDependents: Boolean,
    spills: SpillIndex,
    scanSpills: Sheet => Vector[DynamicArrayAuthoring.Spill],
    clock: Clock
  ): IO[
    (Workbook, Vector[OffGridHit], SpillIndex, Vector[(SheetName, DynamicArrayAuthoring.KeptSpill)])
  ] =
    val scoped = requested.copy(op = canonicalFormulas(requested.op, wb.sheets.map(_.name)))
    IO.fromEither(opSheet(wb, default, scoped).left.map(CliException(_))).flatMap { requested =>
      val sheetName = requested.map(tab(wb, _))
      // #752: the index is keyed by each tab's own spelling, whatever case a ref qualifier uses
      val areas = releaseAreas(sheetName, scoped.op)
        .map((as, contents) => (as.map((name, range) => (tab(wb, name), range)), contents))
      // the sheets this op releases on, scanned once if the index does not know them yet
      val known = areas.toList.flatMap(_._1.map(_._1)).distinct.foldLeft(spills) { (ix, name) =>
        if ix.contains(name) then ix
        else sheetNamed(wb, name).fold(ix)(s => ix.updated(name, scanSpills(s)))
      }
      def spillsOn(requested: SheetName): Vector[DynamicArrayAuthoring.Spill] =
        val name = tab(wb, requested)
        known.getOrElse(name, sheetNamed(wb, name).fold(Vector.empty)(scanSpills))
      val released = areas match
        case Some((as, false)) => releaseSpills(wb, as, known)
        case _ => IO.pure(wb)
      released.flatMap { currentWb =>
        val none = Vector.empty[(SheetName, DynamicArrayAuthoring.KeptSpill)]
        val applied = scoped.op match
          case BatchOp.PutFormulaDragging(rangeStr, formula, fromRef, format) =>
            applyPutFormulaDragging(currentWb, sheetName, rangeStr, formula, fromRef, format)
              .map((next, hits) => (next, hits, none))
          case BatchOp.Clear(rangeStr, all, stylesFlag, commentsFlag) =>
            applyClear(currentWb, sheetName, rangeStr, all, stylesFlag, commentsFlag, spillsOn)
              .map((next, kept) => (next, Vector.empty, kept))
          case BatchOp.CopyRange(sourceStr, targetStr, valuesOnly) =>
            applyCopyRange(
              currentWb,
              sheetName,
              sourceStr,
              targetStr,
              valuesOnly,
              recalcDependents,
              spillsOn
            ).map((next, hits) => (next, hits, none))
          case _ =>
            dispatch(currentWb, sheetName, scoped, recalcDependents, clock)
              .map((_, Vector.empty, none))
        applied.map((next, hits, kept) =>
          (next, hits, nextSpills(known, sheetName, scoped.op, areas, tab(wb, _)), kept)
        )
      }
    }

  /**
   * GH-936: the op with each authored formula's sheet qualifiers spelled as the tabs' own names
   * among `tabs` — the sheets the batch has at this op, an earlier `add-sheet` included — as Excel
   * stores an entered formula (`=sheet1!A1` becomes `=Sheet1!A1`). A dragged formula is respelled
   * before it is shifted. Unknown sheets and external references stay as typed; every other op is
   * returned as is. Shared with the streamed batch.
   */
  private[cli] def canonicalFormulas(op: BatchOp, tabs: IndexedSeq[SheetName]): BatchOp =
    def canon(text: String): String = FormulaOps.canonicalSheets(text, tabs)
    op match
      case p: BatchOp.PutFormula => p.copy(formula = canon(p.formula))
      case p: BatchOp.PutFormulaDragging => p.copy(formula = canon(p.formula))
      case p: BatchOp.PutFormulas => p.copy(formulas = p.formulas.map(canon))
      case other => other

  /**
   * THE sheet rule for one op ([[Resolve.forOp]], ADR-017 §2.5), before dispatch. An op whose
   * target ref is unqualified — or that has no target ref at all (`colwidth`, `unfreeze`,
   * `autofit`, …) — needs a sheet: its `sheet` key, else the batch default, else the only sheet of
   * a single-sheet book, else `SHEET_REQUIRED` at its index. An op whose target ref is qualified
   * (or does not parse — the applier reports that) needs none; `copy` and `chart` resolve their own
   * sides; `add-sheet`, `rename-sheet`, `define-name` and `remove-name` take none (a name's `scope`
   * is its own key, not a `sheet`).
   */
  private def opSheet(
    wb: Workbook,
    default: Option[SheetName],
    scoped: ScopedOp
  ): Either[CliError, Option[SheetName]] =
    val merged = scoped.sheet.orElse(default)
    scoped.op match
      case _: BatchOp.CopyRange | _: BatchOp.AddChart | _: BatchOp.AddSheet |
          _: BatchOp.RenameSheet | _: BatchOp.DefineName | _: BatchOp.RemoveName =>
        Right(merged)
      case op =>
        val refs = OpRegistry.targetRefs(op)
        val unqualified = refs.exists(r =>
          RefType.parse(r).toOption.exists {
            case RefType.Cell(_) | RefType.Range(_) => true
            case _ => false
          }
        )
        if refs.nonEmpty && !unqualified then Right(merged)
        else
          Resolve
            .forOp(
              wb,
              default,
              scoped.sheet.map(_.value),
              None,
              scoped.index,
              OpRegistry.nameOf(op)
            )
            .map(Some(_))

  /**
   * The sheet an unqualified target lands on: the resolved default, else THE rule's steps 3–4
   * ([[Resolve.sheet]]) — reached only by the ops that parse their own sides (`copy`, `chart`),
   * since [[opSheet]] has already run the rule for every registry-listed target; `opFailed` adds
   * the op index.
   */
  private def sheetFor(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    op: String
  ): IO[SheetName] =
    defaultSheetName match
      case Some(name) => IO.pure(name)
      case None =>
        IO.fromEither(Resolve.sheet(wb, None, s"batch $op").map(_.name).left.map(CliException(_)))

  private def dispatch(
    currentWb: Workbook,
    defaultSheetName: Option[SheetName],
    scoped: ScopedOp,
    recalcDependents: Boolean,
    clock: Clock
  ): IO[Workbook] =
    scoped.op match
      case BatchOp.Put(refStr, cellValue, format) =>
        applyPutTyped(currentWb, defaultSheetName, refStr, cellValue, format, scoped.hint)

      case BatchOp.PutFormula(refStr, formula, format, true) =>
        applyPutDynamicArray(currentWb, defaultSheetName, refStr, formula, format, clock)

      case BatchOp.PutFormula(refStr, formula, format, false) =>
        applyPutFormula(currentWb, defaultSheetName, refStr, formula, format)

      case BatchOp.PutFormulaDragging(rangeStr, formula, fromRef, format) =>
        applyPutFormulaDragging(currentWb, defaultSheetName, rangeStr, formula, fromRef, format)
          .map(_._1)

      case BatchOp.PutFormulas(rangeStr, formulas, format) =>
        applyPutFormulas(currentWb, defaultSheetName, rangeStr, formulas, format)

      case BatchOp.PutValues(rangeStr, values) =>
        applyPutValues(currentWb, defaultSheetName, rangeStr, values, scoped.hint)

      case BatchOp.Style(rangeStr, props) =>
        applyStyle(currentWb, defaultSheetName, rangeStr, props)

      case BatchOp.Merge(rangeStr) =>
        applyMerge(currentWb, defaultSheetName, rangeStr)

      case BatchOp.Unmerge(rangeStr) =>
        applyUnmerge(currentWb, defaultSheetName, rangeStr)

      case BatchOp.ColWidth(colStr, width) =>
        applyColWidth(currentWb, defaultSheetName, colStr, width)

      case BatchOp.RowHeight(row, height) =>
        applyRowHeight(currentWb, defaultSheetName, row, height)

      case BatchOp.AddComment(refStr, text, author) =>
        applyAddComment(currentWb, defaultSheetName, refStr, text, author)

      case BatchOp.RemoveComment(refStr) =>
        applyRemoveComment(currentWb, defaultSheetName, refStr)

      case BatchOp.Hyperlink(refStr, target) =>
        applyHyperlink(currentWb, defaultSheetName, refStr, target)

      case op: BatchOp.AddChart =>
        applyAddChart(currentWb, defaultSheetName, op)

      case BatchOp.Clear(rangeStr, all, stylesFlag, commentsFlag) =>
        def spillsOn(name: SheetName) =
          sheetNamed(currentWb, name).fold(Vector.empty)(DynamicArrayAuthoring.spillsOf)
        applyClear(currentWb, defaultSheetName, rangeStr, all, stylesFlag, commentsFlag, spillsOn)
          .map(_._1)

      case BatchOp.ColHide(colStr) =>
        applyColVisibility(currentWb, defaultSheetName, colStr, hidden = true)

      case BatchOp.ColShow(colStr) =>
        applyColVisibility(currentWb, defaultSheetName, colStr, hidden = false)

      case BatchOp.RowHide(row) =>
        applyRowVisibility(currentWb, defaultSheetName, row, hidden = true)

      case BatchOp.RowShow(row) =>
        applyRowVisibility(currentWb, defaultSheetName, row, hidden = false)

      // Row/column outline grouping (GH-421): appliers shared with the CLI commands
      case BatchOp.GroupRows(rows, level, collapsed) =>
        updateSheetE(currentWb, defaultSheetName, "group-rows")(
          GroupingOps.groupRows(_, rows, level, collapsed)
        )

      case BatchOp.GroupCols(cols, level, collapsed) =>
        updateSheetE(currentWb, defaultSheetName, "group-cols")(
          GroupingOps.groupCols(_, cols, level, collapsed)
        )

      case BatchOp.UngroupRows(rows) =>
        updateSheetE(currentWb, defaultSheetName, "ungroup-rows")(
          GroupingOps.ungroupRows(_, rows)
        )

      case BatchOp.UngroupCols(cols) =>
        updateSheetE(currentWb, defaultSheetName, "ungroup-cols")(
          GroupingOps.ungroupCols(_, cols)
        )

      case BatchOp.Structural(edit) =>
        // The checked editor rewrites the whole workbook. It would no-op on a missing tab,
        // so resolve it first and let applyOne report any refusal at this batch index.
        for
          name <- sheetFor(currentWb, defaultSheetName, OpRegistry.nameOf(scoped.op))
          sheet <- IO.fromEither(Resolve.named(currentWb, name).left.map(CliException(_)))
          updated <- IO.fromEither {
            val preserve = !recalcDependents
            val result = edit match
              case Edit.InsertRows(_, at, n) =>
                StructuralEditor.insertRowsChecked(currentWb, sheet.name, at.index0, n, preserve)
              case Edit.DeleteRows(_, at, n) =>
                StructuralEditor.deleteRowsChecked(currentWb, sheet.name, at.index0, n, preserve)
              case Edit.InsertCols(_, at, n) =>
                StructuralEditor.insertColumnsChecked(currentWb, sheet.name, at.index0, n, preserve)
              case Edit.DeleteCols(_, at, n) =>
                StructuralEditor.deleteColumnsChecked(currentWb, sheet.name, at.index0, n, preserve)
            result.left.map(err => CliException(CliError.fromXLError(err, None)))
          }
        yield updated

      case BatchOp.AutoFit(columnsOpt) =>
        applyAutoFit(currentWb, defaultSheetName, columnsOpt)

      case BatchOp.AddSheet(name, after) =>
        applyAddSheet(currentWb, name, after)

      case BatchOp.RenameSheet(from, to) =>
        applyRenameSheet(currentWb, from, to)

      case BatchOp.DefineName(name, refersTo, scope) =>
        nameScope(currentWb, scope).flatMap(s =>
          IO.fromEither(SheetCommands.defineName(currentWb, s, name, refersTo))
        )

      case BatchOp.RemoveName(name, scope) =>
        nameScope(currentWb, scope).flatMap(s =>
          IO.fromEither(SheetCommands.removeName(currentWb, s, name))
        )

      case BatchOp.Freeze(refStr) =>
        // Accept either bare ref ("B2") or qualified ref ("Sheet2!B2").
        IO.fromEither(
          RefType
            .parse(refStr)
            .left
            .map(e => new Exception(s"Invalid freeze ref '$refStr': $e"))
        ).flatMap {
          case RefType.Cell(ref) =>
            sheetFor(currentWb, defaultSheetName, "freeze").flatMap { sheetName =>
              IO.fromEither(
                currentWb(sheetName)
                  .map(s => currentWb.put(s.freezeAt(ref)))
                  .left
                  .map(e => new Exception(e.message))
              )
            }
          case RefType.QualifiedCell(sheetName, ref) =>
            IO.fromEither(
              currentWb(sheetName)
                .map(s => currentWb.put(s.freezeAt(ref)))
                .left
                .map(e => new Exception(e.message))
            )
          case RefType.Range(_) | RefType.QualifiedRange(_, _) =>
            IO.raiseError(
              new Exception(s"freeze expects a single cell reference, got range: $refStr")
            )
        }

      case BatchOp.Unfreeze =>
        sheetFor(currentWb, defaultSheetName, "unfreeze").flatMap { sheetName =>
          IO.fromEither(
            currentWb(sheetName)
              .map(s => currentWb.put(s.unfreeze))
              .left
              .map(e => new Exception(e.message))
          )
        }

      case BatchOp.CopyRange(sourceStr, targetStr, valuesOnly) =>
        applyCopyRange(
          currentWb,
          defaultSheetName,
          sourceStr,
          targetStr,
          valuesOnly,
          recalcDependents,
          // applyOne routes copy itself; here, scan the target sheet
          name => sheetNamed(currentWb, name).fold(Vector.empty)(DynamicArrayAuthoring.spillsOf)
        ).map(_._1)

      case BatchOp.SetSheetView(gridlines, zoom, tabSelected) =>
        updateSheetE(currentWb, defaultSheetName, "sheet-view")(
          AppearanceOps.applySheetView(_, gridlines, zoom, tabSelected)
        )

      case BatchOp.SetTabColor(color, clear) =>
        updateSheetE(currentWb, defaultSheetName, "tab-color")(
          AppearanceOps.applyTabColor(_, color, clear)
        )

      case BatchOp.SetAutoFilter(rangeStrOpt, clear) =>
        applyAutoFilterOp(currentWb, defaultSheetName, rangeStrOpt, clear)

      case BatchOp.SetPageSetup(orientation, scale, fitToWidth, fitToHeight, fitToPage) =>
        updateSheetE(currentWb, defaultSheetName, "page-setup")(
          AppearanceOps.applyPageSetup(
            _,
            orientation,
            scale,
            fitToWidth,
            fitToHeight,
            fitToPage
          )
        )

      case BatchOp.SetHeaderFooter(oh, of, eh, ef, fh, ff, diffOddEven, diffFirst) =>
        updateSheetE(currentWb, defaultSheetName, "header-footer")(
          AppearanceOps.applyHeaderFooter(_, oh, of, eh, ef, fh, ff, diffOddEven, diffFirst)
        )

      case BatchOp.AddConditionalFormat(
            rangeStr,
            rule,
            bold,
            italic,
            underline,
            strike,
            bg,
            fg
          ) =>
        applyConditionalFormat(
          currentWb,
          defaultSheetName,
          rangeStr,
          rule,
          bold,
          italic,
          underline,
          strike,
          bg,
          fg
        )

  // ========== Operation Helpers ==========

  /** Apply a typed put operation with optional format. */
  private def applyPutTyped(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    refStr: String,
    cellValue: CellValue,
    format: Option[NumFmt],
    hint: FormatHint
  ): IO[Workbook] =
    IO.fromEither(RefType.parse(refStr).left.map(e => new Exception(e))).flatMap {
      case RefType.Cell(ref) =>
        sheetFor(wb, defaultSheetName, "put").flatMap { sheetName =>
          updateSheet(wb, sheetName)(putWithHint(_, ref, cellValue, format, hint))
        }

      case RefType.QualifiedCell(sheetName, ref) =>
        updateSheet(wb, sheetName)(putWithHint(_, ref, cellValue, format, hint))

      case RefType.Range(_) | RefType.QualifiedRange(_, _) =>
        IO.raiseError(new Exception(s"batch put requires single cell ref, not range: $refStr"))
    }

  /**
   * Put a value whose number format is a hint (ADR-017 invariant 4, GH-560). An Explicit hint — the
   * op's `format` key — REPLACES the cell's number format through the putf path ([[applyNumFmt]]:
   * font, fill and borders survive, only numFmt changes). An Inferred one — a detected date or
   * currency string — goes through `Formatted`, whose codec keeps `Sheet.put`'s General-only merge
   * rule. No format leaves the style untouched.
   */
  private def putWithHint(
    sheet: Sheet,
    ref: ARef,
    cellValue: CellValue,
    format: Option[NumFmt],
    hint: FormatHint
  ): Sheet =
    (format, hint) match
      case (Some(numFmt), FormatHint.Explicit) =>
        applyNumFmt(sheet.put(ref, cellValue), ref, Some(numFmt))
      case (Some(numFmt), FormatHint.Inferred) =>
        sheet.put(ref, Formatted(cellValue, numFmt))
      case (None, _) =>
        sheet.put(ref, cellValue)

  /**
   * Merge a number format into the cell's existing style (GH-356).
   *
   * Formula cells cannot reuse `Formatted` (that wraps VALUES); instead the numFmt is applied as a
   * style write on top of whatever style the cell already has — the same semantics as the style
   * batch op's numFormat property.
   */
  private def applyNumFmt(sheet: Sheet, ref: ARef, format: Option[NumFmt]): Sheet =
    format match
      case Some(numFmt) =>
        val existing = sheet.getCellStyle(ref).getOrElse(CellStyle.default)
        sheet.style(ref, existing.withNumFmt(numFmt))
      case None => sheet

  /** Apply a single formula to a cell */
  private def applyPutFormula(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    refStr: String,
    formulaStr: String,
    format: Option[NumFmt]
  ): IO[Workbook] =
    val formula = CellValue.canonicalFormulaText(formulaStr)
    val value = CellValue.Formula(formula, None)

    IO.fromEither(RefType.parse(refStr).left.map(e => new Exception(e)))
      .flatMap {
        case RefType.Cell(ref) =>
          sheetFor(wb, defaultSheetName, "putf").flatMap { sheetName =>
            updateSheet(wb, sheetName)(s => applyNumFmt(s.put(ref -> value), ref, format))
          }

        case RefType.QualifiedCell(sheetName, ref) =>
          updateSheet(wb, sheetName)(s => applyNumFmt(s.put(ref -> value), ref, format))

        case RefType.Range(_) | RefType.QualifiedRange(_, _) =>
          IO.raiseError(
            new Exception(
              s"batch putf with single formula requires single cell ref, not range: $refStr. " +
                "Use 'from' field for formula dragging or 'values' array for explicit formulas."
            )
          )
      }

  /**
   * GH-714: the areas a batch's plain (non-array) putf ops wrote, sheet-qualified by THE sheet rule
   * on `wb`, in op order — the input of the `IMPLICIT_INTERSECTION` check, which expands them
   * lazily and only as far as its budget ([[ImplicitIntersection.check]]). An op whose sheet does
   * not resolve contributes nothing (the check is advisory).
   */
  def putfTargets(
    wb: Workbook,
    defaultSheetOpt: Option[Sheet],
    scoped: Vector[ScopedOp]
  ): Vector[(SheetName, CellRange)] =
    finalTargets(wb, defaultSheetOpt, scoped) {
      case BatchOp.PutFormula(ref, _, _, false) => Vector(ref)
      // a drag keeps its source's shape: a source that cannot diverge has no copy that can
      case BatchOp.PutFormulaDragging(range, formula, _, _)
          if dragExpression(formula).exists(ImplicitIntersection.mayDiverge) =>
        Vector(range)
      case BatchOp.PutFormulas(range, _, _) => Vector(range)
      case _ => Vector.empty
    }

  /**
   * GH-869: every area a `put` or `putf` op of the batch wrote, for the column widening Excel's own
   * entry does (`ColumnAutoFit.widenForWrites`), named by the sheet's final name. The ops are
   * walked in order so a later `rename-sheet` carries both the batch default (as the applier's
   * `retarget` does) and the areas already written on that sheet to the new name; `wb` is the final
   * workbook. Other writers (`copy`, `fill`, `import`) leave widths alone, as Excel's paste and
   * fill do.
   */
  def putTargets(
    wb: Workbook,
    defaultSheetOpt: Option[Sheet],
    scoped: Vector[ScopedOp]
  ): Vector[(SheetName, CellRange)] =
    finalTargets(wb, defaultSheetOpt, scoped) {
      case op @ (_: BatchOp.Put | _: BatchOp.PutValues | _: BatchOp.PutFormula |
          _: BatchOp.PutFormulaDragging | _: BatchOp.PutFormulas) =>
        OpRegistry.targetRefs(op)
      case _ => Vector.empty
    }

  /** Move earlier writes along with their cells. A deletion can remove a target entirely. */
  private def finalTargets(
    wb: Workbook,
    defaultSheetOpt: Option[Sheet],
    scoped: Vector[ScopedOp],
    array: Option[(SheetName, CellRange)] = None
  )(written: BatchOp => Vector[String]): Vector[(SheetName, CellRange)] =
    def same(a: SheetName, b: SheetName): Boolean = a.value.equalsIgnoreCase(b.value)
    val (_, areas) = scoped.foldLeft(
      (defaultSheetOpt.map(_.name), array.iterator.toVector)
    ) { case ((default, acc), s) =>
      s.op match
        case BatchOp.RenameSheet(from, to) =>
          (SheetName(from).toOption, SheetName(to).toOption) match
            case (Some(f), Some(t)) =>
              (
                default.map(d => if same(d, f) then t else d),
                acc.map((name, r) => (if same(name, f) then t else name) -> r)
              )
            case _ => (default, acc)
        case BatchOp.Structural(edit) =>
          val target = opSheet(wb, default, s).toOption.flatten
          val moved = acc.flatMap { (name, range) =>
            if target.exists(same(name, _)) then
              shiftTarget(range, edit, array.isDefined).map(name -> _)
            else Iterator.single(name -> range)
          }
          (default, moved)
        case op =>
          val refs = written(op)
          if refs.isEmpty then (default, acc)
          else (default, acc ++ targetAreas(opSheet(wb, default, s).toOption.flatten, refs))
    }
    areas.map((name, range) => tab(wb, name) -> range)

  /** Follow an existing array through the batch, using the same coordinates as earlier writes. */
  private[cli] def finalArray(
    wb: Workbook,
    default: Option[Sheet],
    scoped: Vector[ScopedOp],
    sheet: SheetName,
    range: CellRange
  ): Option[(SheetName, CellRange)] =
    finalTargets(wb, default, scoped, Some(sheet -> range))(_ => Vector.empty).headOption

  /**
   * An array keeps its reference geometry. Earlier writes track only surviving cells, even for a
   * full row or column. Split at an insertion so a large gap adds no cells to the worklist.
   * Warnings need only the rectangles. Formula checks also need row-major order.
   */
  private[cli] def shiftTarget(
    range: CellRange,
    edit: StructuralEdit,
    array: Boolean,
    rowMajor: Boolean = true
  ): Iterator[CellRange] =
    def shift(rows: Boolean, at: Int, n: Int, deleting: Boolean): Iterator[CellRange] =
      if array then Sheet.shiftRange(range, rows, at, n, deleting).iterator
      else
        val first = if rows then range.rowStart.index0 else range.colStart.index0
        val last = if rows then range.rowEnd.index0 else range.colEnd.index0
        val limit = if rows then Row.MaxIndex0 else Column.MaxIndex0
        def part(lo: Int, hi: Int): CellRange =
          if rows then
            CellRange(ARef(range.colStart, Row.from0(lo)), ARef(range.colEnd, Row.from0(hi)))
          else
            CellRange(ARef(Column.from0(lo), range.rowStart), ARef(Column.from0(hi), range.rowEnd))

        val before = Option.when(first < at)(part(first, last.min(at - 1)))
        val lo = if deleting then at.max(first - n) else at.max(first) + n
        val hi = if deleting then last - n else limit.min(last + n)
        val after = Option.when(lo <= hi)(part(lo, hi))
        (before, after) match
          case (Some(a), Some(b)) if deleting => Iterator.single(CellRange(a.start, b.end))
          // Formula advisories visit earlier writes in row-major order, including across a gap.
          case (Some(a), Some(b)) if !rows && rowMajor =>
            a.rows.zip(b.rows).flatMap((l, r) => Iterator(l, r))
          case _ => before.iterator ++ after.iterator

    edit match
      case Edit.InsertRows(_, at, n) => shift(true, at.index0, n, false)
      case Edit.DeleteRows(_, at, n) => shift(true, at.index0, n, true)
      case Edit.InsertCols(_, at, n) => shift(false, at.index0, n, false)
      case Edit.DeleteCols(_, at, n) => shift(false, at.index0, n, true)

  /**
   * GH-714: which of the [[putfTargets]] cells the `IMPLICIT_INTERSECTION` check need not parse
   * again — the cells of a `putf … from` drag whose source may diverge, since a shift keeps a
   * formula's shape. A drag counts only when no reference left the grid at any of its range's
   * corners (a shift's extremes, so then at no cell), and only for the cells no later op writes: a
   * later put, putf or contents clear takes its targets out, a later `copy` the whole drag (its
   * target is not known here). The ops are walked once, last to first, collecting what later ops
   * write as areas — a single cell in a set, a range as a range — so nothing is expanded into
   * cells; the result is a membership test, asked only for the cells the check walks.
   */
  def putfKnownCandidates(
    wb: Workbook,
    defaultSheetOpt: Option[Sheet],
    scoped: Vector[ScopedOp]
  ): ((SheetName, ARef)) => Boolean =
    def sheetOf(s: ScopedOp) = opSheet(wb, defaultSheetOpt.map(_.name), s).toOption.flatten
    val (drags, _) = scoped.reverseIterator.foldLeft(
      (Vector.empty[(SheetName, CellRange, LaterWrites)], LaterWrites.empty)
    ) { case ((acc, later), s) =>
      val withDrag = s.op match
        case BatchOp.PutFormulaDragging(range, formula, from, _) if !later.copied =>
          val drag = for
            expr <- dragExpression(formula).toOption
            if ImplicitIntersection.mayDiverge(expr)
            origin <- RefType.parse(from).toOption.collect {
              case RefType.Cell(ref) => ref
              case RefType.QualifiedCell(_, ref) => ref
            }
            area <- RefType.parse(range).toOption.collect {
              case RefType.Range(r) => r
              case RefType.QualifiedRange(_, r) => r
            }
            corners = Vector(
              area.start,
              area.end,
              ARef.from0(area.colEnd.index0, area.rowStart.index0),
              ARef.from0(area.colStart.index0, area.rowEnd.index0)
            )
            if corners.forall { c =>
              val colDelta = c.col.index0 - origin.col.index0
              val rowDelta = c.row.index0 - origin.row.index0
              !FormulaShifter.shiftReporting(expr, colDelta, rowDelta).anyVoided
            }
          yield targetAreas(sheetOf(s), Vector(range)).map((name, r) => (name, r, later))
          acc ++ drag.toList.flatten
        case _ => acc
      (withDrag, later.after(s.op, targetAreas(sheetOf(s), OpRegistry.targetRefs(s.op))))
    }
    (key: (SheetName, ARef)) =>
      val (name, ref) = key
      drags.exists((n, area, later) => n == name && area.contains(ref) && !later.covers(name, ref))

  /**
   * What the ops after some point of a batch write, for [[putfKnownCandidates]]: single cells as a
   * set, ranges as ranges, and whether a `copy` follows (its target is not resolved here).
   */
  private final case class LaterWrites(
    cells: Set[(SheetName, ARef)],
    ranges: Vector[(SheetName, CellRange)],
    copied: Boolean
  ):
    def covers(name: SheetName, ref: ARef): Boolean =
      cells.contains(name -> ref) || ranges.exists((n, r) => n == name && r.contains(ref))

    /** These writes, preceded by `op` writing `areas`. */
    def after(op: BatchOp, areas: Vector[(SheetName, CellRange)]): LaterWrites = op match
      // A structural edit may move the whole drag and rewrite its formula. Recheck it.
      case _: BatchOp.CopyRange | _: BatchOp.Structural => copy(copied = true)
      case BatchOp.Clear(_, all, styles, comments) if !(all || (!styles && !comments)) => this
      case _: BatchOp.Put | _: BatchOp.PutFormula | _: BatchOp.PutFormulaDragging |
          _: BatchOp.PutFormulas | _: BatchOp.PutValues | _: BatchOp.Clear =>
        val (single, multi) = areas.partition((_, r) => r.start == r.end)
        LaterWrites(cells ++ single.map((n, r) => n -> r.start), ranges ++ multi, copied)
      case _ => this

  private object LaterWrites:
    val empty: LaterWrites = LaterWrites(Set.empty, Vector.empty, copied = false)

  /**
   * GH-714: a putf with `"array": true` — a dynamic-array anchor at the op's cell, its spill
   * computed now ([[DynamicArrayAuthoring]]); a `format` covers the whole spill. A spill Excel
   * would block fails the op (the batch's `BATCH_OP_FAILED`, the blockers in the message).
   */
  private def applyPutDynamicArray(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    refStr: String,
    formula: String,
    format: Option[NumFmt],
    clock: Clock
  ): IO[Workbook] =
    def at(sheetName: SheetName, ref: ARef): IO[Workbook] =
      IO.fromEither(Resolve.named(wb, sheetName).left.map(CliException(_))).flatMap { sheet =>
        IO.fromEither(
          DynamicArrayAuthoring
            .author(wb, sheet, ref, formula, clock)
            .left
            .map(refusal => CliException(CliError.fromSpillRefusal(refusal)))
        ).map(authored => wb.put(format.fold(authored)(authored.withNumFmt).sheet))
      }
    IO.fromEither(RefType.parse(refStr).left.map(e => new Exception(e))).flatMap {
      case RefType.Cell(ref) =>
        sheetFor(wb, defaultSheetName, "putf").flatMap(at(_, ref))
      case RefType.QualifiedCell(sheetName, ref) => at(sheetName, ref)
      case RefType.Range(_) | RefType.QualifiedRange(_, _) =>
        IO.raiseError(
          CliException(
            CliError.fromXLError(
              XLError
                .InvalidReference(s"batch putf with 'array' requires a single cell ref: $refStr"),
              None
            )
          )
        )
    }

  /**
   * The expression a putf drag shifts: the op's formula, canonicalised and parsed. Total (GH-681):
   * `parseBatchJson`, the only constructor from the command line, already refused an unparseable
   * formula as `BATCH_OP_INVALID`, so the Left is met only by an op built in code — and it is the
   * putf verb's `FORMULA_ERROR`, quoting the formula capped as the gates do, never a bare
   * `Exception` classified `INTERNAL`. Shared by the in-memory and the streaming applier.
   */
  private[cli] def dragExpression(formula: String): XLResult[TExpr[?]] =
    val fullFormula = s"=${CellValue.canonicalFormulaText(formula)}"
    FormulaParser.parse(fullFormula).left.map { e =>
      XLError.FormulaError(FormulaEcho.sample(fullFormula), ParseError.describe(e))
    }

  /**
   * Apply formula with dragging to a range. GH-628: also reports every target cell whose shifted
   * formula gained a `#REF!` for a reference that left the grid.
   */
  private def applyPutFormulaDragging(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    rangeStr: String,
    formulaStr: String,
    fromRef: String,
    format: Option[NumFmt]
  ): IO[(Workbook, Vector[OffGridHit])] =
    for
      rangeRef <- parseRangeRef(wb, rangeStr, defaultSheetName)
      (sheetName, range) = rangeRef

      // Parse the 'from' reference
      fromARef <- IO.fromEither(
        ARef.parse(fromRef).left.map(e => new Exception(s"Invalid 'from' reference: $e"))
      )

      // The TExpr the shift needs (dragExpression: total, typed)
      parsedExpr <- IO.fromEither(
        dragExpression(formulaStr).left.map(err => CliException(CliError.fromXLError(err, None)))
      )

      // Apply formula with shifting, reporting the references the shift voided (GH-628)
      sheet <- IO.fromEither(Resolve.named(wb, sheetName).left.map(CliException(_)))
      startCol = Column.index0(fromARef.col)
      startRow = Row.index0(fromARef.row)
      (updated, offGrid) = range.cells.foldLeft((sheet, Vector.empty[OffGridHit])) {
        case ((s, hits), targetRef) =>
          val colDelta = Column.index0(targetRef.col) - startCol
          val rowDelta = Row.index0(targetRef.row) - startRow
          val shifted = FormulaShifter.shiftReporting(parsedExpr, colDelta, rowDelta)
          val shiftedFormula = FormulaPrinter.printFileForm(shifted.expr)
          val cachedValue =
            SheetEvaluator
              .evaluateFormula(s)(
                s"=$shiftedFormula",
                workbook = Some(wb),
                currentCell = Some(targetRef)
              )
              .toOption
          val next = applyNumFmt(
            s.put(targetRef, CellValue.Formula(shiftedFormula, cachedValue)),
            targetRef,
            format
          )
          val recorded =
            if shifted.anyVoided then
              hits :+ OffGridHit(sheet.name.value, OffGridRef(targetRef, shifted.voided))
            else hits
          (next, recorded)
      }
    yield (wb.put(updated), offGrid)

  /** Apply explicit formulas to a range (no dragging) */
  private def applyPutFormulas(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    rangeStr: String,
    formulas: Vector[String],
    format: Option[NumFmt]
  ): IO[Workbook] =
    for
      rangeRef <- parseRangeRef(wb, rangeStr, defaultSheetName)
      (sheetName, range) = rangeRef

      // Validate count matches
      cellCount = range.cellCount.toInt
      _ <-
        if cellCount != formulas.length then
          IO.raiseError(
            new Exception(
              s"Range ${range.toA1} has $cellCount cells but ${formulas.length} formulas provided."
            )
          )
        else IO.unit

      // Apply formulas
      result <- updateSheet(wb, sheetName) { sheet =>
        range.cellsRowMajor.zip(formulas.iterator).foldLeft(sheet) { case (s, (ref, formulaStr)) =>
          val formula = CellValue.canonicalFormulaText(formulaStr)
          val cachedValue =
            SheetEvaluator
              .evaluateFormula(s)(s"=$formula", workbook = Some(wb), currentCell = Some(ref))
              .toOption
          applyNumFmt(s.put(ref, CellValue.Formula(formula, cachedValue)), ref, format)
        }
      }
    yield result

  /** Apply explicit values to a range (row-major order, like applyPutFormulas). */
  private def applyPutValues(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    rangeStr: String,
    values: Vector[ParsedValue],
    hint: FormatHint
  ): IO[Workbook] =
    for
      rangeRef <- parseRangeRef(wb, rangeStr, defaultSheetName)
      (sheetName, range) = rangeRef

      // Validate count matches
      cellCount = range.cellCount.toInt
      _ <-
        if cellCount != values.length then
          IO.raiseError(
            new Exception(
              s"Range ${range.toA1} has $cellCount cells but ${values.length} values provided."
            )
          )
        else IO.unit

      // Apply values; the op-level `format` (GH-416) is the Explicit hint for every element
      result <- updateSheet(wb, sheetName) { sheet =>
        range.cellsRowMajor.zip(values.iterator).foldLeft(sheet) { case (s, (ref, pv)) =>
          putWithHint(s, ref, pv.cellValue, pv.format, hint)
        }
      }
    yield result

  /** Apply a style operation. */
  private def applyStyle(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    rangeStr: String,
    props: StyleProps
  ): IO[Workbook] =
    for
      rangeRef <- parseRangeRef(wb, rangeStr, defaultSheetName)
      (sheetName, range) = rangeRef
      cellStyle <- StyleBuilder.buildCellStyle(
        bold = props.bold,
        italic = props.italic,
        underline = props.underline,
        bg = props.bg,
        fg = props.fg,
        fontSize = props.fontSize,
        fontName = props.fontName,
        align = props.align,
        valign = props.valign,
        wrap = props.wrap,
        numFormat = props.numFormat,
        border = props.border,
        borderTop = props.borderTop,
        borderRight = props.borderRight,
        borderBottom = props.borderBottom,
        borderLeft = props.borderLeft,
        borderColor = props.borderColor
      )
      result <- updateSheet(wb, sheetName) { sheet =>
        val restyle = StyleBuilder.styleEdit(cellStyle, props.replace, props.align, props.indent)
        if props.replace then sheet.style(range, restyle(CellStyle.default))
        else
          // A batch styles an empty position from the default, as under --stream (GH-1002).
          range.cells.foldLeft(sheet) { (s, ref) =>
            val existing = s.getCellStyle(ref).getOrElse(CellStyle.default)
            s.style(ref, restyle(existing))
          }
      }
    yield result

  /** Apply a merge operation. */
  private def applyMerge(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    rangeStr: String
  ): IO[Workbook] =
    for
      rangeRef <- parseRangeRef(wb, rangeStr, defaultSheetName)
      (sheetName, range) = rangeRef
      // GH-935: the hidden cells are cleared (and their dynamic arrays released) as Excel does; an
      // empty upper-left cell receives the first non-empty cell, its readers following
      sheet <- IO.fromEither(Resolve.named(wb, sheetName).left.map(CliException(_)))
      result <- IO.fromEither(
        CellMover
          .merge(wb, sheet.name, range)
          .left
          .map(e => CliException(CliError.fromXLError(e, None)))
      )
    yield result

  /** Apply an unmerge operation. */
  private def applyUnmerge(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    rangeStr: String
  ): IO[Workbook] =
    for
      rangeRef <- parseRangeRef(wb, rangeStr, defaultSheetName)
      (sheetName, range) = rangeRef
      // GH-935 review 3: every merged area the range touches; the batch's trailing refresh
      // re-spills a dynamic array the merge had blocked
      result <- updateSheet(wb, sheetName)(_.unmerge(range))
    yield result

  /** Apply a column width operation. */
  private def applyColWidth(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    colStr: String,
    width: Double
  ): IO[Workbook] =
    for
      col <- IO.fromEither(Column.fromLetter(colStr).left.map(e => new Exception(e)))
      // GH-617: the guard Edit.validate applies, typed
      _ <- IO.fromEither(
        SheetEdits
          .validateColumnWidth("colwidth", width)
          .left
          .map(err => CliException(CliError.fromXLError(err, None)))
      )
      sheetName <- sheetFor(wb, defaultSheetName, "colwidth")
      result <- updateSheet(wb, sheetName) { sheet =>
        val props = sheet.getColumnProperties(col).withWidth(width)
        sheet.setColumnProperties(col, props)
      }
    yield result

  /** Apply a row height operation. */
  private def applyRowHeight(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    rowNum: Int,
    height: Double
  ): IO[Workbook] =
    for
      row <- IO.pure(Row.from1(rowNum))
      _ <- IO.fromEither(
        SheetEdits
          .validateRowHeight("rowheight", height)
          .left
          .map(err => CliException(CliError.fromXLError(err, None)))
      )
      sheetName <- sheetFor(wb, defaultSheetName, "rowheight")
      result <- updateSheet(wb, sheetName) { sheet =>
        val props = sheet.getRowProperties(row).copy(height = Some(height))
        sheet.setRowProperties(row, props)
      }
    yield result

  /** Add a comment to a cell. */
  private def applyAddComment(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    refStr: String,
    text: String,
    author: Option[String]
  ): IO[Workbook] =
    IO.fromEither(RefType.parse(refStr).left.map(e => new Exception(e))).flatMap {
      case RefType.Cell(ref) =>
        sheetFor(wb, defaultSheetName, "comment").flatMap { sheetName =>
          updateSheet(wb, sheetName)(_.comment(ref, Comment.plainText(text, author)))
        }

      case RefType.QualifiedCell(sheetName, ref) =>
        updateSheet(wb, sheetName)(_.comment(ref, Comment.plainText(text, author)))

      case _ =>
        IO.raiseError(new Exception(s"batch comment requires single cell ref, not range: $refStr"))
    }

  /**
   * Set or clear the hyperlink of a cell or of every cell in a range (#932). A range gets one link
   * over the selection, as Excel applies it ([[Sheet.setHyperlink]]: one `<hyperlink ref="A1:A5">`,
   * no cell per position); clearing removes the cells' own links and splits any range hyperlink
   * around the range ([[Sheet.removeHyperlinks]]).
   */
  private def applyHyperlink(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    refStr: String,
    target: Option[String]
  ): IO[Workbook] =
    def setOn(sheetName: SheetName, range: CellRange): IO[Workbook] =
      updateSheet(wb, sheetName) { s =>
        // `#Sheet1!A1` is the authoring dialect for an internal location (GH-406)
        target.fold(s.removeHyperlinks(range))(t =>
          s.setHyperlink(range, Hyperlink(t.stripPrefix("#")))
        )
      }
    def onDefault(range: CellRange): IO[Workbook] =
      sheetFor(wb, defaultSheetName, "hyperlink").flatMap(setOn(_, range))
    // a whole column or row (`A:A`, `3:3`) is one range link, never a cell per position
    IO.fromEither(RefType.parseWithWhole(refStr).left.map(e => new Exception(e))).flatMap {
      case RefType.Cell(ref) => onDefault(CellRange(ref, ref))
      case RefType.Range(range) => onDefault(range)
      case RefType.QualifiedCell(sheetName, ref) => setOn(sheetName, CellRange(ref, ref))
      case RefType.QualifiedRange(sheetName, range) => setOn(sheetName, range)
    }

  /**
   * Add a chart through the same construction path as `chart add` (GH-407). The default sheet is
   * re-resolved by name against the CURRENT workbook (earlier batch ops may have changed it);
   * qualified data/at refs work without a default sheet, exactly like the CLI command.
   */
  private def applyAddChart(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    op: BatchOp.AddChart
  ): IO[Workbook] =
    val sheetIO: IO[Option[Sheet]] = defaultSheetName match
      case None => IO.pure(None)
      case Some(name) =>
        IO.fromEither(wb(name).left.map(e => new Exception(e.message))).map(Some(_))
    sheetIO.flatMap { sheetOpt =>
      com.tjclp.xl.cli.commands.ChartCommands
        .buildChartAdd(
          wb,
          sheetOpt,
          op.chartType,
          op.grouping,
          op.data,
          op.categories,
          op.seriesNames,
          op.seriesColors,
          op.title,
          op.legend,
          op.at
        )
        .map(_._1)
    }

  private def applyRemoveComment(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    refStr: String
  ): IO[Workbook] =
    IO.fromEither(RefType.parse(refStr).left.map(e => new Exception(e))).flatMap {
      case RefType.Cell(ref) =>
        sheetFor(wb, defaultSheetName, "remove-comment").flatMap { sheetName =>
          updateSheet(wb, sheetName)(_.removeComment(ref))
        }

      case RefType.QualifiedCell(sheetName, ref) =>
        updateSheet(wb, sheetName)(_.removeComment(ref))

      case _ =>
        IO.raiseError(
          new Exception(s"batch remove-comment requires single cell ref, not range: $refStr")
        )
    }

  /**
   * A `clear` of contents, styles and/or comments, as the clear verb does it: GH-714 — a contents
   * clear takes a cleared anchor's whole spill and leaves the cells of a live spill whose anchor
   * stays as they were, returned for the `SPILL_CELLS_SKIPPED` warning
   * ([[DynamicArrayAuthoring.clearContents]], against `spillsOn`). GH-886 — a contents clear keeps
   * formatting and merges; `all` drops the cells and unmerges what the range touches. GH-894 —
   * `styles` unmerges what the range touches too, as Excel's Clear Formats does.
   */
  private def applyClear(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    rangeStr: String,
    all: Boolean,
    stylesFlag: Boolean,
    commentsFlag: Boolean,
    spillsOn: SheetName => Vector[DynamicArrayAuthoring.Spill]
  ): IO[(Workbook, Vector[(SheetName, DynamicArrayAuthoring.KeptSpill)])] =
    val clearContents = all || (!stylesFlag && !commentsFlag)
    for
      rangeRef <- parseRangeRef(wb, rangeStr, defaultSheetName)
      (sheetName, range) = rangeRef
      contents = Option
        .when(clearContents)(
          sheetNamed(wb, sheetName)
            .map(s =>
              DynamicArrayAuthoring
                .clearContents(s, spillsOn(sheetName), Vector(range), keepFormatting = !all)
            )
        )
        .flatten
      result <- updateSheet(wb, sheetName) { sheet =>
        val clearStyles = all || stylesFlag
        val clearComments = all || commentsFlag

        // GH-886/GH-894: a merge is formatting. A contents or comments clear keeps it; a
        // styles clear (`styles` or `all`) unmerges every merge the range touches, as Excel's
        // Clear Formats does, and resets the styles of each whole merge it unmerges.
        val s1 = contents.fold(sheet)(_.sheet)
        val overlapping = s1.mergedRanges.filter(_.intersects(range)).toVector
        val s2 =
          if clearStyles then
            // A merge inside the range is already covered; only those crossing its edge need a pass
            val crossing =
              overlapping.filterNot(m => range.contains(m.start) && range.contains(m.end))
            (range +: crossing).foldLeft(s1)((s, r) => s.clearStylesInRange(r))
          else s1
        val s3 = if clearComments then s2.clearCommentsInRange(range) else s2
        if clearStyles then overlapping.foldLeft(s3)((s, mr) => s.unmerge(mr)) else s3
      }
    yield (result, contents.fold(Vector.empty)(c => c.kept.map(c.sheet.name -> _)))

  /** Set column visibility (hide/show). */
  private def applyColVisibility(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    colStr: String,
    hidden: Boolean
  ): IO[Workbook] =
    for
      col <- IO.fromEither(Column.fromLetter(colStr).left.map(e => new Exception(e)))
      sheetName <- sheetFor(wb, defaultSheetName, s"col-${if hidden then "hide" else "show"}")
      result <- updateSheet(wb, sheetName) { sheet =>
        val props = sheet.getColumnProperties(col).copy(hidden = hidden)
        sheet.setColumnProperties(col, props)
      }
    yield result

  /** Set row visibility (hide/show). */
  private def applyRowVisibility(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    rowNum: Int,
    hidden: Boolean
  ): IO[Workbook] =
    for
      row <- IO.pure(Row.from1(rowNum))
      sheetName <- sheetFor(wb, defaultSheetName, s"row-${if hidden then "hide" else "show"}")
      result <- updateSheet(wb, sheetName) { sheet =>
        val props = sheet.getRowProperties(row).copy(hidden = hidden)
        sheet.setRowProperties(row, props)
      }
    yield result

  /** Auto-fit column widths. */
  private def applyAutoFit(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    columnsOpt: Option[String]
  ): IO[Workbook] =
    for
      sheetName <- sheetFor(wb, defaultSheetName, "autofit")
      parsedColumnsOpt <- columnsOpt match
        case Some(spec) =>
          IO.fromEither(parseAutoFitColumnsSpec(spec).left.map(msg => new Exception(msg)))
            .map(
              Some(_)
            )
        case None =>
          IO.pure(None)
      result <- updateSheet(wb, sheetName) { sheet =>
        // Determine columns to auto-fit
        val columns: List[Column] = parsedColumnsOpt.getOrElse {
          sheet.usedRange match
            case Some(range) =>
              (range.colStart.index0 to range.colEnd.index0).map(Column.from0).toList
            case None => List.empty
        }

        // GH-613: measure the sheet with its uncached formulas evaluated — a `putf` earlier in
        // the batch has no cache yet (the recalculation runs after the ops), and the fit must size
        // to the value it will show, not to its formula text
        val measured = ColumnAutoFit.withEvaluatedCaches(sheet, wb, columns)
        columns.foldLeft(sheet) { (s, col) =>
          val w = autoFitWidth(measured, col)
          val props = s.getColumnProperties(col).withWidth(w)
          s.setColumnProperties(col, props)
        }
      }
    yield result

  /**
   * Calculate auto-fit width for a column (character units). Shares the font-metric-aware
   * implementation with `col --auto-fit` and `autofit` so batch autofit cannot drift (GH-156).
   */
  private def autoFitWidth(sheet: Sheet, col: Column): Double =
    ColumnAutoFit.calculateWidth(sheet, col)

  /** Parse autofit columns spec: single column (A) or range (A:F). */
  private def parseAutoFitColumnsSpec(spec: String): Either[String, List[Column]] =
    if spec.contains(':') then
      CellRange
        .parse(spec)
        .left
        .map(err => s"Invalid autofit columns '$spec': $err")
        .map(range => (range.colStart.index0 to range.colEnd.index0).map(Column.from0).toList)
    else
      Column
        .fromLetter(spec)
        .left
        .map(err => s"Invalid autofit columns '$spec': $err")
        .map(col => List(col))

  /**
   * A `define-name` / `remove-name` op's `scope` — the verb's `-s` — as the sheet it names:
   * `INVALID_SHEET_NAME` (the verb's) for a name Excel rejects, `SHEET_NOT_FOUND` with the CLI's
   * one text and did-you-mean candidates for a sheet the book lacks. The sheet is matched by the
   * rule of the verb's `-s` and of every op's `sheet` key ([[Resolve.named]], #752: exact, else
   * ignoring case) and returned in the tab's own spelling. None is the workbook scope. The mutation
   * itself is `SheetCommands.defineName` / `removeName` (GH-462); the caller adds the op index.
   */
  private def nameScope(wb: Workbook, scope: Option[String]): IO[Option[SheetName]] =
    scope.fold(IO.pure(Option.empty[SheetName])) { s =>
      SheetCommands.sheetName(s).flatMap { name =>
        IO.fromEither(
          Resolve.named(wb, name).map(sheet => Some(sheet.name)).left.map(CliException(_))
        )
      }
    }

  /**
   * Add a new sheet to the workbook. Refusals are the verb's (`SheetCommands`, GH-608):
   * `INVALID_SHEET_NAME`, `DUPLICATE_SHEET`, `SHEET_NOT_FOUND` for the `after` anchor.
   */
  private def applyAddSheet(
    wb: Workbook,
    name: String,
    afterOpt: Option[String]
  ): IO[Workbook] =
    for
      sheetName <- SheetCommands.sheetName(name)
      // Excel compares sheet names case-insensitively: `data` beside `Data` is a duplicate tab
      // that Excel repairs on open, so refuse it like Workbook.rename/insertAt do.
      _ <-
        if wb.sheets.exists(_.name.value.equalsIgnoreCase(sheetName.value)) then
          IO.raiseError(
            SheetCommands.duplicateSheet(
              name,
              s"Sheet '$name' already exists (sheet names are case-insensitive). Available: ${wb.sheetNames.map(_.value).mkString(", ")}"
            )
          )
        else IO.unit
      newSheet = Sheet(sheetName)
      result <- afterOpt match
        case Some(after) =>
          for
            afterName <- SheetCommands.sheetName(after)
            idx = wb.sheetIndexOf(afterName).getOrElse(-1)
            _ <- if idx < 0 then IO.raiseError(SheetCommands.sheetNotFound(after, wb)) else IO.unit
            inserted <- IO.fromEither(
              wb.insertAt(idx + 1, newSheet).left.map(SheetCommands.domain)
            )
          yield inserted
        case None =>
          IO.pure(wb.put(newSheet))
    yield result

  /**
   * Rename a sheet and every reference to it (GH-559): cell formulas on every sheet, defined names,
   * CF and DV formulas follow the rename through `SheetRenamer.renameLocated`, caches preserved.
   * The verb's own rename (`SheetCommands.renamed`), so a refusal carries the same code, hint and
   * location under `BATCH_OP_FAILED` (GH-608).
   */
  private def applyRenameSheet(
    wb: Workbook,
    from: String,
    to: String
  ): IO[Workbook] =
    SheetCommands.renamed(wb, from, to)

  /**
   * Apply a copy range operation, respecting qualified sheet refs on each side.
   *
   * Source and target may each be qualified (e.g. `Sheet2!A1`). If unqualified, the default sheet
   * is used. An error is raised if the default is missing and either side lacks qualification.
   * Delegates actual cell copying to [[CopyOps.copyRange]] which handles overlapping copies,
   * formula shifting, and style preservation.
   */
  private def applyCopyRange(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    sourceStr: String,
    targetStr: String,
    valuesOnly: Boolean,
    recalcDependents: Boolean,
    spillsOn: SheetName => Vector[DynamicArrayAuthoring.Spill]
  ): IO[(Workbook, Vector[OffGridHit])] =

    def parseSide(label: String, s: String): IO[(Option[SheetName], Either[ARef, CellRange])] =
      IO.fromEither(
        RefType.parse(s).left.map(e => new Exception(s"Invalid $label ref '$s': $e"))
      ).map {
        case RefType.Cell(ref) => (None, Left(ref))
        case RefType.Range(r) => (None, Right(r))
        case RefType.QualifiedCell(sheet, ref) => (Some(sheet), Left(ref))
        case RefType.QualifiedRange(sheet, r) => (Some(sheet), Right(r))
      }

    /** Each side by THE rule: its own qualifier, else the scoped default, else the only sheet. */
    def resolveSheetName(label: String, qualified: Option[SheetName]): IO[SheetName] =
      sheetFor(wb, qualified.orElse(defaultSheetName), s"copy $label")

    for
      (srcQualified, srcEither) <- parseSide("source", sourceStr)
      (tgtQualified, tgtEither) <- parseSide("target", targetStr)
      sourceSheetName <- resolveSheetName("source", srcQualified)
      targetSheetName <- resolveSheetName("target", tgtQualified)
      sourceSheet <- IO.fromEither(wb(sourceSheetName).left.map(e => new Exception(e.message)))
      targetSheet <- IO.fromEither(wb(targetSheetName).left.map(e => new Exception(e.message)))

      sourceRange = srcEither match
        case Left(ref) => CellRange(ref, ref)
        case Right(r) => r

      // Auto-expand single-cell target to match source dimensions
      targetRange = tgtEither match
        case Right(r) => r
        case Left(ref) =>
          val srcCols =
            Column.index0(sourceRange.colEnd) - Column.index0(sourceRange.colStart)
          val srcRows =
            Row.index0(sourceRange.rowEnd) - Row.index0(sourceRange.rowStart)
          val endRef = ARef.from0(
            Column.index0(ref.col) + srcCols,
            Row.index0(ref.row) + srcRows
          )
          CellRange(ref, endRef)

      _ <- IO.fromEither(
        CopyOps.validateDimensions(sourceRange, targetRange).left.map(new Exception(_))
      )
      // GH-714: the copy onto the target's dynamic arrays, as the copy verb applies it: a copied
      // whole spill must have room, an overwritten anchor's spill is released
      _ <- CopyOps
        .copiedSpillBlocked(sourceSheet, sourceRange, targetSheet, targetRange, valuesOnly)
        .fold(IO.unit)(spill => IO.raiseError(CliException(CliError.fromSpillBlocked(spill))))
      release <- IO.fromEither(
        CopyOps
          .releasedBy(sourceSheet, sourceRange, targetSheet, targetRange, spillsOn(targetSheetName))
          .left
          .map(spill => CliException(CliError.fromSpillBlocked(spill)))
      )
      // GH-628: the copy reports every target cell the displacement wrote #REF! into
      copied <- IO.fromEither(
        CopyOps
          .copyRangeReporting(
            wb,
            sourceSheet,
            sourceRange,
            targetSheet,
            targetRange,
            valuesOnly,
            recalcDependents,
            release = release
          )
          .left
          .map(e => new Exception(e.message))
      )
    yield copied

  /**
   * Add one conditional-formatting rule to a range (GH-324). Rule DSL + dxf flags are parsed by
   * [[CfRuleParser]]; priorities are auto-stamped by `Sheet.conditionalFormat` in add order.
   */
  private def applyConditionalFormat(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    rangeStr: String,
    ruleStr: String,
    bold: Boolean,
    italic: Boolean,
    underline: Boolean,
    strike: Boolean,
    bg: Option[String],
    fg: Option[String]
  ): IO[Workbook] =
    for
      rangeRef <- parseRangeRef(wb, rangeStr, defaultSheetName)
      (sheetName, range) = rangeRef
      dxf <- IO.fromEither(
        CfRuleParser.buildDxf(bold, italic, underline, strike, bg, fg).left.map(new Exception(_))
      )
      rule <- IO.fromEither(CfRuleParser.parse(ruleStr, dxf).left.map(new Exception(_)))
      result <- updateSheet(wb, sheetName)(_.conditionalFormat(range, rule))
    yield result

  /**
   * Set or clear the sheet-level autoFilter (GH-432). The range accepts qualified refs
   * (`Sheet2!A1:M29`); the clear form targets the default (--sheet) sheet. Validation lives in
   * [[AppearanceOps.applyAutoFilter]], shared with the `xl autofilter` command.
   */
  private def applyAutoFilterOp(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    rangeStrOpt: Option[String],
    clear: Boolean
  ): IO[Workbook] =
    rangeStrOpt match
      case Some(rangeStr) =>
        for
          rangeRef <- parseRangeRef(wb, rangeStr, defaultSheetName)
          (sheetName, range) = rangeRef
          result <- updateNamedSheetE(wb, sheetName)(
            AppearanceOps.applyAutoFilter(_, Some(range), clear)
          )
        yield if clear then result else AppearanceOps.syncFilterDatabase(result, sheetName, range)
      case None =>
        updateSheetE(wb, defaultSheetName, "autofilter")(
          AppearanceOps.applyAutoFilter(_, None, clear)
        )

  // ========== Utilities ==========

  /**
   * Parse a range reference (possibly qualified with sheet name); an unqualified one lands on the
   * sheet THE rule gives it ([[sheetFor]]). A single cell is a 1x1 range.
   */
  private def parseRangeRef(
    wb: Workbook,
    rangeStr: String,
    defaultSheetName: Option[SheetName]
  ): IO[(SheetName, CellRange)] =
    IO.fromEither(RefType.parse(rangeStr).left.map(e => new Exception(e))).flatMap {
      case RefType.Range(range) =>
        sheetFor(wb, defaultSheetName, "op").map(name => (name, range))
      case RefType.QualifiedRange(sheetName, range) =>
        IO.pure((sheetName, range))
      case RefType.Cell(ref) =>
        sheetFor(wb, defaultSheetName, "op").map(name => (name, CellRange(ref, ref)))
      case RefType.QualifiedCell(sheetName, ref) =>
        IO.pure((sheetName, CellRange(ref, ref)))
    }

  /**
   * The sheet `name` names, matched as every sheet key and ref qualifier is (`Workbook.apply`,
   * #752: exact, else ignoring case); None when it names no sheet.
   */
  private def sheetNamed(wb: Workbook, name: SheetName): Option[Sheet] = wb(name).toOption

  /** The tab's own spelling of `name`, or `name` itself when it names no sheet. */
  private def tab(wb: Workbook, name: SheetName): SheetName =
    sheetNamed(wb, name).fold(name)(_.name)

  /** `SHEET_NOT_FOUND` with the CLI's one text and did-you-mean candidates. */
  private def sheetNotFound(wb: Workbook, sheetName: SheetName): CliException =
    sheetNotFound(wb.sheetNames.map(_.value).toVector, sheetName)

  /**
   * The same from the workbook's sheet names alone, for the streaming writer, which knows them from
   * `workbook.xml` and must refuse a missing sheet with the very text the in-memory batch reports —
   * `Resolve.sheetNotFound`'s `Sheet not found: X. Available: …`, the text every verb carries
   * (GH-608 unified the sheet verbs and the batch ops on it).
   */
  def sheetNotFound(names: Vector[String], sheetName: SheetName): CliException =
    CliException(Resolve.sheetNotFound(names, sheetName.value))

  /** Update a sheet in the workbook, raising error if sheet not found. */
  private def updateSheet(wb: Workbook, sheetName: SheetName)(
    f: Sheet => Sheet
  ): IO[Workbook] =
    IO.fromEither(Resolve.named(wb, sheetName).left.map(CliException(_)))
      .map(sheet => wb.put(f(sheet)))

  /**
   * Update the default sheet — the one THE rule gives the op ([[sheetFor]]) — with a validated
   * (Either-returning) transform. Used by the appearance ops (GH-358) whose appliers pre-validate
   * and report clean errors.
   */
  private def updateSheetE(
    wb: Workbook,
    defaultSheetName: Option[SheetName],
    opName: String
  )(f: Sheet => XLResult[Sheet]): IO[Workbook] =
    sheetFor(wb, defaultSheetName, opName).flatMap(updateNamedSheetE(wb, _)(f))

  /**
   * Update a named sheet with a validated (XLResult-returning) transform; its typed refusal
   * (GH-617: `INVALID_ARGUMENT` for a value or flag the applier refuses) rides under
   * `BATCH_OP_FAILED` with its own text, hint and candidates.
   */
  private def updateNamedSheetE(
    wb: Workbook,
    sheetName: SheetName
  )(f: Sheet => XLResult[Sheet]): IO[Workbook] =
    IO.fromEither(Resolve.named(wb, sheetName).left.map(CliException(_))).flatMap { sheet =>
      IO.fromEither(f(sheet).left.map(err => CliException(CliError.fromXLError(err, None))))
        .map(wb.put)
    }
