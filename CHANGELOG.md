# Changelog

All notable changes to the XL project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Added

- `PageLayout.plan` computes a headless page plan in points from the modeled print area, paper,
  margins and visible row and column sizes. It includes repeated titles, centering and page order.
  Fixed scale honors caller-supplied breaks. Fit To ignores them and defaults each missing count
  to one page. A plan can use extra pages at the 10% minimum and clip oversized cells.
  XLSX and XLSB readers distinguish inactive fit counts from Fit To. Rebuilding the six
  affected XLSX fixtures now preserves fixed scale instead of enabling Fit To. New fit
  counts activate Fit To unless explicitly disabled. Unknown paper codes require an
  explicit paper selection. Wrapped row heights are estimates. PDF export is unchanged
  ([#686](https://github.com/TJC-LP/xl/issues/686)).
- `xl batch` now accepts `insert-rows`, `delete-rows`, `insert-cols` and `delete-cols`
  ([#583](https://github.com/TJC-LP/xl/issues/583)). Give a one-based row or column letter in
  `at` and an optional positive integer `count`. The operations rewrite references across sheets
  and require in-memory execution. They appear in batch help, the schema and unknown-op diagnostics.
- `xl --json put` and `putf` show before and after values for up to ten directly targeted
  cells, with the full count and a truncation flag. A failed `--strict` recalculation
  reports the failing cells under `data.recalc.errors` while withholding the output.
  Streaming writes keep their existing behavior ([#591](https://github.com/TJC-LP/xl/issues/591)).
- `insert-rows --format-from above|below` and `insert-cols --format-from left|right` can
  copy adjacent cell styles, axis styles, size and outline level into a blank band. The default
  remains `none` ([#889](https://github.com/TJC-LP/xl/issues/889)).
- `copy-sheet Summary --from template.xlsx --styles-only [--as Report]` adds a blank
  formatted sheet to another workbook. `TEMPLATE_STYLES_ONLY` reports the limits on
  theme colors, names and rules. The two-name form still copies within a workbook
  ([#887](https://github.com/TJC-LP/xl/issues/887)).
- `xl audit` lists unlocked formula cells on protected sheets as notes. The new
  `unlockedFormulas` field in JSON and `WorkbookAudit` leaves `--fail-on-findings`
  unchanged ([#865](https://github.com/TJC-LP/xl/issues/865)).
- `PageSetup` can read and write common paper sizes, printed gridlines and headings, and
  horizontal and vertical centering in XLSX and XLSB worksheets ([#685](https://github.com/TJC-LP/xl/issues/685)).
  To turn off a flag in an existing worksheet, set it to `Some(false)`.
  Rebuilding an XLSX without its source context now retains the paper size and explicit
  print flags, including false values. This changes the worksheet XML for six test fixtures.

- `PageSetup.repeatColumns` accepts a checked column span such as `RepeatColumns.parse("A:B")`.
  A worksheet can now repeat rows and columns together. Changing one span with `copy` keeps
  the other. Structural edits shift, trim or remove the affected span ([#685](https://github.com/TJC-LP/xl/issues/685)).
- `xl cell` shows indentation and per-side border colors. It also prints the merged
  range for both the anchor and other cells when the workbook is loaded, matching
  JSON's existing `mergedInto` field. Set an indent with `xl style --indent` or the
  batch `style` operation's `indent` field. A positive level changes General to Left
  unless an alignment is specified. Zero clears the indentation
  ([#888](https://github.com/TJC-LP/xl/issues/888)).

### Changed

- The evaluator now selects which formula results CLI edits save and report
  ([#587](https://github.com/TJC-LP/xl/issues/587)). Changes to names and cell formatting
  still refresh their readers and dependents while preserving unrelated cached values.
- Derived formula evaluators share their inherited settings. Defined names and referenced
  formulas still establish their own scope ([#734](https://github.com/TJC-LP/xl/issues/734)).
- Iterative recalculation reuses the completed Gauss–Seidel sweep for the next round.
  Jacobi builds each round from the previous results using the same member references
  ([#904](https://github.com/TJC-LP/xl/issues/904)).
- `Sheet.put` with multiple entries and `Sheet.putTyped` now apply codec styles in the bulk
  cell build. The last value and last supplied style at a repeated address still win
  independently (#907).

### Fixed

- A single-output, one-variable data table can use a lookup inside its own range when
  its numeric axis never selects the lookup's cell. The optimization requires one table,
  up to 4,096 axis cells and 32 distinct integers. Books with multi-cell arrays,
  unparseable formulas, unresolved names, opaque XLSB formulas or uncertain choices retain the
  full lookup range
  ([#905](https://github.com/TJC-LP/xl/issues/905)).
- In-memory `put` and `putf` now check the entire range size for explicit lists. A range
  larger than 2³² cells could previously accept a short list and write only its first cells
  ([#591](https://github.com/TJC-LP/xl/issues/591)).
- Workbook recalculation refreshes dynamic spill cells and their readers when the result keeps
  its saved dimensions. Changing a source of `SORT` now updates a formula reading its second
  result in the same `put` ([#737](https://github.com/TJC-LP/xl/issues/737)).
- Workbook edits without `-o` or `-i` now report `OUTPUT_REQUIRED` (exit 2) before XL opens the
  input file. Batch inspection still works without an output path ([#584](https://github.com/TJC-LP/xl/issues/584)).
- Streaming XLSX style edits preserve vertical centering, distributed and center-across-selection
  horizontal alignment, and wrapping stored as `wrapText="true"`
  ([#888](https://github.com/TJC-LP/xl/issues/888)).
- `SUMPRODUCT(ROW(A:A))` now sums all 1,048,576 row positions even when the sheet contains
  only a few cells. `SUMPRODUCT(COLUMN(1:1))` likewise sums every column position.
  Products that also read a mask keep their shared range bounds (#732).
- `SUMPRODUCT((A:XFD="")*1)` now counts blank cells outside the used area, including all
  17,179,869,184 cells on an empty sheet ([#758](https://github.com/TJC-LP/xl/issues/758)).

### Performance

- A literal `OFFSET` over constants or blanks can now track its shifted rectangle and skip
  unrelated edits, including under `SUM` or arithmetic with literals. Formula targets,
  self-reads, computed offsets and `INDIRECT` keep dynamic recalculation ([#792](https://github.com/TJC-LP/xl/issues/792)).

### Breaking

- Positional pattern matches on `WorkbookAudit` need one more trailing field for
  `unlockedFormulas`. Existing construction calls can omit it.
- `PageSetup` adds four trailing fields, `paperSize`, `printOptions`, `repeatColumns` and
  `unmodeledPaperCode`. Update positional extractor patterns to match thirteen fields.
  Existing nine-argument construction and copy calls have compatibility overloads.
- Plain sheet-local column and mixed print titles now live in `Sheet.pageSetup` on XLSX
  and XLSB model reads. Use `Workbook.effectiveDefinedNames` to include modeled print titles
  when listing names. Attributed or unsupported titles stay in `metadata.definedNames`.

## [0.29.2] - 2026-12-14

### Fixed

- `xl --stream view` with many ranges over an `.xlsb` no longer rebuilds the workbook's
  defined-name and external-reference dictionaries for every range. Each window used to pay for
  every defined name in the book (about 0.1 s per window on the JVM at 120k names, near-empty
  sheets included); the dictionaries are now built once per read and each sheet adds only its own
  local names. Loading, `names` and other XLSB reads that decode formulas on several sheets share
  them too.

## [0.29.1] - 2026-12-13

### Added

- `xl view` accepts several ranges in one call ([#1190](https://github.com/TJC-LP/xl/issues/1190)).
  JSON returns one view or error per range in request order. Use `--format ndjson` for a line
  as each range finishes. With `--stream`, XLSX and XLSB share one bounded shared-string index
  across the reads. Multi-range views report hidden lines and honor `--skip-hidden` in both modes.
  A misplaced workbook in `xl view book.xlsx A1:B4` now reports the missing `--file` flag and
  keeps the `-f book.xlsx` hint.

## [0.29.0] - 2026-12-12

XL now reads, edits, streams and writes Excel binary workbooks (`.xlsb`). Conversion between
binary and XML formats checks what the destination can represent before replacing a file.
Large XLSX and XLSB row streams can move growing indexes to temporary disk. Recalculation
speeds up repeated lookups and improves compatibility with Excel for arrays, financial
formulas and workbooks that use the 1904 date system. `xl audit` and `xl lint` catch more
problems before a workbook reaches Excel.

### Upgrading from 0.28.x

- **Breaking changes for Scala clients.** Recompile against 0.29.0. Match
  `EvalError.EvalFailed(reason, context, cycle)` with three fields. Build graphs with
  `QualifiedGraph.of(wb)` and use the graph's accessors. The public constructor, `copy`
  and pattern extractor are gone.
- Check exhaustive matches for `FormulaKind.OpaqueBinary` and `SourceContent.Xlsb`.
  Prefer field access over positional patterns on records that gained fields, including
  `Sheet`, `CellStyle`, `ColumnProperties`, `RichText`, `WorkbookMetadata`, `SourceContext`
  and `WorkbookAudit`. Code that constructs financial expressions with `TExpr` builders
  can keep those calls. The raw argument types changed as detailed under #964 below.
- The aggregate `xl` now includes `xl-office-crypto`, which depends on Apache POI 6.0.0
  for the Office encryption container. Applications that only need unencrypted workbook
  I/O can depend on `xl-cats-effect` directly.

### Added

- **Native XLSB support.** Use the same `Workbook` model and `ExcelIO` row streams for
  binary and XML workbooks. A save of an unchanged, unencrypted XLSB preserves the
  original archive. Edits can retain unsupported binary formulas with their tokens and
  cached results. `Excel.readXlsbValues` takes a values-only snapshot. The binary
  `xl lint` checks cover worksheet structure, cell coordinates, style and shared-string
  references, row indexes and data tables.
- **Workbook conversion.** Run `xl -f source.xlsx -o target.xlsb convert` or use
  `WorkbookConversion.convert` in Scala. By default, a reported loss leaves the
  destination untouched. Use `--allow-loss` to accept omissions and see their locations.
  Conversion carries supported charts, drawings, PivotTables, filters, sparklines and
  threaded comments. Use XLSM or XLSB as the destination to keep a VBA project.
- **Password-protected XLSB.** Use `OfficeCrypto.readXlsb` and `OfficeCrypto.writeXlsb`
  in Scala. The CLI accepts `XL_INPUT_PASSWORD` and `XL_OUTPUT_PASSWORD` through the
  environment and keeps the input password by default when editing encrypted files.
- **Data-validation lint** (#1175). `xl lint` and `Excel.lint` report `dv-formula-rejected` when
  a reference operator or array constant causes Excel to remove a validation on open. The new
  three-argument overloads of `WorkbookLint.lint`, `lintBytes`, `lintStream` and `lintStreamBytes`
  accept a `ValidationFormulaCheck` to enable this rule. Existing overloads keep it off.
- Workbook and worksheet editing protection, cell locks and write reservations now round-trip in XLSB and XLSX. Saving a detached workbook retains its worksheet permissions and password verifier.
  Protection attributes the model cannot represent (an empty `password`, a non-boolean flag, an incomplete ISO verifier) read as their defaults and ride through saves verbatim instead of failing the read.

- **`ColumnProperties.customWidth`, `ColumnProperties.withWidth` and `Sheet.baseColumnWidth`**
  (#869): OOXML's `customWidth` flag (true when a width was set on purpose; `withWidth` sets a
  width and marks it so) and `<sheetFormatPr baseColWidth>`. Both fields have defaults.
  Code that sets a width with `copy(width = …)` should use `withWidth`.
- **`xl audit` notes three of Excel's background error-checking rules** (#865): `Formula
  inconsistent with other formulas in the region` (the formulas either side of a cell, in its row
  or column, are the same formula in R1C1 terms and the cell's differs), `Formula omits adjacent
  cells` (a one-column or one-row range in the formula's own column or row stops one cell short
  of a number constant) and `Number stored as text` (a text cell that reads as a plain decimal number).
  Each is a note with the cell and what the rule saw, never a finding, so `--fail-on-findings` is
  unaffected; `--json` gains `inconsistentFormulas`, `formulasOmittingCells` and `numbersAsText`
  (`[{ref, message}]`), and `WorkbookAudit` the same three fields. A book's `<ignoredErrors>` are
  not read yet, and the audit does not yet check for formulas in unlocked cells.

- `xl audit` notes a `SUMPRODUCT` over whole columns that reads no blank tail (with the reason) or whose blank row's product is an error; JSON key `sumproductTails` (#740).
  **Behaviour change:** `xl audit --json` gains `sumproductTails`; no computed value changes.

### Changed

- **Streaming XLSX and XLSB** (#1182–#1186). Row reads and writes use bounded heap as row
  counts grow for a fixed workbook structure, row size and input chunk size. Large string,
  formula and cell metadata indexes can use temporary disk. Allow space for these indexes
  and for uncompressed worksheet data during writes. Set `XL_SPILL_DIR` for the CLI or
  `ExcelIO.withSpillDir` in Scala to choose the scratch directory. `xl --stream stats`
  processes bounded batches. When a sheet has no declared dimensions, `xl sheets` uses
  that directory and shares one XLSX string lookup across the sheets it scans.
- **A cycle failure carries a structured marker** (#751). `EvalError.EvalFailed` has a third field, `cycle: Option[EvalError.CycleKind]` (`Reentry`, `CellDepth`, `SpillDepth`, `DefinedName`), set where a cycle surfaces; xl classifies cycles by it, never by message text. **Breaking:** patterns on `EvalFailed` must name three fields, and equality compares the marker; construction with one or two arguments is unchanged. Messages are unchanged.
- Criteria functions (COUNTIF, SUMIF(S), AVERAGEIF(S), MINIFS, MAXIFS) and exact lookups (MATCH, XMATCH, XLOOKUP, VLOOKUP) over a range that a defined name, OFFSET or LET computes now use the recalculation's column index, as written ranges already did: 2,000 `SUM(COUNTIF(dyn,{1,2,3,4,5}))` over a 20,000-row `OFFSET(…,COUNTA(…))` name took 11.7 s and now take 1.7 s (#744). No results change. **Behaviour change:** none.
- A structural edit on a book with many `INDEX`/`XLOOKUP` formulas parses each of them once instead of twice (#864). **Behaviour change:** none.
- INDEX over a whole axis of a large declared range (`INDEX($A$2:$A$100000,0)`, `INDEX(B1:M50000,0,k)`) no longer costs time in proportion to the declared size: 2,000 such formulas over 200 rows of data took 3.2–4.6 s with ranges declared to row 100,000 against 1.3–2.3 s declared to row 300, and now take the same time at both sizes (#736). No results change. **Behaviour change:** none.
- Exact MATCH, XMATCH, XLOOKUP (match_mode 0 or 2) and VLOOKUP over a single column are answered from the pass's per-column equality index instead of a linear scan, so a book with one lookup per row recalculates in linear instead of quadratic time (#1148). Results are unchanged. Results are unchanged.
- Documented how `CELL(info)` behaves without a reference (#1143). Position, width and
  number-format queries use the formula's own cell. `filename` uses the current sheet.
  `contents` and `type` require an explicit reference. Excel uses the stored active cell.
- Applying a `Patch.Batch` that holds runs of `Put`s is 2 to 3 times faster on 1,000 to 100,000 puts (#907). **Behaviour change:** none.

### Fixed

- **A failed LET binding retains the original cycle marker** (#1180). A lookup that reads
  a cyclic LET result now returns `#VALUE!`, including through nested bindings. An unrelated
  evaluation failure still fails the lookup.
- **Worksheet zoom and number formats survive conversion.** XML output retains each
  sheet's Page Layout zoom (`zoomScalePageLayoutView`). XLSB reads keep the active zoom
  even if an inactive view has an invalid cached percentage. Locale-sensitive built-in
  number formats keep their original IDs, including accounting formats in detached
  workbooks. Genuine custom codes receive separate IDs.
- XLSB saves accept calculated numeric caches such as `=1/3`. Added worksheets, styles and drawings use relative package relationships. Binary lint follows cell metadata prefixes and honors `--max-size`.
- XLSB conversion preserves PivotTable value-sort scopes, Office task panes, classification labels and named styles containing XML-forbidden characters. Named styles retain independent editable formats, including when two styles look identical.
- Source-backed XLSB edits add, update and remove defined names. Sheet copies rebind their local names and table formulas. Conversion carries Office 2010 validations, page breaks, worksheet custom properties and supported sort conditions. Same-format file conversion verifies archive checksums and copies the original bytes.
- Fresh SpreadsheetML sheet-format records emit `baseColWidth` in attribute-name order. The worksheet XML bytes change when a base column width is present.
- SWITCH over an array constant (or, in an array formula, any array) picks element by element, as in Excel: `=SUM(SWITCH({1,2},1,5,2,6))` is 11 and `=SWITCH({1,2},1,5,2,6)` spills `{5,6}` (#1161). **Behaviour change:** these were 5 (the first element) before.
- INDEX, VLOOKUP, HLOOKUP and XLOOKUP in a plain cell keep the first element of an array constant held in a defined name, as for an inline constant; `=SUM(INDEX(B1:B3,Ks))` with `Ks` = `{1,3}` is 10 instead of an error (#1166). **Behaviour change:** the error result is gone.
- In a plain cell, INDEX, VLOOKUP, HLOOKUP and XLOOKUP keep the first element of an array constant, as Excel's legacy evaluation does (#1154). **Behaviour change:** `=SUM(INDEX(B1:B3,{1,3}))` is 10 (was 40) and `=SUM(VLOOKUP({1,2},A1:B3,2,0))` is 10 (was 30); array formulas are unchanged.
- Parallel exact lookups of one column build its equality index once instead of once per racing worker (#1155). Results are unchanged; CPU and peak memory during the first parallel wave drop.
- Renaming a sheet now rewrites a formula that calls a function xl does not know and repeats the sheet on a range end (`=MYADDIN(Data!A1:Data!B2)`); before, it refused (#1159).
- `N` and `T` read each reference `OFFSET` returns over an array of offsets or sizes, and the `#VALUE!` spill of `OFFSET` over arrays takes every input's shape (#1116, #1118). In array mode (SUMPRODUCT's arguments, an array formula) N and T now read each reference and the inputs broadcast; a plain cell's `SUM(N(OFFSET(...array...)))` is unchanged.
  **Behaviour change:** `=SUMPRODUCT(N(OFFSET(A1,ROW(A1:A3)-1,0)))` over 1, 2, 3 returns 6 (was 1); `=SUMPRODUCT(N(OFFSET(A1,{0;1},{0,1})))` returns 33 (was 1); `=SUMPRODUCT(LEN(T(OFFSET(C1,{0;1;2},0))))` returns 5 (was 2); `=SUMPRODUCT(N(OFFSET(A1,{0;-1},0)))` returns `#REF!` (was 1); `=SUMPRODUCT(N(OFFSET(B1,E1:E2,0)))` returns 40 (was 30).
  **Behaviour change:** `=OFFSET(A1,{1;2},{1,2,3})` spills 2x3 and `=OFFSET(A1,0,{0,1},{1;2})` spills 2x2 (were 2x1 and 1x2); `=OFFSET(A1,{0;-1},0)` spills `{#VALUE!;#REF!}` (was `{#VALUE!;#VALUE!}`).
  **Behaviour change:** `=Data!H1` and `=ROWS(Data!H1#)` over an uncached `OFFSET(A1,ROW(A1:A3),0)` anchor return `#VALUE!` and 3 (were 2 and 1).
- `rename-sheet` no longer refuses when a formula that names the sheet calls a function XL lacks (an unimplemented Excel function or an add-in); the sheet qualifiers are rewritten and the rest of the text is kept. A 3-D reference or text that fails to parse for another reason is still refused (#1126). **Behaviour change:** such a rename used to fail with `FORMULA_ERROR`; it now succeeds.
- `recalc` keeps the saved value of a formula that calls a function XL cannot run (an unknown, user-defined or add-in function), and cells that read it calculate from that value, instead of removing the value and turning dependents into errors (#1125). **Behaviour change:** on a full `recalc`, such a formula with a saved value now keeps it and reports `ADDIN_CACHE_KEPT`, where it was left uncached with an error before. After an edit that may reach it, a non-add-in function keeps its old error behaviour. Uncached calls and syntax errors still fail.
- IF, IFS and CHOOSE over an array constant now pick element by element in a plain cell when an aggregate reads them, as Excel does (#1111). **Behaviour change:** `=SUM(CHOOSE({1,2},A1:A3,B1:B3))` was 6, is now 66; `=SUM(IF({1,0,1},10,20))` was 10, is now 40; `=SUM(IFS({TRUE,FALSE},1,{FALSE,TRUE},2))` was 1, is now 3. Under an operator the results are unchanged.
- An `.xlsb` put, fill or copy that writes a legacy array cell's current value back now saves instead of failing with "edit XLSB formula group"; a changed value is still refused (#1146).
- A batch that renames a sheet and then clears a merge's styles on it re-spills the dynamic array the merge truncated (#1145). **Behaviour change:** the spill's cells now hold its values instead of `#SPILL!`.
- `xl --stream putf` now refuses a CELL whose second argument can never be a reference, and `TABLE(` text, exactly as non-stream `putf` does (exit 3, nothing written) (#1142). **Behaviour change:** it used to write them.
- Recalculation rewrites every cell of a legacy CSE array, not just its anchor, and a formula that reads one of those cells recalculates after the anchor (#949). **Behaviour change:** recalculated workbooks with a legacy array now carry fresh cached values in the array's non-anchor cells; dynamic arrays are unchanged. A formula that reads a cell of an array whose formula xl cannot evaluate keeps computing from that cell's saved value.
- An .xlsb book with a legacy CSE array saves after a recalculation or an edit; the array's other cells are written as cache updates of their array records. A value typed into one of those cells is still refused, as before (#949).
- `xl audit` notes a legacy array cell whose cached value is stale (JSON key `staleArrayMembers`; a note, not a finding) (#949). **Behaviour change:** `audit --json` output gains the `staleArrayMembers` key.
- `putf` and `batch` `putf` refuse a formula containing `CELL(info, ref)` whose second argument can never be a reference (a literal, arithmetic or an empty argument), with a "no cell reference" error and nothing written; xl used to write a file that Excel for Mac refused to open (-2700) (#1103). **Behaviour change:** putf of a CELL with a non-reference second argument is now refused instead of writing a file Excel cannot open.
- `NPV` returns an error value found in a referenced range or array constant instead of skipping it, as Excel does (#1102). Blank, text and logical cells are still skipped. **Behaviour change:** `=NPV(0.1,A1:A2)` with A2 `=1/0` was 90.909 and is `#DIV/0!`; `=NPV(0.1,{-100,#DIV/0!,60})` was a number and is `#DIV/0!`.
- A defined name whose definition is a union of references (`Sheet1!$B$1,Sheet1!$D$1`, as Excel stores it, or the parenthesized form) now evaluates inside SUM, COUNT, AVERAGE, MIN, MAX, AREAS and INDEX's `area_num`, in plain and array formulas, and a name chained to it works (#942). **Behaviour change:** `=SUM(nmU)` over such a name was an error ("unparseable definition") and is now the sum of every area (12 for B1=7, D1=5, as in Excel); `=SUM((Sheet1!$B$1,Sheet1!$D$1))` through a parenthesized name was `#VALUE!` and is now 12.
- A union-bodied name in a value position (`=nmU`, `=nmU+1`) and `COUNTBLANK(nmU)` give `#VALUE!`, as Excel does (#942). **Behaviour change:** these were errors reporting an unparseable definition; they are now `#VALUE!` with a message that a multi-area reference is not a value here.
- A reference that would denote more than 65,536 areas (names reusing one another, each doubling the union) is `#VALUE!` instead of exhausting time or memory, and a union name whose computed area reads the name again is `#REF!`, the name-cycle error (#942).
- Recalculation orders the precedents of a union-bodied name before the cells that read it, and the dependency graph knows exactly which cells such a name reads (#942). **Behaviour change:** `=SUM(nmR)` over `=3+4` and `=B1-2` is 12 on the first recalc; an edit outside a union name's areas no longer withdraws its readers' caches as an unknown (blind) name.
- **`ADDRESS` and `CHOOSE`'s index lift over arrays in array formulas; `OFFSET` over an array of offsets is `#VALUE!` (#732).** In a dynamic-array formula or `evala`, `ROW(A1:A3)` and `COLUMN(A1:C1)` arrays now flow through `ADDRESS` (every argument) and `CHOOSE`'s index, element by element, as in Excel 365: `=ADDRESS(ROW(A1:A3),1)` is `{"$A$1";"$A$2";"$A$3"}`, `=CHOOSE(ROW(A1:A3),"a","b","c")` is `{"a";"b";"c"}`, and `=CHOOSE({1,2},A1:A3,B1:B3)` spills 3x2. An index past the values or below 1 is `#VALUE!` at that position. See #1111 for `CHOOSE` inside an aggregate in a plain cell. **Behaviour change:** in an array formula, `ADDRESS` over an array argument returns an array (was its first element).
- **Behaviour change:** in an array formula, `CHOOSE` over an array index returns an array (was the first element or one column); `SUM(CHOOSE({1,2},A1:A3,B1:B3))` is 66 (was 6).
- **Behaviour change:** in an array formula, `OFFSET(A1,ROW(A1:A3),0)` is `#VALUE!` in each of its three cells (was the value at the first offset).
- `COUNTA` and `COUNTBLANK` over a range computed at run time (`INDIRECT`) that holds the formula's own cell now report the circular reference instead of counting the cell (#916).
  **Behaviour change:** `=COUNTA(INDIRECT("A1:A10"))` in A5 was 3 and is now a circular-reference error; `COUNTBLANK` likewise.
- **Evaluator: a typed `Aggregate` over a computed reference resolves it (#863).** `TExpr.Aggregate(id, RangeLocation.Computed(expr))` returned `#VALUE!` (COUNT returned 0, COUNTA returned 1) because the computed reference was never resolved; it now aggregates the cells the expression yields. The parser never builds this node, so formulas read from a workbook are not affected. **Behaviour change:** library callers that build the node get the aggregate instead of `#VALUE!`, 0 or 1.
- **Evaluator: `ROWS` and `COLUMNS` count an operator expression whole in a plain cell (#940).** `=ROWS(A1:C1*1)` was `#VALUE!` and is now 1, and `=COLUMNS(B1:C1*1)` was `#VALUE!` and is now 2, matching Excel for Mac 16.115; the operand was being cut to one cell by implicit intersection before it was counted. `=ROWS(SUM(A1:A10*1))` in a plain cell off the range is still `#VALUE!` where Excel gives 1 (the rest of #940). **Behaviour change:** `=ROWS(A1:C1*1)` and `=COLUMNS(B1:C1*1)` in a plain cell `#VALUE!` -> 1 and 2. **Behaviour change:** `=ROWS(A1:A10*1)` in a plain cell `1` -> 10, and `=ROWS(IF(A1:A10>2,A1:A10,A1:A3)*1)` `1` -> 10 in row 5 and `1` -> 3 in row 1.
- `xl cell` on a book of running totals (`=SUM($A$2:A2)` filled down tens of thousands of rows) no longer runs out of heap; `xl deps --depth 1` likewise (#1009). **Behaviour change:** none in results. **API:** `QualifiedGraph` is no longer a case class (no public constructor, `copy` or `unapply`).
- `NPV(rate, value1, [value2], ...)` takes up to 254 value arguments: numbers, references, ranges and array constants, discounted as one series (#972). Direct arguments read as `SUM`'s do: a reference as its cells, another expression as one value (intersected with the formula's row in a plain cell, whole in an array formula), and an error inside a computed array is returned. **Behaviour change:** `=NPV(0.1,50,60)` was refused, now ≈ 95.04.
- `NPV` at a rate of -1 is `#DIV/0!`, as in Excel (#1094). **Behaviour change:** `=NPV(-1,100,200)` was `#NUM!`, now `#DIV/0!`.
- `XIRR` is `#NUM!` where its terms overflow in double precision near the guess (#1007). **Behaviour change:** `=XIRR(A1:A3,B1:B3,-0.95)` on the issue's flows was 0.009858, now `#NUM!`.

- **#975:** `CELL("width")` uses the workbook's Normal font digit width (Calibri 11's 7 px when unknown) and unsized columns follow `baseColWidth`. **Behaviour change:** widths reported for workbooks whose Normal font is not Calibri 11 (when the host has the font), and for sheets with a `baseColWidth` other than 8, change.
- **#976:** reading a workbook by a relative path records the absolute path, and the writer's same-file check compares absolute normalized paths. **Behaviour change:** library `CELL("filename")` gains the directory (the CLI already passed absolute paths).
- **#978:** `=CELL("row",)` and `=CELL("row",1+1)` evaluate to `#VALUE!`. **Behaviour change:** a `#VALUE!` cell value instead of a host `FORMULA_ERROR` or an uncached formula.
- **#1001:** cached `CELL("width"|"format"|"color"|"parentheses")` refresh after `style`, `col` (width, hide, show), `row`, `autofit` and batch `colwidth`/`style`/`col-hide`, and after `put`/`putf` widening. **Behaviour change:** cached values in written files change to the fresh result; `--stream` writes still never recalculate.
- `view --eval` now warns when a window cell is blocked by a circular reference that lies wholly on another sheet. It showed the cell's formula text with exit 0 and no warning; it now raises `EVAL_FAILED` naming each member of the cycle and the blocked cell, and `--strict` exits 1 with `RECALC_GATE`. The warning for a cycle spanning sheets also lists the members on the other sheet. (#906) **Behaviour change:** scripts that read `view --eval` over such a window see a new warning, and `--strict` now fails.
- `view --eval` over a workbook whose calcPr iterates now warns `NOT_CONVERGED` when a cycle the window reaches does not converge from its saved values, as `audit` and `recalc` do; `--strict` exits 1 with `RECALC_GATE`. (#950) **Behaviour change:** `view --eval --strict` that exited 0 over such a book now exits 1.
- `put`, `putf`, `batch` and the other verbs that recalculate now raise `NOT_CONVERGED` in `warnings[]` when the recalculation leaves a cycle unconverged; it used to appear only in `data.text`. `recalc` still raises exactly one. `data.unconvergedCycles` is not added to these verbs. (#950) **Behaviour change:** `--json` consumers see an extra `warnings[]` entry on such writes.
- `xl eval --at` reports a cycle when the formula reads, directly or through other formulas, a cached formula on another sheet that reads the placement; it used to answer with that cache. (#729) **Behaviour change:** `eval "=Other!A1" --at D5` with `Other!A1` = `=Test!D5*2` now exits 3 with FORMULA_ERROR instead of returning the cached value.
- Recalculation no longer reports a LET-bound reference that is read only for its address as circular: `=ROWS(LET(x,A1:A3,x))` in A1 caches 3, as in Excel. A binding read as a value (`=LET(x,A1:A3,SUM(x))` in A1) stays circular. (#1006) **Behaviour change:** `ROWS(LET(x,A1:A3,x))`, `LET(x,A1:A3,ROWS(x))` and `LET(x,A1,ROW(x))` in their own range now cache a value instead of reporting a circular reference.
- Iterative recalculation seeds cycle members from cached Text, TRUE/FALSE and date values as well as Numbers (never errors, and never the empty placeholder of an uncached formula), so a latch such as `=IF(B1=76,C1,A1)` keeps its text, boolean or date after an unrelated edit, as in Excel (#910). **Behaviour change:** a cycle whose cached value is stale text now stays `#VALUE!` when it does arithmetic on it (as in Excel) instead of healing from a cold start; `IterativeCalc(..., seedFromCaches = false)` restores the cold start.

- **`batch` keeps short date and time format codes such as `m/d`, `d` and `h`** (#999). The
  put/putf `format` hint took a string as a format code only when it had a doubled date letter
  (`yy`, `mm`, …) or a structural character, so `m/d`, `d`, `h` and `m/yy`, all in Excel's Format
  Cells list, were dropped with `FORMAT_HINT_IGNORED` and the value written as General, while
  `style --format m/d` applied the same code with a warning. A string made only of date/time
  letters, `AM/PM` and date separators now counts as a code on both paths; words such as
  `medium` or `curency` still do not.

- **Excel's built-in date, time and currency formats display as Excel shows them** (#995). A
  style naming built-in number format id 15-20 by id alone displayed folded to `m/d/yy` or
  `h:mm:ss`, and ids 5, 6 and 8 to plain Currency (no whole-dollar rounding, no red or
  parenthesized negatives); id 13 lost its two-digit fraction. Those ids now read as their en-US
  Excel code (`d-mmm-yy`, `h:mm AM/PM`, `"$"#,##0_);[Red]\("$"#,##0\)`, …) and are written back
  under the same built-in id with no `<numFmt>` declaration. The ids xl writes for its named
  formats (7, 14, 21, 22) read as before. `NumFmt.excelBuiltInCodes` and `NumFmt.isBuiltInCode`
  expose the table.

- **Renders show a General number rounded to fit its column, not `#####`** (#989). A General
  number with more digits than its column could show (`0.10756634324829006` in a default column)
  rendered as `#` marks in SVG, PNG and PDF. Excel rounds the decimals away instead
  (`0.10756634`), then switches to E form with fewer digits; renders now do the same and show `#`
  marks only when not even one digit fits, or when the format is explicit (`0.00`, currency, date).
  `NumFmtFormatter.formatGeneralWithin(n, width)` is the General display rule for a given width.

- **`XNPV` refuses date text, and `XIRR` and `XNPV` read blank and zero-amount rows as desktop
  Excel does** (#985, #991). Checked against Excel 16.115 on a Mac (Windows Excel not yet checked).
  `XNPV` is `#VALUE!` when a date is text (the empty text `=""` counts as 0), when the first date is
  blank in a range that has other dates, and `#NUM!` for a blank amount or date later in the
  range; `XIRR` still reads date text, skips a row whose amount is 0 or blank whatever its date
  (a blank date included), and returns Excel's 2.98E-09 when the first amount is 0 or blank, a quirk
  copied as observed (also with a guess of 0.2 or 0.05). **Behaviour change:**
  `=XNPV(0.1,{-1000;1100},{"2/27/1900";"3/2/1900"})` was 98.8517 and is `#VALUE!`; XNPV over
  amounts `-1000, blank, blank, 1100` on dates `43831, blank, blank, 44197` was -0.26109 and is
  `#NUM!`; `XIRR` over `0, -1000, 0, 1100` on dates `43000, 43831, 43831, 44197` was 0.0997136 and
  is 2.98E-09, and over `-1000, blank, 0, 1100` on dates `43831, 43000, 43831, 44197` was `#NUM!`
  and is 0.0997136.

- **Renders and `cell` show a row's or column's style at an empty position** (#1003). Excel draws
  an empty cell in a formatted row or column with that row's format (else the column's), but the
  HTML, SVG, PNG and PDF renders and `cell` read styles only from cell records, so a yellow row
  rendered white. A position with no cell record now takes the row style, else the column style;
  a record keeps its own style, even none. New `Sheet.effectiveStyleId(ref)` answers the same
  question for library code. `cell --stream` still reports only the record's own style.
- **A new cell takes its row's or column's style** (#1002). Typing into a cell of a styled row
  or column gives it that row's style (or else the column's) in Excel, but `Sheet.put` and the
  `put`/`putf`/`batch` verbs (in memory and under `--stream`) wrote the new record with no style,
  so it showed General in a currency column. A new cell now inherits the row style, else the
  column style; an explicit style or detected format merges over it, and existing cells keep their
  own. To write an unstyled record into a styled row or column, put a `Cell` with `styleId = None`.
  Merging a number format into a style read from a file also stops writing it as General.
- **A styled column with no width no longer opens hidden in Excel** (#1004). A `<col>` that had a
  style, an outline level or a hidden flag but no width was written without `width`, and Excel
  reads a missing width as 0, so the column opened hidden (and Excel saved it back as
  `width="0" hidden="1"`). Every `<col>` now carries a width: an unsized column gets the width it
  already shows (the sheet's `defaultColWidth`, else the column Excel draws for `baseColWidth`,
  `9.140625` by default, the value Excel writes), without `customWidth`. Applies to both in-memory
  writers and the `--stream` `<cols>` rewrite.

- **`style` on a whole row or column sets a row or column style** (#1000): `style C:C` sets
  the column's `<col style>` and `style 5:5` the row's `<row s customFormat="1">`, the way Excel
  formats a whole column or row, and restyles only the cells already there. **Behaviour change:**
  `style C:C --bold` on an empty sheet wrote 1,048,576 empty bold cells (a 5 MB file whose used
  range was C1:C1048576) and `style 5:5` 16,384; both now write none. An empty cell where a styled
  row crosses the column (or a styled column crosses a newly styled row) is written with both
  formats, since a row style would otherwise hide the column's. `style A:XFD` (the whole sheet)
  sets every column's style and restyles existing row styles instead of building 17 billion cells.
  The batch `style` op and `--stream style` still refuse whole-column and whole-row ranges.

- **The xl-scripting skill's scala-cli install is pinned and verified on every platform**: the
  install page told macOS to run `brew install Virtuslab/scala-cli/scala-cli` and Windows to run
  `winget install virtuslab.scalacli`, which install whatever version those sources serve, with
  no digest. macOS now uses the verified script Linux already used, and Windows a PowerShell
  block; each downloads the v1.9.1 release asset and checks its SHA-256 before installing it.

- **Formula results follow Excel's double range** (#997). xl kept an arithmetic result as an exact
  decimal, so `=A1*A2` over `1E-300` and `3E-300` cached `3E-600`, which Excel refuses to open,
  and `=A3*A3` over `1E+200` cached `1E+400`. Every `+ - * / ^` result, and every formula's
  numeric result, is now held to Excel's double: a magnitude above the largest double is `#NUM!`,
  a nonzero one below the smallest normal double (2.2251E-308) is `0`, as in Excel. Results in
  between keep their exact digits. Typed values (`put A1 1E-600`) are unchanged.
- **`DATEDIF(start, end, "D")` counts serial days** (#983). Excel subtracts the serials, which
  include the phantom 1900-02-29, so a span crossing 1900-03-01 is one day longer than the
  calendar count: `DATEDIF(1,367,"D")` is 366, the same as `=367-1`. Later dates are unaffected.

- **Number-to-text paths are bounded for extreme exponents** (#797). The `RowCodec` header text,
  the CLI's JSON number lexemes (`view --format json`, `cell`), the implicit-intersection hint and
  `inspect` wrote a cell number in full, so `1E+999999999` built a string of a billion characters
  and `100E+2147483647` threw. They now share `NumberText.canonical` (xl-core, the #780 rule):
  plain without trailing zeros within a scale of ±400, scientific (`1E+999999999`) past it.
  Output for ordinary numbers is unchanged.
- **Hidden and collapsed columns and rows saved by LibreOffice stay hidden** (#969). `<col>` and
  `<row>` flags are `xsd:boolean`, and LibreOffice Calc writes `hidden="true"`, not `"1"`. The
  in-memory reader took only `"1"` as true, so a LibreOffice-hidden column or row read as visible
  and the next write unhid it. `hidden`, `collapsed`, `customWidth`, `customHeight`,
  `customFormat`, `thickTop` and `thickBot` now accept both spellings (`XmlUtil.isXsdTrue`).

- **Formulas in 1904-date-system workbooks work in the book's own system** (#970). In a book with
  `<workbookPr date1904="1"/>` the evaluator read the file's stored serials as 1900 serials while
  date cells, dates xl computed (`=B1+365`, `DATE`) and date text were 1900 serials too, so a
  formula mixing a stored serial with any of them was 1,462 days off (`=B2-B1` gave 1,827 for a
  365-day span; XIRR a far smaller rate). Every serial conversion the evaluator makes now uses the
  workbook's date system, as Excel does: a stored serial, a date cell's serial, a date a function
  returns, date text (`DATEVALUE`, `VALUE` and the `XIRR` dates range) and a date's text form in
  a criterion. `XNPV` rejects nonempty date text in either system (#985). The evaluator uses
  the workbook's system. A sheet evaluated alone keeps the 1900 system. New `DateSystem` in
  xl-core names the two systems. `TEXT` prints a 1904 serial as its 1904 date, `DATE` before
  1904-01-01 and a date serial past 9999-12-31 are `#NUM!` there, and a date cell on 1904-01-01 is
  FALSE as a condition. API: `ArrayArithmetic`, `CriteriaMatcher.matches` and `DateText.serial`
  gain a `using DateSystem` parameter defaulting to the 1900 system, and the `TExpr.decode*`
  decoders are now `DateAwareDecoder` values that read in the book's system when handed to
  `TExpr.ref`; calling one directly still reads in the 1900 system, so existing callers compile
  unchanged. `TEXT(date,"General")` prints the 1904 serial. xl's own display reads a 1904 book's
  date-formatted serials as 1904 dates: the CLI's `view`, `cell`, `search` and the HTML/SVG/raster
  renders (in memory and under `--stream`), so a recalculated `=B2+1` no longer shows four years
  early. API: `NumFmtFormatter.formatValue`, `RenderUtils.renderedContent`, `ResolvedCell.apply`,
  `HtmlRenderer.toHtml` and `SvgRenderer.toSvg` gain overloads taking the `DateSystem`, and
  `EvaluatingFormulaDisplay.forWorkbook(wb)` displays (and evaluates) in the book's system. The
  Sheet-only display paths (`sheet.toHtml`, the `excel` interpolator's default strategy) and typed
  codec reads still assume the 1900 system (docs/LIMITATIONS.md).

- **CLI polish from the 0.28.0 dogfood** (#952):
  - `xl merge --help` states Excel's merge rules (growth over existing merges, the cut onto an empty
    upper-left cell, refusals, `#SPILL!`, no-ops), and `unmerge --help` says what it selects.
  - The `merge` summary names the value the cut moved and the formulas that now read `#REF!`
    (`Merged: A1:A3; moved A2 to A1; 2 formulas now read #REF!: C1, Other!B1`).
  - Clearing the middle of a range link writes its one-cell remainders as `ref="A1"`, as Excel
    does, not `ref="A1:A1"`. A link with a tooltip or display text keeps the range form, because a
    cell link cannot carry them back on reread.
  - `name add` and batch `define-name` spell a sheet qualifier as the tab's own name
    (`data!$B$2` is stored as `Data!$B$2`), as #936 does for formulas.
  - New warning code `NO_CHANGE` for a `merge` of a single cell or an already merged area, an
    `unmerge` that finds no merge, and a batch `merge` op of one cell.
  - `--version --json` reports `verb: "version"` instead of `""`.
  - `SHEET_AUTOSELECTED` is raised for `batch` only when an op actually lands on the default
    sheet, not when every op names its own sheet.
  - Skill and docs: the `recalc --strict` row says what gates, and the scripting reference no
    longer hard-codes the batch op count.
- **`put`, `putf` and `batch` widen a column a formatted number would overflow** (#869). A
  currency, percent or date written into a column too narrow for it opened in Excel as `#####`
  until the column was autofitted. Typing the same value into Excel widens the column, so xl now
  does what Excel's entry does: when a written number or date with a non-General format is wider
  than its column, the column is set to the width `autofit` would give it. A width set on purpose
  (`col --width`, `autofit`, batch `colwidth`, the API), a hidden column, text and General numbers
  are left alone, and a column is never narrowed. A width an earlier `put` wrote is not "set on
  purpose", so a wider value in a later command widens the column again. An unsized column's
  width comes from the sheet's `defaultColWidth`, else its `baseColWidth` (Excel for Mac writes
  10), else Excel's 64 px, and the overflow is judged in Excel's digit units whatever font xl
  measures with, so a short date that Excel shows in full is not widened. The write's summary
  names each widened column. `--stream` writes are unchanged. In-memory writes refresh
  `CELL("width")` caches after widening a column (#1001). **Behaviour change:** a
  put/putf/batch write of an overflowing formatted number now also writes a `<col width>` for its
  column (without `customWidth`, as it was not set by hand), and the summary gains a
  `Widened column(s) …` line.
- **`customWidth` and `baseColWidth` are kept** (#869). A `<col width>` without `customWidth="1"`
  was written back with it, and `<sheetFormatPr baseColWidth>` was dropped when a sheet was
  written from the model alone. Both now round-trip. **Behaviour change:** written worksheets
  carry `baseColWidth` when the source had it, and `customWidth` only when the source or the edit
  set it.

- **`IRR` finds a rate where the NPV underflows in double precision** (#971): when Newton from
  the guess fails, the bracket search (#954) sampled the NPV in `Double`, and over a long
  schedule that opens with zero periods the NPV underflows to `0.0` across a whole range of
  rates, hiding any rate there. A sample that underflows is now rescaled in log space so its sign
  survives; every other sample is unchanged. **Behaviour change:** 1100 zero periods then -1, 3
  (rate 2.0) was `#NUM!` and is now 2.0; 1100 zero periods then 2.5, -5.5, 1 (rates -0.8 and
  1.0) was -0.8 and is now 1.0, the rate nearer the default guess. Desktop Excel gives 2.0 and
  1.0.
- **`CELL("format", ref)` reports the cell's number format code, as Excel does** (#982): `G` for
  General, text and fractions, `F2` for `0.00`, `,0` for `#,##0`, `C2` for Excel's currency
  formats (the quoted `"$"` Excel writes; a bare `$` is a literal, so `$#,##0.00` is `,2`), `P0`
  for `0%`, `S2` for `0.00E+00`, `D1`–`D9` for dates and times, with `-` when the negative section
  is coloured and `()` when positives are in parentheses. `CELL("color", ref)` and
  `CELL("parentheses", ref)` report those two flags as 1 or 0. A built-in format id reads as the
  code Excel shows for it (id 15 is `D1`, id 6 `C0-`). A position with no cell record reads its row's format, else its column's; a cell
  record with no style is General, as Excel shows a `<c>` without `s`. Every rule was taken from Excel 16.115 for
  Mac recalculating made-up books, including its quirks: `yyyy-mm-dd` and `[h]:mm:ss` are `G`,
  and a `[$-409]` locale tag shifts a date one place (`[$-409]m/d/yy` is `D2`). **Behaviour
  change:** these three info types returned `#VALUE!`.
- **ROW, COLUMN, ROWS, COLUMNS, AREAS and CELL("address"/"row"/"col") naming their own cell are
  no longer circular references** (#941): these read only the reference's address or shape, so
  Excel computes `=ROW(A1)` in A1 as 1 and `=COLUMNS($A$1:B1)` in B1 as 2. xl's recalculation
  graph recorded a read of the cell, reported a circular reference and left the cell uncached. The
  graph that orders recalculation now skips a reference read only for its address, as the
  `eval --at` placement check already did; a selector that computes the reference
  (`ROWS(INDEX(A:A,A1))`), a value read beside it (`ROW(A1)+A1`) and `CELL("contents",A1)` still
  read the cell and stay circular. A defined name bound to a range or a cell counts as that
  reference (`=ROW(here)` with `here` = the cell itself); one that computes its reference
  (`OFFSET(…)`) still reads its selectors. A LET binding used only for its address follows
  the same rule (#1006). An explicit reference to the formula's own cell through
  `CELL("format"/"width"/"color"/"parentheses")` stays circular. Recalculation keeps that
  dependency so that changes to style or column width can refresh the result.
  `xl deps` still lists such a reference as a precedent, as
  Excel's Trace Precedents does. **Behaviour change:** `=ROW(A1)` in A1 recalculates to 1 instead
  of a circular-reference error, and a running count such as `=ROWS($A$2:A2)` filled down column A
  caches 1, 2, 3, ….

- **The writer stores a number past a ±20 exponent in Excel's E notation, so Excel opens the
  file** (#984): a cell holding `1E-300`, or a formula whose cached result is `-2E-300`, was written
  as `<v>0.000…0001</v>`, about 300 characters, and Microsoft Excel refused to open the book. Such a
  number is now written the way Excel writes it, with the shortest mantissa and a signed exponent:
  `<v>1E-300</v>`, `<v>-2.5E+300</v>`. A number whose exponent is within ±20 (`1E-20` through
  `1E+20`, every ordinary value) is written byte-for-byte as before. This also bounds the writer
  for exponents no double holds (`1E+999999999` is 12 characters, not a billion digits; the
  writer's site of #797). **Behaviour change:** `<v>` text for numbers below `1E-20` or at or
  above `1E+21` in magnitude, in cells, cached formula results and chart caches.

- **`XIRR` and `XNPV` refuse a first date that is not the earliest, and count days as Excel
  serials** (#963): a date that precedes the first date in the dates range makes `XIRR` and
  `XNPV` `#NUM!`, as Excel documents and desktop Excel does; later dates may still come in any
  order. `XIRR` ignores the date of a zero amount (unused rows often hold 0 on a 0 date) and
  makes no order check when the first row's amount is 0 or blank, and an error in its guess
  comes before the order check; `XNPV` checks every date, as in desktop Excel. Day counts are now
  differences of date serials, so a span that crosses Excel's phantom 1900-02-29 counts it:
  `-1000` on serial 1 (1900-01-01) and `1100` on serial 367 (1901-01-01) are 366 days apart.
  **Behaviour change:** `=XIRR({900,-1000,300},{44377,43831,43890})` was 0.1743292 (the sorted
  series' rate) and is `#NUM!`; that 1900 pair's `XIRR` was exactly 0.1 and is
  1.1^(365/366) - 1 ≈ 0.0997136, and `XNPV` moves the same way for flows dated before
  1900-03-01 (serials 59 and 60, the phantom day, were the same day and are now one apart).
  `=XNPV(0.1,{100,100},{44000,43900})` was 129.10 and is `#NUM!`, and so is an `XNPV` whose
  unused rows hold 0 on a 0 or placeholder date before the first (desktop Excel agrees; `XIRR`
  over the same rows is unchanged). Dates on or after 1900-03-01 in order are unchanged.

- **Streaming batch merges guard against stale formula results** (#948, #1069).
  If a merge clears a value that a cached formula may read, `xl --stream batch` reports
  `BATCH_OP_FAILED` before writing the output. The check follows chains of uncached
  formulas across sheets, including formulas written by the batch itself. An uncached
  formula alone does not cause a refusal. When a chain could reach a cached result, XL
  makes one more pass and can store the dependency index on temporary disk. Caches that
  recalculation preserves, such as data tables and cached add-in calls, are exempt.
  Drop `--stream` to recalculate in memory. Use `--no-recalc` or `--preserve-caches`
  only to keep existing results deliberately. Thanks to @Beehtrix for the same-sheet
  examples and analysis in #1070.

- **`eval` and `evala` read a formula with whitespace before its `=` as `putf` does** (#929):
  `xl eval " =A1*2"`, `xl eval " A1*2"` and `xl eval "=A1*2 "` evaluate as `=A1*2`, as Excel reads
  ` =A1*2` typed into a cell, and as `putf`, `batch` and `SheetEvaluator.evaluateAt` already did
  (GH-479's canonical rule: trim, strip one `=`, trim). `evala` and both `--json` forms follow.
  **Behaviour change:** a padded formula with an `=` was refused as `FORMULA_ERROR` ("Unexpected
  character '='"), and the echoed `Formula:` / `Array Formula:` line kept the padding
  (`= A1*2`, `=A1*2 `); it now echoes the canonical `=A1*2`. A blank or lone `=` is still refused.

- **A cached formula that reaches another workbook through a defined name keeps its saved
  value** (#961): with `ExtText` defined as `[1]Data!$B$1` and the source workbook not loaded,
  `=ExtText` and `=IF(A1=1,ExtText,A2)` keep the number, text, boolean or error Excel saved, as a
  formula that names the external book in its own text already did, and their dependents
  calculate from it. This holds inside `LET`, in array formulas and for members of a circular
  reference under iterative calculation. A branch that never reaches the name still calculates (`IF` with `A1` ≠ 1
  gives `A2`). **Behaviour change:** `recalc`, `put`/`putf` and `view --eval` reported such a
  formula as an evaluation error, cleared its saved value and blocked its dependents. An uncached
  formula through such a name, and `xl eval "=ExtText"`, still fail with the message that external
  workbooks are not loaded; xl still does not read the `externalLink` part's cached values.
  A circular-reference member under iterative calculation whose own text names another workbook
  (`=IF(B1>=0,[1]Data!$B$1,0)` in a cycle with B1) now holds its saved value whatever its type.
  **Behaviour change:** a saved number survived but a saved text, boolean or error became 0 (the
  iteration's start value only carries numbers), and when the iteration started cold (data-table
  seeding, `seedFromCaches = false`) even a number became 0.
- **Comparison operators treat numbers that agree to 15 significant digits as equal** (#960):
  `=`, `<>`, `<`, `<=`, `>` and `>=` round both numbers to 15 significant digits before
  comparing them, as Excel does, so `=5/3-1=B1` is TRUE when B1 holds `0.6666666666666667`, and
  `=(5/3)^(1/5)-1=B1` is TRUE against the double Excel computes for it. It is a rounding, not a
  tolerance: `=1=1.0000000000000044` is TRUE but `=-1=-0.9999999999999991` is FALSE, as in Excel
  16.115. **Behaviour change:** these comparisons were exact, so a computed value checked against
  a typed double could be FALSE (and `<` TRUE) where Excel says equal. SWITCH matches its cases
  the same way (**behaviour change:** `=SWITCH(1,1.0000000000000044,"eq","ne")` was `"ne"`).
  Exact lookups (MATCH, VLOOKUP, XLOOKUP) still compare exactly, as Excel does. COUNTIF, SUMIF
  and the other criteria functions still compare exactly too, where Excel rounds (#988).
- **`CELL` reads a column's width, a cell's contents and type, and the file it was opened from**
  (#959): `=CELL("width",A1)` is the column's width rounded to whole characters, as Excel shows
  it (8 for a default column, 11 for a 10.71-character one, 0 for a hidden one);
  `=CELL("contents",A1)` is A1's value; `=CELL("type",A1)` is `b` for a blank cell, `l` for text
  and `v` for anything else. Without a reference, `contents` and `type` are `#VALUE!` (Excel
  reads the selected cell).
  **Behaviour change:** these were `#VALUE!`. `=CELL("filename",A1)` in a workbook read from a
  file is `dir/[file]sheet` for that file, as when the embedder passes the path; **behaviour
  change:** it was `""` unless the embedder did, so at the CLI it was always `""`. The CLI
  records the input's absolute path, so a relative `-f` gives the full path too. A value written
  to `-o` names the input file; CELL is volatile, so Excel recomputes it when it opens the
  output. A book never saved still gives `""`. `format`, `color` and `parentheses` are
  supported (#982). `prefix` and `protect` stay `#VALUE!`.
- **`IRR`, `NPV`, `XIRR` and `XNPV` take array constants** (#964): `=IRR({-100,50})` is -0.5 and
  `=NPV(0.1,{50,60})` about 95.04, as in Excel; XIRR and XNPV take one for the values, the dates
  or both (`=XIRR({-100,60,60},{45292,45474,45658})`). `NPV` and `IRR` skip text and
  logical elements in ranges and array constants, and both propagate error elements (#1102).
  `IRR(A1:A3*1)` is still a parse error (#940). **Behaviour change:** the array constants
  above produced `FORMULA_ERROR` ("expected range"). A LET name bound to an array value
  (`=LET(x,{-100,50},IRR(x))`) reads like that array (it was `#VALUE!`).
  **API:** `FunctionSpecs.IrrArgs`, `XnpvArgs` and `XirrArgs` use `ArgSpec.ValuesArg`
  (`Range(location)` or `Constant(expr)`) for cash flows and dates. `FunctionSpecs.NpvArgs`
  carries the rate, one `ArgSpec.NpvValue` and a list of additional values (#972). Each is
  `Flows(values)` or `Direct(expr)`. The `TExpr.npv`, `irr`, `xnpv` and `xirr` builders
  retain their signatures.

## [0.28.1] - 2026-11-28

Excel parity in the evaluator and package-manager-only rasterizer hints. `DATEVALUE` is new, and
date text is its serial wherever a single value converts text to a number (#953), including
XIRR's and XNPV's dates range (#956). IRR and XIRR fall back to a bracketing search when Newton
from the guess fails (#954). A cached add-in (`_xll.`) formula keeps its saved value so its
dependents recalculate (#962). The rasterizer install hints in the CLI and the skill docs name only
OS package-manager installs. No **Breaking** entries; every fix below is a marked behaviour change.

### Added

- **`DATEVALUE`** (#953): `=DATEVALUE("12/31/2028")` is 47118, the date's serial, as in Excel.
  It reads Excel's US date forms: `m/d/yyyy`, `m-d-yyyy`, `m/d/yy`, `yyyy-m-d`, `yyyy/m/d`,
  `d-mmm-yyyy`, `d mmm yyyy`, `d-mmm-yy`, `mmm d, yyyy` and `mmm yyyy`, with three-letter or full
  month names. It takes text only: a number, a date cell, a logical, text that is no date, or a
  date outside 1900–9999 is `#VALUE!`. A time part and dates without a year are not read yet
  (`docs/LIMITATIONS.md`).

### Fixed

- **Rasterizer install hints name only OS package-manager installs**: `xl rasterizers`, the
  no-rasterizer error and a forced backend that is missing named `pip install cairosvg`,
  `cargo install resvg` and resvg's GitHub release page, none pinned to a version or digest.
  They now name `brew install librsvg` / `apt install librsvg2-bin` and the ImageMagick package;
  cairosvg and resvg stay in the fallback chain and are used when already on PATH. The xl-cli
  skill and `docs/reference/cli.md` say the same.
  **Behaviour change:** the `xl rasterizers` install block and the notes for an available
  cairosvg (`Python, found on PATH`) or resvg (`Found on PATH`) changed text.
- **A cached add-in formula keeps its saved value and its dependents recalculate** (#962): a
  formula calling a worksheet function from an add-in, stored as `=_xll.SomeAddin.FETCH("x",1)`,
  does not parse in xl, so `recalc` left it uncached and every formula reading it failed too.
  When the formula was saved with a value, that value is now kept, as Excel keeps it when the
  add-in is not loaded, and `=SUM(A1:A2)` over it computes from it. `xl recalc` names those cells
  in one informational `ADDIN_CACHE_KEPT` warning. An uncached add-in call is still an error.
  **Behaviour change:** the add-in cell was a parse error ("Unknown function") left uncached, and
  its dependents failed with it; the cell now keeps its saved value and they compute.
- **Date text is its serial wherever a single value converts text to a number** (#953):
  `=VALUE("12/31/2028")`, `="12/31/2028"+0` and `=A1+0` over the text `12/31/2028` are 47118,
  and a numeric, integer or date argument reads date text the same way (`=YEAR("31-Dec-2028")`
  is 2028), in the forms `DATEVALUE` reads. TEXT formats it as that date too
  (`=TEXT("12/31/2028","yyyy")` is `2028`, not the text unchanged). One parser, `DateText`, serves all of them.
  **Behaviour change:** these were `#VALUE!`. Range folds and aggregate arguments still skip or
  refuse date text (`=SUM("12/31/2028")` is `#VALUE!`).
- **XIRR and XNPV read date text in the dates range** (#956): a dates cell holding the text
  `12/31/2028`, typed or returned by a formula such as `=IF(1=2,"x","12/31/2028")`, is that date,
  as in Excel, in the forms `DATEVALUE` reads. A 1904-date-system workbook keeps refusing it
  (`#VALUE!`, as before), because its serials can come from either date system.
  Numeric text there (`'45000`) is still `#VALUE!`.
  **Behaviour change:** these were `#VALUE!`.

- **IRR and XIRR find the rate when Newton from the guess fails** (#954): the solver was plain
  Newton–Raphson, so a step that overshot past -100% or ran away from a large guess ended in
  `#NUM!` where Excel returns a rate. Newton still runs first, so every rate it already found is
  unchanged; when it fails, a bracketing search finds the sign change of the NPV nearest the
  guess (rates above -100%) and safeguarded Newton refines it to the same tolerance. Flows whose
  NPV never crosses zero stay `#NUM!`.
  **Behaviour change:** `IRR` of -100, 50 is -0.5 (was `#NUM!`); of -100, 0.5 is -0.995; of
  -100, 100 with guess 1 is 0; `XIRR` of -1000, 300, 900 on serials 43831, 43890, 44377 with
  guess 2 is 0.174329; `XIRR` of -100, 317 on serials 45231, 47118 with guess 1 is about
  0.25003.

## [0.28.0] - 2026-11-24

**"Excel's own rules."** Fixes for everything a Weaver dogfood of 0.27.0 found (#930–#938). Merge
now follows Excel's Merge Cells exactly. It is a cut of the winner onto the anchor, then a clear:
references follow, the anchor's readers become `#REF!`, line ranges grow or shrink, and absorbed
merges grow the area. This was checked against 128 scenarios run in Excel for Mac (#935). Range
hyperlinks are read and authored (#931, #932). Replaced files keep their exact permission bits
(#930). `audit` and `recalc --json` report cycles that do not converge, and failed gates write
their error to stderr (#933, #934). Authored formulas spell sheet names as the tab does (#936).
**Breaking:** `Edit.Hyperlink` targets an `Area`. **Behaviour changes:** merge, `clear`, `audit`,
`recalc --json` and stderr. Read the entries below before upgrading.

### Added

- **Batch `hyperlink` takes a range** (#932): `{"op":"hyperlink","ref":"A1:A5","target":"…"}`
  links every cell of the range as one link over the selection, the way Excel applies a link to a
  selected range. It is written as a single `<hyperlink ref="A1:A5">` with one relationship, and
  no cell is created per position. With no `target` the op clears every link in the range: the
  cells' own links, and the covered part of any range link, which splits around it. The library
  equivalents are `Sheet.setHyperlink(range, link)` and `Sheet.removeHyperlinks(range)`, and
  `Edit.Hyperlink` now targets an `Area` instead of a `Loc` (**Breaking** for code that builds it
  directly: wrap a cell with `Area.cell(loc)`). A whole column or row (`"ref":"A:A"`,
  `"Summary!B:C"`, `"3:3"`) is accepted and stays one range link, never a cell per position.
  The op stays refused under `--stream`.
  `xl batch --schema` and `docs/reference/generated/batch-ops.md` say a range is accepted.

### Fixed

- **A replaced file keeps its permission bits exactly** (#930): `-i`, `-o` over an existing file,
  the streaming writes and `Excel.modify` used to cap the group bits at the others bits, so `640`
  became `600`, `660` became `600` and `664` became `644`. The staged file now takes the
  original's group and its whole mode, as `cp -p` and editors do; the cap remains only when the
  writer may not give the staged file the original's group. A new output still follows the umask
  (pinned under `022`, `002` and `077`). Residual: the JVM can neither read nor copy a POSIX.1e
  ACL (Linux `setfacl`), so a replaced file with one loses it, and its group bits, which were the
  ACL mask, now apply to the owning group.
- **`xl --version --json` is a success envelope** (#937): it exited 2 with `USAGE` ("Unexpected
  option: --version"). It now prints the `ok:true` envelope with `data.version` and exits 0, in
  either order and with `-v`; plain `xl --version` still prints the bare version.
- **Cells under a range hyperlink report it** (#931): a worksheet link over a range
  (`<hyperlink ref="A1:A5" r:id=… tooltip=…/>`, which Excel writes when a link is applied to a
  selection) is now read into `Sheet.rangeHyperlinks`, a `RangeHyperlinks` value (immutable, equal
  by its links; `RangeHyperlinks.empty` / `.from(...)`, `toVector`, `at(ref)`) holding
  `RangeHyperlink`s (range, target, tooltip, display). `sheet(ref).hyperlink`, `sheet.getRange(…)` and the new `sheet.hyperlinkAt(ref)` report
  it for every covered cell that has no link of its own, and `xl cell` / `cell --json` show it
  where they printed nothing or `null`. Covered cells are not materialised, so a whole-column link
  stays one entry. `describe --full` counts a range link once, and `diff` reports range links by
  the rectangles they cover. An unedited book writes the same bytes as before: the source element
  is kept whenever the model still holds that link unchanged. Removing the link from part of the
  range (batch `hyperlink` with no target, a contents clear, `Sheet.removeHyperlinks`) splits the
  range around it as Excel does, keeping the source tooltip and display on the remaining parts,
  and removing all of it drops the element and its relationship. Putting back a cell read through
  `sheet(ref)` keeps the link inherited rather than splitting the range. `Sheet.put` of a cell whose
  `hyperlink` is `None` does not remove a range link from that cell; use `removeHyperlinks`.
  Range links nested in `mc:AlternateContent` are still kept as preserved XML without being
  reported, and range links do not yet move with structural edits (#924). Lookups and writes stay
  fast on sheets with a range link per row: the covering link is found through an index that the
  `RangeHyperlinks` value builds on its first lookup and that a sheet's copies share (O(log n) per
  cell, no cache outside the value), and the writer matches source elements to model links
  through a map, so the cost range links add to a write or a recalc grows linearly with their
  number instead of quadratically.
- **Merging keeps one value, as Excel's Merge Cells does** (#935). Checked against Excel for Mac
  16.115: 93 merge scenarios (477 cell expectations, every name and merged area), including 69
  cut-and-paste controls in which cutting the winner onto the anchor produced the merge's formulas
  and names character for character; the scenarios ship as
  `xl-evaluator/test/resources/excel-oracle/merge-references.json` and `ExcelMergeOracleSpec`
  replays all 93 — plus 14 union and intersection cases checked by hand in Excel (`f8-*`) and 17
  scenarios from a fourth review's Excel runs (`f9-*` function argument kinds, `f10-01` 3-D,
  `f11-01` data validation, `f12-*` assorted) and 3 from a fifth (`f9b-01` array-typed arguments
  of formulas xl cannot parse, `f11-02`/`f11-03` validation rules over a bare range) and 1 from a
  sixth (`f9b-02` argument separators and the newer array functions), 128 in all —
  through the workbook-level merge (formula text exactly, values after recalculation, names,
  merged areas) plus a sample through the `merge` verb. Excel's merge is
  "cut the winner onto the anchor, then clear the rest":
  - The final area grows to the bounding box of the range and every merged area it touches, to a
    fixpoint; the absorbed merges are replaced by the one area. Merging inside an existing merged
    area, or the same range again, changes nothing.
  - A non-empty upper-left cell (the anchor) keeps its value, the other cells are cleared, and no
    formula or name anywhere is rewritten. When the anchor is empty, the winner is the first
    non-empty cell in row-major order (a formula returning `""` counts, as do 0 and FALSE), skipping
    the hidden cells of an absorbed merge (cleared, never moved); it is cut onto the anchor — value
    or formula verbatim apart from the rewrite below, its format and hyperlink — and the rest is
    cleared. No winner: nothing moves and nothing is rewritten.
  - The rewrite (`CutReferences`, behind `FormulaOps.relocateCell` and `CellMover`) is Excel's cut
    rule, applied to every formula on every sheet (the winner's own included) and every defined
    name, for references to the merge sheet: a reference to the winner (cell or one-cell range,
    `$` flags kept per end) follows it to the anchor; a reference to the anchor becomes `#REF!`
    (`Sheet1!#REF!` when qualified) — the pasted cell overwrote it; a one-row range on a horizontal
    move or one-column range on a vertical move with the winner at an end grows (`B1:C1` →
    `A1:C1`) or, with the winner last and the anchor inside, drops it (`A1:A5` → `A1:A4`);
    everything else (2-D ranges, the winner in the middle, diagonal moves, whole columns, unions,
    INDIRECT text) is unchanged, and references to cleared cells never change. A formula is
    touched only when one of its reference expressions depends on the winner or the anchor: a
    reference, an intersection (`B1:C1 B1:B3`) or a parenthesised union (`(B1:C1,D5)`); Excel's
    dependency for an intersection or union is conservative — every cell of every operand area,
    not the cells the areas share, wherever the formula sits. Only a lone range that is a bare
    value in a plain cell (`=B1:C1+0`, `=(B1:C1)`) narrows to its implicit intersection with the
    formula's own row or column; as a whole function argument (or in an array formula) it depends
    on all its cells. So
    `=SUM((B1:C1,D5))` → `=SUM((A1:C1,D5))`, `=SUM(B1:C1 C1:C3)` → `=SUM(A1:C1 C1:C3)` (the
    areas share C1, not the winner), an empty intersection `=B1 C1` → `=A1 C1`, a bare union
    `=(B1:C1,D5)` → `=(A1:C1,D5)` (in F1 or in Z10 alike), while `=SUM(C1:D1 C1:C3)` (no operand holds the winner or
    the anchor) is untouched and `=SUM(B1:B3 A1:C1)` passes the gate yet stays byte-identical (no
    rule applies to either area). An argument whose parameter Excel types as an array —
    SUMPRODUCT's, INDEX's first, ROWS' and COLUMNS' (declared on the function registry as
    `FunctionFlags.arrayArguments`) — depends on every cell of every range anywhere inside it, even
    in a plain cell: `=SUMPRODUCT((B1:C1>0)*B1:C1)` → `=SUMPRODUCT((A1:C1>0)*A1:C1)`,
    `=INDEX(B1:C1*1,1,1)` → `=INDEX(A1:C1*1,1,1)`, while value-typed contexts (`SUM(B1:C1*1)`,
    `MAX(B1:C1*2)`) keep the implicit-intersection rule. A formula xl cannot parse is judged by
    the same rule from its text, through a table of Excel's array-typed parameters
    (`CutReferences.ArrayParameters`, a superset of the registry flags, pinned by a law): a
    reference anywhere inside such an argument depends on all its cells. Checked in Excel:
    LOOKUP's vectors, IRR's and MIRR's values, XLOOKUP's lookup and return arrays, XMATCH's lookup
    array, SORT's and UNIQUE's array, MMULT, SUMX2MY2, CORREL, FILTER, SORTBY, TOCOL, VSTACK,
    FORECAST.LINEAR's known values, COVARIANCE.P (`=XLOOKUP(7,B1:C1*1,B1:C1*1)` →
    `=XLOOKUP(7,A1:C1*1,A1:C1*1)`); taken from Excel's function reference without a merge check:
    SUMX2PY2, SUMXMY2, PEARSON, RSQ, SLOPE, INTERCEPT, COVAR, FORECAST, FREQUENCY, TREND, GROWTH,
    LINEST, LOGEST, MDETERM, MINVERSE, HSTACK, TOROW, TAKE, DROP, CHOOSECOLS, CHOOSEROWS,
    WRAPROWS, WRAPCOLS, EXPAND, COVARIANCE.S and the FORECAST.ETS family. Value-typed arguments
    stay out (checked: LARGE, SMALL, PERCENTILE, QUARTILE, TRIMMEAN, MATCH, TRANSPOSE, SUM, LET, a
    LAMBDA call). Arguments are counted on the formula's own commas: those inside array constants
    (`=XLOOKUP(1,{1,2},B1:C1*1)` → `=XLOOKUP(1,{1,2},A1:C1*1)`), quoted sheet names
    (`=XMATCH('a,b'!A1,B1:C1*1)` → `=XMATCH('a,b'!A1,A1:C1*1)`), strings and structured references
    do not separate arguments, and their parentheses do not open or close a call. A 3-D reference (`Sheet1:Sheet2!B1`) is
    kept verbatim and the formula's other references still follow the cut
    (`=SUM(Sheet1:Sheet2!B1)+Sheet1!B1` → `=SUM(Sheet1:Sheet2!B1)+Sheet1!A1`). Only
    the changed reference spans are replaced; everything else is byte-identical. The `merge` verb's
    refresh is seeded with every cell the merge changed on any sheet, so a reader rewritten to
    `#REF!` elsewhere is recalculated, not left on its old cached value.
  - Every other cell is cleared the way Clear Contents clears it: the value or formula and the
    hyperlinks go (its own link and its part of a range hyperlink, which splits around the merge),
    a cell's own formatting and its comment stay, an unstyled cell is removed. A moved cell carries
    its effective link (its own, or the range hyperlink covering it) to the anchor.
  - Data-validation formulas follow the full cut rule, judged at the rule's first cell (checked in
    Excel: with the winner B1 of `A1:C1`, `SUM(B1:C1)>0` → `SUM(A1:C1)>0`, `A1>0` → `#REF!>0`,
    `B1>0` → `A1>0`), as array formulas: a bare range in a rule is never narrowed to the rule
    cell's row or column (checked in Excel: a list or custom rule over `$C$1:$D$1` follows the
    winner D1 to `$C$1:$C$1` whether the rule sits in A5 or C5). Conditional-format formulas follow
    the same rule (not verifiable through Excel's AppleScript, so not Excel-checked). A validation
    or conditional format over a single cell is written `sqref="A5"`, as Excel writes it (it used
    to be `A5:A5`).
  - Merging a single cell (`A1`, `A1:A1`) does nothing, as in Excel, on every path (the verb says
    "A1 is a single cell: nothing to merge", and the batch summary "MERGE A1 (a single cell:
    nothing to merge)", in memory as streamed, sheet-qualified or not); no one-cell `<mergeCell>` is ever written (the verb
    used to exit `INTERNAL`, the batch wrote `A1:A1`). Files that already hold one are left as
    they are.
  - Not determined by the oracle, kept as before: circular winner formulas, spills (below),
    relative defined names, structured and external references (left as typed). Pending in
    `ExcelMergeOracleSpec` (formula text matches in every case, the VALUE differs for an evaluator
    reason that holds before the merge too): four winner formulas naming their own cell in
    ROW/COLUMN/ROWS/COLUMNS (`f4-13`…`f4-16`, reported circular where Excel reads only the
    address); `ROWS(A1:C1*1)` in a plain cell (`f9-03`: xl intersects the argument, #VALUE!, where
    Excel types it as an array, 1); 3-D references (`f10-01`, not evaluated by xl); a defined name
    whose definition is a union (`f12-05`). Known gaps: `SUM(TRANSPOSE(B1:C1))` in a cell off the
    merged row is rewritten where Excel keeps it (a whole function argument depends on all its
    cells, and xl does not yet model the value-typed parameter beneath it); in a formula xl cannot
    parse, a 3-D span keeps the sheet-name case it was typed in when the other qualifiers are
    respelled to the tab's case.
  - Spill children are not merge content: a cell holding a dynamic array's spilled value, or a
    member of a legacy array other than its anchor, is never the cell moved into an empty
    upper-left cell (nothing becomes a constant), and a spilled value AT the upper-left cell does
    not win either: the first cell holding real content of its own does (with `=SEQUENCE(3)` in
    A1, B2 = 5 and `D1 = B2*10`, merging `A2:B3` moves 5 to A2 and D1 reads `=A2*10`, 50). When the
    cell moved is itself a dynamic-array anchor, its old spill is released first and it moves as
    a one-cell anchor, which evaluates to `#SPILL!` in the merged cell; its spilled values never
    stay behind as constants. A merge that covers part of the range a dynamic
    array's result spills into blocks it, as in Excel: the anchor evaluates to `#SPILL!` (reason
    "spill range is merged", judged on the evaluated result's shape, so every later recalculation
    agrees) and its spill range is EMPTY — the merge clears the spilled values and leaves the
    anchor a one-cell record cached at `#SPILL!`, so a reader of a spill cell reads blank (with
    `=SEQUENCE(3)` in A1 and `C1 = A3*10`, merging `A2:B2` or `A1:A2` gives `#SPILL!` and C1 = 0).
    Any path that removes the blocking merge re-spills it and refreshes its readers (C1 = 30
    again): the `unmerge` verb and batch op (now cell-mutating), `clear --styles`/`--all` and the
    batch `clear` with styles, and a streamed `unmerge` followed by `recalc`. Every write's
    dependent refresh and `recalc` re-establish a dynamic array stored truncated to its anchor
    (`DynamicArrayAuthoring.respillTruncated`) when its result is larger and nothing blocks it,
    whatever its cached value says. **Behaviour change:** this also re-spills a dynamic array
    authored as one cell whose result later grows (`=SEQUENCE(D2)` after `D2` goes from 1 to 3),
    which used to stay one cell; an array authored with a larger spill still keeps its authored
    extent on a later input change (the pinned limitation; Excel re-spills on open).
  - `unmerge` unmerges every merged area its range touches, as Excel's Unmerge Cells does for a
    selection (`Sheet.unmerge`, `Patch.Unmerge`, `Edit.Unmerge`, the verb, the batch op in memory
    and streamed); a single cell selects its merge (it used to fail with `INTERNAL`). The verb
    names the areas it unmerged, and a range that touches no merge is a no-op that says so
    ("nothing unmerged"). **Behaviour change:** `unmerge` used to remove only an exactly matching
    merge and report success otherwise.
  - A merge whose range (grown over existing merges) touches a legacy array formula or a data
    table is refused, as Excel refuses it (it cannot change part of an array, and array formulas
    are not valid in merged cells): `InvalidRange` from `Edit.Merge`, `CellMover.merge`, the verb
    and the batch op, in memory and streamed, with nothing written. The total `Sheet.merge` (and
    `Patch.Merge`, the `range.merge` DSL) leaves the sheet unchanged in that case rather than
    produce a merge Excel cannot hold. A dynamic array is not refused: merging over its spill
    blocks it (above); merging its anchor in as a hidden cell discards it like any other hidden
    content, and an anchor that is the upper-left cell stays the merged cell's value (blocked if
    its spill meets the merge) — that last case is not verified against Excel.
  - Merging a range that touches existing merged areas absorbs them, as Excel extends a selection
    over the merged cells it touches: the merge covers the bounding box of the range and every
    merged area it intersects (grown until stable), the absorbed merges are removed, and the
    one-value rule applies over the whole box, so no two `<mergeCell>` entries ever overlap (an
    overlap made Excel repair the file; 0.27.0 wrote one). The verb reports the range it merged.
    This holds in memory and in a streamed batch, which now also keeps the file's other merges.
  - Paths: the `merge` verb (with or without `--stream`, which loads the book for this verb) and
    the batch `merge` op in memory use `CellMover.merge`; `wb.edit(Edit.Merge(...))` rewrites
    readers through the new `FormulaSupport.relocateCell` (`EvalFormulaSupport`; the text-only
    support refuses a moving merge with `UnsupportedCapability`). The parser-less sheet-level
    paths — `Sheet.merge`, `Patch.Merge` and the `range.merge` DSL — cannot rewrite readers, and
    moving the cell without them would silently change their values, so over an empty upper-left
    cell they leave the first non-empty cell where it is and clear only the other cells: every
    reader keeps Excel's value (`=B1+1` still reads 8, `SUM` over the area is the kept value) and
    only the merged cell's display differs from Excel. For Excel's move, use
    `wb.edit(Edit.Merge(...))` or `CellMover.merge` (`CellMover.mergeSheet` moves and rewrites the
    readers on the same sheet). `Edit.Merge` runs through the new `FormulaSupport.merge`, which
    `EvalFormulaSupport` implements as `CellMover.merge`, so the library edit, the verb and the
    batch op share one merge. A streamed batch writes exactly the file the in-memory batch writes,
    or refuses: it replays the batch's merges and unmerges first so every merge's grown range is
    known, reads those ranges' cells, every array-formula, data-table and hyperlink range in one
    pass, and refuses (`BATCH_OP_FAILED`, before anything is written, "drop --stream") a merge that
    would move a cell, touches any array formula or data table, or hides a linked cell. (A streamed
    merge that grew over an existing merge used to judge only the requested range and could clear
    the value the in-memory merge moves.)
  - The formulas that read a cleared or moved cell are recalculated by the verb and the batch op
    as for any other content edit (`--no-recalc` keeps their caches; a streamed batch never
    recalculates), so the issue's `put A1 1; put B1 2; put A2 3; merge A1:B2;
    putf D1 =SUM(A1:B2)` gives 1, not 6, and a later `clear` of the merged cell leaves nothing
    hidden under it.
  - In memory a hidden dynamic-array anchor releases its spill first, as `clear` does. A file
    whose merges already hide values is read and rewritten unchanged: only the merge operation
    clears. A streamed batch is checked against the in-memory batch on random merge, unmerge and
    put sequences: the files agree or the stream refuses. (It used to drop the clearing of a cell
    an earlier merge in the same batch had emptied, so a second merge over it brought the value
    back.) Residuals: `Sheet.merge` does not release spills; comments are not moved with a moved
    cell; a streamed batch `unmerge` re-spills only at the next recalculation (the stream never
    recalculates); the library's `wb.recalculate()` does not re-spill a truncated dynamic array by
    itself (the CLI's refresh and `recalc` do, through `respillTruncated`); a value a streamed
    merge clears from an unstyled cell leaves an empty `<c>` record where the in-memory merge
    removes it. A moved array formula or data-table master
    carries its anchored result range.
  - **Behaviour change:** merging used to keep every hidden value, invisible in Excel yet counted
    by `SUM`, and never moved a value into an empty upper-left cell. The batch `merge` op is now
    cell-mutating (a batch holding one runs the trailing dependent refresh), `Edit.Merge` reports
    its range as touched content, and `Edit.lower` / `Patch.toEdits` do not lower a merge that
    moves a cell.
- **`clear` refreshes the formulas that read the cleared cells** (found during #935). The `clear`
  verb wrote the cleared book without recalculating dependents, so `clear B1` left
  `D1 = SUM(A1:B2)` with its stale cached value. A contents clear now ends with the same scoped
  dependent refresh as `put`, `merge` and the batch `clear` op (which already had it):
  `--no-recalc` keeps every cache and `--strict` gates on the recalculation. A styles- or
  comments-only clear changes no value and refreshes nothing. **Behaviour change:** the verb's
  summary gains the `Recalculated N formula(s)` line when readers were refreshed.
- **Authored formulas store each sheet qualifier in the sheet's own spelling** (#936). Since #752 a
  qualifier resolves ignoring case, but the text kept what was typed; Excel respells it when the
  formula is entered. `putf` (one cell, a drag, an explicit list; in memory and under `--stream`)
  and the batch `putf` op (one cell, `from` drag, `values`; in memory and streamed, an earlier
  `add-sheet` of the same batch included) now store `=sheet1!A1` as `=Sheet1!A1`, `='my data'!A1`
  as `='My Data'!A1` and `=data!rate` as `=Data!rate`. A qualifier that names no sheet (or folds
  onto two tabs differing only by case), an external-workbook reference (`[1]sheet1!A1`) and a
  string literal (`INDIRECT("sheet1!A1")`) stay as typed, and a formula already in canonical form
  is stored byte-identical. Only the qualifier's spelling changes, as in Excel: every other byte
  of the formula (spacing, parentheses, `1E3`, `-(-x)`, function-name case) is kept as typed. A
  structured reference (`Table1[Col]`) does not hide the qualifiers after it; only an
  external-workbook prefix (`[1]Sheet1!A1`) guards its own. A formula the qualifier scanner finds
  ambiguous is stored as typed; a 3-D reference (`Sheet1:Sheet2!A1`) is kept verbatim as one span
  and no longer stops the formula's other qualifiers from being respelled. In the library, `Edit.PutFormula`, `Edit.PutFormulas` and
  `Edit.DragFormula` respell through the new `FormulaSupport.canonicalSheets` (identity in
  `FormulaSupport.textOnly`; `EvalFormulaSupport` uses `FormulaOps.canonicalSheets`, built on
  `FormulaShifter.canonicalSheets`), so `wb.edit(...)` behaves like the CLI; `Edit.lower` no longer
  lowers a sheet-qualified formula (the kernel has no tab names). Formulas read from a file are
  never rewritten. Evaluation is unchanged. **Behaviour change:** the stored formula text (and the
  text `view --formulas` shows) differs from the typed text when a qualifier's case differs.
  Not covered: `Sheet.put(ref, fx"…")` (no workbook in scope), defined-name `refersTo`,
  conditional-format and data-validation formulas, and `fill`/`copy` of existing formulas.

### Changed

- **Behaviour change: `audit` reports a cycle that does not converge as a finding** (#934). With
  iterative calculation on, every cycle used to be listed under "Cycles (iterative calculation
  on, not a finding)", so a book whose cycle exhausts its rounds was `Audit: clean` and passed
  `audit --fail-on-findings`. The audit now runs the book's iterative recalculation (only when the
  book iterates and has a cycle, on the audit's own graph) and moves each cycle that exhausts its
  rounds or stalls to a new finding bucket, `unconvergedCycles`, worded as `recalc` words it: the
  text report adds an `Unconverged cycles (n): iterative calculation <verdict>` section with one
  line per cycle, and `audit --json` adds `unconvergedCycles` (`[{cells, verdict, rounds,
  maxChange, stalled}]`) and `unconvergedVerdict`. A converging cycle stays a note in
  `iterativeCycles`. Library side: `WorkbookAudit.unconvergedCycles: Vector[SccReport]` and
  `WorkbookAudit.unconvergedVerdict`. `unconvergedCycles` is a new field of the `WorkbookAudit`
  case class: it defaults to `Vector.empty`, takes part in equality and `findings`, and changes the
  shapes of `copy` and `unapply`; `iterativeCycles` no longer lists the unconverged cycles.
- **Behaviour change: `recalc` flags a cycle that does not converge as structured data** (#933).
  The verdict used to live only in the text summary. `recalc` now raises one `NOT_CONVERGED`
  warning (`Warning[NOT_CONVERGED]: …` on stderr in text mode, `warnings[]` under `--json`), in
  the words `view --eval` already used (#917), located at the first cycle's first member, and
  `recalc --json` always carries `data.unconvergedCycles` (`[{cells, verdict, rounds, maxChange,
  stalled}]`, `[]` when every cycle converged), the same shape `audit --json` gives. Under
  `--strict` the non-convergence is the gate's reason, as before, and no warning is raised.
- **Behaviour change: findings and failed gates write their `Error:` line to stderr** (#933).
  `recalc --strict`, `put --strict` and every other `--strict` write that fails its gate, `audit
  --fail-on-findings`, `diff` with differences and `lint` with findings exited 1 with an empty
  stderr, while the xl-cli skill promises one `Error: <message>` line (only `view --eval --strict`
  gave one). Every such run now writes its error to stderr as a failure does: in text mode the
  diagnostics block (`Error: <message>`, `code:`, and `hint:` when there is one) after the report,
  which stays on stdout unchanged; under `--json` the one-line `Error: <message>` echo beside the
  envelope, whose `data` still holds the report. A `--strict` gate's error now carries a hint (the
  summary on stdout names the failing cells; drop `--strict` to write the file anyway), and
  `audit --fail-on-findings` on an unconverged cycle hints at the iteration limit.

## [0.27.0] - 2026-11-23

**"Bedrock storage."** `xl audit` is 3–20× faster on real models (#891): `Sheet.cells` is a
`CellStore` row-radix trie, the legacy recalculation paths are gone in favour of one graph and one
parse per operation, a fixpoint shares one criteria cache, and relational `*IFS` criteria use a
sorted index (#920). The library gains `SheetEvaluator.evaluateAt` (#741), `Workbook.adopt` (#526),
qualified table-column references (#669) and computed references in range arguments (#723). Sheet
names resolve ignoring case as in Excel (#752), `clear` follows Excel's Clear Contents / Clear
Formats (#886, #890, #894, #897, #909), and `view --eval` reports unconverged cycles (#917).
Several **Breaking** entries: read the `### Changed` migration notes for `Sheet.cells` before
upgrading.

### Added

- **Library closure evaluation with placement protection** (#741):
  `SheetEvaluator.evaluateAt(workbook, sheet, formula, at, overrides)` (the formula first, the cell
  after, as `xl eval <formula> --at <ref>` reads them) now owns the same
  formula placement, value-read precedent closure, guarded evaluation and cycle checks as
  `xl eval --at`. `evaluateWithClosure` and `evaluateArrayWithClosure` share the positionless
  closure and spill-tracking evaluator. Typed overrides and cell edits in the supplied sheet invalidate their cached readers. A
  failure is `FormulaEvaluationError.Cycle(error, path)` (the complete path, the placement alone
  for a read of it computed at run time) or `Failed(error)`, `error` the diagnostic the existing
  APIs report; `clock` and `rng` parameters, defaulting to the system, pin TODAY/NOW and RAND as
  `evaluateFormula(formula, clock, rng)` does. Spill detection and the placement guard read the
  evaluation copy (supplied sheet and overrides applied), so `x#` readers that only the supplied
  sheet or an override carries are tracked. The supplied sheet replaces the tab its name
  resolves to under `Workbook.apply`'s rule (#752), so `Sheet("data")` edits a book's `Data`.
  CLI output, existing evaluation APIs, and the cached cross-sheet limitations tracked in #729
  remain unchanged, with one message aside: `xl eval " =A1*2"` (whitespace before the `=`),
  refused as before with `FORMULA_ERROR`, now quotes `'==A1*2'` at position 0 where 0.26.0
  quoted `'= =A1*2'` at position 1.

- **Date-window benchmark book** (#920): `LoadsBookMain shape=DateWindow [rows=50000]
  [formulas=2000]` (`xl-evaluator.perf`) builds a made-up book of seeded dates, amounts and regions
  read by trailing 30-day `SUMIFS` over whole columns, half of them also keyed by region: the
  relational criteria that still test every row. `RecalcDateWindowBenchmark` (JMH) runs it with
  the criteria index on and off.

- **`xl audit --skip-data-tables`** (#891): leaves out the stale-data-table note, which
  re-evaluates each data table's corner at sampled inputs and on a large circular model costs one
  fixpoint over the whole cyclic core per sampled cell. The JSON report now always carries
  `dataTableCheck` (`"checked"` or `"skipped"`), and text mode prints `Stale data tables: not
  checked` when skipped. The note is never a finding, so `clean` and `findings` do not move.
  `WorkbookAudit.of(wb, clock, checkDataTables)` and `WorkbookAudit.dataTablesChecked` are the
  library side. `dataTablesChecked` is a new field of the `WorkbookAudit` case class: it
  defaults to `true`, takes part in equality, and changes the shapes of `copy` and `unapply`.

- **Qualified table-column references** (part of #669): plain references such as
  `SUM(Table1[Col])` and `COUNTIF(Table1[Col],1)` evaluate as data-row references, including
  workbook table lookup, dependency ordering and formula copy/structural-edit support.
  Row-relative references, special selectors and escaped/nested column syntax remain
  unsupported.

- **Computed references in range argument slots** (part of #723): OFFSET, INDIRECT, INDEX,
  XLOOKUP and computed `:` ranges can feed range-consuming functions directly. Preserve
  reference errors, resolved SUMIF/AVERAGEIF resize geometry, structural edits and dynamic
  recalculation. Array-taking argument expansion remains separate.

- **Breaking: `TExpr.RangeLocation` gains a `Computed(expression)` case** (#723): added at
  the end of the public enum. A downstream exhaustive match on `RangeLocation` needs the new
  arm, and fails to compile under `-Werror` until it has one.

- **Binary change:** `SourceContext` gains a defaulted `preservedSheetNames` field so adoption
  can detect collisions with chart, dialog and macro tabs kept in the source file. Recompile
  callers that construct or pattern-match the context.
- **Explicit conservative sheet adoption** (part of #526): `Workbook.adopt(sheet, from)` refuses
  external-reference rebinding, foreign source-backed transfers, unsupported sheet payloads and
  name collisions and incompatible default-font/theme contexts. Source-free simple sheets retain their model and styles; raw `put` is unchanged.
  The sheet's hidden/veryHidden state carries over. The checks trust `from`: pass the workbook the
  sheet was read from, since wrapping a loaded sheet in `Workbook(sheet)` hides its source.
  **Behaviour change:** the external-reference scanner now shared with `xl lint` (#525) honours
  the `'` escape inside structured references, so an ordinal after an escaped bracket, as in
  `Table1['[Col])+[1]Data!A1`, is now reported as `external-ref-dangling` when it dangles.

### Changed

- **Breaking: `Sheet.cells` is a `CellStore`, not a `Map[ARef, Cell]`** (#891). `CellStore` is a
  persistent row-radix trie whose rows keep their cells in parallel arrays (value, style and
  hyperlink side by side), so a cell costs roughly 12-17 bytes of overhead instead of about 60,
  a lookup is a few shifts with no hashing, and every node carries summaries: `usedRange` reads
  them in O(height) instead of scanning every cell. A row of more than 64 cells that spans
  several 256-column bands keeps one leaf per band, so a single-cell write copies at most 256
  cells however wide the row is. It is keyed by each cell's own `ref`, has
  value equality (equal cells at equal references, however the store was built) and iterates
  row-major (rows, then columns), where the `Map` iterated in hash order. Written bytes do not
  change. Single-cell writes are slower than on the `Map` (about 1.5× on 20-column rows, about 3×
  on 500-column rows: a `put` copies the row's leaf, or its 256-column band); bulk writes
  (`putAll`, `Sheet.withValues`, the builder) are not: see "Sheet cell storage" in
  `docs/reference/performance-guide.md`. Java-serialized `ARef`s and sheets are not portable
  across this version: the `ARef` packing changed and the store has its own serial form (its
  cells, rebuilt through the builder on reading). Migrating:
  - `cells.get(ref)`, `contains`, `size`, `isEmpty`/`nonEmpty` are unchanged; the cell-lookup
    macros (`sheet.cell("A1")`, `range`, `get`) and `sheet(ref)` work as before.
  - `cells.values`/`valuesIterator` → `cells.iterator` (it yields `Cell`; the ref is `cell.ref`);
    `cells.keys`/`keySet`/`keysIterator` → `cells.refs` (`.toSet` for a set); a `(ref, cell)`
    traversal → `cells.iterator` with `cell.ref`; a range's cells → `cells.inRange(range)`.
    The five `Map` names (`keys`, `keySet`, `keysIterator`, `values`, `valuesIterator`) remain as
    deprecated forwarders (since 0.27.0) so such code compiles with a warning: views over the
    store, row-major, nothing copied. No other `Map` method is kept (`map`, `filter`, `foreach`,
    `toMap`, `(ref, cell)` tuples: go through `iterator`). A script that must compile against
    both 0.26.0 and this version can read through `sheet.cellsSorted`/`rowsSorted` and
    `cells.get(ref)`, which did not change.
  - Building: `Map(ref -> cell, …)`/`.toMap` → `CellStore.of(cell, …)`/`CellStore.from(cells)`/
    `CellStore.newBuilder`; `Map.empty` → `CellStore.empty`; `updated(ref, cell)`/`+` →
    `updated(cell)`; `removed(ref)` stays; `++` → `putAll(cells)`; dropping a range →
    `removedIn(range)`.
  - `Optics.sheetCells` is a `Lens[Sheet, CellStore]`. `CellStore` is exported from
    `com.tjclp.xl.{*, given}` and the scripting prelude.
  - `Sheet.withValues(refs, values)` writes many values in one store rebuild. Row and column
    inserts and deletes re-key the store instead of rebuilding it.
  - `RecalcCounters.Counter.UsedRangeScans` is removed with the per-pass used-range memo it
    counted: the store's summaries answer `usedRange` without a scan.

- **Breaking: long-deprecated API is removed** (#891).
  - `Workbook.addSheet`, `insertSheet`, both `removeSheet` and `renameSheet` (deprecated since
    0.2.0): use `put`, `insertAt` (which refuses a duplicate name, as `addSheet` did), `remove` and
    `rename`.
  - `Cell.comment`, `withComment` and `clearComment` (deprecated since 0.12.1) and the `Sheet.put`
    shim that moved a cell comment into `sheet.comments`: `Cell` is `Cell(ref, value, styleId,
    hyperlink)`; comments live in `sheet.comments` (`sheet.comment(ref, …)`).
  - `Cell.hyperlink` is an `Option[Hyperlink]`, no longer an `Option[String]`. The comment was
    `Cell`'s fourth parameter, so `Cell(ref, value, None, Some("review note"))` (a comment until
    now, compiled with a deprecation warning) would otherwise still compile and silently write a
    hyperlink; it is now a type error. `Hyperlink` is an opaque type over the target string,
    exported from `com.tjclp.xl.{*, given}` and the scripting prelude: build one with
    `Hyperlink("https://…")`, read the text with `.target`. Migration: `hyperlink = Some(url)`
    becomes `hyperlink = Some(Hyperlink(url))`, and `cell.hyperlink` reads become
    `cell.hyperlink.map(_.target)`; `cell.withHyperlink(url: String)` and `clearHyperlink` are
    unchanged (a `withHyperlink(Hyperlink)` overload stores the link as given). A file that
    wildcard-imports the edit cases beside the library (`import Edit.*`) now sees two `Hyperlink`s
    and must write `Edit.Hyperlink(at, target)`; that case keeps its `Option[String]` target.
    Written workbooks and CLI output are byte-identical.
  - `Font.withUnderline(Boolean)` (0.18.0): use the `Underline` enum.
  - The identity `Sheet.unsafe`.
  - `ArgSpec.cellRange` (0.18.0) with the `ArgValue.Cells` slot it alone produced: `ArgSpec.map`
    takes `(mapExpr, mapRange)`, and `ArgPrinter.cellRange` is gone.
  - `StructuralEditor`'s throwing facade: use the `*Checked` variants (`XLResult`); the unused
    `Workbook` `insertRowsShifted`/`deleteRowsShifted`/`insertColumnsShifted`/`deleteColumnsShifted`
    extensions now return `XLResult[Workbook]`.
  - `writeFast`, `writeFastWith`, `writeStreamMaterialized` and `writeStreamMaterializedR` on
    `Excel`/`ExcelIO`: use `write`/`writeWith` with a `WriterConfig`.

- **An edit computes every formula that holds no value** (#891, Excel parity). Excel has no
  formula without a value (after any calculation every formula holds one, an error value
  included), so the after-edit pass every CLI write ends with now evaluates each uncached formula
  with the edit, and what reads it, exactly as a full recalculation would: a formula that fails
  again withdraws its readers' caches instead of being read as empty. A book saved without caches
  therefore computes in full on its first edit, as Excel computes it on open. A formula xl cannot
  evaluate (an unsupported function, a closed external workbook) holds no value after a
  recalculation, so every later write re-evaluates it and lists it in the summary: **`--strict`
  now fails any write to such a book**, where it used to pass when the edit did not reach the
  formula (2 of 60 real books; the written bytes are unchanged). The uncached pass
  (`recalculateUncached`) now lists circular cells before the cells they block, as the full pass
  does.

- **Breaking: the sheet-level graph and evaluator are removed** (#891). Gone: the
  `DependencyGraph(dependencies, dependents)` case class with `DependencyGraph.fromSheet`,
  `precedents`, `dependents`, `transitiveDependencies`, `transitiveDependents`, `detectCycles`,
  `cyclicNodes`, `topologicalSort`, `dynamicClosure`, `deferDynamic` and `dynamicCells(sheet)`;
  the unused `fromWorkbook`, `fromWorkbookBounded`, `detectCrossSheetCycles`,
  `qualifiedCyclicNodes`, `qualifiedTransitiveDependents`, `qualifiedTransitivePrecedents`,
  `qualifiedTopologicalSort` and `extractDependenciesBounded`; and
  `sheet.evaluateWithDependencyCheck`, `evaluateAllFormulas` and `evaluateForRange`. They were a second, per-sheet copy of the workbook machinery, with hash-map
  Tarjan and Kahn engines that saw no other sheet. Use `Workbook(sheet).recalculate(...)` to
  evaluate (cycles are reported per cell instead of failing the call), `QualifiedGraph.of(wb)` for
  precedents, dependents and cycles (`.sccs.filter(_.cyclic)`), and
  `sheet.evaluateForRangePerCell` for a window. `sccs` follows declared reads, so a
  VLOOKUP/HLOOKUP that sits inside its own table shows there as a self-cycle although
  recalculation (and Excel, verified) computes it; the errors of `recalculate` and `xl audit` are
  the authority on real cycles. `evaluateForRangePerCell` (what `view --eval`
  renders) now takes its closure, cycles and order from the workbook's recalculation graph, so a
  cycle that runs through another sheet is reported instead of evaluated against stale caches.

- **Breaking: `sheet.recalculateDependents` and `wb.recalculateDependents(WithClock)` are
  removed** (#891). They were a second and third copy of targeted recalculation that ordered by a
  hash-seeded FIFO and dropped evaluation errors. Use `wb.recalculateAfterEdit(sheet, refs,
  options)`: it evaluates the edited formulas too, reports and withdraws cycle members and the
  formulas a failure blocks, and draws `options.rng` (previously ignored there) in the canonical
  order a full recalculation uses.

- **Targeted recalculation runs on the compact graph in canonical order** (#891). The after-edit
  pass (every CLI write, `copy` included) orders its cone with the graph a full recalculation
  uses, so seeded RAND draws match a full pass; the cone uses the same precise lookup reads (#504):
  an edit inside a fixed-column VLOOKUP/HLOOKUP table but off its key and result columns no longer
  re-evaluates the lookup. A batch `copy` now refreshes through the same pass, so a pasted formula
  that fails is reported. The internal `RecalcEngine.Legacy` (the per-cell graph kept as a rollback
  for #767) is gone.

- **`audit`'s cycles are the ones `recalc` isolates** (#891): they come from the recalculation
  graph, with #504's precise lookup reads, so a fixed-column VLOOKUP/HLOOKUP whose table contains
  its own cell (off its key and result columns) is no longer reported as circular while `recalc`
  evaluates it. `QualifiedGraph.sccs` (the declared-reads view behind `deps`) is unchanged.

- **Data-table seeding reads the recalculation graph** (#891): `recalc --tables` and the audit's
  stale-table note took their cycles, what-if cones and input dependents from a separate
  used-range-bounded per-cell graph. That graph resolved a case-variant sheet qualifier
  (`'MID'!A1` for sheet `Mid`) to no sheet, and an empty cell outside its sheet's used range had
  no readers, so a cycle or a dependent could be missed. The seeder now asks the recalculation
  graph (case-insensitive sheets, every range, #504's precise lookups), which also walks upstream
  now (`CompactGraph.precedentClosure`). No change on the 60-book corpus beyond NOW() cells.
  The audit's volatility exemption asks the same graph the what-if pass uses: a table whose
  lookup column is chosen by one of its own inputs is exempt when any column that input can
  select draws RAND()/NOW() in the table's cone, not only the column selected today.

- **One graph and one parse of each formula per operation, beyond `recalc`** (#891). `recalc
  --tables` built a second recalculation graph to seed the tables, and `batch`, `name add|rm` and
  writes to an iterating book built a second one for the edit's dirty cone; each now hands the
  recalculation's graph to its second consumer (as does `recalculate` with `seedTables`). Data-table
  seeding, and the audit's stale-table check with it, parsed the corner and every formula of the
  what-if cone again for each interior cell; they read the graph's parses now. Results are
  unchanged. A table whose corner is a VLOOKUP/HLOOKUP selected by the table's own input still
  costs seeding a second graph (the recalculation graph narrows that lookup).

- **`ARef` packs the column as `col ^ (row << 14)` in its low word** (#891): a `Long` hashes as
  `high ^ low`, which for the old `(row << 32) | col` packing was `row ^ col`, one hash per
  anti-diagonal of a sheet, so every `Map[ARef, _]` (every sheet's cells) scanned collision
  buckets of up to min(rows, columns) boxed keys. The hash is now distinct for every cell of the
  grid below row 2^18; the packing is still a bijection on all `Int` pairs (off-grid refs from
  `shift` decode unchanged) and in-grid values still order row-major. Code that decoded the raw
  `Long` by hand (the only in-repo case was `FormulaPrinter`) must use `ref.row` and `ref.col`.
  The iteration order of `Map[ARef, _]` and `Set[ARef]` changes with it.

- **A generated shared-string table is numbered in row-major first-reference order** (#891): it
  followed `sheet.cells`' hash order, so the indices written into text cells depended on how
  `ARef` hashes. Files written with a freshly generated table now number their strings
  differently from 0.26.0 (same strings, same cells); a preserved table is unchanged.

- **Breaking (0.24.0, noted late): an `Aggregator` that does not override `combineN` is O(n) in a
  sparse array's fill** (#750, #758): released in 0.24.0 without saying so. The default repeats
  `combine` once per cell outside the array's populated box, so a downstream aggregator that keeps
  it makes up to 17,179,869,184 `combine` calls for a whole-sheet argument (`A:XFD*1`). Every
  built-in aggregator overrides it in closed form; a downstream one should too (SUM's is
  `acc + value * n`). The default is unchanged: `combine` alone cannot merge two accumulators, so
  no faster default gives the same result.

### Fixed

- **A sheet name matches its sheet ignoring case, as in Excel** (#752): `Workbook.apply(SheetName)`
  tries the exact spelling first, then the one sheet whose name is equal ignoring case
  (`SheetName.folded`, lower case under the root locale, the fold the dependency graph already
  used). Every lookup of a sheet by name uses this rule:
  - formulas: on a book with the sheet `Data`, `=data!B1`, `=SUM(DATA!A:A)`, `=INDIRECT("data!B1")`
    and a sheet-qualified defined name `=data!rate` read `Data`; the dependency graph resolves the
    qualifier the same way, so `xl audit` no longer lists `=data!rate` under "Unresolved names"
    and such a cell is no longer treated as an always-dirty reader;
  - the library: `wb.update`, `upsert`, `remove`, `delete`, `rename`, `setSheetState`, the scope of
    `withDefinedName` / `removeDefinedName`, the Edit algebra's sheet targets (`wb.edit`,
    `wb.editIn`), `recalculateAfterEdit`, `seedDataTables(sheetName)`, `Excel.readSheet`, and the
    streaming readers `ExcelIO.readSheetStream`, `readSheetStreamRange` and `streamCellDetails`;
  - the CLI: `-s`, a verb's qualified ref, the sheet verbs' arguments (`remove-sheet`,
    `rename-sheet`, `move-sheet`, `copy-sheet`, `add-sheet --after/--before`, `sheets hide|show`),
    and in batch JSON an op's `sheet` and `scope` keys and a target ref's qualifier, in memory and
    under `--stream`.

  A spelling that matches two sheets differing only by case (a book Excel refuses to save) and is
  neither of them is refused with `XLError.InvalidReference` (`INVALID_REFERENCE`) rather than
  resolved to one of them. The total `upsert` leaves an ambiguous workbook unchanged;
  the exact spellings still resolve, and a defined name's scope given as
  `DATA` on such a book now attaches to `DATA`, not the first tab equal to it ignoring case.
  **Behaviour change:** these lookups were `SheetNotFound` (a formula's value was an evaluation
  error, `xl -s data` and a batch op naming `data` were `SHEET_NOT_FOUND`, exit 3, and
  `recalculateAfterEdit(SheetName("data"), refs, options)` refreshed nothing); they now resolve to the
  `Data` sheet. **Behaviour change:** a batch op whose `sheet` key and ref qualifier differ only by
  case (`"sheet": "Data"`, `"ref": "data!A1"`) was `BATCH_OP_INVALID`; it is now one sheet.
  On a book with case-only twin tabs, a `sheet` key and qualifier that land on different tabs
  (`"sheet": "Data"`, `"ref": "DATA!A1"`) remain `BATCH_OP_INVALID`.
  `seedDataTables` with an unknown sheet now lists the workbook's sheets in
  `SheetNotFound.available`, as `Workbook.apply` does. `Excel.readSheet` with a string no tab could
  carry is `SheetNotFound`, as before. `wb.put(sheet)` still adds or replaces by exact name.

- **`view --eval` says when an iterated cycle did not converge** (#917): in a book with iterative
  calculation on, a window over a cycle with no cached values shows what an iterative
  recalculation computes, but dropped its verdict: a cycle that ran out of rounds showed its
  last-round values with no notice, and `--strict` exited 0, where `recalc` warns and
  `recalc --strict` exits 1. The window now prints one `NOT_CONVERGED` warning in `recalc`'s
  words and gates under `--strict` (`RECALC_GATE`). It covers the cycles the window depends
  on; when one of those cells is an `INDIRECT` or `OFFSET`, whose targets are not known ahead,
  every unconverged cycle of the book is named. Library: `RangeEvalResult.unconverged` (a new field with a default, so `copy`
  and `unapply` change shape) and `unconvergedVerdict`; `SccReport.unconvergedVerdict` is the
  shared wording.

- Assigning a cell hyperlink inside an existing range hyperlink now gives that cell its new target
  and keeps the original target, tooltip and display text on the remaining cells across repeated saves (#925).
- **Removing a sheet's last hyperlink sticks in the saved file** (#895): on a sheet read from a
  file, removing its only cell hyperlink (batch `{"op":"hyperlink","ref":"B7"}` with no target,
  a contents `clear`, or `Cell.clearHyperlink`) used to write the source's `<hyperlinks>` element
  and its relationship back, so the link returned on the next read. The writer now treats cell
  hyperlinks as model-driven on every write: it drops removed cell links and their unused
  relationships. Range links, unresolved targets and `mc:AlternateContent` stay with their source
  relationships, including when a new cell hyperlink is added.
  **Behaviour change:** a removed last hyperlink no longer reappears after a save.

- **The library's styles clear unmerges too, like Excel's Clear Formats** (#909):
  `Sheet.clearRange(range, ClearWhat.styles)` and `Edit.Clear(at, ClearWhat.styles)` now unmerge
  every merged region the range touches (inside it, partly overlapping it, or wholly covering it)
  and reset the styles of each whole merge, as the CLI's `clear --styles` does since #894. A clear
  with contents and styles (`ClearWhat.all`) also resets the styles of a merge's cells outside the
  range, as the CLI's `--all` does. Contents-only and comments-only clears still keep merges.
  `Edit.lower` adds a `ClearStyle` per crossing-merge cell and an `Unmerge` per touched merge, and
  `Patch.toEdits` no longer desugars `ClearStyle` on a merged cell (it has no exact `Edit`).
  **Behaviour change:** with B2:D2 merged and bold, `sheet.clearRange(C2:C2, ClearWhat.styles)`
  leaves B2:D2 unmerged and all three cells on the default style (was: B2:D2 still merged, only
  C2 reset). The CLI still has its own copy of this rule; pointing it at the library is a
  follow-up.

- **`view --eval` computes the window's precedents on other sheets** (#891). The window
  evaluation (`sheet.evaluateForRangePerCell`, `view --eval` and its rendered pictures) evaluated
  the window's formulas and their precedents on the window's own sheet, and read every other
  sheet's caches as they stood. With `S!F1 = A1*2`, `T!B1 = S!A1+S!F1` and `S!H1 = T!B1*10`, after
  `put --no-recalc A1 5` it showed `H1 = 30` where `recalc` writes `150` (0.26.0 does the same).
  The closure now follows precedents across sheets, in the canonical order, so the window shows
  what a recalculation would put in its cells. Consequences: a precedent on another sheet that
  cannot evaluate is listed in `RangeEvalResult.failures` under its own sheet (the `EVAL_FAILED`
  warning names it there) and the window's cell that reads it is `blocked` and keeps the file's
  value, where it used to be computed off that precedent's cache; a dynamic reader
  (INDIRECT/OFFSET) among the precedents on another sheet has that sheet's formulas computed with
  it. Unchanged: cycles report as before (members on the window's sheet are listed, a reader of a
  cycle on another sheet is blocked), and what a dynamic reader reads on a sheet the closure never
  reaches is still read from the file.
  The evaluation is now a recalculation pass over the closure (the graph's parses, column slices,
  the criteria index), so a window costs what recalculating its closure costs: a summary cell over
  a whole model takes about as long as `recalc`, where it used to return at once with whatever
  the caches held. On a 40,000-formula SUMIF model: 0.2-0.4 s and a stale value before, about 6 s
  and the recalculated value now (`recalc`: 5-7 s); a window whose closure is a few cells is
  unchanged.
  In a book whose `calcPr` iterates, cycle members keep the converged values the file holds, as
  Excel shows them. When a member holds no value at all (a library-authored or `--no-recalc`
  book; Excel never writes one) there is nothing converged to show, so the window is taken from
  an iterative recalculation of the book and costs one: the window used to fail such a cell with
  "Circular reference … read again while its own evaluation is in progress", or compute it from
  its precedents' stale caches.
  When every member holds a value, the cycle is a source of those values and nothing else: a
  formula that only feeds the cycle is not evaluated for the window, a failure behind the cycle
  does not block a cell that reads it, and a member that reads through INDIRECT keeps its value
  (a member downstream of one lost its cache and was recomputed once, out of the cycle).

- **`clear --styles` unmerges, like Excel's Clear Formats** (#894): `clear <range> --styles`
  and the batch op `{"op":"clear","range":"A1","styles":true}` now unmerge every merged region
  the range touches, as `--all` already did, and reset the formatting of each whole merge they
  unmerge (Excel widens a selection to the merges it touches), so `clear B1 --styles` on a merged
  A1:F1 also resets A1. A contents clear (no flags) and `--comments` still keep merges. **Behaviour change:** on a sheet where A1:F1 is a merged title "Sample Co" in
  Georgia 16 bold, `clear A1 --styles` leaves A1 holding "Sample Co" with default formatting and
  A1:F1 no longer merged (was still merged).

- **`clear` keeps formatting and merges, like Excel's Clear Contents** (#886): a contents
  clear (`clear <range>` with no flags, the batch `clear` op and `--stream clear`) now empties
  the values and formulas and drops the cell's hyperlink, but keeps its number format, font,
  fill and border, and leaves merged regions merged. A cell with no style is still removed.
  `clear --all` is unchanged: it removes the cells and unmerges what the range touches;
  `--styles` and `--comments` are unchanged. **Behaviour change:** after `clear B4:E5` over cells
  formatted `#,##0_);\(#,##0\);\-\-_)` in blue Times New Roman, B4:E5 are empty and keep that
  format (was General, Calibri, no border). **Behaviour change:** `clear A1` on the anchor of a
  merged A1:F1 leaves A1:F1 merged (was unmerged); use `unmerge` or `clear --all` to unmerge. A
  cleared hyperlink cell keeps its underline font but not its link, as in Excel (a sheet's
  last hyperlink still comes back on write until #895 is fixed). The library follows the same
  rule since #890.

- **The library's contents clear keeps formatting and merges too** (#890): `Sheet.clearRange(range,
  ClearWhat.contents)` and `Edit.Clear(at, ClearWhat.contents)` now make the same change as the
  CLI's `clear` (#886): each emptied cell keeps its style and loses its hyperlink, a cell with no
  style is removed, and merged regions stay merged. An unstyled cell in a row or column with a
  default style keeps an empty record, so it does not take that row's or column's format, as in
  the CLI since #897; both share one rule since #908. A clear with `styles` as well as `contents`
  (`ClearWhat.all`) still removes the cells and unmerges what the range touches; styles-only and
  comments-only clears are unchanged. `Edit.lower` lowers a contents clear to `Remove` +
  `SetStyle` per cell instead of `RemoveRange` + `Unmerge`, and `Patch.toEdits` desugars
  `Remove`/`RemoveRange` to a contents-and-styles clear. **Behaviour change:**
  `sheet.clearRange(A1:A1, ClearWhat.contents)` on a Percent-formatted A1 inside a merged A1:B1
  leaves A1 empty with its Percent format and A1:B1 merged (was: A1 removed, A1:B1 unmerged).

- **A contents `clear` no longer gives an unstyled cell its row's or column's format** (#897):
  a cell with no style of its own that sits in a row or column with a default style
  (`<row s= customFormat="1">` or `<col style=>`) used to lose its record on a contents clear,
  so it took on that row's or column's format. It now keeps an empty record with no style, so it
  stays on the default format, as Excel's Clear Contents leaves it. So do the spill cells of a
  dynamic-array anchor the clear removes. Cells outside a styled row or column are still
  removed, and `clear --all` still removes the record. **Behaviour change:**
  with column B styled with a yellow fill and an unstyled `5` in B4, `clear B4` leaves B4 empty
  with no fill (was: empty with column B's yellow fill).

- **Written workbooks honour the umask again** (#868): every atomic write (`put`/`putf`/`batch`
  and other verbs with `-o` or `-i`, `Excel.modify`, surgical `XlsxWriter` writes and the streaming
  transforms) staged its output in an owner-only temp file and renamed it into place, so the output
  ended up `0600` (`-rw-------`) whatever the umask. The staged file stays owner-only while it is
  written, then takes the right mode just before the rename.
  **Behaviour change:** a new output gets the mode any new file gets in its directory (`0644` under
  umask `022`). A replaced output keeps its mode and, where the writer may set it, its group, with
  its group bits capped at its others bits: `0644` and `0600` stay as they are, a group-shared
  `0664` becomes `0644` and `0660` becomes `0600`. The JVM cannot read POSIX ACLs (on a file with
  one, the group bits are the ACL mask), so the cap is what guarantees no user or group gains access.
  An extended ACL is not carried over: the users and groups it names lose that access.

- **Relational numeric criteria match number cells only** (#798): `">n"`, `">=n"`, `"<n"` and
  `"<=n"` in COUNTIF(S), SUMIF(S), AVERAGEIF(S), MAXIFS and MINIFS now match numbers and dates
  only, as desktop Excel does; numeric text and booleans no longer match. Equality (`"4"`, `"=4"`)
  still matches the text `"4"`, and `"<>n"` is unchanged (#731). **Behaviour change:** with the text
  `"4"` beside the numbers 4, 5 and 45, `=SUMIF(A1:A14,">=4",B1:B14)` on #798's grid is 8216 (was
  9240), Excel's value. **Behaviour change:** a TRUE or FALSE cell no longer counts as 1 or 0
  for a relational criterion: `=COUNTIF(A1:A3,"<4")` over 4, TRUE, 5 is 0 (was 1).

- **Cloud sessions build despite Maven Central rate limits**: the SessionStart hook
  (`scripts/remote-setup.sh`) now pre-fetches every build dependency
  (`./mill --no-daemon __.prepareOffline`) and retries it, the JDK and the scala-cli bootstrap with
  backoff. Maven Central intermittently answers a sandbox's parallel downloads with HTTP 429, which
  coursier never retries, so the first `./mill` or `make install-jar` of a session failed with
  `Failed to download ….pom`. Opt out with `XL_REMOTE_PREFETCH=false`.

- **SUMPRODUCT counts the blank rows of a whole column INDEX or `:` computes** (#755): a computed
  reference whose range is known before evaluation — INDEX at literal positions (`INDEX(A:A,0)`,
  `INDEX(A:B,0,2)`, `INDEX(A2:A1048576,0)`) and a `:` range of such operands
  (`A1:INDEX(A:A,1048576)`, `A2:INDEX(A:A,1048576)`) — is bounded and adds back the blank rows past
  the used range as its written range does. **Behaviour change:** with data in rows 1-3 and A2
  blank, `SUMPRODUCT(--(INDEX(A:A,0)=""))` and `SUMPRODUCT(--(A1:INDEX(A:A,1048576)=""))` were 1
  and are now 1048574, Excel's value (#755's report); `SUMPRODUCT(--(A2:INDEX(A:A,1048576)=""))`
  was 1 and is now 1048574, as the written `A2:A1048576` gives. **Behaviour change:** with only A2
  and B2 filled, `SUMPRODUCT(--(A2:A1048576="")*INDEX(B2:B1048576,0))` was B2 × 1048574 and is
  now 0, the blank rows reading INDEX's range as blank. Products with a value column over the data
  rows are unchanged. OFFSET, INDIRECT, XLOOKUP, an INDEX position read from a cell or from ROW()
  or COLUMN(), and a LET-bound computed reference keep the trimmed sum; see LIMITATIONS.

- **RasterSubprocessSpec CI timeout** (#877): the forced-ImageMagick race case started three
  interpreted (`-Xint`) JVMs in a row and overran munit's 30 s per-test limit on loaded CI
  runners. Its three attempts now run in one interpreted JVM (a test-only `CliRepeatProbe`), with
  the same assertions on each; the case takes about a third of the time (6.7–8.5 s → 2.1–3.4 s
  in an alternating local A/B). Tests only; no behaviour change.

- **The stdin race case tests the failed write again** (#879): since the pipe-thread stdin write
  (#703), the forced-ImageMagick case's `-Xint` JVM almost never lost the race it was written for
  (0 of 36 instrumented attempts; about 1 in 600 early-exit probes measured in-process), so it no
  longer covered the failed write. `PipedBackendSpec` now drives that branch deterministically,
  with an input larger than any pipe buffer sent to a child that closes stdin: a probe is false
  even on exit 0 with output, and a conversion keeps the child's own failure rather than a raw
  `IOException`. The end-to-end case runs once in an ordinary JVM, and `CliRepeatProbe` (#877) is
  removed. Tests only; no behaviour change.

- **SUMPRODUCT lines up a range that reaches the sheet's edge from below row 1** (#746): `A2:A1048576` now takes the same used extent as INDEX or XLOOKUP over the same rows, keeping its own start, in SUMPRODUCT and in the criteria functions (COUNTIF(S), SUMIF(S), AVERAGEIF(S)) that share its bounds; the blank rows it drops are added back as for whole columns, and where they cannot be (ROW over the range, a whole column in a range slot beside it) SUMPRODUCT reads every row as before. A range of more than one row that stops short of the edge turns the trimming off along that axis, so same-height ranges a row apart stay paired.
  **Behaviour change:** with A2:A4 = 1,2,3 and B2:B4 = 10,20,30, `=SUMPRODUCT(A2:A1048576*INDEX(B2:B1048576,0))` is 140 (was `#N/A`) and `=SUMPRODUCT(A2:A1048576,INDEX(B2:B1048576,0))` is 140 (was `#VALUE!`), as in Excel; `=SUMPRODUCT((A5:A1048576>0)*(B5:INDEX(B:B,1048576)))` sums the shared rows (was `#N/A`). Ranges of different heights stay `#VALUE!`/`#N/A` (`SUMPRODUCT(A2:A1048576,B:B)`).
  **Behaviour change:** a whole column beside INDEX over an edge range one row shorter, `=SUMPRODUCT(A:A*INDEX(B2:B1048576,0))`, is `#N/A` as in Excel (1,048,576 rows against 1,048,575); it was a sum when the sheet's data started at row 2, because the whole column was trimmed at the top to the same rows.

- **`IO_READ` names where a relative path resolved** (#870): when the input was given as a relative
  path, the message adds `(resolved to <absolute path> from working directory <dir>)`, in text and
  in the `--json` envelope's `error.message`, so a run from the wrong directory says where xl looked.
  `error.location.file` keeps the path as given; absolute paths are unchanged. A `.` segment is
  dropped from the resolved path (`./model.xlsx` reads as `<dir>/model.xlsx`); `..` is kept, since
  through a symlinked directory collapsing it would name a different file. On Windows a relative
  path that carries a root (`\model.xlsx`) keeps its drive; one on another drive (`D:model.xlsx`)
  gets no suffix, since xl cannot tell that drive's working directory.
  **Behaviour change:** `xl -f model.xlsx cell A1` with no such file now reports
  `No such file: model.xlsx (resolved to /work/model.xlsx from working directory /work)`.

- **macOS install hint for rasterizers** (#866): on macOS, `RASTERIZER_UNAVAILABLE` and the
  `xl rasterizers` warning list `brew install librsvg` (rsvg-convert) first and
  `brew install imagemagick` for the ImageMagick opt-in, in place of the apt commands; a forced
  `--rasterizer rsvg-convert` or `imagemagick` that is missing names the same brew command. Other
  platforms are unchanged.
  **Behaviour change:** on macOS, the "Install one of:" list opens with
  `rsvg-convert: brew install librsvg`.

- **No fallback warning on a successful raster export** (#867): a PNG/PDF/JPEG/WebP export that
  passes over backends that are not installed, or cannot write the format, no longer prints
  `Warning: Batik, cairosvg unavailable, using rsvg-convert`; the `Exported: …` line already names
  the backend used. A backend that is installed but fails before a later one succeeds is still
  reported: `Warning: <reason>; using <backend>`, on one line. When every backend fails,
  `RASTERIZER_UNAVAILABLE` still lists all of them, each by its own one-line message (no longer
  `cairosvg (cairosvg conversion failed …)`).
  **Behaviour change:** `xl … --format png` on a machine with only rsvg-convert prints just the
  `Exported:` line.

- **Reference producer scalar inputs** (#723): reject unsupported multi-element arrays before
  INDIRECT/OFFSET and other reference producers can collapse them into one cached reference result.
  Preserve singleton inputs, supported element lifting, plain-cell intersection and genuine errors.

- **Computed reference argument admission** (#723): INDEX over known value arrays, scalars or
  arithmetic remains unsupported in reference-only slots. Value-producing names and LET bindings
  report unsupported evaluation instead of caching a fabricated #VALUE! result.
  Reference-producing INDEX and its standalone value form remain supported.

### Performance

- **Relational criteria in `COUNTIFS`/`SUMIFS`/`AVERAGEIFS`/`MAXIFS`/`MINIFS` use a sorted index**
  (#920): `">="&start`, `"<"&end`, `">70"` and the like no longer test every row. Each criteria
  column slice gets an order index on its first numeric window lookup (number and date rows sorted
  by value, built once per pass and charged against `PassCache.Limits.maxIndexBytes`, like the
  equality index). The windows on one range merge into one interval, so a criterion is a binary
  search plus the matching run. The index is a filter, never a judge: every candidate is still
  tested with the unchanged `CriteriaMatcher.matches`, and results are unchanged. On the made-up
  `LoadsBookMain shape=DateWindow` book (50,000 rows, 2,000 trailing 30-day `SUMIFS`), an
  in-process recalculation went from 27.8 s, a 1.32 GB heap peak and 96.8M rows tested to
  4.1 s, 0.53 GB and 1.9M. A native `xl recalc` of the same file went from 12.2 s to 1.5 s.
  `RecalcCounters.CriteriaWindowOnly` still counts calls whose criteria are all windows; such
  calls now also count as `CriteriaIndexed` when the index answers them.

- **`QualifiedRef` hashes the row and the column as separate words** (#891): the derived hash
  mixed the cell as a `Long`, whose hash is `row ^ column`, so every cell on an anti-diagonal of a
  sheet collided (512 distinct hashes for a 500 x 64 sheet) and hash sets and maps of qualified
  cells scanned buckets of up to min(rows, columns) entries. `xl audit` on three real workbooks,
  JVM, same output: 38.0 s to 17.7 s, 20.4 s to 15.3 s, 91.3 s to 81.3 s. (`ARef` keys are fixed
  under Changed.)

- **`xl audit` on real models: 206.7 s to 84.6 s, 228.6 s to 11.2 s, 92.0 s to 30.9 s** (#891;
  the 0.26.0 release binary against a native build of this change, macOS arm64, one serial run
  each, same findings and notes). Data-oriented rewrites, no caches:
  - the workbook SCC condensation (`qualifiedSccOrder`, `qualifiedCyclicNodes`) numbers the
    formula cells once in grid order and runs Tarjan and the key-minimum condensation over one
    CSR edge array, sharing the compact graph's kernel (`SccKernel`); it rebuilt two immutable
    `Map[Int, Set[Int]]` per edge;
  - `withinComponentOrder` (the Gauss–Seidel sweep) runs on the same ids with an `Int` heap and a
    cursor for the cut instead of immutable `TreeSet`s;
  - the `ARef` hash fix above;
  - a criteria range read cell by cell (SUMIFS and friends outside a recalculation pass) indexes
    by offset arithmetic instead of copying the range into a `Vector` of boxed refs per call;
  - a data table's cycle members parse once per table instead of once per sampled cell.
  On the three books, JVM, from the `QualifiedRef` fix above: 82.3 s to 25.6 s, 14.5 s to 3.9 s,
  17.0 s to 7.2 s. What remains on
  the first is the stale-data-table note (64 fixpoints over a 4,930-member cycle);
  `--skip-data-tables` (under Added) audits it in 2.6 s.

- **Building a `CellStore` from sorted cells streams it 32 rows at a time** (#891): the builder
  kept several arrays with a slot per cell and held them all while assembling the store, so
  loading a numeric workbook peaked higher than on the `Map` although the finished store is a
  seventh of the size. A cell that sorts after the last one now goes straight into its row
  group, and only finished groups are kept; a cell out of order is buffered, sorted and merged
  at the end (last write still wins). A 2M-cell build in 8 columns allocates 13.8 bytes a cell
  where it allocated 133, and a 1M x 8 numeric workbook loads in a 5,120 MiB heap where the
  `Map` needed 5,696. The built store is unchanged.

- **Array mode reads a range that lies mostly past the data through its populated box** (#891):
  a range was read position by position whenever it had no more positions than the sheet had
  cells, which on a sheet of more than 1,048,576 cells sent a whole column down that path (a
  million reads for a column whose data ends at row 60,000). The rule now also asks that at
  least half of the range lie inside the sheet's extent, which the store answers from its
  summaries. SUMPRODUCT's choice for a raw range beside a sparse argument uses the same rule.
  Values are unchanged.

- **INDEX prints its call only for an error message** (#758): INDEX quoted its call in its
  `#REF!`/`#VALUE!` messages by printing it before selecting, so every successful INDEX printed
  its first argument, and an array constant was spelled out cell by cell. The call is now printed
  on the error path alone; messages and results are unchanged.

- **`xl audit` on a model with data tables over a circular block takes half the time** (#891;
  JVM, median of three serial runs against the change before it, same output: 20.8 s to 9.7 s on
  a quiet machine, 22.0 s to 10.9 s re-measured at the final commit on a busy one; the other two
  real workbooks are within noise). An iterative fixpoint (a circular block under
  recalculation, and each interior cell of a data table whose corner reads one) evaluated its
  criteria calls with nothing shared, so every SUMIFS, COUNTIFS, SUMIF and AVERAGEIFS re-read
  its ranges row by row: 219 million row tests for one audit, over two 200-row ranges.
  - Within one fixpoint only its member cells change, so the fixpoint keeps one set of criteria
    columns and their equality indexes for all its rounds. A column window that holds a member
    or a formula without a value is never kept. Aggregate results are still never shared between
    rounds or between member evaluations.
  - The order a cycle's members are swept in is computed on formula ids (`CompactGraph`), with
    scratch sized to the cycle, not through a map of qualified references per member.

### Security

- **Dependency age policy follow-ups** (#839): pin reasons now carry a review date
  (`// pinned until YYYY-MM-DD: reason`) and stop exempting an old pin after it, at most a
  year ahead. The live age check runs in its own CI job, so a Maven Central outage cannot
  skip the release-version gates; the existing `plugin-version` check also requires the age
  policy to pass. Renovate groups available compiler and wartremover updates using the current
  `scala3Version`. A compiler bump needs a plugin published for the new suffix. A URL inside a block
  comment in a `.mill` file no longer breaks the check. **Behaviour change:** an undated
  `// pinned:` comment is now an error; the existing pins are reviewed by 2027-11-05.

### Testing

- Five suites now allow two minutes per test for large recalculation, spill, streaming and CLI
  fixtures that can exceed the default timeout during parallel runs (#913, #919).

## [0.26.0] - 2026-11-12

Criteria and lookups follow desktop Excel (#774, #773, #780, #731, #724, #775, #693): wildcards
match text only, `~` escapes and `"=op"` read as Excel reads them, `<>` criteria count error
cells, MATCH, XMATCH, XLOOKUP, VLOOKUP and HLOOKUP share one exact test, rich text is
text, and COUNTBLANK counts empty text. A cycle closing through a reference computed at run time is
a circular reference with the same error on every run (#828, #829), and a running total through
`INDEX(…, ROW()-1)` is no longer one (#743, #745). Each formula is parsed once per recalculation
(#790), ROW and COLUMN position arrays are lazy (#735), and reference aggregates skip absent
blank borders (#736). Many entries are behaviour changes, each marked; two are **Breaking** (`IfArgs`, #723, and
`TExpr.RangeLocation.Binding`, noted late from 0.24.0) and two are binary changes
(`LightMetadata.preservedSheets`, #788; `StreamingTransform.WorksheetMetadata.clearContents`, #738).

New: `SLN`, `SYD`, `ISNONTEXT`, two-argument `IF`, array fallbacks in `IFERROR`/`IFNA`, preserved
macro and chart sheets in `xl sheets` and a `macro-sheet` lint finding.

Security (#833–#839): a checksummed dependency lock, a dependency age policy with a compatible
refresh of published dependencies, workflow actions and pre-commit hooks pinned to verified
commits, release jobs without shared caches, verified launcher and release downloads, and agent
credentials read only from the environment or a local `.env`. Releases now attach `SHA256SUMS`,
which the documented CLI installer checks.

### Added

- **Add SLN and SYD depreciation** (part of #684): numeric inputs use the existing financial
  functions' Double arithmetic. SYD rejects nonpositive life/period and periods beyond life,
  while retaining fractional periods, verified against desktop Excel 16.114.3.

- `ISNONTEXT` (#775): TRUE for a number, logical, error or blank cell, FALSE for text, empty text
  and rich text.

- **Two-argument IF** (#723, part a): `IF(test, value_if_true)` parses, and a false test gives the
  logical FALSE; the test is coerced as in the three-argument form. Over an array test the
  unmatched elements are FALSE, which SUM, COUNT and MAX skip and COUNTA counts. An empty third
  argument is unchanged: `IF(FALSE,5,)` is 0. **Behaviour change:** `IF(FALSE,5)` was a parse
  error ("expected 3 arguments") and is now FALSE; a workbook cell holding one now recalculates.

- **IFERROR and IFNA preserve array fallbacks** (#754): in array contexts a scalar error selects
  the whole fallback, and an array primary selects fallback elements with row/column broadcasting.
  Fallbacks stay lazy, and a successful scalar stays scalar. SUMPRODUCT applies its shared
  whole-column bounds to fallback arguments too.
  **Behaviour change:** `SUMPRODUCT(IFERROR(1/0,{10,20}))` returns 30 instead of 10;
  with A5:A7 = 1,2,3, `SUMPRODUCT((A:A>0)*IFERROR(1/0,ROW(A:A)))` returns 18 instead of 15
  (the bounded A1:A10 form returns 18 instead of 3). IFNA follows the same Excel array rule;
  the issue reports #N/A from LibreOffice 24.2 for the whole-column IFNA case. A fresh
  LibreOfficeDev 26.8 alpha check with correctly prefixed `_xlfn.IFNA` storage matches Excel.

- `xl sheets` exposes preserved macro, international macro, chart and dialog sheets with kind,
  name and visibility in a separate read-only section (`preservedSheets` in JSON), in quick,
  streaming and stats modes. Worksheet indices and `-s` resolution remain worksheet-only.
  `Excel.readMetadata` exposes the same read-only metadata (#788). **Binary change:**
  `LightMetadata` gains a defaulted `preservedSheets` field.

- `xl lint` reports one `macro-sheet` finding (severity `info`) per Excel 4.0 macro sheet, including
  hidden state and any `Auto_Open` / `_xlnm.Auto_Open` name scoped to or directly referencing it.
  Behaviour change: presence now makes JSON `clean` false; info alone exits 0, or 1 under
  `--strict`. International-macro structural scanning remains the separate #791 / PR #794 fix.

### Changed

- **Breaking: `FunctionSpecs.ifFn`'s `IfArgs` is `(TExpr[Boolean], TExpr[Any],
  Option[TExpr[Any]])`** (#723): value_if_false is optional. Code that builds or matches an IF
  call's arguments directly needs `Some(ifFalse)`; `TExpr.cond` is unchanged.

- **Breaking (0.24.0, noted late): `TExpr.RangeLocation` gains a `Binding(name)` case** (#710,
  #753): released in 0.24.0 without the prefix. A downstream exhaustive match on `RangeLocation`
  needs the new arm, and fails to compile under `-Werror` until it has one.

- **Criteria and match_mode 2 lookups follow desktop Excel** (#774, #773, #780, #731). Checked
  against desktop Excel for Mac on one synthetic workbook. Each change below affects SUMIF(S),
  COUNTIF(S), AVERAGEIF(S), MINIFS and MAXIFS unless it names XMATCH/XLOOKUP.
  - XMATCH and XLOOKUP with match_mode 2 read the lookup value with the `~` escape grammar,
    wildcard or not. **Behaviour change:** `XMATCH("~*",r,2)` and `XMATCH("a~~b",r,2)` found
    nothing (`#N/A`); they now find the cell holding `*` and the cell holding `a~b`. `~` before
    any character drops: `XMATCH("~4",r,2)` finds the text `4`.
  - `"=op"` reads `op` like the bare operand. **Behaviour change:** `COUNTIF(r,"=a*")` counted only
    the text `a*`; it now counts every text starting with `a`, as `"a*"` does. A bare `"="` now
    matches truly empty cells only: it counted a formula's empty text (`=""`) too, and the
    criterion `""` still does.
  - In an operand with a `*` or `?`, `~` escapes any character. **Behaviour change:**
    `SUMIF(r,"a~b*",s)` matched the text `a~bc` and not `abc`; it now matches `abc` and `ab`.
  - Wildcards match text cells only (Text, rich text and a formula's text). **Behaviour change:**
    `COUNTIF(r,"*")` counted numbers and booleans, and `"4*"` matched the number 45; neither does
    now. `"<>*"` now counts every cell that is not text, errors included. The same holds for
    XMATCH/XLOOKUP match_mode 2: `XMATCH("4*",r,2)` skips the number 4 and `XMATCH("t*",r,2)` no
    longer finds TRUE.
  - `"<>n"` matches every cell but a number equal to `n`. **Behaviour change:**
    `COUNTIF(A1:A14,"<>4")` counted only the numbers other than 4 and the booleans (TRUE read as
    1); it now counts blanks, text (the text `4` included) and errors too, so `COUNTIF(A:A,"<>4")`
    counts the blank rows.
  - Every `<>` criterion counts error cells. **Behaviour change:** `"<>abc"`, `"<>TRUE"`, `"<>a*"`
    and a bare `"<>"` left error cells out; they now count them. A bare `"<>"` also counts a
    formula's empty text, which it left out.
  - **Behaviour change:** because `<>` criteria now match error cells, a SUMIF, SUMIFS,
    AVERAGEIF, MAXIFS or MINIFS whose sum, average or max range holds an error in a matched row
    returns that error. With A1:A4 = 4, 5, `=NA()`, "x", `SUMIF(A1:A4,"<>4")` returned 5 and now
    returns `#N/A`, as in Excel; `SUMIF(A1:A4,"<>#N/A")` still returns 9.
  - **Behaviour change:** a match_mode 2 lookup value that spells `#NAME?` is a text pattern whose
    `?` is a wildcard, as in Excel. With M1:M2 = "#NAMEX", "#NAME?", `XMATCH("#NAME?",M1:M2,2)`
    returned 2 and now returns 1; `XMATCH("#NAME~?",M1:M2,2)` returns 2.
  - A number with an extreme exponent no longer stalls or fails a criteria call: a wildcard
    criterion tested a number like `1E+999999999` by writing it out in full (a billion digits), and
    one like `100E+2147483647` threw. UNIQUE, VLOOKUP/HLOOKUP text keys and `xl audit` write such
    numbers in scientific notation.

- **One exact lookup test for MATCH, XMATCH, XLOOKUP, VLOOKUP and HLOOKUP; rich text is text**
  (#724, #775, #693). Checked against desktop Excel for Mac on one synthetic workbook.
  - Exact VLOOKUP and HLOOKUP match by the key's own type, as MATCH and XLOOKUP do.
    **Behaviour change:** `VLOOKUP("10",t,2,FALSE)` returned the row of the number 10 and now
    returns the row of the text `10`; `VLOOKUP(1,t,2,FALSE)` returned the row of TRUE and
    `VLOOKUP("1",t,2,FALSE)` the row of the number 1; they now return the row of the number 1 and
    of the text `1`.
  - MATCH type 0 and exact VLOOKUP/HLOOKUP apply wildcards to a text lookup value, reading `~x` as
    `x`. **Behaviour change:** `MATCH("a*",r,0)`, `VLOOKUP("1?",t,2,FALSE)` and
    `MATCH("~a~bc",r,0)` were `#N/A`; they now find the first text starting with `a`, the text
    `10` and the text `abc`. XMATCH and XLOOKUP still apply wildcards only in match_mode 2.
  - A `~` with nothing after it drops from a lookup value that takes wildcards (MATCH type 0, exact
    VLOOKUP/HLOOKUP, match_mode 2). **Behaviour change:** `MATCH("a~",r,0)` and
    `XMATCH("a~",r,2)` found the text `a~` and now find the text `a`.
  - **Behaviour change:** MATCH, VLOOKUP and HLOOKUP read a blank lookup value as the number 0.
    `MATCH(A6,r,0)` over a blank A6 was `#N/A` and now finds the 0 key.
  - **Behaviour change:** MATCH over a range with more than one row and more than one column is
    `#N/A` in every match_type. `MATCH("fig",G1:I5,0)` returned the row-major position (4) and now
    returns `#N/A`.
  - A rich-text key matches its plain text in every exact lookup. **Behaviour change:**
    `MATCH("kiwi",r,0)`, `XLOOKUP("kiwi",…)` and `VLOOKUP("kiwi",…,FALSE)` missed a rich-text
    `kiwi` (`#N/A`) and now find it.
  - **Behaviour change:** `ISTEXT` of a rich-text cell was FALSE and is now TRUE. UNIQUE reads rich
    text as its plain text (rich `kiwi`, `kiwi` and `KIWI` were two rows and are now one), and SORT
    places rich text among the text instead of after it.

- **COUNTBLANK counts empty text and takes a reference only** (#731). Checked against desktop
  Excel for Mac on one synthetic workbook.
  - COUNTBLANK counts a cell holding text of length 0: the constant `""`, a formula whose value is
    `""` (cached or not) and rich text with no characters. **Behaviour change:** with A2 and A13
    blank and A3 = `""`, A4 = `=""`, A11 = `=IF(1,"","x")`, `COUNTBLANK(A1:A14)` returned 2 and
    now returns 5; `COUNTBLANK(C:C)` over a column holding only `""` cells returned 1048574 and now
    returns 1048576. The same holds for a reference that IF, CHOOSE, INDEX, OFFSET, INDIRECT, LET
    or XLOOKUP returns, for an intersection and for a spill reference (`D1#`), which counts the
    spill's cells that hold `""` (a blank element spills as 0). COUNTA still counts `""` cells.
  - **Behaviour change:** COUNTBLANK of an array or a value is `#VALUE!`, as Excel computes it in
    a single cell. `COUNTBLANK(IF({TRUE,FALSE},A1:A3,B1:B3))` returned 1 and now returns
    `#VALUE!`; `COUNTBLANK(IF(TRUE,5,6))` and `COUNTBLANK(5)` returned 0 and now return
    `#VALUE!`, and so does `COUNTBLANK((A1:A2)*1)`. Excel refuses to load the last two.
  - **Behaviour change:** an argument that evaluates to an error value is that error, as in Excel:
    `COUNTBLANK(INDIRECT("zzz"))` and `COUNTBLANK(OFFSET(A1,-1,0))` returned 0 and now return
    `#REF!`.
  - An uncached formula in COUNTBLANK's range is evaluated to see whether its value is `""`, as
    COUNTIF does. A formula xl cannot evaluate there (an unknown function, a cross-sheet reference
    without a workbook) is not blank and the rest of the range is still counted; an uncached data
    table is not blank and is not evaluated. A COUNTBLANK whose range holds its own uncached
    formula is now a circular reference when evaluated alone, as the matching COUNTIF already was.

- **INDEX over a scalar or any other value** (#725, #753): INDEX's first argument may be a value,
  indexed as an array, a scalar as a 1x1 one. Index 1, 0 or omitted gives the value with its type
  (`INDEX("",1)` is text, `INDEX(TRUE,1,1)` TRUE); out of bounds or area_num 2 is `#REF!`; a
  negative or text index, or area_num 0, is `#VALUE!`; an array row_num spreads
  (`SUM(INDEX(5,{1,1}))` is 10). The value is evaluated as an array, outside SUMPRODUCT's shared
  extent (`INDEX(A1:A3*2,2)`). A call returning a reference there (OFFSET, INDIRECT, IF, CHOOSE,
  XLOOKUP) is still a parse error (#723). **Behaviour change:** `INDEX(5,1)`, `INDEX(1+2,1)` and
  `INDEX(SUM(A1:A3),1)` were parse errors and are now the value; `INDEX(konst,1)` with a name
  `konst = 5`, and `LET(x,5,INDEX(x,1))`, were `#VALUE!` and are now 5. A name bound to an array,
  constant or computed, is indexed too: `INDEX(arrThree,2)` with `arrThree = {1,2,3}` was
  `#VALUE!` and is now 2.

- **Behaviour change: invalid date serials return `#NUM!`** (#726). YEAR/MONTH/DAY and
  other date slots now return `#NUM!` for serials outside 0..2958465, through literals,
  references, numeric text, computed values, LET and lifted arrays. Previously they returned
  `#VALUE!`; ERROR.TYPE now reports 6 instead of 3. IFERROR still catches the error.

- **Behaviour change: numeric text in scalar slots and arithmetic uses bounded ASCII syntax** (#726). Full-width
  digits (such as `ABS("５")`) and overflow/underflow text (`ABS("1e400")`, `"1e-400"`)
  now return `#VALUE!`, instead of unrestricted BigDecimal values. Nonzero text must fit
  Excel's normal double range; signs, decimal points, scientific notation and surrounding
  whitespace remain accepted. Extreme exponents are refused before BigDecimal construction
  or scaling, including in ROUND. Zero text is canonicalised to avoid retaining extreme
  scales. Currency, locale and date/time text coercions are unchanged.

- Run the 120k-definedNames native XML-security smoke gate before release (#485): a focused
  PR/main-push workflow and a nightly Linux GraalVM build share the release smoke script.
  Parser security settings and finite entity-size limits are unchanged.

- **Reference aggregates skip absent blank borders** (#736): SUM and the other reference folds
  reuse the populated box for ranges larger than their sheet's stored records. COUNTBLANK retains
  the missing-blank count. Small bounded windows and positioned evaluation guards keep their
  positional reads; declared array shapes and internal blank gaps are unchanged.

- **Lazy ROW/COLUMN positions** (#735): array-mode position sequences retain their shape without
  allocating a numeric cell and row vector per position. Aggregates stream the values;
  known-pure dense arithmetic/comparisons and SUMPRODUCT read through a private lazy box.
  Derived lazy reads have a fixed work budget; larger expression trees store an intermediate
  result so repeated LET operands cannot compound recomputation. Printing/spilling still materializes cells. Public constructors, Fill Vector payloads,
  callback execution, logical dense/sparse geometry and existing whole-axis bounds are unchanged.

### Fixed

- **Dynamic cycles are circular references, deterministically** (#828, #829): a cycle closing
  through a reference computed at run time (INDIRECT, OFFSET, INDEX at ROW(), a range reaching an
  uncached cell, `x#`) is invisible to the dependency graph, and its evaluation ran until either
  the recursion-depth guard or the thread's stack gave out, whichever came first on the JIT tier
  at hand, so recalculating the same workbook twice could report different errors and, through
  lookups, different values. It is now caught at the first re-entry into a cell whose evaluation
  is in progress (an in-progress marker in the per-pass memo, and a guard on the cell a pass is
  evaluating), before any recursion, so the result is the same on every run and stack; the depth
  and stack guards remain as backstops for acyclic chains deeper than their limit.
  Behaviour change: such a cell failed with
  `Evaluation failed: Cross-sheet formula recursion depth exceeded (max: 100). Possible circular reference.`
  or, depending on JIT warmth, `Evaluation failed: Evaluation exhausted the stack at A1: …`; it
  now fails with `Circular reference through S!A1: the cell is read again while its own evaluation
  is in progress`, beside the static cycle's `Circular reference`. A spill reaching its own anchor
  names the spill (`through S!A1#`). Lookups treat it as they treated the depth guard: a cyclic key
  is a non-match, a cyclic result cell is `#VALUE!`. `xl eval --at` keeps its
  `Circular reference detected` for a read of the placement. `xl recalc` summaries, `--strict`
  failures and `view --eval` advisories show the new text.

- **A defined name that begins like a cell reference is read whole after a range's `:`** (#841,
  GH-713): the lexical-range reader took only letters, digits, `$` and `!` after the `:`, so a name
  such as `B2_x`, `C3.Total`, `D5\y` or `UK9\f` was cut at its cell-shaped prefix, the prefix
  accepted as the range's end, and the rest refused as text after the expression. The reader now
  takes every name character (ECMA-376 §18.17.2: letters, digits, `_`, `.`, `\`), as the first
  token and a sheet-qualified end already did; a token that is not a cell, column or row is the
  range operator's right operand, as `A1:Start` was. Found by the weekly Law Fuzz run.
  Behaviour change: `=A1:B2_x` was `Unexpected character '_' at position 5: unexpected characters
  after expression` and is now the range operator over A1 and the name `B2_x` (`=SUM(A1:b6\8_.T)`
  likewise). The `:` printer writes such a tree as `A1:B2_x` where it grouped the name
  (`A1:(B2_x)`); both spellings re-parse to the same tree. A refused end is named whole:
  `=A1:My_Sheet!B2` was `Invalid cell reference 'A1:My'` and is now
  `Invalid cell reference 'A1:My_Sheet!B2'`. `A1:B2`, `A:A`, `1:$3`, `$A$1:$B$2`, `A1:INDEX(…)`,
  `A1:B2!`, `Sheet1!A1:B2` and `A1:Sheet2!B2` are unchanged.

- **ROWS and COLUMNS of an error are that error** (#725): an argument that evaluates to an error
  value is the result, as in Excel: an OFFSET off the top, left or bottom edge, a name or LET name
  computing one, an INDIRECT to a missing sheet, `NA()`. A reference to a cell holding an error is
  still a reference (`ROWS(A6)` is 1), also through a LET (`ROWS(LET(x,A6,x))` is 1), and an
  array keeps its shape whatever it holds, written, named or LET-bound (`ROWS({1,#N/A;2,3})` is 2,
  `ROWS({#N/A})` and `ROWS(arrNA)` with `arrNA = {#N/A}` are 1). A LET in a reference position
  binds references in an array context as it does in a plain cell. **Behaviour change:**
  `ROWS(OFFSET(A1,-1,0,10,1))` and `ROWS(dynRef)` with `dynRef = OFFSET(Sheet1!$A$1,-1,0,10,1)`
  were 1 and are now `#REF!`;
  `ROWS(NA())` and `ROWS(INDEX({#N/A},1))` were 1 and are now `#N/A`.

- **`x#` on a formula that does not spill is that one cell, as in Excel** (#803). Checked against
  desktop Excel for Mac 16.114 on one synthetic workbook. **Behaviour change:** with C1 `=5`,
  `ROWS(C1#)` and `SUM(C1#)` were `#REF!`; they are now 1 and 5. A formula whose value is an error
  is one error cell: with G1 `=1/0`, `COUNTBLANK(G1#)` was `#DIV/0!` and is now 0, and `ROWS(G1#)`
  is 1. A constant, a blank and a cell inside another formula's spill stay `#REF!`.

- **Reject oversized stored formulas** (part of #693): CLI-authored formula text must fit the
  8,192-character limit after storage-prefix expansion. Report input and expanded storage lengths,
  retain per-cell context, and validate after resolving the target and selecting the write mode.

- **`--stream putf` over a range drags the formula** (#789): one formula over a range was written
  unchanged into every cell, so every row after the first computed the first row's result. It is now
  dragged from the range's top-left cell with `$` anchoring, as the in-memory `putf` and the batch
  `putf … from` stream arm do, and a reference dragged off the grid raises the `OFF_GRID_REF`
  warning. The streamed formula is not evaluated, so no cached value and no automatic date format is
  written.
  Behaviour change: `xl --stream putf A2:A5 "=B2*C2"` wrote `=B2*C2` in A2:A5; it now writes `=B2*C2`,
  `=B3*C3`, `=B4*C4` and `=B5*C5`.
  Behaviour change: the `--stream putf` summary lines changed. One formula over a range printed
  `Filled <range> with formula (streaming, no dragging)` and now prints `Applied formula to N cells
  in <range> (streaming, with anchor-aware dragging)`. One formula to one cell printed
  `Put formula → <cell> (streaming, no dragging)` and now prints `Put formula → <cell> (streaming)`.
  Several formulas printed `Put N formulas to <range> (streaming, no dragging)` and now print
  `Put N formulas to <range> (streaming, explicit, no dragging)`, matching the in-memory verb.

- **`eval --with` drops the cache of a reader whose references are computed at run time** (#763):
  a cached formula that reads an overridden cell through OFFSET or INDIRECT, directly or through a
  defined name (`dyn = OFFSET(Data!$B$1,0,0,2,1)`), kept its cached value, because the stale-reader
  search saw only the static arguments (`Data!$B$1`). Every formula recalculation treats as dynamic
  is now stale under any override, and its readers with it.
  Behaviour change: with Data!B1 = 10, B2 = 1 and Other!A1 = `SUM(dyn)` cached as 11,
  `-s Data eval "=Other!A1" --with B2=0` was 11 and is now 10.

- **`evala --at` validates its anchor** (#727): an invalid or sheet-qualified `--at` silently fell
  back to the Z1000 anchor. It now follows the sheet rule `eval --at` follows.
  Behaviour change: `evala "=B1:B3*2" --at ZZZZ9` showed `Spill Range: Z1000:Z1002` with exit 0
  and is now `INVALID_REFERENCE` (exit 3); `--at Other!C2` showed Z1000:Z1002 on the `-s` sheet
  and now evaluates on Other, anchored at C2 (`C2:C4`); a range `--at` is `INVALID_REFERENCE`,
  and so is an anchored ref (`--at $C$2`, which also fell back to Z1000), as for `eval --at` and
  every other ref argument: write `C2`.

- **Behaviour change:** `sort` refuses data rows intersecting a multi-cell dynamic-array spill,
  including its anchor, instead of moving cells with an inconsistent array extent. An excluded
  header and disjoint spills remain allowed (#738).

- **Behaviour change:** streamed `put`, `putf` and batch content writes reject writes inside a
  live dynamic spill and clear the old spill when overwriting its anchor, keeping styles.
  Previously those paths left orphaned cached constants or wrote into live spills. Batch writes
  apply the rule in operation order; style-only writes retain array and cell metadata (#738).

- **Binary change:** `StreamingTransform.WorksheetMetadata` gains a defaulted `clearContents`
  range field for spill cleanup. Recompile callers and update positional pattern matches (#738).

- **Streaming dynamic-array round trips** (#749): all row writers emit `cm` on dynamic anchors
  and generate their XLDAPR metadata through the existing append-only metadata planner. Legacy
  arrays remain legacy; package transforms keep existing metadata bytes and indices, and replacing
  an anchor still removes its `cm`/`vm` markers. Ordinary row-writer output stays byte-identical.
  **Behaviour change:** `writeStream`, `writeStreamStyled` and `writeStreamsSeq` now consume their
  input once into temporary worksheet files before assembling the ZIP, as the auto-detect variants
  already do. They use O(worksheet XML) temporary disk space (configurable with `withSpillDir`),
  and the destination is written after input consumption. Row memory remains bounded.

- **The shared-string `count` follows every sheet a write regenerates** (#784): the writer
  recounted only modified and new sheets, but a write can regenerate a sheet it did not modify
  (adding a sheet regenerates them all). When regenerating changed that sheet's number of `t="s"`
  cells, for example a `t="s"` index past the table's end written as `#REF!` (`t="e"`), the
  `count` attribute (ECMA-376 Part 1, §18.4.9) kept the old total. Every sheet written from the
  model is now recounted.
  Behaviour change: in that case `xl/sharedStrings.xml` `count` was the source total (for example
  `4`); it is now the number of `t="s"` cells in the written package (`3`).
  Behaviour change: an inline string (`t="inlineStr"`) in a sheet the write regenerates without
  modifying it (for example any sheet when a sheet is added) used to stay inline, and
  `xl/sharedStrings.xml` was not given its text; it is now appended to the shared-string table and
  the cell is written as a `t="s"` reference (a table of Alpha, Beta, Gamma with `count="3"` becomes
  Alpha, Beta, Gamma, Zeta with `count="4"` `uniqueCount="4"`). The cell reads as the same text.

- **`xl lint` accepts international macro sheets** (#791): a `<sheet>` whose relationship is
  `xlIntlMacrosheet` was reported as `wrong-rel-type` ("expected worksheet"), its part was not
  scanned, and a shared string referenced only from it was reported as `shared-string-orphan`. The
  part is now checked like a plain macro sheet (CT_Macrosheet child order, relationships, bounds,
  shared-string indices).
  Behaviour change: such a workbook used to get a `wrong-rel-type` finding on `xl/workbook.xml`
  and possibly a `shared-string-orphan` finding; it now gets neither.

- **Tight right-aligned SVG text keeps both ends** (#505): near-clipped, fitting, unwrapped
  right-aligned text declares its measured SVG advance for Batik. The adjustment is restricted
  to less than padding plus two pixels of slack; roomy cells retain natural backend glyph layout.

### Performance

- **Each formula is parsed once per recalculation** (#790): `recalculate`, parallel waves,
  iterative passes and `recalculateUncached` (so `Excel.writeChecked`) parsed every formula while
  building the dependency graph and again when evaluating it. A cached formula whose text contains
  `[` (a closed-workbook reference such as `[1]Sheet!A1`, or a `[` in a string) was parsed a third
  time to decide whether its cache is pinned, and each member of a cycle under iterative calculation
  was parsed again by the fixpoint. Cell evaluation, that pin check, iterative fixpoints, the scan
  for dynamic (`INDIRECT`/`OFFSET`) cells and the pin check of a pass with failures now reuse the
  graph build's parse of a cell while the cell still holds the text it was parsed from; a formula
  whose text differs, or that the build could not parse, is parsed again. On the 187,699-formula
  synthetic book (`LoadsBookMain shape=Real`) a pass makes 187,699 formula parses, one per formula.
  The pass holds those parses until it ends. Results are unchanged: a property test compares every
  cell, exact `BigDecimal` scale included, and every error with the reuse on and off, in sequential,
  parallel and iterative passes. The data-table seeder's what-if fixpoints still parse their cycle
  members themselves.

- **A running total through `INDEX(…, ROW()-1)` is no longer a circular reference** (#743, #745).
  INDEX at a position written with literals, `ROW()` and `COLUMN()` (combined with `+`, `-` and
  `*`) now depends only on the cells it selects for the formula that holds it, in every dependency
  graph: the sheet and workbook graphs, the compact recalculation graph, the edit cone and the
  `eval --with`/`--at` checks. A position that does not fold this way (one that reads a cell, a
  fraction, a row outside the array) keeps the whole array as before, and so does INDEX inside a
  defined name (`prev` = `INDEX($B:$B,ROW()-1)`, read through `SUM(B1:prev)`) or under a `:`
  operand that is not a fixed reference (`B1:CHOOSE(1,INDEX(B:B,ROW()-1))`): both are still
  reported as circular references, where Excel computes them. The formula-only graph that
  whole-book recalculation and every CLI write build now finds the formula cells in a range by
  column and row instead of scanning every formula once per distinct range, so a column of
  running totals that each read their own `B1:B{r}` builds in linear time. Internally, each
  reference-computing function now declares where its result lies (an envelope hook on its spec)
  rather than the graph matching INDEX and XLOOKUP by identity.
  - **Behaviour change:** `=SUM(B1:INDEX(B:B,ROW()-1))` in B5 was reported as a circular
    reference; it now evaluates to `SUM(B1:B4)`. `=SUM(B1:INDEX(B:B,ROW()))`,
    which reads its own cell, is still circular.
  - **Behaviour change:** an edit to a cell inside INDEX's array but outside its folded selection
    (B6 for `=INDEX(B:B,ROW()-1)` in B5) used to mark the formula dirty; it no longer does.

- **A criteria window whose matching rows are numeric text is sized exactly** (#842):
  `CriteriaCandidates.compute` counted a row once per posting list it sits in — text `"1"` holds
  the keys Text("1") and Num(1), and a lookup for `"1"` reads both — so a window with few such rows
  could be counted past half its size, refused candidates, and scanned. The selection is now
  counted distinctly by a bounded merge over the posting lists that stops once it passes n/2; a
  one-list lookup is still counted by binary search. Results are unchanged: the index is a filter,
  and a refused call tested every row with the same matcher.

- Whole-column and whole-row lookups and returned references reuse the recalculation pass's
  existing used-range memo (#747). MATCH, XMATCH, XLOOKUP, VLOOKUP, HLOOKUP, LOOKUP, INDEX,
  INDIRECT, OFFSET, aggregates and logical range reads share one scan per sheet and structural
  generation, including empty sheets. Bounded references skip the scan; formula results and
  clipping geometry are unchanged.

### Security

- **fs2-io 3.11.0 → 3.12.2, cats-effect 3.5.7 → 3.6.3 in `xl-cats-effect`** (GHSA-rrw2-px9j-qffj,
  CVSS 5.3): the TLS half-shutdown spin loop in `fs2.io.net.tls` is fixed in 3.12.2. xl opens no
  sockets, so no xl code path was reachable; the bump removes the flagged artifact from the
  published POM and aligns `xl-cats-effect` with the cats-effect line `xl-cli` already uses.

- **Dependency age policy and compatible refresh** (#839): CI checks direct Maven dependency age,
  records justified pins, and prepares Renovate updates while retaining Scala 3.9 LTS. Published
  modules now depend on newer compatible versions, which users resolve transitively:
  cats-effect 3.6.3 → 3.7.1, fs2-core/fs2-io 3.12.2 → 3.14.0 and fs2-data-xml/fs2-data-xml-scala
  1.11.1 → 1.14.1 (`xl-cats-effect`); scala-xml 2.3.0 → 2.5.0 (`xl-ooxml`); cats-core 2.12.0 →
  2.13.0 (`xl-core`, `xl-evaluator`) and cats-laws 2.12.0 → 2.13.0 (`xl-core`).

- Include the benchmark JMH core and inherited bytecode generator in dependency-age checks and Renovate updates.

- **Dependency integrity gate** (#833): record resolved Maven artifacts and their SHA-256
  checksums in `deps.lock.json`; CI rejects dependency or checksum drift. This captures the
  existing resolution without upgrading libraries. See `docs/reference/dependency-lock.md`.

- **Agent credential discovery** (#838): load API keys from the process environment or local
  working-directory/module `.env` files only; never search parent or legacy example directories.

- **Verified launcher and release downloads** (#837): check committed Mill/Coursier SHA-256
  digests before execution, publish release checksums, and verify native CLI downloads before installation.
  Preserve session setup after verification failures, honor trusted platform tools, and provide
  pinned current-release and Linux Scala CLI installers with isolated shell settings.

- **Installer follow-up** (#837): check the documented CLI version during release preparation, require manifests for future releases, and isolate setup-owned Coursier files from user-installed tools.

- **Installer test fixtures** (#837): derive release asset names and version-drift probes from the selected version and platform; exercise two future release bumps.

- **Release cache isolation** (#836): release jobs no longer restore or save shared
  Actions caches before building, signing, or publishing artifacts. CI guards this boundary.

- **Workflow guard follow-up** (#836): ignore comments and shell scalar text while retaining checks on release cache actions and inputs.

- **Immutable workflow actions** (#834): pin existing action versions to verified upstream
  commits and reject mutable workflow references in CI.

- **Action pin guard** (#834): reject YAML node properties, aliases and explicit keys that could hide mutable actions; allow harmless empty and scalar option mappings.

- **Workflow guard follow-up** (#834): reject implicit flow-sequence action maps and encoded option keys, and respect block-scalar key indentation.

- Enforce an explicit block-style action-pin grammar so unknown YAML structures fail closed; preserve scalar/comment content and document supported workflow forms.

- Require matching quotes and ASCII separators around pinned action references; reject suffixes that YAML would retain in a mutable ref.

- **Immutable pre-commit hooks** (#835): retain pre-commit-hooks v4.5.0 at its verified
  commit and reject mutable or missing remote hook revisions in CI.

### Testing

- **Performance gates are counters, not clocks** (#843): `FormulaGraphPerfSpec`'s #743 gate missed
  its 5 s budget in about a third of CI runs, where `./mill -i __.test` shares a 4-core runner among
  several test JVMs, and nine more tests carried wall-clock budgets with the same failure mode (five
  of them equal to MUnit's 30 s default timeout, so they never decided anything). The formula-graph
  build now counts its range lookups and index work (`RecalcCounters.RangeLookups`,
  `RangeLookupWork`); the #743 and GH-522 gates pin those counts at 2,000 and 8,000 rows; the #692
  lookup gate pins `UsedRangeScans`; the GH-714 drag pins `ImplicitIntersection.Report`; the GH-715
  stale-reader walk pins its containment checks (`ReadCommands.UncacheTrace`); every other
  wall-clock assert in `__.test` is a diagnostic clue (`RecalcPerfSpec`, `StylePerformanceSpec`,
  `EvaluationTotalitySpec`, ...), with `munitTimeout` overrides where a fixture is large.
  `LintOracleSpec` proves a real overflow at the stack boundary (recursing to the overflow, then
  calling the oracle while unwinding) instead of hoping a 64 KB stack hint, below the JVM's minimum,
  overflows on the JIT tier at hand; it warms the oracle on the normal stack first, and its
  small-stack threads are daemons joined with a bound.

- `FormulaGrammarSpec`'s keyword-`NOT` arm writes `NOT(e)` when the operand opens with `(`:
  `NOT (A1,B2):C3` is a two-argument call to the parser (GH-653: `NOT (` is the call), so the
  generator wrote an unparsable formula (law-fuzz seed `ixtuskxBKlWtxyQgxJQlGS5jvQmQybdX-J8aerf723H=`).
  `CriteriaIndexSpec`'s candidate property is total for a window of no rows (a shrunk `n`) and
  checks the listing decision both ways.

- `PassCacheLawSpec`'s generated books always hold a criteria reader whose window excludes the
  dynamic row (#828): a reader covering that row is a member of the deferred bucket, which the pass
  never slices, and each generated window avoided it with probability about 0.24, so about one
  book in 2,500 could build no slice and the "not vacuous" property failed about once in a hundred
  runs. The suite now takes the law-fuzz seed plumbing (`XL_ROUNDTRIP_RANDOM_SEED`,
  `-Dxl.roundtrip.seed`), so a printed seed replays.

- `RasterSubprocessSpec` removes `JAVA_TOOL_OPTIONS`, `_JAVA_OPTIONS` and `JDK_JAVA_OPTIONS` from
  the forked JVM's environment, so the JVM's `Picked up …` notice no longer leads the stderr the
  cases assert on (#728).

- Add ScalaCheck laws for dynamic-name resize discovery and array-mode LET reference-binding
  neutrality, including Unicode identifiers, quoted sheets, literals, colon name corners and
  unrelated SUMPRODUCT/array bindings (#748).

- **Reliable CLI oracle regressions** (follow-up to #509 and #681): the structural-cache
  LibreOffice fixture computes its `#REF!` through `INDEX`, avoiding an inline error-literal
  incompatibility in LibreOfficeDev 26.8 while retaining exact error and cache assertions. The
  small-stack lint test permits safe completion after JVM warm-up and checks the real lint path
  while unwinding actual stack exhaustion, without guessing a frame limit. Both 256 KiB and 1 MiB
  stacks are covered; injected overflow coverage still requires a lint finding. Internal
  formula/cache assertions run even when LibreOffice is unavailable.

- **Finite computed-reference regression budgets** (#736): pin 200 reader calls for both array
  materialization and SUM over 10k/100k declared templates; preserve INDEX/XLOOKUP/colon shapes,
  blank padding, arithmetic alignment, spill output, first errors and formula precedents.

## [0.25.0] - 2026-10-19

Recalculation is faster and uses far less memory (#767). Each pass keeps per-pass caches of used
ranges, defined-name resolutions and criteria column slices; the `*IFS` functions test only the rows
an equality criteria index selects; and the dependency graph has one node per distinct range read
and per segment of a formula column instead of one edge per cell in a range. A synthetic workbook of
187,699 formulas over 33,233 rows, shaped like a real customer book, now goes through `writeChecked`
in about 7.6 s under a 4 GB heap, where 0.24.1 ran out of memory. Evaluation follows one canonical
order, which `RecalcResult.errors` and seeded `RAND` draws reflect (**Breaking**, behaviour).

Shared strings an edit leaves unreferenced are removed on write (#768, **Breaking**, behaviour), and
`WriterConfig.compactSharedStrings` / `--compact-strings` drop every unreferenced entry (**Breaking**,
binary: `WriterConfig` gains a field). Every reader, the writer and the `shared-string-orphan` lint
read a `t="s"` value with one rule that matches desktop Excel; appending strings no longer changes an
out-of-range index in a copied sheet (#781), and formula escaping keeps the positions a copied macro
sheet or revision log references (#783).

Also: a criterion with no `*` or `?` compares `~` literally (#765), `T()` is supported (#684), a
global flag a verb does not take is named in a `USAGE` error (#766), and a workbook with an Excel 4.0
macro sheet, chartsheet or dialog sheet reads, keeping that sheet as it was on write (#785).

### Fixed

- **Workbooks with a macro sheet, chartsheet or dialog sheet read** (#785): a `<sheets>` entry
  whose relationship is `xlMacrosheet`, `xlIntlMacrosheet`, `chartsheet` or `dialogsheet` was read
  as a worksheet, so `XlsxReader`, `Excel.read`, `xl view`/`put` failed with `Missing worksheet`
  and `xl sheets` with `Worksheet not found for sheet index 2`. These entries are now left out of
  the model, which holds worksheets only, and a write keeps each one's `<sheet>` element (name,
  sheetId, r:id, state), part, relationships and content type unchanged. Each stays after the
  worksheet it followed in the source; when that worksheet is removed, after the nearest earlier
  one still present, or first. `localSheetId` and `activeTab` index `<sheets>` (ECMA-376 Part 1
  §18.2.5, §18.2.30), so both are renumbered: a model sheet's position counts worksheets only, and
  on write the positions are mapped back, so a name scoped to a worksheet after a macro sheet keeps
  its scope through add, delete, rename and reorder. A name scoped to the macro sheet itself is
  not in the model and is written back from the source with its new position and its text as
  written (a worksheet it names that was renamed or deleted is not rewritten). An `activeTab` on a
  macro sheet reads as the next worksheet (else the last) and stays on the macro sheet while that
  worksheet is still the active sheet, including after a reorder; selecting it again explicitly
  cannot be told apart and also keeps the tab on the macro sheet. A worksheet named like a kept entry (case-insensitively) fails the write with
  `XLError.DuplicateSheet`. The light metadata reader (`Excel.readMetadata`, `xl sheets`,
  `xl names`) lists worksheets only and renumbers scopes the same way. The stream readers
  (`readStream`, `readStreamByIndex`, `readSheetStream`) skip the same four kinds, so their indices
  match the model; they previously skipped every relationship type other than the Transitional
  `worksheet`, and now stream an entry of any other type as a worksheet, as the full reader does.
  Macro sheets' shared-string indices stay valid on write (#771, #782).

- **A criterion with no `*` or `?` compares `~` literally** (#765): SUMIF(S), COUNTIF(S),
  AVERAGEIF(S), MINIFS and MAXIFS folded `~~` to `~` (and `~*`/`~?` patterns) in every criterion,
  so `"a~~b"` matched the text `a~b`, and a cell holding `a~~b` used as its own criterion
  (`COUNTIFS(A:A,A2)`) missed itself. An operand with no `*` and no `?`, after any `<>` or `=`, is
  now compared as written, as desktop Excel does: a key pre-escaped with
  `SUBSTITUTE(key,"~","~~")` counted in xl and LibreOffice and not in Excel. A bare or `<>` operand
  containing `*` or `?` keeps the escape grammar (`~*`, `~?`, `~~`). A `~` before an ordinary character in
  such an operand stays a literal tilde (`"a~b*"` matches `a~bc`): a Microsoft Q&A thread suggests
  Excel drops it, but no Excel observation confirms that, so it is unchanged and noted in
  `docs/LIMITATIONS.md`. XLOOKUP/XMATCH match_mode 2 and SEARCH are unchanged.

- **`--max-size` no longer breaks `lint` or `batch --dry-run`; every other global a verb does not
  take is named** (#766): `xl -f f.xlsx --max-size 0 lint` (in any position) runs the lint, and
  `xl --max-size 0 batch --dry-run b.json` validates the document. Both accept the flag and ignore
  it: lint reads the zip parts with no size limit and a dry run reads no workbook. A global a verb
  does not take was reported as `Unexpected argument: <verb>`; it is now `USAGE` (exit 2) naming
  the flag, with a hint: `view does not take --backend`, `sheets does not take --no-recalc`,
  `functions does not take --max-size`, `new does not take -f/--file`, and `--strict` before
  `view` points at view's own `--strict` after the verb. Without `-f`, `batch --dry-run` and
  `batch --schema` name the other globals too (`batch --dry-run does not take --no-recalc`; it was
  `Missing expected flag --file!`). `Argv.verbGlobals` is the table of the globals each verb
  takes; `ArgvSpec` checks every verb (and the standalone batch forms) with every global, before
  and after the verb, against the parser, so the table cannot drift from the parser chains.

- **Text an edit removes leaves `xl/sharedStrings.xml`** (#768, follow-up to #567): a surgical write
  kept every entry of the source's shared-string table, so a label replaced, cleared or deleted from
  every cell (or a removed sheet's strings) still rode in the package. The writer now drops the
  entries its edit left unreferenced. An entry past every position an untouched sheet references is
  dropped and the regenerated sheets are renumbered; one before such a position becomes an empty
  `<si>`, so the untouched sheet still rides byte-for-byte. When every sheet is regenerated (a
  one-sheet book, a sheet add/remove/reorder) every unreferenced entry is dropped, old ones
  included. A `t="s"` index at or past the end of the table names no entry (ECMA-376 §18.4.9): it
  pins nothing, and an untouched part that holds one is treated as malformed, so the write removes
  no entry. A surgical write that creates the table (the source had none) builds it from the sheets
  it regenerates only, not from sheets copied with their inline strings. **Breaking (behaviour):**
  the table of an edited book can shrink and change positions where earlier versions only appended.

- **One rule reads a `t="s"` value as a table position** (#768): `XlsxReader`, both streaming
  readers, the single-cell reader behind `ExcelIO.streamCellDetails`, the writer's reference scan
  and `shared-string-orphan` read it the same way, so a position the writer keeps is the position
  the readers resolve. The value names position `n` when it is optional XML whitespace, an optional
  `+` or `-`, ASCII digits (leading zeros allowed) up to `Int.MaxValue`, and optional XML
  whitespace, with no negative value. This is what desktop Excel for Mac 16.114 did with a
  four-entry table: it opened `3`, ` 3 `, `3` after a tab or before an LF or CR, `+3`, ` +3 `, `03`
  as the fourth entry and `-0`, `-00` as the first, with no repair prompt; it repaired `3.0`, `3.`,
  `3.5`, `3e0`, `3 3`, `+ 3`, `+-3`, `--0`, a no-break space before `3`, `٣` (Arabic-Indic) and `３`
  (fullwidth) into a text cell holding the value as written, removed the cell for `4` (past the end)
  and `-1`, and opened an empty value as a blank cell. **Behaviour change:** a value with
  surrounding XML whitespace now resolves (it read as `#VALUE!` in `XlsxReader` and empty in the
  streaming readers); a value in non-ASCII digits no longer resolves (it read as the entry those
  digits spell), and `XlsxReader` reads a negative value as `#VALUE!` rather than `#REF!`. The scan
  keeps no characters of a value, so a value padded with any number of zeros costs no extra memory.

- **Formula escaping keeps the positions a copied macro sheet or revision log references** (#783):
  `FormulaInjectionPolicy.Escape` regenerates every worksheet and rebuilt the shared-string table
  from the cells, but macro sheets and revision logs are copied byte for byte, so their `t="s"`
  values came to name other strings or no entry. When such a part references the source table,
  the table now keeps the source order up to the highest position those parts reference (an entry
  nothing references becomes an empty `<si>`), and the cells' strings follow. A copied part that
  cannot be read, or holds a value naming no entry, keeps every source entry.

- **`shared-string-orphan` skips entries with no text** (#768): an empty `<si>` carries nothing
  to leak, so the lint no longer reports it; its message names the new options instead of the
  fresh-write workaround.

- **`shared-string-orphan` reports every `t="s"` value that names no entry** (#768, #567): the
  lint read a value with `toIntOption`, so it skipped a value that is not an index (`3.0`, `3e0`,
  `٣`) and reported `-1` as past the table. It now reads the value with the readers' rule above and
  reports, per sheet part, every value that names no entry (an index past the table, a negative
  index, or a value that is not an index), showing a value that is not an index as written (at
  most 16 characters). The finding is severity `repair`, or `hygiene` when every such value is
  empty, which Excel opens as a blank cell.

- **Adding a shared string no longer gives a copied cell's unresolved index a value** (#781): a
  `t="s"` value that names no entry (an index at or past the end of `xl/sharedStrings.xml`, ECMA-376
  Part 1 §18.4.9, a negative index, or a value the index rule above does not read) resolves to
  nothing: `XlsxReader` reads it as `#REF!` (`#VALUE!` when the value is not an index or is
  negative), and the streaming readers as an empty cell. Desktop Excel for Mac 16.114 shows its
  repair prompt for such a value and, on repair, deletes the cell for an index past the end or a
  negative one and keeps any other value as a text cell holding the value as written (an empty value
  it opens as a blank cell, with no prompt). When a surgical write copied such a part byte for byte
  and appended new strings, the index came to name an appended string, so an untouched cell changed
  value. The writer now reads the reference scans of the parts it copies (worksheets it does not
  regenerate, macro sheets, revision-log `<nc>`/`<oc>` values) and, when one holds such a value or
  cannot be read, adds no string: the copied part keeps its bytes, the regenerated sheets write
  their new strings inline (`t="inlineStr"`, §18.3.1.4), the table keeps its entries, and `count`
  covers only table references (a copied part's `t="s"` cells included). The same holds when formula
  escaping builds the table (the source table ships unchanged), and a surgical write that would
  create a table the source did not have writes none, even with `SstPolicy.Always`. Each copied part
  is scanned once per write, by the scan orphan removal uses.

### Added

- **`T(value)`** (#684): text returns itself (a rich-text cell its plain text); a number, boolean,
  date or empty cell returns `""`; a formula cell answers `T` of its cached value; an error
  propagates (`T(1/0)` is `#DIV/0!`). A range lifts element-wise: it spills in an array context
  and is implicitly intersected in a plain cell. `T` was an unknown function, so `xl recalc`, and
  `xl put` on a precedent, wrote every `T()` cell with no cached value; both now cache the values
  LibreOffice computes.

- **`WriterConfig.compactSharedStrings` and `--compact-strings`** (#768): drop every shared
  string no cell references, including the ones the source already carried, with no empty
  entries unless a part xl does not model (a macro sheet, a revision log) pins a later position;
  the untouched sheets that reference a later position are regenerated (values
  unchanged), and a clean workbook is copied verbatim unless its table holds such an entry. The
  CLI flag is global for the write verbs and `sheets hide|show`; with `--stream` it is refused
  as `UNSUPPORTED_IN_STREAM` (a streaming write copies the table untouched). **Breaking
  (binary):** `WriterConfig` gains a field, so its constructor, `apply` and `copy` change.

### Changed

- **Recalculation evaluates in one canonical order** (#767): whole-workbook `recalculate` and
  `recalculateUncached` (what `Excel.writeChecked` runs) evaluate formulas in the
  dependency-first order that always takes the top-left ready formula next (sheet name, then row,
  then column), where they used the hash order of the formula set. Values are unchanged; three
  things become observable: `RecalcResult.errors` lists circular references, then cells blocked by
  them, each in grid order (row 2 before row 10), then evaluation failures in evaluation order; a
  seeded `RAND`/`RANDBETWEEN`/`RANDARRAY` draws across cells in that order; a parallel
  recalculation still returns exactly the sequential result, errors included. The order no longer
  depends on `ARef` hashing. **Breaking (behaviour):** code that compared `RecalcResult.errors`
  order or seeded `RAND` sequences across versions sees a different order.

### Performance

- **Per-pass recalculation caches** (#767): a recalculation pass (`recalculate`, parallel waves,
  iterative acyclic segments, `recalculateUncached` and so `Excel.writeChecked`, after-edit)
  now keeps, for its own lifetime, each sheet's used range (scanned once per sheet instead of once
  per whole-column range per criteria call), each defined name's parsed body and static range
  resolution (the range is cached, the sheet is bound again from the current workbook on every
  read), and column slices of criteria ranges. COUNTIF(S), SUMIF(S), AVERAGEIF(S), MINIFS and
  MAXIFS read a single-column criteria range of at least `max(256, used rows / 16)` rows through a
  slice instead of a map lookup per row, and still test every row with `CriteriaMatcher.matches`.
  A slice is built only when every formula in its box that the pass evaluates has already been
  evaluated (checked against the pass's own order, never against cache presence) and the copy
  meets no uncached formula; otherwise the call scans as before. A column whose formulas are all
  done gets one slice that serves every window of it; otherwise a window is sliced on its second
  request, so running and sliding windows (`COUNTIF($A$2:A9,A9)`) scan as before instead of each
  holding a copy of its rows. On the 20k-row raw-criteria benchmark book a sequential
  recalculation drops from 151 s to 12.2 s, `writeChecked`'s recalculation from 160 s to 13.1 s
  (6.4 s with two threads); name parses on `Tiny` drop from 3,456 to 15. Results are unchanged:
  property tests compare every cell, exact `BigDecimal` scale included, and every error with the
  caches on and off.

- **Criteria index** (#767): COUNTIF(S), SUMIF(S), AVERAGEIF(S), MINIFS and MAXIFS whose criteria
  ranges all read through the pass's column slices now test only the rows their equality criteria
  can match. Each slice gets an index on first use (rows by case-folded text, number without
  trailing zeros, boolean and error value; date-times, text with surrogate characters and numbers
  too large to strip are candidates for every lookup); the rows every equality criterion selects
  are intersected, and equal calls in a pass share the result. Every candidate is still tested
  with the unchanged matcher for every criterion, in row order, so sums, first errors and MIN/MAX
  are unchanged. Comparisons, wildcards, `<>` and `""` are not indexed, and a call whose smallest
  selection is more than half its rows tests every row, as before. Indexes and shared results are
  capped at 256 MB per pass, shared results at half of it. On the 20k-row raw-criteria benchmark
  book a sequential recalculation drops from 10.9 s to 2.3 s (matcher calls from 161.8M to 0.6M);
  the real-shape book with raw criteria (33,233 rows, 88k formulas) goes through `writeChecked` in
  9.4 s under a 4 GB heap. Property tests check that every matching row is a candidate over
  edge-case text (dotted and dotless I, sharp s, final sigma, Kelvin sign, surrogates), numeric
  text, booleans, date-times and errors, that the case fold agrees with `equalsIgnoreCase` on every
  BMP character, and that results are identical with the index on and off.

- **Numeric text in criteria** (#767): criteria matching no longer parses text that cannot start a
  number (anything but a sign, a point or a digit after trimming) through an exception; results
  are unchanged.

- **Compact recalculation graph** (#767): recalculation orders formulas with a graph that has one
  node per formula, per distinct range read and per segment of a formula column, so a formula
  reading a range costs O(log rows) edges instead of one edge per formula inside the range. On the
  10k-row helper-criteria benchmark book the graph drops from 92.5M edges to 116k (build, Tarjan and
  Kahn from 77 s to 1.0 s; the whole recalculation from 134 s to 49 s, now all criteria scans), the
  book recalculates within a 2 GB heap (peak 1.4 GB; it needed about 25 GB), and a 200k-row running
  total builds and orders its graph in 1.6 s. Results are unchanged: property tests compare
  reachability, cycles, order, SCC condensation, waves and every `RecalcResult` field against the
  previous per-cell graph, which stays one release as an internal fallback. With the
  per-pass caches and the criteria index, the real-shape book with helper criteria (33,233 rows,
  187,699 formulas) now goes through `writeChecked` in 7.6 s under a 4 GB heap. It completes under
  1 GB as well; every earlier engine ran out of memory on it at 4 GB.

### Testing

- **Recalculation benchmark and work counters** (#767): the new `xl-evaluator.perf` module
  (`xl-evaluator/test-perf`) builds a synthetic freight-loads workbook in five shapes (`Tiny`,
  `H10`, `R20`, `Real`, `RunTotal`) and recalculates it with internal work counters
  (`RecalcCounters`: graph nodes and edges, criteria calls, `CriteriaMatcher.matches` calls,
  used-range scans, defined-name parses) and per-phase timing (parse, graph build, Tarjan, Kahn,
  eval, criteria, `Sheet.put`, write). `LoadsBookMain` prints the breakdown; on 0.24.1 the 10k-row
  helper-criteria book spends 78 s of 134 s building and ordering a 92.5M-edge graph, and the
  20k-row raw-criteria book 116 s of 118 s in criteria scans. A non-blocking CI `perf` job pins the
  `Tiny` counters and every `Tiny` formula value under a 2 GB heap; `RecalcBenchmark` (JMH,
  counters off and on) runs weekly in `perf-trend.yml`. Public entry points use disabled counters,
  and a property test checks that a counted recalculation returns exactly what the public one does
  in every `RecalcOptions` mode; results are unchanged. The perf job also gates the criteria index
  on the 20k-row book (#767): 40 oracle cells, every call indexed, matcher calls per call flat from
  5k to 20k rows, at most a twentieth of the index-off matcher calls, and a 30 s backstop.

## [0.24.1] - 2026-10-14

A patch release with one fix: `xl eval --with` no longer answers from a stale cache when a
formula reads the overridden cell through a defined name in a function's range argument, or
through a name that sizes `SUMIF`'s or `AVERAGEIF`'s sum range.

### Fixed

- **`eval --with` uncaches a reader through a defined name in a range slot** (#761): a cached
  formula reading an overridden cell through a defined name in a function's range argument
  (`SUMIF(rng,">0")`, `COUNTIF(rng,">5")` with `rng` naming the overridden cell's range) kept its
  stale cache, while the same name read as a value (`SUM(rng)`) did not. `ValueDependencies`
  mapped a `RangeLocation.Name` to no read; it now resolves the name through the reader's `Names`
  as a value-position name is, under the same scoping rules (sheet-scoped over workbook-scoped,
  resolved from the referencing or the qualifying sheet). A name in `SUMIF`'s or `AVERAGEIF`'s
  range or sum range also sizes the sum range as evaluation does (#733): with `rng` naming
  `Data!$B$1:$B$2`, `SUMIF(rng,">0",Data!C1)` reads C1:C2, as does `SUMIF(Data!B1:B2,">0",cost)`
  with `cost` naming `Data!$C$1`, so `--with C2=0` uncaches both. Without `Names` (the
  `eval --at` static check) nothing changes.

## [0.24.0] - 2026-10-12

Excel parity in the evaluator, from three runs: the Weaver dogfood of 0.23.1 (#683), wave 31's
sweep of the wave-30 follow-ups (#697, then #698–#704 for #687–#696, which its reviews filed) and
wave 32 (#705–#722, #756, #757), every evaluator change pinned against a LibreOffice
recalculation. A plain formula cell now evaluates as Excel's legacy formula, implicit intersection
included, while array contexts keep dynamic-array semantics and 74 scalar functions lift over
arrays; xl authors Excel 365 dynamic arrays (`putf --array`, `cm`/metadata kept on every write,
the `IMPLICIT_INTERSECTION` warning) and evaluates a formula as the cell it would be (`eval --at`).
XLOOKUP returns a reference and `:` joins the references functions return; ROW and COLUMN over a
range are arrays; whole-column blank tails count in SUMPRODUCT, COUNTIF(S) and COUNTBLANK; whole-axis
arrays (`A:XFD`, `A:A*{1,2,3}`) evaluate exactly through a sparse `ArrayResult` instead of being
built cell by cell (#750); dynamic named ranges and LET references work in range arguments; the
lookups share one `#N/A` error channel whose reason the recalc summary names; and text in a typed
scalar argument is `#VALUE!`. Number formats gain text sections, Excel's integer padding, the
11-character General display, scaling commas and extreme-exponent safety; the renders paint
conditional formatting, spill text and autofit rows; `diff` compares sheet structure, `deps`
collapses ranges, and a failed `--strict` gate writes nothing. Eighteen entries carry a
**Breaking** label: the behaviour changes callers must act on, and the source- or
binary-incompatible API changes (`ArrayResult`, `Aggregator`, `FormulaKind.ArrayFormula`, the
XLOOKUP type, `TExpr.cond`, `ErrorLit`, `DefinedName`, `FunctionFlags`, `RecalcResult`).

The 2026-09-25 Weaver dogfood of 0.23.1 filed five findings against the CLI — `view --eval` exiting
`INTERNAL` on one unevaluable cell, `--strict` still writing `-o` (#677), three gaps in the PNG
render (text overflow, row height, conditional formats — #497), `diff` blind to sheet structure,
and `deps` expanding a whole-column range cell by cell. Each was designed by independent panels,
implemented test-first in its own worktree and adversarially reviewed (mutation checks, headless
Chromium for the HTML render, the LibreOffice oracle for the evaluator) before integration.

Wave 31 then swept the Wave-30 follow-ups (#460, #669–#681) in six worktree clusters, each
test-first and adversarially reviewed, with the evaluator and display changes pinned against a
LibreOffice 25.8 recalculation: the formula grammar Excel writes and the parser refused (union and
intersection, array constants, `TRUE()`), flat operator chains of any length, lookup and financial
error-code parity, `LOOKUP`/`XMATCH`, Excel's 11-character General display, raster backends that
exit early, a data-table staleness note in `audit`, and the library gaps `describe`/`lint` left.

### Added

- **Dynamic-array authoring** (#714): `putf --array` and batch `putf` with `"array": true` write
  an Excel 365 dynamic-array formula (`cm="1"` and the `xl/metadata.xml` dynamic-array properties)
  anchored at the target, with its spill cached (in memory only; `--stream --array` is refused, and a
  spill Excel would block is refused without writing), so Excel opens it spilling instead of as a legacy
  `@` formula. A file's existing `cm` and metadata part now survive every in-memory and `--stream`
  write, where they were dropped (Excel then read the formula as a legacy `{=…}` array). As in
  Excel, an in-memory `put`, `putf`, `copy`, `fill` or `clear` over a dynamic anchor (batch
  included) clears its spill, and a write into a spill cell, whose anchor stays, is refused
  (`FORMULA_ERROR`) rather than leaving a `#SPILL!` or values Excel would overwrite, while a
  contents clear there leaves those cells, clears the rest of its range and warns
  `SPILL_CELLS_SKIPPED`; a blocked spill's hint names its own remedy (unmerge a merge, clear an
  occupied cell). A formula that reads its own spill range (`putf --array A1 "=A1:A3"`) is circular,
  as in Excel: it is written uncached and not spilled. Deleting an anchor's row or column removes
  its spill, and a `fill` of a dynamic anchor whose copies' spills would overlap warns
  `FILLED_SPILLS_OVERLAP`. A spill of more
  than 1,048,576 cells (one full column) is refused before anything is written, and a `copy` of a
  whole spill onto a merge or table is refused as the `#SPILL!` it would be. The streaming reads
  (`readStream`, `readSheetStream`, `streamCellDetails`) now also read `xl/_rels/workbook.xml.rels`
  and the metadata part, under the default ZIP size and ratio limits; `ExcelIO.withStreamLimits`
  sets others (the CLI passes its `--max-size` limits), and the shared-string table keeps its own
  policy. A metadata part that is not readable XML is kept, and new anchors are written in the
  legacy shape with a CLI `DYNAMIC_ARRAY_DOWNGRADED` warning; a relationship naming a missing part
  gets the part generated at its target.
- **`IMPLICIT_INTERSECTION` warning** (#714): an in-memory `putf` or batch `putf` whose plain-cell
  value differs from the value the formula has as an array at that cell (`=SUM(A1:A10*B1:B10)` in
  row 5, `=A1:A10*2`) gets one informational warning naming the cell, both values and the remedy
  (SUMPRODUCT, `--array`, or `@`). It never gates, `--strict` included; `--stream` writes do not
  evaluate and never warn; the check samples at most 1,000 candidate cells per command, and a sample
  that finds no divergence says so with an informational `INTERSECTION_SAMPLED` note (#739). The
  advisories never sink a write: a failure to compute one (an exhausted heap included) means no
  advisory, never a different exit code or a discarded output.
- **`xl eval --at <ref>`** (#715): evaluates the formula as the plain (legacy) cell it would be at
  `<ref>`, implicit intersection included (`=SUM(A1:A10*B1:B10) --at D5` is A5*B5 where a
  positionless `eval` gives the array sum), read-only, with `--with`, under the one-sheet rule. A
  placement that would read itself is a `FORMULA_ERROR` naming the cycle, whose path, like any
  long cycle path from positionless `eval` and `evala`, now elides its middle. Contract:
  `eval --json` gains an `at` field, the cell as evaluated (`"Data!D5"`), `null` without `--at`.
  For JSON consumers the change is additive: every existing field keeps its name and shape.
- **The recalc summary names its error-valued cells, with the evaluator's reason** (#692):
  `Recalculated 3 formulas (1 error value: Data!D1 #N/A — VLOOKUP exact match not found:
  VLOOKUP(42, A1:B3, 2, FALSE))` — the first three (`RecalcResult.MaxSummaryErrorCells`) in the
  text, the rest counted as `… and N more`, the same cap as the could-not-evaluate list; the first
  ten (`RecalcResult.MaxNamedErrorCells`) as `RecalcResult.errorCells: Vector[ErrorValueCell]`
  (`sheet`, `ref`, `error`, `reason`). The reason is the
  diagnostic the evaluator raised the error with (a lookup's miss echoing its call, a division's
  operands); an error that arrived as a plain value (`NA()`, an error literal, a precedent's error
  read through a reference, a cycle member) has none. `xl recalc --json` publishes the same list as
  `errorCells` (`{ref, error, reason}`) beside `errorValuedCycles`; the envelope is otherwise
  unchanged. `ErrorValueCell.render` (and so the summary and the CLI's text) carries each reason
  as one line bounded to `ErrorValueCell.MaxReasonLength` (120) characters with a trailing `…`,
  every control character (an ANSI or OSC escape in an untrusted key) replaced by a space — a
  lookup echoes its key, which can be a 32,767-character multi-line cell — and the sheet name's
  control characters replaced the same way (never cut or collapsed: `SheetName` rejects only
  `:\/?*[]`), while `ErrorValueCell.reason`, `ErrorValueCell.sheet` and the JSON keep the full
  text. **Breaking (binary):** `RecalcResult` gains the
  defaulted field `errorReasons: Map[QualifiedRef, String]`: source-compatible, but the binary
  signatures of its `apply`/`copy`/`unapply` change for code compiled against an earlier
  `xl-evaluator`.
- **The `:` range operator between references a function returns** (#713):
  `=SUM(A1:INDEX(A:A,COUNTA(A:A)))`, `=SUM(INDEX(B1:B3,1):INDEX(B1:B3,2))` and
  `=SUM(B1:XLOOKUP(2,A1:A3,B1:B3))` parse, print back, shift, and evaluate to the bounding range,
  as in Excel; a cell holding one is a dynamic dependency, like OFFSET.
- **Union and intersection reference operators, array constants, `TRUE()`/`FALSE()`** (#669): the
  parser now reads `=SUM((A1,A2))`, `=INDEX((A1:B2,A1:C2),1,1,2)`, `=AREAS((A1,B1))` (LibreOffice's
  `~` union too) and `=SUM((A1:B2 B1:C2))`; the aggregates fold every area, `INDEX` gains
  `area_num`, a union anywhere else is `#VALUE!` and an empty intersection `#NULL!`, and
  intersection dependency edges are the shared cells. Array constants `{1,2;3,4}` (numbers,
  negatives, text, booleans, error values) parse, print verbatim and evaluate as arrays, in plain
  cells too (`SUM({1,2}*2)` is 6). `TRUE()`/`FALSE()` are zero-argument calls, a bare `NOT` at the end
  or before an operator is a defined name, and `Sheet1!A1:Sheet1!B2` is the range `Sheet1!A1:B2`.
  Batch `putf` and the `putf` verb accept all of them. Structured references, 3-D references and
  `LAMBDA` calls remain parse errors (#669 stays open for them).
- **`LOOKUP` and `XMATCH`** (#670): `LOOKUP` in its vector and array forms; `XMATCH` with
  match_mode −1/0/1/2 and search_mode 1/−1/2/−2 (a 2-D array or an unknown mode is `#VALUE!`).
  Misses are the typed `#N/A` `IFNA`/`ISNA` see. The registry holds 124 functions.
- **`Excel.lint` / `Excel.lintStream`** (#674): the library lint runs the same parser-backed
  `formula-unparseable` rule `xl lint` does (the oracle moved to xl-evaluator's
  `UnparseableFormula`); exported with `Finding`/`LintCategory`/`LintSeverity` from the scripting
  prelude and `com.tjclp.xl.{*, given}`.
- **`Workbook.effectiveDefinedNames`** (#674): the workbook's names including the print area and
  print titles a read lifts into `Sheet.pageSetup`, in the order the writer emits them.
  `WorkbookSummary.definedNames` (so `wb.describe`) and `describe --full` read it.
- **`ExcelIO.writeStreamStyledWithAutoDetect`** (#675): the O(1) two-pass writer with a style table,
  so a CSV imported into a new workbook through the streaming branch shows its dates as dates.
  Streaming zip entries carry time 0, so identical input writes byte-identical archives.
- **Lint rule `autofilter-name-mismatch`** (hygiene, #460): a sheet-scoped `_xlnm._FilterDatabase`
  naming a range other than the sheet's `<autoFilter ref>`. Probed on Excel for Mac and LibreOffice:
  a stale name opens without repair, so it is hygiene, and a missing or leftover name is not a
  finding. `xl autofilter` and the batch op now move the name with the filter, as Excel does.
- **`xl audit` notes stale data tables** (#678): after `put` re-solves a model, a data table's
  interior keeps its old caches (Excel parity under `autoNoTable`). The audit re-evaluates up to 8
  interior cells per table through the `recalc --tables` path and reports a `dataTableStale` note
  naming them, with the lever. Tables whose what-if cone is volatile (directly or through defined
  names) are skipped, so two audits of one file agree.
- **Cycles that settle on error values are named** (#678): `SccReport.errorValued`,
  `RecalcResult.errorValuedCycles`, `recalc --json` `data.errorValuedCycles`, and the summary adds
  `, 1 cycle settled on error values`. `certified` keeps meaning "at a fixpoint with no host errors"
  (Excel keeps an error as a stable value).

- **Conditional formatting in the pictures** (#497): `xl view --format html|svg|png|jpeg|webp|pdf`
  paints a sheet's conditional formatting as Excel does, with no flag — cell-value rules (all eight
  operators), formula rules (evaluated as array formulas, as Excel evaluates them:
  `=SUM(($A$1:$A$10=A1)*1)>1`, `=OR(A1=$X$1:$X$5)`), the four text rules, top/bottom N and N%, 2- and 3-point colour
  scales, Excel 2007 data bars, and Excel's blanks, errors and dates-occurring rules. Rules compose
  in Excel's precedence: the lower priority wins each property, non-conflicting formats combine,
  and Stop If True stops lower rules, scales and bars included. Relative references anchor at the
  block's top-left cell and shift per cell. Rules see the values the picture draws — cached, or live
  under `--eval`, which evaluates every formula the window's rules read with the window (a
  top/bottom, scale or bar rule's whole range, the cells a formula rule reads, including local
  precedents reached through workbook or sheet-scoped name aliases), so a cell's paint
  never depends on the window asked for. Without `--eval` an uncached formula (as openpyxl writes
  them) is computed, and top/bottom, scale and bar statistics follow a chain filled down or across
  whatever its length (a formula rule, or a chain read from its far end, stops at the 100-level
  recursion guard and is reported: run `xl recalc` first, or view with `--eval`). The new informational `CF_NOT_RENDERED` warning names every rule not painted
  — a kind xl does not paint yet (icon sets, above/below average, duplicate/unique values, Excel
  2010+ data bars), a rule whose formula does not parse, or a numeric rule over a cell xl cannot
  compute, which is never painted from partial statistics nor affects another rule — and every
  rule painted only where it could be evaluated (`partly rendered`, naming the first cell it failed
  at). It never gates, `--strict` included. An engine failure degrades to an unpainted picture with
  that warning, never `INTERNAL`.
- **Conditional-formatting library API**: `sheet.conditionalFormatOverlay(range)` and
  `sheet.evaluateConditionalFormats(range, workbook, clock)` produce a `CfOverlay` (engine:
  xl-evaluator's `CfEvaluator`, reporting unpainted rules as `CfUnevaluated`); the new overloads
  `sheet.toSvg(range, overlay)` / `sheet.toHtml(range, overlay)` (plus full-option and
  `SvgRenderer`/`HtmlRenderer` object forms) paint it, while the existing `toSvg`/`toHtml` take no
  overlay and stay CF-blind (`CfOverlay.empty` renders byte-identically to them; their output still
  changes in this release through the text-spill and row-autofit fixes under Fixed). Also new: `Dxf.orElse` (a monoid), `Dxf.applyTo` (a homomorphism
  onto `CellStyle`), the shared `CfTextOp.formula`, and xl-ooxml's render-only `CfRenderLift.lift`.
- **Excel array lifting for scalar functions**: a scalar function handed an array evaluates once
  per element, as in Excel 365 — `=ABS(C2:C4+D2:D4)` is `{2;2;3}` under `evala`,
  `=SUMPRODUCT(--ISNUMBER(r))` counts, `=SUMPRODUCT(1/COUNTIF(r,r))` counts the distinct values of
  a bounded range without blanks. 74 functions lift: math, text, the IS* family,
  DATE/YEAR/MONTH/DAY/DATEDIF, PMT/PV/FV/NPER/RATE/RRI, VLOOKUP/HLOOKUP/MATCH/INDEX, the criteria of
  SUMIF(S)/COUNTIF(S)/AVERAGEIF(S)/MAXIFS/MINIFS, the k of LARGE/SMALL/PERCENTILE/QUARTILE, RANK's
  number and NPV's rate; IFERROR, IFNA and XLOOKUP lift their first argument only
  (`IFERROR(5,A1:A3)` is 5); the Analysis ToolPak functions (EDATE, EOMONTH, WORKDAY, NETWORKDAYS,
  YEARFRAC, MROUND) lift an array but answer `#VALUE!` for a multi-cell range reference, as Excel
  does (pass `+A2:A10` in an array context; in a plain cell it is intersected like any operand).
  Arrays broadcast like the operators, each lifted argument is evaluated
  once, an element that fails to coerce is `#VALUE!`, a function's own domain error is its Excel
  error value per element (see Fixed) and a host failure (a missing sheet) fails the call. The lift is
  implemented once, at the call node (`FunctionFlags.lift` = `ArrayLift.Off | On(slots,
  rangeRefs)`, `ArgSpec.scalarSlots`/`replaceScalarSlots`, `ExprCoercer.liftSlot`, `LiftSlot`);
  the policy is not yet published in `xl functions --json`. `docs/LIMITATIONS.md` lists the
  exclusions and the known divergences (whole-column trimming, numeric-text and cached-formula
  single references); the selected IF branch is array-aware inside an array context
  (`=SUMPRODUCT(IF(TRUE,ABS(r),0))` sums every element).
- **`sheet.evaluateForRangePerCell(range[, clock, workbook])`** returns
  `RangeEvalResult(values, failures, blocked)` — the total, per-cell range evaluation behind
  `view --eval`, with `isClean` and a one-line `summary`; exported through `com.tjclp.xl.{*, given}`
  and the scripting prelude. `evaluateForRange` / `evaluateWithDependencyCheck` keep their
  fail-fast semantics (and no longer throw).
- **`QualifiedGraph` declared view**: `declaredPrecedentsOf(q)`, `declaredPrecedents(q, depth)`,
  `occupiedIn(range)`, `QualifiedGraph.DeclaredRange` (Excel display spelling via `a1`; build with
  the anchor-stripping `DeclaredRange.of`), `enum QualifiedGraph.Node { Cell, Range }` and
  `nodeOrder`, also through the scripting prelude.
- **`xl diff --cells-only`** restores the cell-only comparison and exit code.
- **`xl deps --expand`** lists a range precedent's occupied cells one by one (the pre-0.24 shape).

### Changed

- **Breaking: `ArrayResult` is no longer a case class** (#750): its storage is private, and a
  whole-axis array (`A:B*1`, `A:A*{1,2,3}`) is held as its populated box plus a fill instead of
  every cell. `values` is removed: read a cell with `arr(row, col)` (Empty out of bounds, as
  before), walk the cells in row-major order with `runs` (`(value, length)` runs: a sparse array's
  constant fill comes as a few long runs) or `cells` (one value per cell, for arrays known to be
  small), transform them with `map` (first error wins; each fill entry is mapped once) or
  `mapPure`, take a window with `slice` (an `Either`: a window past the edge of an array whose
  fill is not Empty is built cell by cell and refused past `ArrayResult.MaxCells` cells; any other
  window stays sparse and is `Right`), and get the whole grid with `toDense(label)`, which is an
  `EvalError` past `ArrayResult.MaxCells` cells. `rows`, `cols`, `transpose`, `isEmpty` and the
  factories (`ArrayResult(rows)`, `single`, `empty`, `fromFlat`) are unchanged; `cellCount` and
  `fill` are new. `fill` describes the cells outside the box as an `ArrayResult.Fill`: `Const(v)`
  (one value; `Const(Empty)` for a dense array), `ByCol(values)` (one value per column) or
  `ByRow(values)` (one per row), each read with `fill.at(row, col)`. A pattern
  `case ArrayResult(v)` no longer compiles (match `ar: ArrayResult` and read through the
  accessors), there is no `copy`, and `ArrayResult` is no longer a `Product`. Equality stays cell
  by cell, whatever the storage (two arrays with the same box and fill compare them directly). A
  ragged grid passed to `ArrayResult(rows)` is read at its first row's width.
- **Breaking: `Aggregator` counts in `Long`, and folds equal values in one step** (#750): COUNT,
  COUNTA and COUNTBLANK are `Aggregator[Long]`, AVERAGE's accumulator is `(BigDecimal, Long)`,
  the STDEV/VAR family's count is a `Long`, and MEDIAN's accumulator keeps each value with its
  multiplicity (`Vector[(BigDecimal, Long)]`), so a whole-sheet array (2^34 cells) cannot overflow
  a count. The new `combineN(acc, value, n)` combines `value` `n` times in closed form (every
  built-in aggregator overrides it; the default repeats `combine`).
- **`evaluateArrayFormula` refuses a spill past XFD1048576 or over `ArrayResult.MaxCells` cells**
  (#750): a `FormulaError` with the dynamic-array refusal's wording (Excel's `#SPILL!` for the
  first), checked from the result's shape before a cell is built, where it used to build the
  whole grid; `evala` reports it the same way.
- **Breaking: `FormulaKind.ArrayFormula` gains a fourth field, `mode: ArrayMode`** (#714): it tells
  a legacy CSE record from an Excel 365 dynamic array (`ArrayMode.Legacy` by default, so
  constructor calls still compile). A pattern match must name the new field —
  `ArrayFormula(r, a, c)` → `ArrayFormula(r, a, c, _)` — and code compiled against an earlier
  release must be recompiled (`apply`, `copy` and `unapply` changed). To build or test a dynamic
  array, use `FormulaKind.dynamicArray(extent)` and `kind.isDynamicArray` rather than matching on
  `mode`.
- **Writes into a spilled cell of an Excel-authored book are refused** (#714): xl now reads Excel
  365's dynamic arrays as such, so an in-memory `put`, `putf`, `copy` or `fill` into a cell of a
  live spill whose anchor stays is `FORMULA_ERROR` (`BATCH_OP_FAILED` in a batch) and writes
  nothing, where it used to succeed (every array read as legacy). Write over the anchor (its spill
  goes with it) or outside the spill. A contents `clear` there is not refused: it leaves the spill's
  cells and warns `SPILL_CELLS_SKIPPED`.
- **The recalc summary line gains a suffix** (#692): every mutation verb's
  `Recalculated N formulas (K error values)` is now `Recalculated N formulas (K error values:
  Sheet!A1 #N/A — …; …)`, naming up to three cells (`… and N more` past that). A regex over that
  line should expect the `: …` suffix inside the parentheses; `recalc --json` is additive and
  unchanged in shape.
- **Breaking: XLOOKUP is typed `ArrayResult` (source and binary)** (#713): `TExpr.xlookup` returns
  `TExpr[ArrayResult]` (it was `TExpr[CellValue]`), and the public spec `FunctionSpecs.xlookup`
  (exported as `com.tjclp.xl.formula.FunctionSpecs`) is a `FunctionSpec[ArrayResult] { type Args =
  XLookupArgs }` (it was `FunctionSpec[CellValue]`). XLOOKUP now returns a reference, typed like
  INDEX. Code that ascribed the old types no longer compiles; drop the ascription or take the
  `ArrayResult` form. Code compiled against an earlier release must be recompiled too: both types
  erase as before, so it still links, but where it reads the result as a `CellValue` it can fail
  at run time (a `ClassCastException`).
- **Computed references keep their declared shape** (#713): `INDEX($A$1:$A$100000,0)` is 100k rows, not
  the used rows, for correct ROWS/COLUMNS and alignment; it reads only the populated cells, but array work
  over it (`SUMPRODUCT(INDEX(…)*…)`) now costs the declared size — a slowdown on upgrade #736 tracks.
- **`TExpr.RangeLocation` gains a `Binding(name)` case** (#710): a LET name in a range slot.
  Constructing and matching the existing cases is unchanged; a downstream exhaustive match on
  `RangeLocation` needs the new arm (the compiler warns until it has one).
- **Breaking: `--raster-output` must name a regular file** (#690): raster exports now write beside
  the output path and publish only a verified image, so a device or pipe (`--raster-output
  /dev/stdout`, a FIFO), a directory or `/` is `IO_WRITE` before any backend runs, where a backend
  used to write to it directly. Write to a file, then `cat` it. A new output in a missing or
  read-only directory is `IO_WRITE` too, instead of every backend failing into "No SVG rasterizer
  available".
- **Breaking: plain lookups follow Excel's error codes** (#670): an error-typed lookup_value is the
  answer (`VLOOKUP(1/0,…)` is `#DIV/0!`); `MATCH` reads match_type by sign (5 is 1, −3 is −1);
  approximate matching compares text case-insensitively over sorted text and never crosses text
  with numbers, across VLOOKUP/HLOOKUP/MATCH/XLOOKUP/XMATCH/LOOKUP; a blank lookup_value matches
  nothing; `INDEX` past its array caches `#REF!` (negative `#VALUE!`), and an XLOOKUP shape mismatch
  `#VALUE!`. Public API: the lookup_value slot of `MatchArgs`/`XLookupArgs` is `TExpr[CellValue]`
  and `xl functions --json` names it `cell`; `IndexArgs` is a 4-tuple over a
  `ReferenceOperators.Operand` (area_num).
- **Breaking: financial failures cache `#NUM!`** (#670 h): XIRR/IRR without a sign change, XIRR/XNPV
  count mismatches and empty ranges, zero slopes, numeric overflow and `NPV` at rate −1 were host
  failures that left the cell uncached (so `xl audit` called inherited books uncached); they are now
  the cached `#NUM!` Excel shows (unreadable flows or dates `#VALUE!`).
- **Breaking: General cell display follows Excel's 11-character rule** (#672): `view`, the renders
  and `--json` `formatted` show 0.000012345 as `1.2345E-05` and 123456789012 as `1.23457E+11`
  (values keep every digit); the E form no longer depends on the locale, and a hostile stored
  exponent renders bounded. `TEXT` keeps the text-conversion rule, also through a `General` keyword
  inside a custom code.
- **Scaling commas before the decimal point** (#672): `#,##0,.0` and `0,,.0` scale by 1,000 per
  comma, as Excel documents. Any other stray comma is literal text (`0"x",` no longer drops it) and
  `General0` renders the value once.
- **A cached formula in a text position reads its value** (#671): `=""&B1` over a cached
  `B1` is its cached value, not its formula text, without a prior recalc; boolean and date literals
  in text positions re-print as written (`=TRUE&""`).
- **Operator chains cost no nesting** (#680): the 128-level budget counts nesting (calls,
  parentheses, prefix/postfix operators), so flat `+`, `&`, comparison and `*` chains of any length
  parse, including terms ending in `%` or holding an intersection. A new per-formula budget of 1,024
  binary operators (`TooManyOperators`) bounds what still recurses; Excel's own limit is the
  8,192-character formula.
- **Parse errors read the same everywhere** (#681): the caret sits under the character it names,
  counting the `=`; `putf` leads with `the formula does not parse` and puts the formula block on its
  own lines; every gate caps the echoed formula at 80 characters (a window around the caret for a
  longer one, no caret for `FormulaTooLong`, never splitting a surrogate pair); a batch drag's
  re-parse fails with a typed `FORMULA_ERROR`; `xl eval` prints the diagnostic, not the parser's
  case class; `--stream putf` names the failing cell as the in-memory verb does; `xl audit` and
  `xl lint` render an unparseable formula on one line, line breaks flattened (#676).
- **A global flag a verb cannot take is named** (#676): `xl -f f.xlsx -s Data names` says
  `names does not take -s/--sheet` (every sheetless verb), and `xl new -o out.xlsx` says so with the
  hint `xl new out.xlsx`, each with the repaired command line; a second mistake on the line
  (`view --bogus -o x`) is reported first. The `--json` stderr `Error:` echo stays, documented.
- **Raster failures are typed** (#673): a forced backend that cannot write the format
  (`--rasterizer rsvg-convert --format jpeg`) and a conversion failure are `RASTERIZER_UNAVAILABLE`
  with the backend's stderr, not `INTERNAL`.

- **Breaking: a failed `--strict` gate writes nothing, with `-o` as with `-i`** (#677): a write
  whose recalculation reports formula-evaluation errors, iterative non-convergence, data-table seed
  warnings or an off-grid `#REF!` still exits 1 (`RECALC_GATE`) with its full summary, but the
  staged output is now discarded under `-o` too: the target is not created, and a file already at
  that path (the input itself when `-o` names `-f`) is left byte-identical. The summary reads
  `NOT saved (--strict failure): nothing written to <out>` (`-i`, and `-o` naming `-f`, keep
  `<file> left untouched`) and `--json` reports `saved: null`, `written: false`. Before, `-o`
  committed the gated workbook, so a pipeline that checked for the file instead of the exit code
  shipped formulas left uncached. One rule now governs every write — a staged file is published
  only by a run that exits 0 (`Outcome.publishesOutput`) — and the exit table (`xl --help`,
  `xl schema --json`, `generated/exit-codes.md`) says exit 1 writes nothing. It covers `put`,
  `putf`, `fill`, `copy`, `batch`, `recalc`, the structural verbs and `name add|rm`, including their
  backend-loading `--stream` runs; `--stream --strict` on the O(1) writes is still refused. A file
  left at the `-o` path by an earlier run is not replaced, so branch on the exit code or
  `data.written`. **Remedy**: to keep the file for inspection, drop `--strict` — the flag decides
  only the verdict, so the advisory run writes the identical bytes, exits 0 and prints the same
  summary.
- **Breaking (CLI contract): `deps` lists a range precedent as ONE node**: `deps` on
  `=SUMIFS(Data!B:B,Data!A:A,A1)` printed every occupied cell of both columns (18,714 lines on
  Weaver's book) and `cell` printed them all on one `Dependencies:` line. A range the formula
  reads is now one node, as Excel's Trace Precedents draws one box, carrying its counts in plain
  digits: `1  Data!A:A  range, 401 occupied cells`, plus `(N formulas)` when any of its cells are
  formulas. Ranges are spelled as Excel displays them, anchors dropped (`A:A`, `3:5`, `1:1048576`
  for the whole sheet, `B2:B9`); a one-cell range slot is a cell node; a SUMIF sum range shows at
  the size Excel reads it. Depth still counts formula hops: the walk continues through the formulas
  inside a range, a cell an earlier layer listed or covered is not listed again, and a range
  reached later is still listed once. A range with no occupied cell — even over a sheet the book
  lacks — is listed with `0 occupied cells` (it explains a zero). JSON: every node gains `kind`
  (`"cell"` | `"range"`) after `ref`; a range node is `{ref, kind, depth, formula: null,
  value: null, occupied, formulas}`; `data` gains `expand`. Dependents change only by
  `kind: "cell"`. `cell`'s `Dependencies` names each range once the same way (`=SUM(B1:B3)` gives
  `B1:B3`), still pasteable, `--json` still an array of strings. `QualifiedGraph` gains a fourth
  case-class field, `rangeCells` (no default): build graphs with `QualifiedGraph.of`.
- **`xl diff` compares sheet structure, not only cells** (a row-height-only change printed "Files
  are identical."). Besides cells, merges, comments and hyperlinks it reports rows and columns
  (effective `height`/`width` at 2 decimals — explicit, else the sheet default, else Excel's stock
  15pt / 9.140625 — `hidden`, `outlineLevel`, `collapsed`, default style), collapsed into Excel
  whole-row/column runs (`5:200`, `K:XFD`); sheet properties (`defaultRowHeight`,
  `defaultColumnWidth`, the `freezePanes` anchor, `visibility`); conditional formats and data
  validations as blocks keyed by sqref (token order, renumbered priorities, dxf ids and `xr:uid`s
  ignored when rule order is unchanged; precedence is compared across blocks as well as within
  them); the relative order of shared sheets; and defined names by scope and case-insensitive
  name (`_xlnm.*` skipped). View state, tab colour, print setup, tables, autofilter, drawings,
  `calcPr`, theme and document properties are not compared. **Behaviour change:** a
  structure-only difference is now `DIFFERENCES_FOUND` (exit 1); `--cells-only` restores the old
  scope. The JSON gains typed keys (every existing field unchanged); markdown is byte-identical
  when nothing structural changed.
- **Breaking: a plain formula cell evaluates as Excel's legacy formula (implicit intersection)**.
  Excel 365 opens a plain `<f>` (what `putf`, batch `putf`, openpyxl and most writers produce) as
  a legacy formula, and xl now computes it the same way. `PlainCellIntersectionSpec` pins xl to
  LibreOffice's recalculation of 327 plain cells inside and outside the referenced rows;
  `docs/LIMITATIONS.md` lists where xl, LibreOffice and Excel differ.
  - A reference in a value position — an operand (`=A1:A10*2`), `&`, a scalar argument
    (`=ROUND(A1:A10/7,1)`), a criterion (`COUNTIF(r,">"&r)`), the IF condition, the CHOOSE index,
    NOT's operand, a bare `=A1:A10` — reads the cell in the formula's own row (a column) or
    column (a row), and is `#VALUE!` where that row or column misses it.
  - Before, xl read the range's first cell (GH-302) or failed with "must be used within a
    function", and an IF condition over a range was an array whose first element decided every
    row.
  - An aggregate's argument (SUM, COUNT, AVERAGE, MIN, MAX, STDEV, … and AND/OR, ROWS, COLUMNS)
    keeps a reference whole but evaluates an expression as a value. **`=SUM(A1:A10*E1:E10)` in
    row 5 is now A5*E5, and `#VALUE!` outside rows 1–10, where it was the array sum** (so was
    `=SUM(ABS(r))`). Excel 365 gets the array sum for that typed formula only because it saves it
    as an array formula. Write `SUMPRODUCT(...)` for array math in one cell, with conditions as
    `--(r>0)` factors rather than IF.
  - References stay references until a position reads them. A single cell is one; IF, IFS,
    CHOOSE and SWITCH return the reference they select; OFFSET, INDIRECT and INDEX return theirs;
    a name bound to or computing a reference (a dynamic range, a scenario switch), including an
    alias chain to that name, is it; a LET
    name bound to one is it. Whole in an aggregate (`SUM(IF(A1:A10>2,A1:A10,0))` in a row where
    the condition holds is the whole-range sum, `SUM(IF(TRUE,C1,0))` skips a text C1), counted by
    ROWS without reading it, intersected in a value position.
  - A value passed to an aggregate follows Excel's typed-argument rule: TRUE is 1, `"5"` is 5, and
    other text is `#VALUE!` where it failed loudly.
  - LET never changes a value: a binding evaluates in the cell's mode and keeps a reference a
    reference (`LET(r,nmRef,SUM(r))` is `SUM(nmRef)`), including a reference returned by a nested
    LET: `LET(x,LET(y,A1:A3,y),SUM(x))` sums all three cells in a plain formula, as verified in Excel.
  - Array contexts keep dynamic-array semantics: array formulas (CSE and dynamic-array records,
    in an iterative cycle too), `evala`, SUMPRODUCT, FILTER's include, named formulas,
    conditional-format formulas, and a formula evaluated without a cell position (`xl eval`,
    `sheet.evaluateFormula(f)`: as the formula typed into a new Excel 365 cell, showing its
    top-left value, where a lifted range used to be a loud error). The raw `Evaluator.eval(expr,
    sheet)` without a cell treats a value-position range as the loud `@` failure; pass the cell,
    or use `sheet.evaluateFormula`.
  - Every path that evaluates a stored cell evaluates it at its own position by its kind: `recalc`
    and `view --eval`, `putf --no-recalc` / batch `putf` caching, `recalculateDependents`, `copy
    --values-only`, the data-table seeder's source formula (a CSE source seeds its array value),
    the JSON renderer's `--eval`, and the display of an uncached cell (`sheet.displayCell`, the
    `excel"…"` interpolator with `EvaluatingFormulaDisplay`) through the new
    `FormulaDisplayStrategy.formatAt(formula, numFmt, sheet, at)`, whose default delegates to
    `formatCached`.
  - Recalculated books change wherever a plain cell relied on the old reading.
- **Cached values move where formulas relied on the old array collapse**: recalculated books
  change for array contexts (SUMPRODUCT arguments, CSE records), and a defined name bound to a
  single blank cell now reads as that cell (LEN 0, YEAR 1900) instead of as 0. An uncached
  precedent evaluated on demand now runs at its own cell position and in its own mode (array mode
  for an ArrayFormula record), whether a reference or an aggregate, criteria or SUMPRODUCT range
  walk reads it.
- **Breaking (binary): `FunctionFlags` gains two fields (`lift`, `selector`)**: source-compatible,
  binary-incompatible for positional construction and for `unapply` / positional pattern matches on
  `FunctionFlags(...)` (the `volatile` precedent, #597).
- **Breaking: whole-column SUMPRODUCT counts the blank rows past the used range** (#711): any
  whole-column SUMPRODUCT argument that is non-zero, or an error, at a blank row now counts every
  blank row past the used range, as in Excel, where it counted only the rows inside it. Recalculated
  books move by about a million for `SUMPRODUCT(--(A:A<5))`, `SUMPRODUCT((A:A<5)*1)`,
  `SUMPRODUCT(--(MONTH(A:A)=1))`, `SUMPRODUCT(--(A:A=0))` and `SUMPRODUCT(--(A:A<>"x"))`, and become
  `#DIV/0!` for `SUMPRODUCT(B:B/C:C)`, `SUMPRODUCT(--(A:A="x"),B:B/C:C)` and
  `SUMPRODUCT(1/COUNTIF(A:A,A:A))` with no zeros in A. Bound the range when only the data rows
  should count (`SUMPRODUCT(1/COUNTIF(A1:A100,A1:A100))`), or use the blank-safe distinct count
  `SUMPRODUCT((A:A<>"")/COUNTIF(A:A,A:A&""))`.
- **Breaking: `TExpr.cond` takes a `using ExprCoercer[A]`**: the IF call is brought to `A` through
  the slot's coercer, so a mistyped branch is a `Left` rather than a mistyped value. A call whose
  `A` has no `ExprCoercer` (one exists for `BigDecimal`, `Boolean`, `String`, `Int`, `CellValue` and
  `LocalDate`) no longer compiles, and code compiled against 0.23.x must be recompiled.
- **A contained evaluator defect in `xl eval` / `evala` is `FORMULA_ERROR`** (still exit 3) with
  the defect wording, where it was `INTERNAL`.
- **Breaking (library): a refused text cell at a reference is `EvalError.ErrorValue(#VALUE!)`, not
  `CodecFailed`** (#709): for library callers, when any single-reference decoder refuses a text cell
  (plain, rich, or a formula's cached text), including a decoder passed to the public `TExpr.ref(at,
  decode)`, evaluation now returns the `#VALUE!` error value instead of `EvalError.CodecFailed`.
  Code that matched `CodecFailed` on such cells sees the error value instead.

### Fixed

- **Whole-column and whole-row arrays evaluate exactly, without being built cell by cell** (#750):
  once #683 read ranges as arrays in positionless and conditional-format evaluation (unreleased),
  `xl eval "=R:KHI"`, a conditional-format rule `R:KHI>0` or `A:XFD`, and any array formula over a
  whole axis built a grid of up to 2^34 cells and ran out of memory (the CF totality property ran
  for 36 minutes on the text `kHi:r`; 0.23.1 refused a bare range there). An array now holds a
  range's populated box plus a fill for every other cell: one value, or one value per column (or
  per row) when the cells outside the box differ along that axis, as a whole column times a row
  of constants does (`A:A*{1,2,3}`, `(A:A="")*{10,20}`, `{1;2;3}*(1:1)`). Only cells holding a
  value make the box: a style-only record (a formatted blank in XFD1) reads as the Empty fill
  does and widens nothing. Elementwise operators, comparisons, `&`, IF, NOT, lifted calls and
  date serials compute the box and each fill entry once, aggregates fold the fill in closed form
  (`Aggregator.combineN`), SUMPRODUCT multiplies the fills once per entry and walks only the
  cells inside some argument's box (two one-cell boxes in opposite corners of a 524,288 × 16,384
  shape walk two cells; a raw range larger than its sheet beside a whole-axis argument is read
  through its populated box too), AND/OR fold each distinct value once, and INDEX/TRANSPOSE
  slice and transpose the box. So `SUM((A:B="")*1)` is 2,097,152 minus the filled cells,
  `ROWS(A:A*1)` is 1,048,576, `SUM((A:XFD="")*1)` counts all 17,179,869,184 cells and
  `SUM((A:A="")*{1,2,3})` is 6 for every blank row, each in milliseconds, as Excel computes them
  (0.23.1 computed the whole-column-times-vector shapes cell by cell; they stay exact). A
  positionless `=R:KHI` is its top-left value (as `=A1:B3` is), a plain cell's `=R:KHI` in B2
  stays `#VALUE!`, and the box of a range is found once per pass. A box is read position by
  position, never more than 0.23.1's positional read of the whole range, so ordinary tables
  evaluate (a header row in A1:J1 over 200,000 rows of column A is a 2,000,000-cell box); only a
  box past 16,777,216 cells (`ArrayResult.MaxBoxCells`, sixteen full columns, or the sheet's own
  cell count when larger) is refused, as a loud error rather than an out-of-memory: populated
  cells at opposite corners of `A:XFD`, or a whole row times a whole column whose populated band
  is past that bound along both axes (`(1:1="")*(A:A="")` is exact while A's populated rows span
  at most 1,024 rows, or row 1's populated cells 16 columns; past both it is refused, as
  LibreOffice refuses the 17-billion-cell matrix and Excel runs out of resources). A spill of
  more than 1,048,576 cells is refused too (docs/LIMITATIONS.md): `putf --array A1 "=B:C"` is
  refused as too large from the result's shape before a cell is built, and the
  implicit-intersection warning still sees a whole-axis divergence.
- **Text cells render through their format's text section** (#693): `@,` showed `abc` for `abc,` and
  `0;-0;0;"T:"@` ignored its prefix, in cell display and `TEXT` alike (rich text included; `_`
  spacers pad, so `_(@_)` is ` abc `). `TEXT` reads a numeric string as its number first
  (`TEXT("123","0.00")` is `123.00`), and an escaped `\;` (or the operand of `_`/`*`) no longer
  splits a code into sections. `VALUE` and `TEXT` accept one `$`, leading or after the sign, and
  commas only as thousands groups of the integer part: `VALUE("1$2")` and `VALUE("1,23")` are
  `#VALUE!` (were 12 and 123), and a numeric string past the double range (`"1e999999999"`) is
  no number (`VALUE` is `#VALUE!`, `TEXT` keeps the text). The coercion runs before any section is
  chosen, so a code whose only section is `@` sees the number: `TEXT("007","@")` is `7`. HTML/SVG
  rendering, column-width measurement and row-height autofit draw rich text through the text
  section too: its literals take the cell's base font, and a text section that hides the text
  collapses the row to the default height.
- **Integer placeholders pad as Excel does** (#693): `?` pads with a space and a zero integer part
  has no significant digit, so the accounting zero `_(* "-"??_)` is ` -   ` (was ` -0 `), `#.00` on
  0.5 is `.50` (was `0.50`) and `0#` on 0 is `0` (was `00`). Padding zeros group: `0,000` on 0 is
  `0,000` (was `0000`).
- **MATCH, VLOOKUP, HLOOKUP and XLOOKUP read uncached formulas in their lookup ranges** (#715):
  MATCH's lookup_array, the VLOOKUP/HLOOKUP key line and result cell, and XLOOKUP's lookup_array
  read each cell the way a reference to it does, so an uncached formula evaluates. Before, they
  read its bare record and matched it as blank. XLOOKUP's return cell is read as a reference
  reads it too (#713 makes XLOOKUP return one), so an uncached formula there evaluates (#742).
  XMATCH and LOOKUP read their keys the same way. Keys are read lazily, in search order: a key whose evaluation fails is a non-match, so a broken
  cell after the match changes nothing, and a whole-column lookup (`XLOOKUP(x,A:A,B:B)`) reads
  only the used range. A key in a cycle is read past the same way, as Excel computes a lookup over
  a cycle's value; only `eval --at` reading its own placement fails the lookup, as the circular
  reference it is. A VLOOKUP/HLOOKUP result cell that computes an Excel error shows it (`#DIV/0!`)
  as the cell would, and one in a cycle is `#VALUE!`.
  **Behaviour change:** a VLOOKUP/HLOOKUP result cell holding an unknown function now fails the
  lookup, as a reference to that cell does, instead of giving `#VALUE!`.
- **`eval --with` overrides** (#715): a sheet qualifier matches the evaluated sheet's name in any
  case (`--with data!B1=5` overrides Data!B1; it was "Cross-sheet override not supported").
  Positionless `eval` and `evala`, like `eval --at`, now evaluate against the workbook with the
  evaluated sheet threaded in, so a formula on another sheet that reads back into it sees the
  overrides and the computed closure. Every cached formula in the book that reads an overridden
  cell, directly, through a defined name (`rate*2` with `rate` naming `Data!$B$1`) or through
  other formulas on any sheet, drops its stale cache, so `Data!B1`,
  `INDIRECT("B1")` and another sheet's read-back (`Other!A1` holding `=Data!B1*2`, cached as
  Excel saves it) see the override too. This costs one parse of the sheet's formulas, and of each
  other sheet's formulas that qualify a reference with a sheet holding an overridden or stale
  cell or mention a defined name, when `--with` is given. The overrides apply to the sheet the
  formula evaluates on: the `--at` sheet, else `-s`.
- **`eval` and `evala` analyse only the formula's own precedents** (#715): the closure they
  evaluate first is walked from the formula's value reads, as `eval --at` does, instead of from a
  dependency graph of the whole sheet. A cycle elsewhere on the sheet no longer fails them, a
  formula that inspects its own address (`ROW(A1)` in A1) is no longer taken for a cycle, a read
  qualified with the sheet's own name is followed, and a sheet of running totals
  (`SUM($A$1:A{n})`) is no longer quadratic to analyse. A precedent the formula reads only as a
  reference (`B1:B3` in `ROWS(B1:B3)`) is no longer evaluated first, so which errors surface can
  change: only a formula whose value the evaluation reads can fail it.
- **One error channel for the lookups, `#VALUE!` for a bad XLOOKUP mode, and the evaluating
  reader everywhere** (#692, the #670 remainder): an XLOOKUP miss now raises the typed `#N/A`
  through `lookupNotFound` like VLOOKUP/HLOOKUP/MATCH/LOOKUP/XMATCH, so its call is the cell's
  reason in the recalc summary (every guard still sees the same `#N/A`); a match_mode or
  search_mode outside its table is Excel's documented `#VALUE!` for XLOOKUP as it was for XMATCH
  (XLOOKUP answered `#N/A`, and read an unknown search_mode as forward); MATCH and XLOOKUP read
  their lookup range through the evaluating reader, so a formula key with no cached value is
  computed rather than silently skipped (`MATCH(20, A1:A3, 0)` over an uncached `=5*4` is 2, not
  `#N/A`); a full-column or full-row lookup range stops at the sheet's used range, and a bounded
  range walks its declared cells without the used-range scan (LOOKUP and XMATCH paid that scan of
  every populated cell on every call, bounded or not; they no longer do). The exact and wildcard
  modes of XLOOKUP, XMATCH and MATCH walk that range lazily, one cell at a time in search order,
  so a hit near the top of a 50k-row column costs the cells up to it, never the column (200
  `XLOOKUP` + 200 `MATCH` keyed near the top of 50k rows: `xl recalc` 63 s → 34 s, of which 19 s
  is reading and writing the book); the approximate modes read the used range as before. XLOOKUP's
  `return_array` cell is read through the same evaluating reader, so an uncached formula there is
  computed instead of returning the raw formula record. A key cell whose formula cannot be
  evaluated (unparseable, or an unknown function) is a non-matching key in every lookup and mode,
  as Excel reads an error in a lookup array (#715); LOOKUP and XMATCH, which failed the lookup on
  such a key, now read past it too.
- **XLOOKUP returns a reference, and a whole matched row or column** (#713):
  `=XLOOKUP(2,A1:A3,B1:C3)` is `{20,200}` where it was `#VALUE!`, `ROWS` of it is 1, `SUM` of it
  folds the row, and a plain cell intersects it like any returned reference (`@XLOOKUP`).
  `INDEX(r,i,0)` and XLOOKUP's returned row or column keep the reference's shape. A 2-D
  `lookup_array` is now `#VALUE!`, as in Excel: a same-shaped 2-D pair (`XLOOKUP(k,A1:B2,C1:D2)`)
  used to be searched cell by cell and return a value, so a workbook relying on that now shows
  `#VALUE!`.
- **Array contexts keep the reference IF and CHOOSE select** (#711): in an array formula,
  SUMPRODUCT, a conditional-format rule or a positionless `xl eval`, a whole column that IF, IFS,
  CHOOSE or SWITCH selected was materialized row by row and folded as an array, so
  `=AND(IF(TRUE,B:B,A:A))` was FALSE (its blanks counted as FALSE) where `=AND(B:B)` is TRUE, and
  `SUMPRODUCT(IF(TRUE,B:B,A:A))` read a million cells. A reference position (aggregates, AND/OR,
  ROWS) now folds the selected reference within the used range, as a plain cell already did.
- **COUNTBLANK over a whole column or row counts every blank cell, as Excel does** (#711): it
  counted only the blanks inside the sheet's used range, in plain cells too, so a recalculated
  `=COUNTBLANK(B:B)` over a sheet holding only B1:B3 was 0 where Excel shows 1048573. It now
  counts the blank cells above, below and beside the used range, whether the column is written,
  selected by IF or CHOOSE, or computed by INDEX or OFFSET.
- **SUMPRODUCT, COUNTIF and COUNTIFS count the blank rows past the used range** (#711, GH-192):
  SUMPRODUCT read a whole column only within the used range, so a blank-testing element never saw
  the blank rows below it: `SUMPRODUCT(--(A:A=""))` and `SUMPRODUCT(--ISBLANK(A:A))` were 0 with A
  filled to its last row, where Excel counts every blank row. SUMPRODUCT now adds the dropped rows,
  each blank in every argument, as one product times their count. This keeps
  `SUMPRODUCT(IF(A:A="",1,0))` exact now that a selector's whole columns are trimmed too.
  `COUNTIF(B:B,"")` and COUNTIFS count the blank cells past the used range when every criterion
  matches a blank. Values move to Excel's: `SUMPRODUCT(1/COUNTIF(A:A,A:A))` over a whole column with
  no zeros is now `#DIV/0!`, as in Excel. Bound the range for the distinct count, or use
  `SUMPRODUCT((A:A<>"")/COUNTIF(A:A,A:A&""))`.
- **ROW and COLUMN over a multi-cell reference are arrays** (#712): `=SUMPRODUCT(ROW(A1:A10))` is
  55, `=SUMPRODUCT(COLUMN(A1:E1))` 15 and `=SUMPRODUCT(--(ROW(A1:A10)>5))` 5, as in Excel, where
  they read the first number only. A plain cell still keeps the top-left (`=SUM(ROW(A1:A10))` is 1,
  legacy Excel's value). Inside SUMPRODUCT a whole-column `ROW(A:A)` is trimmed to the used rows, the
  GH-192 trimming that keeps `SUMPRODUCT((A:A="x")*ROW(A:A))` sized.
- **Dynamic named ranges and LET references work in range arguments** (#710): a name computing a
  reference (`dyn = OFFSET(Sheet1!$A$1,0,0,10,1)`, or INDEX/INDIRECT/IF/CHOOSE over references) was
  `#VALUE!` in every slot that takes a range — `COUNTIF(dyn,">2")`, `INDEX(dyn,3)`, `MATCH(7,dyn,0)`,
  `VLOOKUP(7,dyn,1,FALSE)` — and so was a LET name bound to one (`LET(r,dyn,COUNTIF(r,">2"))`). Every
  range slot now resolves them through one evaluator-aware resolver, matching LibreOffice. Each range
  slot evaluates the name's formula when it reads it, so a book with many readers of one dynamic
  name recalculates more slowly than the instant `#VALUE!` it used to get (caching: #744).
- **SUMIF and AVERAGEIF resized through a named range recalculate correctly** (#710, #733):
  `SUMIF(A1:A3,">0",amt)` with `amt = S!C1` reads C1:C3, and an edit to C2 used to leave it stale.
  A name bound to a range now records its resized cells, so these readers, like
  `SUMIF(Categories,"Rent",Amounts)`, stay static. A resize through a LET name or a name computing
  its reference (OFFSET, INDIRECT) is dynamic: `xl audit` lists it under `dynamic`,
  `recalc --tables` skips a data table whose cone holds it, and `recalculateDependents` treats it
  as always dirty.
- **Text in a typed scalar argument is `#VALUE!`, not an evaluation failure** (#709): `=ABS(C5)`,
  `=ROUND(C5,0)`, `=IF(C5,1,0)`, `=NOT(C5)` over a text cell left the cell uncached
  (`RECALC_ERRORS`, `--strict` exit 1); they now cache Excel's `#VALUE!`, which IFERROR and ISERROR
  see. Numeric text still reads as its number in a numeric or date slot (`'45000` in `YEAR` is
  2023); date range folds (NETWORKDAYS holidays, XIRR/XNPV dates) still refuse text, as Excel does.
  On every path (literal, reference, computed), a date serial outside 0..2958465 and an integer
  argument outside the integer range (`=LEFT("abc",1E10)`) are now `#VALUE!` too, not a
  recalculation failure; Excel's `#NUM!` for dates is tracked in #726. A huge exponent in an
  integer argument (`'1e2147483647`) no longer raises an internal defect or stalls.
- **Fraction patterns take an exact absolute value at the bottom of the scale range** (#707): a
  negative value with more than 34 significant digits and a scale near `Int.MinValue` (within the
  number of digits past 34) threw `ArithmeticException: Underflow` under a `?/?`-style code: the
  formatter took Scala's `BigDecimal.abs` eagerly on every path, and it rounds under DECIMAL128
  before negating. The absolute value is now computed only in the convergent-search branch that
  needs it, exactly, through Java's `abs`. The `ExtremeExponentFormatSpec` generators and the
  `DisplaySpec` General sign-law oracle negated through the same Scala operator, which hid the
  defect (negative samples were rounded to 34 digits first) and made both suites flake; they now
  negate the unscaled value or use Java's `negate()`.
- **Number formats render extreme stored exponents without throwing** (#689): a digit pattern on
  a value whose scale sits near either end of the Int range threw `ArithmeticException` (`0.00` on
  `1E-2147483647`, `General;-General` and `General%` on `1E±2147483647`), so cell display broke the
  purity charter and `TEXT` returned an internal evaluator defect. Digit, percent, scaling-comma,
  `General`-keyword, scientific and fraction patterns now round through `BigInteger` with `Long`
  exponents: tiny values render as zero, scientific exponents print in full (the engineering
  exponent no longer wraps at scale `Int.MinValue`), and an integer part longer than Excel's
  32,767-character cell text (`FormatCodeParser.MaxDigitBlockLength`) renders in General form
  instead of building billions of digits. `TEXT(x,"General")` on a 16+ digit value at scale
  `Int.MinValue` no longer throws either.
- **`@` in a numeric section renders the number** (#689): `TEXT(123456789012,"@;@")` was the empty
  string; a text placeholder that numbers reach now renders them in General form, like a lone `@`
  (SheetJS/SSF's behaviour; Excel unverified), when nothing else in its section does. Beside a
  digit placeholder, decimal point or `General` it still renders nothing (`0.00 @` → `1.50 `).
- **Defined-name walks are stack-safe, linear and keyed on the resolved name** (#691): a
  1,000-deep chain of names (`N1 = N2+1`, `N2 = N3+1`, …) killed `xl audit` and `xl recalc` with a
  raw `StackOverflowError` (exit 1), and the graph behind `deps` overflowed at 500–1,000. A
  "diamond", where each name reads the next twice, was walked once per path, so a depth-22 audit
  took 9.3 s, and the evaluator, recalc included, was exponential the same way. The cycle guard was
  keyed on the name's text, so a sheet-local `X` on S defined as `T!X` beside T's own `X` read as a
  cycle: `S!A1 = X+1` failed to evaluate, had no graph edge and was not seen as volatile.
  - Every name walk now follows the same rules. Guards and memos key on the resolved definition
    plus the sheet its body resolves from. A chain resolves at most 100 names deep, the bound
    `unresolvedReaders` already used, and the evaluator refuses the 101st name on any chain it
    follows. Following a longer chain produces a per-cell `Defined name chain too deep` error;
    its readers are unresolved in `audit`, and the graph adds no edge past the cap. Dynamic and
    volatile classification remains conservative when a call is found: `IF` can skip a deep
    branch, and `IFERROR` can recover from its refusal. Keeping those dynamic readers deferred
    prevents successful formulas from reading stale caches during full and targeted recalculation.
  - The audit's volatility check, `dynamicCells`, `unresolvedReaders` and the name-change readers
    walk the names once with an iterative Tarjan pass: every name gets one step, however many
    formulas and paths reach it. The graph expands names from a breadth-first queue. Neither
    recurses per name, so the stack holds one expression at a time. On a 40-sheet book with 4,500
    chained names, `dynamicCells` and `unresolvedReaders` run faster than before.
  - The evaluator memoises name values inside the outermost name it evaluates, so a depth-30
    diamond recalculates in milliseconds. A reused value is the one evaluating again would give.
    A value that drew from `RAND` is never stored, so each reference to a name over `RAND()` still
    draws anew (`Rnd-Rnd` is not 0). After a cycle or the cap refuses a name, nothing is stored or
    reused for the rest of that evaluation.
  - A data table whose corner reads a chain too deep to resolve is exempt from the stale-table note,
    even when no volatile call has been found and its reader is not listed as volatile.
  - Pre-existing; found by the Wave 31 lint-audit review.
- **Excel's `Sheet1!#REF!` parses** (#694): the parser refused the spelling Excel writes after a
  formula's or a name's target is deleted ("missing cell reference after !"). So `insert-rows` /
  `delete-cols` exited 3 on any sheet with a deleted-target `_xlnm._FilterDatabase` or print area,
  `put`/`recalc` dropped the cached values of `=Sheet1!#REF!` and `=IFERROR(Sheet1!#REF!,0)` with a
  `RECALC_ERRORS` warning, and `putf` refused the text. A sheet, quoted or external qualifier
  followed by an error literal now parses as that error and keeps its qualifier, in expressions and
  range arguments alike: it prints back as written, evaluates to the error, has no dependency edges,
  and follows a sheet rename as Excel's does. Structural edits carry such names verbatim.
  **Breaking** for library code: a pattern match on `TExpr.ErrorLit(e)` or `RangeLocation.Error(e)`
  now needs the second field (`ErrorLit(e, _)`); constructing them is source-compatible. Neither is
  binary-compatible with 0.23.x: code compiled against 0.23.x that constructs, copies or matches
  either must be recompiled.
- **Spill references read their anchor during recalculation** (#695): every evaluation fold
  (`recalc`, the targeted recalculation behind `put`, the sheet-level dependency folds and the
  `eval` precedent pass) wrote each computed value back as a plain constant before later cells
  read it, so a dynamic-array anchor stopped being an anchor and an `x#` reader evaluated after it
  got `#REF!`. On an Excel book with `C1 = SUM(B1#)` cached as 15, `recalc` and any `put` that
  re-evaluated B1 overwrote the correct 15 with `#REF!`, and `eval "=SUM(B1#)"` disagreed with
  `eval "=SUM(Sheet1!B1#)"`. A formula cell now keeps its record in the fold, cached with its
  value, so a Normal-kind anchor (an xl-authored `SORT(...)`) stays one too; for an ArrayFormula
  anchor the fold records its result in the generation memo (only for a book with `x#` readers),
  which `x#` reads before the recorded extent's cells, under the same rule as an anchor it
  evaluates itself (a scalar result is `#REF!`, an error is that error): an uncached record with no spill cells reads its
  whole array, an edited input reaches readers (`SORT` over a changed A1 gives the new sum, not the
  previous spill cells), and plain and spill readers share one evaluation (one `RAND()` draw;
  pinned external caches and iterative fixpoints read as before). `eval`/`evala` evaluate their
  precedents and the target formula with one evaluator, so `--with` overrides re-spill too.
  A function that returns a referenced cell itself (`IFERROR`, `IFNA`, the lookups) now stores
  that cell's value when the cell is a cached formula, not the formula record (pre-existing for a
  precedent a targeted recalculation did not re-evaluate).
  `IFERROR`, `IFNA` and the lookups unwrap the selected cached value before a nested function
  consumes it, including fallback branches: `TEXT(IFERROR(A1,0),"0")` formats A1's value, and
  `SUM(IFERROR(A1,0),1)` counts a TRUE result as 1 instead of dropping it.
  A bare reference to a formula cell cached with an error (`=Y1` over `Y1 = X1+1` cached as
  `#DIV/0!`) is that error, not 0 (pre-existing; the folds now thread such records).
- **A regenerated `<definedNames>` keeps every attribute** (#696): when xl rewrote the table (a name
  edit, a GH-593 or #687 heal, a structural edit) it wrote back only `name`, `comment`,
  `localSheetId` and `hidden`, so one unrelated name edit turned every macro name into a plain name
  and dropped `description`, `shortcutKey` and the rest. `DefinedName` now carries every ECMA-376
  §18.2.5 attribute, plus unknown unprefixed ones in source order; both readers fill it and the
  writer emits them in Excel's order. A print name with any such attribute stays in the table
  instead of being lifted into `PageSetup`, which would have dropped it. **Breaking (binary):**
  `DefinedName` gains 12 defaulted fields: source-compatible, not binary-compatible with 0.23.x
  (code compiled against 0.23.x that calls `DefinedName.apply`/`.copy` must be recompiled).
- **A raster backend's exit code no longer counts as success on its own** (#690): an rsvg-convert,
  cairosvg or ImageMagick that exited 0 without writing was reported as `Exported: out.png` with
  exit 0 and no file. Every backend now writes beside the output path, and the image replaces it
  only when it exists and is non-empty: otherwise the backend failed (the default chain tries the
  next), and an earlier run's file at the path can neither pass for this run's output nor be lost to
  a failed one. Also: the message keeps the last 4 KiB of stderr (2 MB of stderr was a 2 MB message)
  and drops the JDK's `(Stream closed)`/`(Broken pipe)`; the default chain no longer cuts each
  backend's message to 50 characters; an empty stderr no longer leaves a dangling colon; a backend
  that cannot be started is `RASTERIZER_UNAVAILABLE`, not `INTERNAL`; conversions stop after 5
  minutes (a timed-out backend ends the default chain) and availability probes after 30 seconds
  instead of hanging the CLI (a backend that ignores SIGTERM is killed after a short grace period);
  resvg and every availability probe run through the same subprocess layer as the conversions; an
  output path the image cannot replace is `IO_WRITE`, without retrying other backends; an existing
  output is overwritten in place, keeping its owner, group, permissions, ACLs, hard links and
  symlink, and restored if the overwrite fails partway. If a helper holds the backend's pipes
  open after exit, abandoning their drains still rejects a failed or unfinished SVG write;
  partial output cannot become a successful export or replace the previous image.
- **Date serials 1–59 display the day Excel shows** (#688): the display formatter converted a
  serial to a date without Excel's 1900 leap-year offset, so `view` (every format and surface,
  both import paths) showed serial 1 as `12/31/99` and serial 59 as `2/27/00`. They now render
  1/1/1900 and 2/28/1900. The phantom serial 60 renders `2/29/1900`, as Excel does (LibreOffice
  shows 2/28/1900). Serial 0 renders Excel's `1/0/1900`. Weekdays before 1900-03-01 follow Excel's
  serial count, where serial 1 is a Sunday. A date-typed cell outside Excel's range (before
  1899-12-31, or from year 10000) fills with `######`, as its serial does. The date → serial
  direction was already right and is now pinned over the whole range, and `ImportParityLawSpec`'s
  date domain starts at 1900-01-01. Pre-existing; found by the Wave 31 library review.
- **Excel's `Sheet!#REF!` names survive a write** (#687): the spill-operator scanner read the `Sheet1!`
  of `Sheet1!#REF!` as a reference and its `#` as the spill operator, so any in-memory write turned
  a defined name Excel leaves after a deleted target (a `_xlnm._FilterDatabase`, a print area, a
  user name) into `_xlfn.ANCHORARRAY(Sheet1!)REF!`, which Excel does not know, and `xl lint`
  raised a false `xlfn-missing` finding on every such book. A bare sheet qualifier is never a
  spill operand now (`@Sheet1!#REF!` included), in every writer, the streaming paths and lint.
  Pre-existing since the spill operator landed. Files 0.23.0–0.23.1 already corrupted heal: the
  reader turns `_xlfn.ANCHORARRAY(Sheet!)REF!` back into `Sheet!#REF!` and the next in-memory edit
  rewrites workbook.xml and each edited worksheet with the Excel spelling, and the new repair-tier
  lint rule `anchorarray-qualifier-corrupt` finds the corruption where no edit has healed it yet
  (an unedited worksheet, a rule xl carries verbatim, a no-op write, `--stream`).
- **A raster backend that exits early prints no stack trace** (#673): rsvg-convert, cairosvg and
  ImageMagick (conversion and availability probe) now run through one `java.lang.Process` backend
  that writes stdin while draining stdout and stderr, so a backend exiting before it reads its SVG
  reports `ConversionFailed` with its stderr instead of a 23-frame "Stream closed" trace.
- **Non-finite doubles are `#NUM!`** (#681): `&` over NaN/Infinity (scalar and array elements) and
  text coercion no longer write `NaN` or throw; `ExprValue.from` is total.
- **Lint cannot leak a `StackOverflowError`** (#681): the formula oracle converts a parser stack
  overflow on untrusted `<f>` text into a finding (fail closed), and structured (`Table1[Amount]`)
  and external (`[1]Sheet1!A1`) references no longer force a parse per formula.
- **`ROW`/`COLUMN`/`CELL` quote a non-reference argument as written**, not as the expression's
  case class, and a long chain there no longer exhausts the stack while building the message.

- **Streaming read errors print one diagnostic**: metadata, shared-string and style reads cache
  failures as values before raising them in the caller. A fast memoized failure no longer races
  the caller's join and prints a raw exception ahead of the normal `IO_READ` diagnostic. The
  streaming missing-file golden remains unchanged; deterministic scheduling tests cover all three
  memoized reads.
- **`view --eval` no longer crashes on a cell xl cannot evaluate, and degrades cell by cell**:
  a sheet holding `=SUMPRODUCT(--(B2:B4>0),ABS(C2:C4+D2:D4))` made `view --eval` exit 3 `INTERNAL`
  ("stack trace is imprecise" in the native image, a `ClassCastException` on the JVM), `evala`
  crashed on the same shapes and `recalc` left them uncached. It is now Excel's 5 in
  `view --eval`, `recalc` and `batch` (array lifting, above). When a formula does fail, every
  other formula in the window still shows its live value; the failing cell and the formulas that
  depend on it (not evaluated, so no stale cache is mixed in — dynamic `INDIRECT` readers included)
  show what the file holds, and one `EVAL_FAILED` warning names them. Under `--strict` the
  markdown/csv/json/html/svg renders gate with `RECALC_GATE` (nothing rendered); raster formats
  warn. A cycle or a failing formula outside the window's closure no longer fails the view, even
  when an `INDIRECT` on the sheet makes every formula part of the evaluation. For html, svg and
  the raster formats the closure includes what the window's conditional formatting reads.
- **Array arguments are type-sound**: an array-valued expression reaching a numeric, integer,
  text, boolean or date argument (in `SUMPRODUCT`/`SUM` arguments, `IF` branches, `evala`) used to
  reach the function body as a raw cell value and throw a `ClassCastException` (ABS, ROUND, MOD,
  RANK, RANDBETWEEN, DATE…). Every typed position now receives its type or a clean `Left`
  (`TExpr.scalarKind` drives one typed collapse). `&` broadcasts element-wise instead of
  returning the text `ArrayResult(Vector(…))x` (a plain cell intersects a range under `&`, above);
  `DateToSerial`/`DateTimeToSerial` are total.
- **A throwable escaping the evaluator is contained per cell** (#681): every `Evaluator` factory
  returns a guarded evaluator. A `NonFatal` throw becomes the per-cell failure `Evaluation threw
  <class>: <message> at <cell> — an internal evaluator defect, not an Excel error value; please
  report it with the formula`; a `StackOverflowError` becomes `Evaluation exhausted the stack at
  <cell>: …` (it used to escape `recalculate`). IFERROR and ISERROR cannot swallow a defect;
  `OutOfMemoryError` (the `RESOURCE_LIMIT` contract), `InterruptedException` and `boundary.Break`
  still propagate.
- **Rendered text spills as Excel spills it** (`view --format png|svg|html`, `toSvg`/`toHtml`):
  text wider than its cell now overflows into neighbours that hold no value, whatever their fill,
  border, font or number format — before, an empty neighbour that only carried a fill stopped it.
  A value (`""` and a formula cached as `""` included) or a merge still blocks it, and the rendered
  range's edge bounds it. Right-aligned text spills left and centred text both ways, clipped on a
  blocked side; hidden-column, wrapped and merged cells never spill. Every cell under spilled text
  keeps its own fill and borders: SVG no longer stretches the source's background over the span,
  and HTML keeps one `<td>` per cell, drawing the text in a box laid over its neighbours, pinning
  the table width (so browsers honour `table-layout: fixed` instead of widening the column) and
  clipping a merged cell's text to its merge. `RenderUtils.overflowSpan` (`OverflowSpan(left,
  right)`) is the one decision point; `calculateOverflowColspan` is its rightward extent.
- **Rendered rows autofit to their content**: a row with no explicit height gets the height
  Excel's autofit gives it — the line height of its largest font, rich-text runs included (Calibri
  11pt → 15pt, 14pt → 18.75pt, 18pt → 23.25pt, 24pt → 31.5pt), times the line count for wrapped
  text — never below the sheet's default. Explicit heights, hidden rows and merged cells are left
  alone. Before, an 18pt title was clipped in a 20px row. The formula needs no installed font, so
  a headless render matches a desktop one; sizes other than the four calibration points may differ
  from Excel by a pixel.
- **A style-only cell is no longer an occupied precedent**: a formatted blank inside a read range
  was listed by `cell` and `deps` and counted by `QualifiedGraph.precedentsOf`. Occupied now means
  the cell holds a value, the rule `search`, `view` and the streaming reader already use.
- **Array contexts that silently took the top-left element now answer Excel's array**:
  `=SUMPRODUCT(--ISNUMBER(B2:B4))` was 0, `=SUMPRODUCT(ROUND(C2:C4/3,1))` was the first element,
  `=IFERROR(1/(B2:B4-5),0)` spilled 1×1.
- **CSE and dynamic-array anchors evaluate as arrays**: an `<f t="array">` record's anchor caches
  element (0,0), Excel's anchor value, instead of evaluating scalar-wise — including an uncached
  anchor read by another formula through a reference or an aggregate or criteria range, and an
  anchor inside an iterative cycle, evaluated as an array every round.
- **Functions' domain errors are Excel error values**: FIND not finding its text (or a bad
  start), LEFT/RIGHT with a negative length, MID with a start below 1 or a negative length and
  SUBSTITUTE with an instance below 1 are `#VALUE!`. They were evaluation failures: the cell was
  left uncached, and inside a lifted call one failing element failed the whole call, which
  IFERROR/ISNUMBER/ISERROR then caught, so a wrong value was cached silently
  (`=SUMPRODUCT(IFERROR(FIND("p",A1:A5),0))` was 0; it is now Excel's 7). A POWER, EXP or `^`
  whose result is not a finite number (`POWER(-8,1/3)`, `EXP(1000)`) is `#NUM!` and 0 to a
  negative power `#DIV/0!`, where they threw a `NumberFormatException` reported as an internal
  defect. CEILING, FLOOR and MROUND follow Excel 2010+: a negative number with a positive
  significance rounds (`CEILING(-1.5,1)` is -1, `FLOOR(-1.5,1)` is -2), a positive number with a
  negative significance (or an MROUND sign mismatch) is `#NUM!`, `FLOOR(x,0)` is `#DIV/0!` and
  `CEILING(x,0)` is 0.
- **A formula whose value is a reference to an empty cell is 0**: `=INDEX(Z1:Z5,2)` — or
  INDIRECT, OFFSET, CHOOSE or a lookup landing on a blank — cached and showed blank where Excel
  shows 0, as `=Z1` already did in xl. `recalc`, `batch` and `view --eval` now give 0, so text to
  its left no longer spills over it in the live picture. Only the cell's value changes: inside a
  formula the reference stays blank (`ISBLANK`, `COUNTA`).
- **OFFSET sizes its result like its base reference, on the base's sheet**: an omitted height or
  width is the base's own, as in Excel (`=SUM(OFFSET(A1:A10,0,1))` sums B1:B10 where it read B1
  only), and a cross-sheet base (`OFFSET(Other!A1,1,0)`) reads that sheet, not the formula's. A
  whole-column result folds within the used range (`SUM(OFFSET(A:A,0,1))` costs the data, as
  `SUM(INDIRECT("B:B"))` does).
- **`@` intersects the reference a function or a name returns**: `=@OFFSET(A1,0,0,10,1)`,
  `@INDEX(r,0)`, `@INDIRECT("A1:A10")` and `@dyn` (a name bound to OFFSET) read the cell in the
  formula's row, as Microsoft's `@` rule says for a range, where they read the range's first cell;
  only an array value (SEQUENCE, FILTER, arithmetic) takes its top-left element. `@f` in a plain
  cell is now `f`.
- **A reference passed straight to AND or OR follows Excel's reference rule**: `=AND(C1)` over a
  text or blank C1 ignores it (`#VALUE!` when no argument is logical, `=AND(C1,TRUE)` is TRUE),
  where a text cell failed the evaluation.
- **ROWS and COLUMNS count a returned reference without reading it**: `ROWS(INDIRECT("B:B"))` and
  `ROWS(OFFSET(A:A,0,1))` are 1048576 where INDIRECT's was the used height; a name bound to
  CHOOSE or IF of ranges (a scenario switch) now works in a value position and in ROWS, where it
  failed with "must be used within a function".
- **OFFSET's base can be any reference**: a name computing one (`OFFSET(dyn,0,1)` over a dynamic
  range) or a function returning one (`OFFSET(INDEX(A:B,0,2),1,0)`), where it failed with "OFFSET
  requires a cell reference"; a base that is no reference is `#VALUE!`.
- **STDEV and VAR of fewer than two values are `#DIV/0!`** (STDEVP and VARP of none), as in Excel,
  where the evaluation failed and left the cell uncached.
- **A copied, filled or sorted single-cell array formula stays an array formula**: `copy`, `fill`,
  `sort`, the batch `copy` op and `Sheet.copyRange`/`fill`/`sort` pasted a `{=SUM($A$1:$A$3*10)}`
  cell as a plain formula, which now evaluates as a legacy formula and computes something else
  (`copy B1 D5` was `#VALUE!`, `fill B1 B1:B5` gave 60, 20, 30, `#VALUE!`, `#VALUE!`). As in
  Excel, each pasted cell is `{=...}` anchored at itself, keeping the record's `aca`/`ca` flags,
  and computes 60; `copy` and `fill --no-recalc` cache it by its kind. A multi-cell array anchor
  still pastes a plain shifted formula.
- **SUMPRODUCT's whole-column trimming (GH-192) reaches inside lifted arguments, `^` and `&`**:
  `SUMPRODUCT(--(A:A>0),ABS(B:B))` no longer mismatches dimensions. Rows past the used extent are
  dropped there too, so blanks beyond it are not counted (`SUMPRODUCT(--ISBLANK(A:A))`), as with
  the operators' `SUMPRODUCT(--(A:A=""))`.

## [0.23.1] - 2026-09-15

Wave 30 — the 2026-09-15 dogfood of 0.23.0 (103 probes across the CLI, the scripting library and
the tjc-modeling template lane; every recorded 0.19.x quirk re-tested as fixed) filed seven
issues, run as six worktree-isolated clusters, each adversarially reviewed with the LibreOffice
oracle: the typed `#N/A` on legacy lookups (#662), the batch `putf` parse gate and the
`formula-unparseable` lint rule (#663), the rsvg-convert adapter (#664), Excel's number → text rule
(#665), `General` and scaling commas inside custom formats (#666), three CLI polish items (#667)
and the skill drift the dogfood read (#668).

### Added

- **`xl lint` gains `formula-unparseable`** (#663): a repair-tier finding for a `<f>` whose text
  the parser refuses in the classes Excel certainly repairs — a text that ends early by its own
  shape (an open `(`, an unterminated string or sheet name, a trailing operator), a `]` or `}`
  closing a `(`, more than 8192 characters. A complete text the parser cannot finish (`NOT`, a
  legal defined name read as its prefix operator) is not a finding. Nesting is not judged: the parser's
  128-level depth budget counts every chained operator segment, so a flat 130-term `B2+B3+…`
  chain Excel opens intact fails it while a 100-deep nest passes (PR #679 review; the parser
  side is #680). One finding per sheet names the
  cells and quotes the first offending formula (capped at 80 characters); the DOM and SAX
  scanners fold identically. Shapes the parser does not yet accept but Excel opens — `TRUE()`
  as a call, an extra closer after a complete expression, a `,` or space inside parentheses
  (Excel's union and intersection reference operators) — are left to `xl audit`. Only the CLI
  wires the rule; the one-argument `WorkbookLint.lint(path)` library entry cannot see the
  parser and does not carry it (#674). A first cut flagged Excel's union and intersection
  operators as repairs; the adversarial re-review caught it with the LibreOffice oracle and the
  rule was narrowed before release.
- **`General` inside a custom number format** (#666): the keyword renders the value in General
  form wherever it sits in a section — `General"A"` on 2021 is `2021A` (the FY-suffix idiom),
  `"FY"General` is `FY2021`, `General" units"` on 12.5 is `12.5 units`, `General;(General)`
  parenthesises negatives — where it used to print the word. Quoted `"General"` and `\G`
  escapes stay literal; the whole-code `General` path (ECMA-376 §18.8.30) is unchanged.
- **Thousands-scaling commas** (#666): a comma after the last digit placeholder of a section
  divides by 1000, once per comma, before rounding and grouping — `$#,##0.0,,"mm"` on 1,500,000
  is `$1.5mm` (the IC-exhibit idiom), `#,##0,` on 1,234,567 is `1,235`, `0.0,%` still applies
  the percent first. Commas between digits keep grouping. Display only: stored format codes are
  byte-identical. `FormatCodeParser.FormatToken` gains `Scale` and `General`;
  `FormatPattern.hasThousands` is now true only for grouping commas.
- **`-o` on a read-only verb is a usage error that names the flag** (#667): `xl -f f.xlsx view
  A1:B2 -o out.xlsx` says `view is read-only and does not take -o/--output` with the hint to
  drop it (exit 2, `USAGE`, the same in the `--json` envelope; `-i/--in-place` likewise), where
  decline used to report `Unexpected argument: view`. Read-only is read from the verb registry
  (`Needs.output` false on every form of the verb); `new`, whose output is its positional, is
  excluded.

### Changed

- **Breaking: a VLOOKUP, HLOOKUP or MATCH miss is the typed `#N/A`** (#662): the three legacy
  lookups raised a host failure ("VLOOKUP exact match not found") where XLOOKUP returns the error
  value, so `IFNA(VLOOKUP(miss),0)` left its cell uncached and `ISNA(VLOOKUP(miss))` answered
  FALSE — `=IF(ISNA(VLOOKUP(2030,A3:B7,2,FALSE)),0,1)` cached 1 where Excel shows 0, with no
  warning and nothing in `xl audit`. Exact and approximate misses now raise `#N/A` on the error
  channel with the diagnostic kept as context; IFNA, ISNA, ISERR, IFERROR, ISERROR, ERROR.TYPE
  and an IF condition all see it; an unguarded miss caches `#N/A` (the cell is no longer
  "uncached" to audit, and `recalc` counts it as an error value rather than a RECALC_ERRORS
  warning); `xl eval` prints `#N/A (error)` at exit 0. An index below 1 is `#VALUE!` and one past
  the table `#REF!`, as in Excel, in place of the former host failure. The lookup-miss law
  (legacy miss ≡ XLOOKUP miss ≡ `NA()`) is pinned in `ErrorValueLawsSpec`; LibreOffice displays
  the recalculated book identically.
- **Breaking: batch `putf` parses every formula before writing** (#663): the single-cell,
  `values[]` and `from`-dragging shapes, in memory and under `--stream`, and `--dry-run`, refuse
  a formula the parser rejects with `BATCH_OP_INVALID` (exit 2), the 1-based op index and the
  same caret diagnostic the `putf` verb prints; an unknown function is refused with its
  "Did you mean" suggestion, as the verb does; no output file is created. The `--stream putf`
  verb, which had no gate at all, now raises the in-memory verb's `FORMULA_ERROR`. `=SUM(A1:A2` used to
  reach the file at exit 0 with `xl lint` clean and Excel's repair prompt waiting. The gate is the
  evaluator's parser, so the shapes it does not yet accept — `TRUE()`/`FALSE()` as calls, array
  constants, structured references, the union and intersection reference operators — are now
  refused in batch as they always were in the verb (#669 tracks the parser).
- **Breaking: a number becomes text by Excel's General rule** (#665): `&`, CONCATENATE,
  text-typed function arguments, a numeric literal in a text position and `TEXT(x,"General")`
  render at most 15 significant digits with trailing zeros stripped, plain while the unsigned form
  fits 20 characters and in `E` notation past it (`1E19` is `10000000000000000000`, `1E20` is
  `1E+20`, `1/3` is `0.333333333333333`), where `BigDecimal.toString` carried the stored scale —
  `="Total "&B8` shipped `Total 1070.0`, `=A1&""` on a `<v>2.0</v>` cell `2.0`, `=1/3&""` 34
  digits, and `=(A1&A2)+1` failed on `2.03.0` where Excel returns 25. Dates still concatenate as
  their serial (#561); `TEXT` with an explicit format is unchanged; `=2.50&""` re-prints
  byte-identically (the literal is no longer folded to a string). One rule,
  `NumFmtFormatter.generalText` (now public beside `isGeneralCode`), backs every site; LibreOffice
  agrees on the plain range (its own `&` conversion diverges from Excel in `E` notation, noted in
  `docs/LIMITATIONS.md`).
- **`describe --full` lists the lifted print names** (#667): the reader lifts a modelable
  sheet-scoped `_xlnm.Print_Area` / `_xlnm.Print_Titles` into the sheet's page setup, so the
  loaded name table `describe --full` printed (text and `--json`) omitted them while the
  metadata-only `describe` and `names` listed them. Both forms now list the effective table a
  write emits; `PrintNames` is `private[xl]` for it.
- **Skills** (#668): the xl-cli skill's rasterizer text names the four-backend automatic chain
  (ImageMagick is opt-in only, the sole webp backend), `evala --at` is described as positioning
  the displayed grid (the verb writes no file), batch `values` is a flat row-major array; the
  xl-scripting quick reference carries the real shapes (`seedDataTablesReport()` returns a
  `DataTableSeedReport`, `editIn`/`EditScope.of` take a `SheetName`, `Edit.Put` takes a `Loc` and
  a format), the post-solve checklist names `excelErrors`, and `certified` is dated to 0.19.2.

### Fixed

- **`view --format png` on the default rasterizer chain** (#664): the rsvg-convert adapter passed
  a bare `-` as the input file; librsvg 2.40 through 2.54 reject it (`Error opening file …/-`),
  so the chain fell through to `RASTERIZER_UNAVAILABLE` on Debian images although
  `xl rasterizers` listed the binary. The SVG is now piped on stdin with no positional, which every
  librsvg reads; verified on 2.40.20, 2.54.7 and 2.61.3.
- **`import` CSV date columns carry a date format** (#667): a column detected as ISO dates was
  typed as dates but written with no number format, so the serial (`46037`) showed where
  `put "2026-01-15"` shows the date; import now attaches the same `Date` format detection picks,
  for the positioned import and `--new-sheet` alike. The O(1) `--stream --new-sheet` path into a
  new workbook still writes no styles (#675).

## [0.23.0] - 2026-09-14

Formula parity with Excel-authored models — the 0.21.0 dogfood's parser gaps (#603, #604, #605)
and the evaluator bugs beside them (#578, #580, #596): one real projection model's 209
"unparseable" formulas now parse and evaluate.

Wave 29 — the 2026-09-13 triage of every open issue, run as twelve worktree-isolated clusters of
issues that share logic, each adversarially reviewed: OOXML fidelity (#557, #595, #593, #566,
#649), `xl lint` coverage (#460, #567), render overflow (#500, #501, #502), iterative
recalculation (#537, #482), defined names (#538, #462), `--no-recalc` (#509), the formula model
(#479), records (#614), the writer's scratch files (#516, #517), the `--json` contract (#618) and
the grammar-complete formula generator (#653). #519 (SIGTERM) had already shipped in #521 and
#465 (underline builder, outline collapse) in 0.20.0/0.21.0; both close without code.

Before release the wave itself was adversarially reviewed (eighteen reviewers, every finding
attacked by three skeptics): 51 findings held and all are fixed here — three regressions (`xl
lint` failing on xl's own edits, `--no-recalc` showing stale numbers in LibreOffice, a
lexicographic cycle sweep), the Breaking labels the wave had omitted, and a dozen older defects
the review surfaced (table part numbering, totals rows, streaming theme colours, non-text
overflow in renders, `name add|rm` caches, RowCodec header collisions, `NOT (A1)`).

### Added

- **Omitted arguments** (#603): a formula may leave an argument slot empty, as Excel does —
  `RATE($G$8-$D$8,,-D9,G9,)`, `IF(cond,,x)`, `PMT(r,n,pv,,1)`, `INDEX(rng,,2)`. The parser emits
  an explicit `TExpr.Missing` for each empty slot, Excel's blank: a typed slot coerces it like a
  blank cell (`LEFT("abc",)` is `""`, `SUM(1,,2)` is 3, `PMT(r,n,pv,,1)` reads fv 0), a value slot
  reads it as 0 (`IF(TRUE,,5)` is 0, on the array route too), and an optional slot holds it as a
  *present* blank — `VLOOKUP(x,rng,2,)` is the exact match every model spells that way,
  `MATCH(x,rng,)` too, `RATE(…,,)` iterates from a guess of 0, `INDEX(rng,,2)` selects the whole
  column. The dynamic-array and reference functions read the empty slot as omitted, as Excel does
  (`OFFSET(A1,0,0,,2)` keeps the anchor's height, `SEQUENCE(3,,5)` is 5,6,7, `SORT(rng,,-1)`
  sorts by its first column, `XLOOKUP(x,a,b,,0)` is `#N/A` on no match). Every slot prints back
  empty, trailing ones included (`RATE(10,, -100, 150,)`), so a drag or structural edit never
  turns an exact match into an approximate one; `F()` is still the zero-argument call. Semantics
  verified against LibreOffice's recalculation. `xl audit` no longer lists these cells as
  unparseable (172 of one model's 209).
- **`@` — implicit intersection** (#604): Excel 365 stores the `@` operator as `_xlfn.SINGLE(x)`,
  which the registry did not know, so every `@name` an Excel user typed failed to parse. `SINGLE`
  joins the registry: a single cell or scalar is itself, a column vector yields the cell in the
  formula's row, a row vector the cell in its column, a 2-D range or a vector the formula does not
  cross is `#VALUE!`; a defined name bound to a range intersects the same way; an array value
  collapses to its top-left element. The parser accepts `@x` (one primary operand: `@A1:A3*2` is
  `(@A1:A3)*2`) and `SINGLE(x)`; the printer emits `@x`; `FormulaStorage` maps `@x` ↔
  `_xlfn.SINGLE(x)` at the `<f>` boundary for every operand the parser accepts — a reference,
  name, call, literal, parenthesized expression or nested `@` (`@(A1:A3*2)` ↔
  `_xlfn.SINGLE(A1:A3*2)`, `@INDEX(@A1:A3,1)` ↔ `_xlfn.SINGLE(INDEX(_xlfn.SINGLE(A1:A3),1))`;
  `Table1[@Col]` and strings untouched) — and `xl lint`'s `xlfn-missing` reports a bare `@` in a
  file as the token it is (Excel repairs it away on open), beside any prefix-less calls.
  `ANCHORARRAY` (`x#`, the spill reference) followed in #655, below.
- **`x#` — the spill reference** (#655): Excel 365 stores `A1#` as `_xlfn.ANCHORARRAY(A1)`; the
  model keeps the formula-bar spelling. `ANCHORARRAY` joins the registry as a reference-returning
  function (typed `ArrayResult` like OFFSET): the value is the whole array the anchor cell's
  formula spills — the file's `<f t="array" ref>` span read through its cached cells when Excel
  wrote one, so a spill from a function xl does not evaluate (`SORTBY`, `TAKE`) still reads; else
  the anchor's formula evaluated as an array at its own position. A constant, a scalar formula or
  a spilled non-anchor cell is `#REF!`, as in Excel; so is a range before the `#`. The parser
  accepts `x#` on a cell reference or a defined name (qualified, anchored or external) and
  `ANCHORARRAY(x)`; the printer emits `x#`; `FormulaStorage` maps `x#` ↔ `_xlfn.ANCHORARRAY(x)`
  at every formula-text boundary, nesting under `@` (`@A1#` ↔
  `_xlfn.SINGLE(_xlfn.ANCHORARRAY(A1))`); `xl lint`'s `xlfn-missing` reports a bare `x#` as its
  own fact. Readers of a spill are dynamic-dependency cells (the static graph sees the anchor, not
  its extent) and recalculate last. 119 functions.
- **`RRI(nper, pv, fv)`** (#605): the equivalent interest rate for the growth of an investment —
  `(fv/pv)^(1/nper) - 1`, the CAGR idiom; `#NUM!` when nper ≤ 0, pv = 0 or the ratio is negative.
- **`xl lint` gains five raw-zip rules** (#460, #567), each folded identically by the DOM and
  `--stream` SAX scanners: `empty-inline-str` (a `t="inlineStr"`/`t="str"` cell with neither
  `<is>` nor `<v>` — openpyxl's `value=""`; one finding per part), `mc-ignorable-undeclared` (an
  `mc:Ignorable` prefix no ancestor declares, or an `ns0`-prefixed main-namespace root — the
  ElementTree re-serialization class), `dxf-id-out-of-range` (`dxfId`-family attributes past the
  actual `<dxf>` children of `xl/styles.xml`), `unreferenced-part` (a zip entry the rels closure
  from `_rels/.rels` never reaches; `.rels`, `[Content_Types].xml` and `[trash]/` excluded) and
  `shared-string-orphan` (`<si>` entries no `t="s"` cell references — count and first five
  indices, never the text — plus `t="s"` indices past the table). Documented carve-out: a
  surgical edit of a foreign shared-string book that replaces text leaves the old entry in
  `xl/sharedStrings.xml` (xl never prunes a preserved table), which `shared-string-orphan` now
  reports; `#460` item 5 (`_xlnm._FilterDatabase` vs `<autoFilter>`) and on-write SST compaction
  are follow-ups. `XmlUtil.nsMarkupCompatibility` added.
- **Sheet-scoped defined names outside the Edit algebra** (#462): `Workbook.withDefinedName(name,
  refersTo, scope: SheetName)` and `removeDefinedName(name, scope)` (`XLResult`; `SheetNotFound`
  with candidates; the sheet matched case-insensitively). `xl name add|rm` honour `-s` as the
  name's scope (`localSheetId`, following the sheet across reorders; a single-sheet book without
  `-s` still writes a workbook-scoped name; scoped output appends ` (scope: <Sheet>)`), so
  `_xlnm.Print_Area` / `_xlnm.Print_Titles` are authorable from the CLI:
  `xl -f in.xlsx -o out.xlsx -s Sheet1 name add _xlnm.Print_Area 'Sheet1!$A$1:$D$20'`; removing
  a scoped print name the read lifted into `PageSetup` clears that page-setup field too. Batch
  twins `define-name` (`name`, `refersTo`, `scope`) and `remove-name` (`name`, `scope`) —
  EditSchema's field shape; a `sheet` key is not a scope; `scope` names the sheet exactly as
  spelled, like `-s`; non-streamable; a changed binding recalculates its readers (see Fixed).
- **`@header` and `RowCodec.withHeaders`** (#614): a record field's header text when the sheet's
  header is not something an identifier can spell (`@header("Rev ($M)") rev: BigDecimal`).
  `RowCodec.headers` — the header row `putRowsWithHeader`/`putTable` write and `readRowsByHeader`
  matches, the field names by default — sits beside `fields`, which stay the names every
  `RowCodecError` carries. The annotation is read off the constructor (through type aliases) when
  the codec is derived; a non-literal argument, a blank, or two fields ending up with the same
  header is a compile error naming both fields. `codec.withHeaders(Map("rev" -> "Rev ($M)"))`
  is the total runtime twin (`InvalidArgument` on an unknown field, a blank or a duplicate) and
  layers on the annotation. Exported from `com.tjclp.xl` and the scripting prelude. Spell the
  given `RowCodec.derived[A].withHeaders(…)`, never `RowCodec[A].withHeaders(…)`.
- **`StructuralEditor.StructuralCachePolicy`** (#509): `Invalidate | PreserveUntouched |
  CarryForward`, with a `policy` overload of every `insertRows/deleteRows/insertColumns/
  deleteColumns` (+ `*Checked`); the `preserveUntouchedCaches: Boolean` signatures are unchanged
  and delegate (`true` → `PreserveUntouched`, `false` → `Invalidate`, byte-identical).
- **CLI: `XL_SPILL_DIR`** (#517) redirects the two-pass streaming writer's scratch file (the CSV
  import into a new workbook) away from `java.io.tmpdir`; read once per process at the CLI's
  write interpreter (an override of `ExcelIO.spillDir` that keeps the heap guard), trimmed,
  blank = default; a value that is not a path is a usage error (exit 2) naming the variable
  before a row is read, and a scratch file that cannot be created or filled fails the write as
  `IO_WRITE` naming the configured directory instead of `INTERNAL`. The library stays
  deterministic (no environment read in `ExcelIO`); a `--spill-dir` flag waits for the
  registry-driven CLI (#584). The dead `StreamingWriteCommands.importCsvStream` is removed.
- **Grammar-complete formula round-trip generator** (#653, item 4): `FormulaGrammarSpec`
  generates formula text over the grammar Excel writes — sheet qualifiers on both sides of the
  quoting boundary, external `[n]Name` qualifiers, refs and ranges in every spelling under every
  qualifier, error literals, defined names, the spill reference `x#`, `@` on every primary,
  escaped string literals, every registry function at every legal arity with any subset of slots
  left empty, `_xlfn.`/`_xlfn._xlws.` spellings, LET and a recursive mixer — and holds it to
  `parse ∘ print ∘ parse = parse`, print-as-fixpoint and byte-identity where the spelling is
  canonical; the grammar the parser rejects (3-D spans, array constants, structured references,
  union, intersection, LAMBDA) is pinned as total: a `Left` with a position, byte-identical
  ride-through at the `FormulaStorage` boundary, and a refusal from `FormulaOps.shift`/
  `renameSheet`. The weekly law-fuzz job runs `xl-evaluator.test` with a random seed.
- **Review-round API** (PR #659 review): `SccReport.verdict` and `RecalcResult.unconvergedVerdict`
  (#537); `DependencyGraph.QualifiedRef.gridKey` / `gridOrdering` (#482); `RowCodec.headerKey`
  (the normalised key header matching and the duplicate-header guards share, #614); `LintSeverity`
  and `Finding.severity`; `DefinedName` exported from `com.tjclp.xl` and the scripting prelude —
  the type of `wb.metadata.definedNames` and its companion (`DefinedName.PrintArea`,
  `PrintTitles`, `sameName`, the `matches` extension) resolve through `import com.tjclp.xl.{*,
  given}` / `com.tjclp.xl.scripting.{*, given}` alone, gated by `DefinedNamePreludeProbe` (#462,
  #538).

### Changed

- **`xl lint` gates on severity** (PR #659 review): every finding carries a tier — `repair` (Excel
  repairs or refuses the file, or a reader misreads a value) or `hygiene` (a valid file carrying
  dead weight, a privacy hazard or a compatibility smell: `unreferenced-part`, the orphan half of
  `shared-string-orphan`, the generated-prefix root of `mc-ignorable-undeclared`). Repair findings
  exit 1; hygiene findings are listed, tagged `(hygiene)`, counted in the header, published as
  `severity` in `--format json`, raise a `LINT_HYGIENE` warning and exit 0 — `lint --strict` (the
  global flag, before or after the verb) promotes them. `xl lint && send` therefore passes again
  on xl's own `put`/`clear`/`--stream put` of a shared-string book, whose orphaned entry the
  writer leaves behind by design. `Finding` gains `severity: LintSeverity` (defaulted to
  `Repair`); `LintSeverity` and `WarningCode.LINT_HYGIENE` added.
- **The skills are drop-in vendorable.** Installation moved out of both `SKILL.md` bodies into
  `plugin/skills/<skill>/reference/INSTALL.md` (the xl-cli page also carries the rasterizer
  install; the xl-scripting page adds the offline warm-cache recipe and the Scala-version rule),
  so a host that pre-installs `xl` or scala-cli loads no install text. Both `SKILL.md` files now
  tell the agent to read `reference/LOCAL.md` first when it exists — a file the upstream tree
  never contains, where a deployment puts the binary's path, its pre-warmed cache, output
  directories and house rules. A downstream copy of a skill directory is therefore the release
  tag's tree byte for byte plus that one local page; `plugin/README.md` states the contract. The
  release zips pick up `INSTALL.md` with the rest of `reference/`.
- **Breaking: unary minus binds tighter than `^`** (#578): `=-2^2` is 4, as in Excel (Microsoft's
  precedence table lists negation above exponentiation) — it was -4. `=-A1^2/2`, the Gaussian
  exponent, now carries Excel's sign; `=0-2^2` (binary subtraction) is still -4 and `=-(2^2)`
  keeps its grouping. The printer follows: a signed base prints flat (`-2^3`, `+2^3` — the former
  `(-2)^3` re-parses to the same tree and reprints flat) and a negated power keeps its parens
  (`-(2^3)`, `+(2^3)`).
- **Breaking: `sort --desc`, `Sheet.sort` and `SORT(…,-1)` keep blank keys last** (#596): Excel
  excludes blanks from the ordering and appends them in both directions; the CLI/library comparator
  treated a blank as the minimum and reversed it to the top, and the `SORT` function reversed its
  ascending result (blanks first, ties reversed). Both now flip only the comparison between two
  non-blank keys; ties keep their source order. Ascending is unchanged.
- **Breaking: `INDEX` is a reference-returning function, typed `ArrayResult`** like OFFSET and
  INDIRECT: `FunctionSpecs.index` is a `FunctionSpec[ArrayResult]` and `TExpr.index` returns
  `TExpr[ArrayResult]`. A 1×1 selection collapses to its value in scalar positions as before; a 0
  or empty position selects the whole row or column (`SUM(INDEX(A1:B2,,2))` is B1+B2,
  `INDEX(rng,0,0)` the whole array), spilling standalone and folding under aggregates — it was a
  `#REF!`. The two-argument form on a 2-D array selects the whole row (its first cell in a scalar
  position, the value it always returned there).
- **Breaking: `Fill.Pattern` carries `foreground: Option[Color]` and `background: Option[Color]`**
  (`None` = Excel's automatic colour) instead of two mandatory colours; wrap existing arguments in
  `Some(...)` or use the new `Fill.pattern(fg, bg, patternType)`. `PatternType.token`/`fromToken`
  expose the canonical ST_PatternType table (#566).
- **The StAX writer backend is xl-owned** (#649): `StaxSaxWriter` is a UTF-8 tag writer rather
  than the JDK `XMLStreamWriter`; bytes are unchanged except for the newly escaped attribute
  characters, and an empty element immediately followed by its parent's end tag now nests
  correctly. Data-validation prompt/error text is written with `&#10;`-style character references
  (Excel's and openpyxl's spelling) instead of the `_x000A_` Xstring escape; files written with
  the previous spelling still decode on read. **Breaking** for code that constructed the writer
  itself: `new StaxSaxWriter(xmlStreamWriter)` is gone (the constructor is private and no longer
  takes a `javax.xml.stream.XMLStreamWriter`); use `StaxSaxWriter.create(outputStream)`, which is
  unchanged. Writing an attribute or namespace declaration when no start tag is open is dropped
  rather than thrown (the JDK writer threw `IllegalStateException`); no xl emitter does this.
- **Breaking: `SccReport` gains `stalled: Boolean = false`; `IterativeCalc` gains
  `scheme: IterationScheme = IterationScheme.GaussSeidel`** (#537, #482) — constructors and named
  access compile unchanged thanks to the defaults, but positional pattern matches on the full
  constructor break: `case SccReport(members, converged, rounds, maxDelta)` and
  `case IterativeCalc(maxIter, maxChange, seed)` no longer compile ("wrong number of argument
  patterns") and need the new field, exactly as the #612 entry warned for `Comment`.
  Binary-incompatible for `xl-evaluator` consumers compiled against 0.22.x.
- **Within-cycle iteration is Gauss–Seidel by default** (#482): a cyclic component's members
  evaluate in `DependencyGraph.withinComponentOrder` (Kahn on the component's induced subgraph,
  cutting at the top-left remaining member — sheet name, then row, then column — when stuck; a
  pure function of the graph) and each value is published before the next member reads it — a
  sequential sweep with the latest values, Excel's iteration model, in Excel's documented
  left-to-right, top-to-bottom order (`A1 = B1+1`, `B1 = A1` reaches 100/100 after 100
  iterations in xl; the previous Jacobi round gave ~50/50). The sweep order is xl's graph order,
  not a calc chain read from the file, and has not been verified against Excel itself. The order
  is observable: round counts change, a non-convergent cycle keeps different last values, and
  convergent cycles reach the same fixpoint within `maxChange`, typically in fewer rounds; results
  stay deterministic and insertion-order independent. `IterativeCalc(…, scheme =
  IterationScheme.Jacobi)` reproduces the 0.13.0–0.22.x trajectories.
- **A cyclic member that fails every round stalls its component instead of burning `maxIter`**
  (#537): once a round consumes no randomness and replays the previous one exactly with a member
  still failing, the fixpoint stops and reports `SccReport.stalled = true` (`converged = false`,
  the member in `errors`);
  `RecalcResult.summary` and the CLI say "WARNING: iterative calculation stalled after N
  round(s): a cyclic member fails every round" when every unconverged component stalled. The
  CLI's `formatRecalcSummary` delegates to `RecalcResult.summary`.
- **Breaking: defined-name mutation is case-insensitive, like resolution and Excel** (#538):
  `Workbook.withDefinedName` / `removeDefinedName`, `Edit.DefineName` / `Edit.RemoveName` and
  `xl name add|rm` match the identifier with `String.equalsIgnoreCase` (`DefinedName.sameName`,
  the relation `DefinedNameIndex` hashes): a write replaces every same-scope spelling with one
  entry in the caller's spelling, a remove drops them all, and `NAME_NOT_FOUND` candidates are the
  names in that scope. Previously `withDefinedName("case", …)` beside `CASE` appended a shadowed
  duplicate the evaluator never saw. Print-name edits follow call order: a scoped
  `_xlnm.Print_Area` / `_xlnm.Print_Titles` write clears the corresponding PageSetup field, and
  a later `withPageSetup` edit overrides the earlier metadata entry (#462).
- **`--no-recalc` structural writes keep only the caches the edit provably left unchanged and mark
  the book `fullCalcOnLoad`** (#509, refs #468, #503, #507): `insert-rows`, `insert-cols`,
  `delete-rows` and `delete-cols` under `--no-recalc` keep a pre-edit `<v>` only where the
  formula's text, record kind and address are unchanged and it lies outside the edit's dirty cone
  (every reader of a moved or removed cell — point, range or resolvable defined name — and
  everything downstream across sheets, every dynamic reference, every reader the static graph
  cannot resolve); every other formula is written WITHOUT a `<v>`, and `workbook.xml` gets
  `<calcPr fullCalcOnLoad="1"/>`, overlaying the book's own calcPr (iterate triple, calcMode,
  calcId and unmodeled attributes survive). Excel recomputes the whole book on open. LibreOffice
  does **not** honor the marker at its shipped default ("never recalculate on load" for xlsx): it
  displays a present `<v>` and computes only uncached cells — which is why the dirty cone is
  withdrawn rather than carried (a first cut of this change carried every cache and LibreOffice
  displayed the pre-edit numbers; verified with `soffice --headless --convert-to csv`, now pinned by
  `LibreOfficeOracleSpec`, skipped when `soffice` is absent). Cache-only readers (openpyxl
  `data_only`, pandas, `xl view`) see a blank there, never a stale number. Summary:
  `Recalculation skipped (--no-recalc): N cached value(s) preserved, M withdrawn (the edit could
  have changed them; written without <v>); workbook marked for full recalculation on load
  (fullCalcOnLoad)`. Non-structural `--no-recalc` writes are unchanged and never set the marker.
  The library's `StructuralCachePolicy.CarryForward` (keep every pre-edit cache) remains available
  to embedders who control the reader; the CLI does not offer it.
- **Breaking: the formula model is canonical and `CellValue.formula` returns `XLResult[Formula]`**
  (#479): `fx"=…"`, the core `FormulaParser.parse` and
  `Sheet.putFormulaInheriting` store the bare expression (`fx"=SUM(A1:B10)"` is
  `CellValue.Formula("SUM(A1:B10)")`), the shape the OOXML readers, the CLI and the edit
  interpreter always produced — so an authored formula cell compares equal to its own read-back,
  and the test-side `WorkbookEquivalence` is strict again (undoing the #478 modulo-prefix
  weakening). `CellValue.canonicalFormulaText` is the single rule every entry shares (trim, one
  leading `=` off, trim — see the next entry). `CellValue.formula(text)` is total — it returns
  `XLResult[Formula]` (`Left(XLError.InvalidFormula)` for an empty expression) instead of a
  `Formula` that threw — so 0.22 code such as `sheet.put(ref"A1" -> CellValue.formula("=A1*2"))`
  fails to compile (`Found: XLResult[Formula], Required: CellValue`); migrate to `fx"=A1*2"`, to
  `CellValue.Formula("A1*2")`, or unwrap the result. `fx"="` fails to compile. A raw
  `CellValue.Formula("=…")` stays constructible and tolerated but is no longer the canonical shape:
  it no longer compares equal to its own read-back.
- **One canonical formula rule at every entry** (#479 follow-up, PR #659 review):
  `CellValue.canonicalFormulaText` is trim, one leading `=` off, trim — interior spaces, a leading
  `+` and an interior `=` stay — and every entry shares it: `fx` (all three paths), the core
  `FormulaParser.parse`, `CellValue.formula`, `Sheet.putFormulaInheriting` (a padded
  `" = B2 - B3 "` parses and stores as `B2 - B3` instead of failing), `Edit.PutFormula`, and
  `xl putf` / batch `putf` / `--stream putf`, which had their own strip. Before, the runtime `fx`
  path kept the `=` of `" =SUM(A1) "` (`<f> =SUM(A1) </f>`) while `Edit.PutFormula` stored
  `SUM(A1)`. A blank or padded lone `=` is empty: `fx"   "` and `fx" = "` fail to compile like
  `fx"="` (now pinned with `compileErrors`), and the runtime entries return `Left` naming the
  original text.
- **`CellValue.dataTable` keeps its scalar-cache invariant** (PR #659 review): a `Formula` offered
  as the cached value is dropped (the record is the cache-less record every writer would emit for
  it), restoring the check `CellValue.formula` still refuses with a `Left`; #479 had made the
  constructor total by bypassing that check.
- **Breaking: a record whose field names collide under `RowCodec.headerKey`** (`unitPrice` /
  `unit_price`, `rev` / `Rev`) **no longer derives a `RowCodec`**, even for positional `putRows` /
  `readRows` (#614, PR #659 review); rename a field or give one an `@header`. See Fixed.
- **`XlsxWriter.writeToBytes` heap** (#516 follow-up, PR #659 review): the array is sized from the
  source archive (exact for a clean book, returned without a copy) instead of a doubling
  `ByteArrayOutputStream` plus a final copy: ~1x the archive in transient heap for a clean book,
  ≤ ~2x edited, ≤ ~3x only for a fresh book or an outgrown estimate (was 2–3x for every write).
  The tmpdir-independence claim is pinned from a child JVM whose `java.io.tmpdir` does not exist.
- **Breaking (binary): `TableColumn` and `OoxmlTableColumn` gain defaulted fields**
  (`totalsRowLabel`, `totalsRowFunction`; `totalsRowFormula` on the OOXML column) — constructor
  calls compile unchanged, `case TableColumn(id, name)` extractor patterns need the new arity,
  binary-incompatible for 0.22.x consumers. `TableConversions.toOoxml(spec, id)` is kept as a
  two-argument overload (the wave's defaulted third parameter had removed the 0.22.x JVM method —
  `NoSuchMethodError`); `toOoxml(spec, id, source)` no longer has a default.
- **Breaking: `totalsRowCount` is authoritative on read** (`OoxmlTable.fromXml` /
  `TableConversions.fromOoxml`): a part carrying `totalsRowShown="1"` and no count — Excel's
  hidden-totals form, and xl ≤ 0.22's own output for a totals table — now reads as no totals row,
  matching what Excel displays.
- **Breaking for `--json` consumers of `sheets`, `names` and `functions`: `data` is always a JSON
  object** (#618): a listing verb keys its array by the noun — `sheets --json` →
  `{"sheets": [...]}` (also `--stats` and `--stream`), `names --json` → `{"names": [...]}`,
  `functions --json` → `{"functions": [...]}`. 0.20.0–0.22.0 printed bare arrays; migrate jq
  paths `.data[]` → `.data.sheets[]` / `.data.names[]` / `.data.functions[]`. `sheets`' elements
  are built by the same function as `describe --json`'s `data.sheets` (and `names`' as its
  `definedNames`), so the two verbs cannot drift; the envelope schema types `data` as
  `object | null`. The xl-agent grader and the CI/release smoke read the new paths.

### Fixed

- **Defined-name edits refresh affected formula caches** (#659 review): the batch `define-name` /
  `remove-name` AND the verbs `xl name add` / `xl name rm` share one write tail — readers are
  invalidated through aliases, named ranges, local shadows and cross-sheet references, then their
  dependent cone is recalculated; the verbs print the batch op's `Recalculated N formula(s)` line
  and honour `--no-recalc` (every cache kept, the note printed) and `--strict` (exit 1 on
  recalculation errors; `xl schema` lists exit 1 for both). A file written by `name add|rm` no
  longer caches a value its own name table contradicts. Unrelated caches stay intact; a reader
  `name rm` leaves unevaluable is left uncached and reported.
- **`xl schema` publishes the batch twins of `name add` / `name rm`** (#659 review): `batchTwin`
  is `define-name` / `remove-name` (was `null`); SchemaSpec now checks the twin relation in both
  directions so an op's `cliVerb` can no longer point at a verb that disowns it.
- **Batch `scope` names the sheet exactly as spelled** (#659 review): `define-name` /
  `remove-name` refuse a case variant of a sheet name with the same `SHEET_NOT_FOUND` text and
  did-you-mean candidates as `-s` and every op's `sheet` key, instead of matching it
  case-insensitively — one rule for every sheet key in the CLI.
- **Iterative stall detection observes RNG consumption** (#659 review): repeated `RANDBETWEEN`
  values or rounded `RAND` values no longer terminate a recoverable cycle. Tracking attempted
  draws also covers names, dynamic references and a custom RNG that throws.
- **Later PageSetup edits override earlier scoped print names** (#659 review), for both print
  areas and repeated rows on both XML backends. The reverse edit order remains supported.
- **Cycle members are ordered on the grid, never on the A1 text** (#482, PR #659 review): the
  Gauss–Seidel cut, component listings (`SccReport.members`, `DependencyGraph.Scc`) and the
  data-table seeder keyed on the A1 string, so `"A10" < "A2"` and `"AA1" < "B1"` swept row 10
  before row 2 and column AA before column B — isomorphic models kept different values by the
  digit count of a row number (A2 = A10+1, A10 = A2 gave 100/99; A2/A9 gave 100/100). Every
  positional order is now `QualifiedRef.gridKey` (sheet name, row, column —
  `QualifiedGraph.byPosition`, the order every CLI listing already used); member listings of
  components spanning those boundaries change accordingly, and a seeded-RNG Jacobi draw order
  follows the listing.
- **One iterative verdict for the summary and `--strict`** (#537, PR #659 review): the `--strict`
  reason said "exhausted N round(s)" for a cycle that STALLED, under a summary saying "stalled",
  and the summary's stall count was the longest run of ANY component, converged ones included.
  `RecalcResult.unconvergedVerdict` is the single string both carry — `exhausted <budget> round(s)
  without converging (last values kept)` when any component exhausted, else `stalled after <round>
  round(s): a cyclic member fails every round` from the stalled components' own rounds (`2–5` when
  they differ); `SccReport.verdict` renders each component's own count.
- **Excel 4.0 macro sheets are a lint sheet kind** (PR #659 review): a `<sheet>` whose
  relationship is `xlMacrosheet` (`xl/macrosheets/sheetN.xml`, root `<xm:macrosheet>`) is scanned
  like a worksheet in both modes — its `t="s"` cells feed the shared-string union (no false
  `shared-string-orphan`), its child order is checked against CT_Macrosheet, and the rel is no
  longer reported as `wrong-rel-type` on a file Excel writes itself. `XmlUtil.relTypeMacrosheet`
  added.
- **The `ns0`-prefixed-root lint no longer claims Excel opens the part blank** (PR #659 review):
  Excel and LibreOffice open a namespace-correct prefixed root with every cell intact (verified);
  the finding, its scaladoc, `lint --help` and `docs/reference/cli.md` now describe it as the
  signature of the ElementTree round-trip that strips `mc:Ignorable` declarations and a spelling
  prefix-naive tooling misreads, at severity `hygiene`. The undeclared-`mc:Ignorable` half keeps
  its blank-tab wording and its `repair` tier.
- **Lint's dxfId probes run only on dxf-bearing elements** (PR #659 review): both scanners look
  for the seven `dxfId`-family attributes on `cfRule`, `sortCondition`, `table` and `tableColumn`
  alone, so the `<row>/<c>/<v>/<f>` path of a million-row `--stream lint` does no attribute
  lookups for the rule (~10% of raw SAX time before). A `dxfId` on a cell is not a finding.
- **Render: non-text that does not fit is `####` under every alignment, empty neighbour or not**
  (#500, #502, #459, PR #659 review): a number, date, logical or error that does not fit its
  column renders `####` inside that column — Excel never lets non-text overflow. A centred
  `#DIV/0!` or `TRUE` was drawn across the empty cell to its right and a left/centre-aligned
  number bled into it; only text spills now.
- **Render: each cell's style and content are resolved once** (PR #659 review): `ResolvedCell`
  carries the resolution through every overflow, alignment, hash and text decision instead of
  re-formatting the value and re-parsing a Custom format code up to five times per rendered cell;
  output bytes unchanged.
- **`RowCodec` duplicate-header guards use the matcher's key** (#614, PR #659 review): the
  compile-time check for `derives` and the runtime check for `withHeaders` now key on
  `RowCodec.headerKey` (case, whitespace, `_` and `-` ignored), the key `readRowsByHeader` matches
  by, so `@header("Unit Price")` beside `unit_price`, or `rev` beside `Rev`, is refused naming
  both fields and headers instead of silently binding two fields to one column; `TableSpec.create`
  (hence `putTable`) refuses column names that differ only by case, as Excel does for structured
  references.
- **`NOT (A1)^2` with whitespace before the paren is the function call** (#653 follow-up, PR #659
  review): the GH-653 fix reclassified only `NOT(` as a call; `NOT (`, `NOT  (` and `-NOT (` still
  took the lenient paren-less keyword path, so a postfix after the closing paren bound inside
  (`NOT (A1)^2` evaluated `FALSE` where Excel gives `0`) and every drag, shift or rename reprinted
  the text as `NOT(A1^2)`. Whitespace between `NOT` and its paren now selects the call, as
  `SUM (A1)` already did for every other function; `NOT (A1)#` is rejected like `NOT(A1)#`. The
  grammar generator now spells every registry function with whitespace before the paren too.
- **Table parts keep their source numbers** (#557, PR #659 review): the writer renumbered every
  `xl/tables/tableN.xml` by sheet order on each write while an untouched sibling sheet's rels rode
  verbatim naming the old number, so a book whose parts were numbered out of sheet order (Excel
  numbers them in creation order) came out with two sheets pointing at one table and the other
  orphaned (`unreferenced-part`, Excel repair). A table the source holds now keeps its part number;
  only new tables are numbered, past the highest in use; `[Content_Types].xml` registers the
  emitted numbers and drops a vanished table's Override.
- **Totals rows survive a write** (#595 follow-up, PR #659 review): a table with a totals row was
  written with only `totalsRowShown="1"` (the "ever shown" flag), no `totalsRowCount`, no column
  `totalsRowLabel`/`totalsRowFunction`, and an autoFilter spanning the totals row — Excel showed no
  totals row. xl now writes `totalsRowCount="1"`, the column totals attributes (and
  `<totalsRowFormula>` for `custom`), and the autoFilter over header + data rows, as Excel does;
  `TableColumn` gains `totalsRowLabel` and `totalsRowFunction` (`TotalsRowFunction`). Reading
  follows Excel too: `totalsRowShown="1"` without a count is a table whose totals row is hidden.
- **`--stream style` theme colours** (#566 follow-up, #448, PR #659 review): the streaming style
  codec wrote theme colours by enum ordinal, so `theme:dark1` landed as `theme="0"` (Light1) and
  Dark2/Light2 swapped; it now shares the DOM writer's index mapping and tint form (a zero tint is
  omitted).
- **`render --rasterizer resvg` honours `XL_SPILL_DIR`** (#517 follow-up, PR #659 review): resvg's
  scratch SVG lands in the spill directory when set (else `java.io.tmpdir`); a directory that
  cannot take it fails the render as `IO_WRITE` with a hint naming the directory and the lever,
  not `INTERNAL` with a bare path. `docs/reference/cli.md` no longer claims every other write
  avoids `java.io.tmpdir`.

- **`ROWS` and `COLUMNS` count any array** (#655): `ROWS(A1#)`, `ROWS(SEQUENCE(3))` and
  `COLUMNS(A1:C1*2)` count the array's rows or columns, as in Excel; a scalar argument is 1. Only a
  literal range was accepted ("requires a range argument").
- **`FILTER` accepts an array-valued `include`** (#580): `=FILTER(B1:B3,B1:B3>1)`,
  `=SUM(FILTER(B1:B3,A1:A3<>"a"))` and `(A1:A3="x")*(B1:B3>0)` were "expected range" at parse
  time — only a range of precomputed flags was accepted. The include is now a range, a single
  cell or any array-valued expression, evaluated elementwise like SUMPRODUCT's; a one-row include
  as wide as the array filters columns; a shape matching neither rows nor columns is `#VALUE!` (it
  used to truncate silently). **Breaking** for code building the call programmatically:
  `FunctionSpecsBase.FilterArgs`' second member is an `ArgSpec.SumProductArg` (range or
  expression), no longer a bare `TExpr.RangeLocation`.
- **Rewriting a sheet that carries a table together with a legacy comment, printer settings or
  foreign (openpyxl / Excel) sheet rels no longer re-points `<tablePart r:id>`** (or a generated
  `<legacyDrawing r:id>`) to an id the preserved `.rels` part does not carry (#557): the writer
  plans the sheet rels before emitting the worksheet, reuses a preserved table rel whose target
  is the emitted part, drops stale ones and allocates fresh ids past the highest numeric id, so
  `xl lint` stays free of `unresolved-rel-id`/`wrong-rel-type` and Excel no longer repairs the
  file.
- **Table parts are deterministic** (#595): `xr:uid` / autoFilter `xr:uid` / column `xr3:uid`
  ride through from the source file's part (matched by table name) and are omitted on a fresh
  table instead of a random UUID per write, so two writes of one workbook are byte-identical and
  an Excel-authored table keeps its uids; `putTable` enables the table's autoFilter (filter
  buttons), matching Excel's Format as Table.
- **The writer's CF / data-validation / defined-name clean gates are storage-form aware** (#593):
  a bare post-2007 call (`IFS(`, `XLOOKUP(`, …) in a third-party file is healed to Excel's
  `_xlfn.` form by any in-memory write that regenerates the worksheet (CF/DV) or `workbook.xml`
  (names — every non-clean write), including an identical re-author; Excel-authored parts stay
  byte-identical. The `xlfn-missing` finding, the `xl lint` help, `docs/reference/cli.md` and
  `docs/LIMITATIONS.md` state the condition and its residuals (unmodeled preserved rules, x14
  `<xm:f>`, untouched worksheets, `--stream` writes).
- **Non-solid pattern fills survive read and write** (#566): `StyleParser` no longer collapses a
  texture whose `fgColor` or `bgColor` is absent, `auto="1"` or Excel's system index 64/65 to no
  fill, both serializers emit only the colour children a texture carries, a source table's bare
  `gray125` deduplicates against the writer's placeholder, and `--stream style` keeps textures
  instead of rewriting them as solid with lowercased tokens.
- **Attribute values containing TAB/LF/CR are written as `&#9;`/`&#10;`/`&#13;` on both XML
  backends** (#649), so data-validation prompts and errors (typed, Preserved and through
  `--stream put/putf/style`), defined-name comments and table column headers with line breaks
  round-trip instead of coming back as spaces.
- **The in-memory reader no longer fails the whole workbook on a childless `<c t="inlineStr"/>`
  / `<c t="str"/>`** (openpyxl's `value=""`) (#460): the cell reads as blank with its style index
  kept, matching Excel, openpyxl and xl's streaming readers; an `<is/>` without text reads as the
  empty string on both paths.
- **Render overflow decisions follow the formatted content, not the raw value** (#500, #501,
  #502): `RenderUtils.renderedContent(value, numFmt)` resolves the kind (`Numeric | Text | Bool |
  Error | Empty`) and text a cell actually draws, and the `####` gate, General alignment and
  overflow colspan all read it. Logicals and error values that do not fit render `####` instead
  of clipping, and errors are centred like logicals under General alignment (#500); a number or
  date under a text-only format (`@`, or a custom code with no numeric section —
  `FormatCodeParser.isTextOnly`) lays out as text: left-aligned, overflowing, never hashed (#501);
  overflow spans are sized from the formatted text, so a rounding format no longer claims empty
  neighbours and a widening one (`$1,234.50`, `#DIV/0!`) gets the span it needs (#502).
  `RenderUtils.alignmentFor(kind)` / `resolveHAlign(style, content)` are the single alignment
  resolution for both renderers. #505 (the Batik/AWT measurement gap) stays open.
- **`XlsxWriter.writeToBytes` serialises in memory** (#516) instead of round-tripping through a
  scratch file in `java.io.tmpdir`; a new `writeToBytes(workbook, config: WriterConfig)` overload
  honours a custom configuration, and `copyVerbatim` targets a stream as well as a file, so a
  clean read-back workbook still yields its source bytes verbatim.
- **Parser and printer defects the grammar generator exposed** (#653): a leading-dot fraction
  (`=.5`, `=A1+.5`) was rejected as `Invalid number ''` and now parses (reprinting as `0.5`);
  `NOT(` took the lenient keyword path so `=NOT(A1)%` read as `NOT(A1%)` — it is now the function
  call; `=YEARFRAC(A1, B1, 0)` dropped its explicit basis on every reprint, drag, insert and
  rename; a `"` inside a quoted sheet name (`'Q1 "Final"'!A1`) broke `FormulaOps.mentionsSheet`
  and let a rename leave the reference stale.
- `EditSchema`'s `remove-name` named its CLI twin `name remove`; the verb is `name rm` (#462).

### Performance

- **Shared-string lint accumulation is linear in distinct indices** (#659 review): both scanners
  build one bit set per sheet and publish an immutable snapshot, avoiding a backing-array copy
  per cell. A streaming lint probe with 200k distinct strings allocated 229 MB versus 2.74 GB
  before the fix (about 92% less cumulative allocation).

- **Iterative recalculation** (#537): each cycle member's formula is parsed once per fixpoint and
  its `TExpr` evaluated per round (previously re-parsed every round); the generation
  `AggregateMemo` serves every acyclic segment of the iterative condensation walk (previously
  disabled for the whole walk) with a fresh memo per round inside a fixpoint;
  `DependencyGraph.dynamicCells` parses each name definition once per distinct text, dedups
  case-variant names under the resolution relation and classifies sheet-independent names once
  for the workbook instead of once per sheet — linear in the names, not sheets × names (40 sheets
  × 5,000 names: 2.27 s → 0.6 s). The non-iterative path is unchanged.

## [0.22.0] - 2026-09-08

The 0.21.0 dogfood's follow-through, four PRs (#646, #647, #648, #650): named cell styles, the
recent-colours palette and the styles `extLst` survive every write and `"` is written verbatim in
element text (#610, #611); an unbounded `--stream view` streams in constant memory, every verb
declares what `--stream` does to it in `xl schema`, and the shared-string table is parsed once per
run (#635, #638, #640). Formula semantics follow Excel: a structural delete writes `#REF!` for the
deleted reference alone, `COUNT`/`COUNTA` treat error arguments as Excel does, the seven modern
error values and `ERROR.TYPE` join `CellError`, `SUMIF`/`AVERAGEIF` size `sum_range` to `range`, a
reference dragged off the grid raises `OFF_GRID_REF`, and AutoFit measures cached values, never
formula text (#628–#631, #613). The CLI contract is tidied — `INVALID_ARGUMENT` and
`NAME_NOT_FOUND`, help on stdout, one diagnostic for a missing input, `diff` sees caches, the
`filter`/`stats` shapes, `Excel.readSheet` as an `XLResult` with `SheetNotFound` candidates
everywhere, `xl-agent` traces carrying the sandbox exit code (#607, #615, #617, #619–#622, #626,
#639, #641, #644). Twelve entries are led with **Breaking:** — each a behaviour fix toward Excel or
the contract, and each states the old behaviour beside the new.

### Added

- **`XLError.NameNotFound(name, available)` / `NAME_NOT_FOUND`** (#626): a defined name that does
  not exist is a typed error, exit 3, carrying every defined name — the nearest become the
  `did you mean` candidates by the same edit-distance rule as `SHEET_NOT_FOUND`, the message lists
  them all, and the hint points at `xl -f <file> names`. Raised by `xl name rm`, by
  `Edit.RemoveName` (so a batch position rides on the `EditFailed` that wraps it) and registered in
  `xl schema --json` and `generated/error-codes.md`. `name rm Nope` used to be `OTHER`.
- **`XLError.InvalidArgument(op, reason)` / `INVALID_ARGUMENT`** (#617): every `Edit.validate`
  refusal that needed no workbook — a column width past 255, a row height past 409, an empty style
  merge, a count below one, `clear` with nothing to clear, an empty hyperlink target, a conditional
  format with no range or rule, `move-sheet` with no or two positions, an empty defined name, a
  negative font size or indent, an outline level outside 1-7, a zoom outside 10-400 — is this
  typed error instead of `XLError.Other`, so a script or the envelope can branch on the code, and
  `EditFailed` supplies `opIndex`. The CLI verbs and batch ops report the same code: `group-rows
  --level 9`, `sheet-view --zoom 5`, `page-setup`, `tab-color`, `autofilter`, `header-footer` and
  their flag-grammar refusals (`GroupingOps`/`AppearanceOps` now return the domain error instead
  of prose the handlers re-wrapped as `OTHER`), and `col --width 300` / `row --height 500` / batch
  `colwidth`/`rowheight` are refused by the guard `Edit.validate` uses
  (`SheetEdits.validateColumnWidth`/`validateRowHeight`) where they used to write a width Excel
  repairs. Messages read `<op>: <reason>`; the outline-level and zoom texts changed from `Outline
  level must be 1-7, got: 9` / `Zoom scale must be 10-400, got: 5` to `outline: level must be 1-7,
  got: 9` / `sheet-view: zoom scale must be 10-400, got: 5`.
- **Breaking: `diff` compares cached values** (#607): a formula cell whose text is unchanged but
  whose cached value differs, or is present on one side only, is a difference of kind `cache` —
  what a recalculation, a `--no-recalc` edit or a cache-stripping writer produces, and what a
  workbook that lost 273 caches was invisibly missing. Two books whose formulas agree but whose
  caches do not now exit 1 (`DIFFERENCES_FOUND`) where they exited 0; pass `--formulas-only` for
  the old verdict. Every changed cell now carries `kind`: `value`,
  `formula`, `cache` or `style` (`styleChanged` is kept beside it); markdown renders a cache change
  as `B4: =SUM(B1:B3) cached 42.5 -> 43.5 [cache]` (`(none)` for a missing cache).
  `--formulas-only` keeps the text-only comparison. Goldens: `diff-changed*` gain `B4`'s cache
  change, `diff-*-json` the `kind` field.
- **`--help` is a result** (#620): `xl --help` and `xl <verb> --help` print to stdout, exit 0 —
  `xl put --help | head` works and an agent capturing stdout sees it — and under `--json` yield the
  `ok: true` envelope with the text as `data.usage` (`xl --json --help` included; decline used to
  refuse the flag order). Help went to stderr before.
- **`stats` and `view` accept whole-column and whole-row spans** (#641): `stats AM:AM`,
  `stats B:D`, `view 3:3`, bare or sheet-qualified (`'Q1 Data'!B:B`), are clamped to the sheet's
  used range on the open axis — the used rows of a column span, the used columns of a row span —
  so they fold or render what the sheet holds (`totalRows` counts the used rows), never the
  1,048,576-row axis, under both engines; `stats` labels the result as spelled (`"range": "B:B"`),
  `view`'s JSON `range` is the window rendered, as for every range. They used to be
  `INVALID_REFERENCE: missing row digits`.
- **Breaking: `stats` over a range with no numbers is a result, exit 0** (#641): `count: 0, sum:
  0.00, min: n/a, max: n/a, mean: n/a` (`null` for the three in JSON) with a new
  `NO_NUMERIC_VALUES` warning out of band, as `search` and `filter` treat an empty result. It used
  to fail `OTHER`, exit 3 — a script that branched on that exit now reads `count` (or the warning).
- **`filter --format json` carries the match total** (#639): `matched`, `shown`, `truncated` and
  `limit` (`null` under `--limit 0`) beside `rows`, as `view` carries `totalRows`/`truncated` and
  `search` `count`/`total`; `--format csv` raises the same `TRUNCATED` warning `view --format csv`
  does when `--limit` clipped the rows (stderr, or `warnings[]` under `--json`), so stdout stays
  parseable; markdown keeps its `Matched N row(s); showing first M (--limit).` footer.
- **`xl-agent` traces record the sandbox exit status** (#622): `ToolResult.exitCode` carries the
  bash tool's `return_code` instead of `null`, so error-recovery statistics (how many `USAGE`
  errors, how many turns to recover) need no stdout regex; `UnifiedRunner --help` names the real
  `--output` default, `results/<timestamp>/`.
- **Library: the shared-string table as a value** (#640): `ExcelIO.loadSharedStrings(path, config)`
  parses `xl/sharedStrings.xml` once through the streaming reader's SAX parser under the reader's
  ZIP-bomb limits (`ReaderConfig.maxUncompressedSize`, `maxCompressionRatio`; a breach is an
  `XLException` carrying `SecurityError`), and `readSheetStream`, `readSheetStreamRange` and
  `streamCellDetails` gain overloads that take a loaded table, so several reads of one file parse
  it once. `streamCellDetails` without one now parses the table with the SAX reader the row streams
  use (it parsed a DOM before, three times the memory of the table).
- **`xl schema` says what `--stream` does to every verb** (#638): each verb of `xl schema --json`
  carries `stream` (`o1` — constant memory; `backend` — accepted, the workbook is loaded and only
  the write goes through the streaming writer; `refused` — `UNSUPPORTED_IN_STREAM`, exit 2, before
  any read) and `refusedWith` (an `o1` verb's own flags the flag still refuses once parsed:
  `view --eval` and its styled formats, `sheets --stats`, `describe --full`, `put --csv`, `--strict`
  on the streamed writes); the text table gains a STREAM column and
  `docs/reference/generated/cli-verbs.md` the two columns.
- **`OFF_GRID_REF` warning** (#628): a `putf` range drag, a batch `putf … from`, `fill`, `copy`
  or a streaming batch drag that writes `#REF!` for a reference the shift carried off the grid
  (before row 1 or column A, past XFD1048576) now says so — `Warning[OFF_GRID_REF]: 2 formulas
  gained #REF! for a reference dragged off the grid: Data!Z1 (A2), Data!Z2 (A1) …` on stderr, in
  `warnings[]` under `--json`, located at the first such cell — and `--strict` fails on it
  (`STRICT FAILURE (--strict): 2 formulas gained #REF! for a reference dragged off the grid`); the
  streaming batch, which has no `--strict` (`--stream --strict` is `UNSUPPORTED_IN_STREAM`), warns
  with `drop --stream to gate on it with --strict`.
  Excel writes the `#REF!` silently and so did xl: `copy Z13 AB1` producing
  `=COUNTIF($A:$A,#REF!)` exited 0 with "Recalculated 4 formulas (4 error values)" because a
  `#REF!` is a successful evaluation of an error value, not an evaluation failure. The shifter
  reports which references it voided (`FormulaShifter.shiftReporting` /
  `shiftStructuralReporting`, `FormulaOps.shiftReporting`, `FormulaSupport.shiftReporting` with
  `Sheet.fillReporting` / `copyRangeReporting` returning `OffGridRef`s in xl-core), so a `#REF!` the
  author typed is never mistaken for one. The code is in `xl schema --json` and
  `generated/error-codes.md`.
- **Breaking: Excel 365 books with a `#SPILL!`/`#CALC!` cell open; the modern error values and
  `ERROR.TYPE`** (#630): the DOM reader REFUSED any workbook containing a `t="e"` cell whose value
  was not one of the classic seven — `IO_READ: Unknown error: #SPILL!` for a dynamic-array book, the
  same for `#CALC!`, `#FIELD!`, `#CONNECT!`, `#BLOCKED!`, `#UNKNOWN!` and `#GETTING_DATA` — and the
  three streaming readers, with their own hard-coded table of seven, read such a cell as empty.
  `CellError` now models all fourteen (new enum cases: an exhaustive `match` over `CellError`
  downstream needs the seven arms); they parse as formula literals (case-insensitively,
  `#GETTING_DATA` matched whole), print, evaluate to the error they name and round-trip through the
  writer and every reader; `CellError.parse` is case-insensitive. `ERROR.TYPE(error_val)` joins the
  registry with Microsoft's numbers (`#NULL!` 1 … `#N/A` 7, `#GETTING_DATA` 8, `#SPILL!` 9,
  `#CONNECT!` 10, `#BLOCKED!` 11, `#UNKNOWN!` 12, `#FIELD!` 13, `#CALC!` 14; `#N/A` for a
  non-error), also exposed as `CellError.errorTypeNumber`.
- **Breaking: a single cell in a range slot** (#631): `SUMIF(A1:A10, ">0", C1)`,
  `COUNTIF(A1, "x")`, `VLOOKUP(x, A1, 1)` parse — Excel accepts a cell wherever a range is expected
  and reads it as the 1×1 range it addresses; xl refused with
  `InvalidArguments(SUMIF,0,range,1 arguments)`. The new `RangeForm.Cell` (a fourth enum case, like
  #612's `RangeForm` itself: an exhaustive `match` over `RangeForm` needs the arm) keeps the
  spelling, so the formula prints back as `C1`, never `C1:C1`, and drags like the cell it is.

### Changed

- **Breaking:** `--stream sheets --stats` is refused (`UNSUPPORTED_IN_STREAM`, exit 2) before any
  read, as `describe --full` is (#638). In 0.21.0 the flag was accepted and the verb loaded the
  workbook — it worked on a book within `--max-size` and failed above it with `IO_READ`; a script
  that relied on the small-book case must drop `--stream` or `--stats`.
- **Breaking:** the reader's size limit is `SECURITY_ERROR`, no longer `IO_READ` (#638): exit 3
  either way, but the code, the message (`Security error: Total uncompressed size … exceeds limit`,
  as before), the hint (`re-run with --max-size 0 or --stream`) and the file in `error.location`
  now say what happened. `MemoryGuard.excel` keeps the reader's typed `SecurityError` instead of
  flattening it into the `Failed to read XLSX` text.
- **Breaking:** `view --limit -1` — and `--offset`/`--max-cols` below 0 — is a `USAGE` error (exit
  2) before any read (#635); `-1` used to read as "no limit" and render everything.
- **Breaking:** under `--stream`, `--max-size` (default 100 MB, `0` unlimited) bounds the
  shared-string table, the one part a streaming read holds in memory (#640): a table past it is
  `SECURITY_ERROR` with the hint that the flag bounds this part, where it was read without limit.
- `--stream names` runs (the verb reads `workbook.xml` alone, GH-638) and `--stream lint` runs the
  SAX lint (`WorkbookLint.lintStream`, the same findings); both used to be `USAGE: Unexpected
  argument`. `xl --help` lists `--stream` for `names`, `lint` and the standalone `batch` forms
  (accepted and inert on a dry run); `xl schema`'s NEEDS column shows `--stream` for `names` and
  `lint`.
- A streamed table that fails after its first byte (a worksheet the parser rejects mid-sheet)
  stops the output where it is and reports on stderr with exit 3; under `--json` the envelope on
  stdout is left unterminated — the exit code and stderr carry the failure. Nothing is written
  before the first row has been read, so a failure before it is the ordinary failure with its
  envelope. A reader that closes stdout while rows stream (`xl … | head`) ends the run quietly with
  exit 0, as a tool killed by SIGPIPE would; a stdout that fails otherwise (no space, an I/O error)
  is `IO_WRITE`, exit 3 — the streamed bytes go through a stream of our own on the descriptor, so
  the two are told apart.

### Fixed

- **`--stream view --limit 0` streams** (#635): the three table formats are written row by row
  from either source. `view`'s csv, json and markdown are now a `Payload.Streamed` — the lines
  before the rows, one line per row as the reader produces it, the lines after — and the runner
  writes them 256 fragments at a time, in text mode and inside the `--json` envelope, where the JSON
  document is spliced element by element in `ujson`'s layout and a text table's `data.text` is
  escaped line by line as `ujson` escapes one string; the bytes are those of the gathered table (a
  property law holds every generated window in both modes, and every existing `view` golden passes
  unchanged). Markdown, and csv under `--skip-empty`, read the window twice — once for the column
  widths and the empty columns (O(columns) memory), once to render — instead of holding it. Nothing
  is ever gathered. On the 1,000,000 × 41 dogfood book `--stream view --limit 0 --format csv | head
  -c 1000` answers in 1.4 s and the full dump completes in a 384 MB heap where it ran for 57 minutes
  and 13.8 GB and printed nothing.
- **Every verb's `--stream` answer comes from one table** (#638): `Cli.run` refuses from the verb
  table before the parser runs, so `--stream diff`, `eval`, `evala`, `audit`, `deps`, `new`,
  `functions`, `rasterizers` and `schema` all say `<verb> is not supported with --stream
  (<reason>)` with the in-memory alternative as the hint, where `names` and `lint` answered
  `USAGE: Unexpected argument`; `--stream <verb> --help` still prints the verb's help.
- **Streaming `cell` shares the shared-string table** (#640): the streaming source parses
  `workbook.xml`, `styles.xml` and `sharedStrings.xml` at most once per run (memoised) and hands the
  table to every read — the row streams, the second pass of a markdown table, the header row of
  `--header-row`, and `cell`, which used to parse the table again through a DOM (`cell B2` on the
  dogfood book cost 3.4 s and 880 MB against `view B2:B2`'s 1.1 s and 300 MB; it now costs the
  same as `view`).
- **A worksheet the streaming parser rejects is `IO_READ`** (#635): `Parse error at worksheet
  '<sheet>': <message> (line L, column C)` with the file and sheet in `error.location`, as the
  loaded reader reports the part; it was `INTERNAL` with the parser's bare message.
- **A positional workbook path gets the right hint** (#619): `xl view input.xlsx A1:B4` — how 8 of
  9 benchmark cases opened — is still `USAGE`, exit 2, but the hint now reads `did you mean -f
  input.xlsx? xl takes the file as -f/--file; the positional argument is the range or verb
  argument` instead of pointing at `--help`. Fires only when no `-f`/`--file` was given, the verb
  does not take a file of its own (`new`, `lint`) and a non-flag token ends in a workbook
  extension.
- **One diagnostic for a missing input** (#621): every verb — the in-memory reads and writes,
  `lint`, `diff`, and the `--stream` reads and writes (`put`, `putf`, `style`, `batch`) — reports a
  file that does not exist as `No such file: <path>`, `code: IO_READ`, with the hint `check the
  path; the previous write may have failed` and the path in `error.location`. The message was
  `Failed to read XLSX: IO error: Failed to read XLSX: <path>` with `hint: null` (or `IO error:
  Failed to open file: …` from the metadata and lint openers): `XlsxReader`,
  `WorkbookMetadataReader` and `WorkbookLint` now name the cause alone (`no such file: <path>`, or
  the exception's own message — `IOError.message` supplies the one `IO error: ` prefix), and
  `ExcelIO.read`/`readMetadata`/`readDimension` and the CLI's guarded reader raise the
  `XLException` the documentation always promised instead of re-prefixing the error's message.
  Any other failure while opening an input keeps the library's text; a defect stays `INTERNAL`.
- **`Workbook.apply`/`update`/`remove`/`delete`/`rename`/`setSheetState` name the candidates**
  (#615): their `SheetNotFound` carries the workbook's sheet names, so `orExit(wb("Sumary"))`
  prints `did you mean: Summary` like `Excel.readSheet` and `xl -s` do (the six sites used to build
  it without `available`); `Edit`'s own lookups (`add-sheet --after`, `copy-sheet`, `move-sheet`,
  every sheet-scoped edit) do the same.
- **Breaking: `Excel.readSheet(path, name)` returns `XLResult[Sheet]`** (#615) like the rest of the
  sync surface, so `orExit(Excel.readSheet(path, name))` is the documented script shape: a missing
  sheet is `Left(SheetNotFound(name, available))`, a missing, corrupt or over-limit file `Left` of
  the reader's `IOError`/`ParseError`/`SecurityError`. 0.21.0 returned `Sheet` and threw
  `XLException`; add `.unsafe` or `orExit(...)` to a 0.21.0 call site.
- **Breaking: `filter --limit 0` means no limit** (#639), as it does for `view` and `search`; it
  used to show no rows and report the count alone. `filter --format json` is now one document
  (`{matched, shown, truncated, limit, rows}`) where it was the bare `rows` array — under `--json`
  read `.data.rows` instead of `.data`.
- **Markdown row labels line up past row 9** (#641): the label column is as wide as the widest row
  number in the window (`| 10 |` under `| 9  |`), in both engines; it was hard-wired to two
  characters, so `| 10|` drifted.
- **`rename-sheet` refusals keep the sentence break** (#644): `ParseError.describe` renders
  `Unknown function 'SINGLE' at position 3. Did you mean: SIGN?` wherever the diagnostic is
  embedded; the full stop before `Did you mean` was missing.
- **`Option[T]` record fields and empty-string cells** (#617, documented): a cell holding `""` —
  SheetJS writes `<v></v>` text cells for "blank" — decodes as `Some("")` for `Option[String]`
  (a `TypeMismatch` for `Option[Int]`), because Excel distinguishes `""` from blank (`ISBLANK`
  FALSE, `COUNTA` counts it); normalise with `.filter(_.nonEmpty)` or clear such cells first.
  Noted in `docs/LIMITATIONS.md`, the scripting reference and the skill's API page.
- **Breaking: a structural delete rewrites the deleted reference, not the whole formula**
  (#629): `delete-rows 1` on `=A1+B3` now writes `=#REF!+B2` and `delete-cols B` on
  `=COUNTIF($A:$A,B1)` writes `=COUNTIF($A:$A,#REF!)` — the error literal in place, the rest of the
  formula intact, exactly as Excel does and as the drag path has written since #612. Before, the
  whole cell became the constant `#REF!` (`CellValue.Error(Ref)`) and the formula was lost. The
  cache is withdrawn as before and the recalculation caches the `#REF!` error value; a reference an
  insert pushes past the sheet edge (GH-428) becomes `#REF!` the same way, and a fully-deleted
  conditional-format, data-validation or defined-name reference still degrades to `#REF!` text.
  `FormulaShifter.shiftStructural` is total (`TExpr[A]`, no longer `Option`); the deprecated
  bare-`CellRange` argument slot, which has no error form, is the one place a deleted range still
  voids its whole call.
- **Breaking: `COUNT`, `COUNTA` and `COUNTBLANK` with error arguments follow Excel** (#630):
  `COUNT(#REF!)` is 0 and `COUNT(1,#N/A,2)` is 2 (an error is not a number, in a direct argument
  as in a range), `COUNTA(#REF!)` is 1 (an error is not empty), `COUNT(1/0)` is 0 and
  `COUNTA(1/0)` is 1; `COUNTBLANK(#REF!)` stays `#REF!` (its argument must be a range — unchanged).
  `COUNT` and `COUNTA` used to return the error, on both the expression channel and the range
  slot (`#REF!` as a `SUM`-style argument parses to the range branch), in the typed
  `TExpr.Aggregate` node as in the `Call` form, and for a defined name bound to an error
  (`COUNT(bad)` with `bad = #N/A` is 0, `COUNTA(bad)` 1, `SUM(bad)` `#N/A` — the name used to
  resolve to `#VALUE!`). `SUM`, `AVERAGE`, `MIN`, `MAX` and the rest still propagate it
  (`SUM(1,#N/A)` is `#N/A`); host failures (a cycle) stay loud. Confirmed against LibreOffice.
- **`SUMIF` and `AVERAGEIF` size their third argument to their first** (#631): the cells summed
  start at `sum_range`'s upper-left cell and take `range`'s shape — `SUMIF(A1:A3,">1",C1)` is 50
  with C1:C3 = 10,20,30, `…,C2)` is 30, `…,C1:D5)` is 50, `AVERAGEIF(A1:A3,">1",C1)` is 25
  (LibreOffice agrees) — where xl failed with `range and sum_range must have same dimensions`. A
  pairing past the grid edge contributes nothing. Dependency extraction records the RESIZED area
  (`CriteriaRangeResize`, one statement of the rule for evaluation and the graph), so an edit to
  C3 dirties `SUMIF(A1:A3,">1",C1)` and refreshes its cache instead of leaving it stale — the
  class #606 addressed for blind readers, here for a formula xl parses. Pairing uses the
  unconstrained origins: `SUMIF(A:A, ">0", C4)` on a sheet used from row 3 pairs A3 with C6, so a
  book whose data starts below row 1 sums 4300 where the first cut of this fix summed 30. The
  `*IFS` family never resizes: a shape mismatch is now Excel's `#VALUE!` error VALUE
  (`IFERROR`-catchable, cached) where it was a host failure that left the cell uncached — so
  `--strict`, which gates on evaluation FAILURES, now passes a write whose formulas mismatch
  `*IFS` shapes or resize `SUMIF`'s (they evaluate), and fails instead on the off-grid drags
  `OFF_GRID_REF` reports.
- **AutoFit measures display values, never uncached formula text** (#613): `Edit.AutoFit` /
  `Sheet.autoFitWidth` sized a column to `=COUNTIF('Deal Pipeline'!$E$2:$E$1000,A2)` — 44
  characters — when the formula had no cache yet, which the natural script order (`wb.edit(…
  AutoFit …)` then `Excel.writeChecked`) always hits because caches are computed at write time. A
  formula cell is now measured by its cached value and an uncached one contributes nothing
  (documented on `AutoFit` and `autoFitWidth`). The CLI's `autofit`, `col --auto-fit` and the batch
  `autofit` op measure with every uncached formula in the fitted columns evaluated first (one
  dependency-ordered pass, the recalculation machinery every write ends with), so an `autofit`
  after a `putf` in the same batch sizes to the value the formula will show.
- **Named cell styles, the recent-colours palette and the styles `extLst` survive every write**
  (#610): a source workbook's `cellStyleXfs`, `cellStyles`, `tableStyles`, `colors` and
  styles-level `extLst` now ride through the in-memory writer verbatim — the same
  opaque-passthrough contract as `dxfs`, byte-identical on the default DOM backend — and every
  `cellXf` keeps the `xfId` of the named style it derives from. Both serializer backends emit them
  in CT_Stylesheet order (`numFmts … cellStyles, dxfs, tableStyles, colors, extLst`); the
  `fontId`/`fillId`/`borderId` references inside a preserved `cellStyleXfs` follow the component
  tables should those move. `WorkbookStyles` gains `xfIds` and `preserved: PreservedStyleParts`,
  `StyleIndex` a per-cellXf `xfIds` vector, `OoxmlStyles` a fifth `preserved` field. The reader now
  registers a source's cellXfs positionally in each sheet's `StyleRegistry` (`s="8"` is registry
  slot 8, canonical-key twins included) and the surgical `StyleIndex` maps such slots back to
  themselves instead of folding them onto the first equal xf: an xf that differs only in `xfId`
  ("Comma 2" applied vs the same formatting typed by hand) is a different xf to Excel. A NEW use of
  twin formatting shares the direct twin (`xfId="0"`) when one exists, so hand formatting never
  lands on a named style. Because slots are positional, every source `<xf>` of `cellXfs` is emitted
  verbatim too (`applyFont`/`applyFill`/`applyBorder`/`applyNumberFormat`, `quotePrefix`,
  `<protection>` and attribute order intact); only the xfs xl adds are regenerated, and those now
  point at the FIRST of equal table entries (a `toMap` kept the last duplicate font). An empty
  `<cellStyleXfs count="0"/>` or an out-of-range `xfId` in the source is repaired to `Normal` — xl
  introduces no dangling reference. Styles xl authors still get `xfId="0"`; xl-authored workbooks
  and scratch writes still emit exactly one `Normal`, so no golden changed. On the dogfood model,
  `put` keeps 74/74 `cellStyleXfs`/`cellStyles`, `mruColors`, `extLst`, all 593 `cellXfs`
  byte-verbatim with their `xfId`s (was 1/1, all 0), and `styles.xml` goes 109,665 → 105,818 bytes
  (was 70,193; the rest is unmodeled font attributes and two equal-parsing fills). New fixture
  `named-styles-excel.xlsx`.
- **`"` is written verbatim in element text** (#611): `XmlUtil.compact` serializes text nodes
  escaping only `&`, `<` and `>` (attribute values keep `&quot;`), as the StAX backend and Excel
  already did. Defined-name array constants, formula string literals, shared strings and
  data-validation list formulas shrink accordingly (`{"detail",#N/A,FALSE,"mfg"}` no longer becomes
  `{&quot;detail&quot;,…}`); the reader accepts both spellings. `DataValidationPreservationSpec`
  re-pinned to the literal form; no CLI golden changed.

## [0.21.0] - 2026-09-08

Agent-first Wave 2a (ADR-017): the `Edit` algebra — one operation vocabulary for every batch op and
mutating verb, with a refusing `FormulaSupport` and seven laws — `RowCodec` records
(`derives RowCodec`, `readRows`/`readRowsByHeader`/`putRows`/`putTable`), `CellRecord`/`SheetSource`
behind every read verb with typed `--json` payloads, the scripting completions
`Excel.writeChecked`/`readSheet`/`readMetadata`/`modifyR` and `orExit`, the CLI contract as a CI
gate, and the `_xlfn.` remainder (#577, #588). The 0.21.0 dogfood then fixed what a million-row book
and a real financial model surfaced: an edit no longer withdraws the caches of formulas it cannot
reach (#606), whole-column and whole-row forms survive every rewrite and error literals parse (#612),
an in-memory load that cannot fit is a typed `RESOURCE_LIMIT` instead of a raw `OutOfMemoryError`
(#636), `search` stops at `--limit` (#637), and `rename-sheet` refusals are typed and located (#608,
#609). ADR-016 (Scala Native / Scala.js) is deferred; its Wave 25 A1 platform shims (#542) landed as
hygiene with byte-identical output. Entries led with **Breaking:** change behaviour for existing
users: `search`'s total is a lower bound unless `--total`, the formula AST's range nodes carry a
`RangeForm` (pattern arity), a fill-drag writes `#REF!` instead of clamping, column letters parse
ASCII-only, and `RenderUtils.toAwtFont` is removed.

### Added

- **`RESOURCE_LIMIT` and `MEMORY_PRESSURE`** (#636): a CLI error code (exit 3) for a workbook
  that does not fit in memory, and a warning for one that may not. Every in-memory load now runs
  under `MemoryGuard` (xl-cli): an `OutOfMemoryError` raised while parsing — fatal to cats-effect,
  which halted the binary with a raw stack trace, exit 1 and no `--json` envelope — is caught
  inside the load's own thunk (the only place the runtime lets it be caught) and reported as
  `RESOURCE_LIMIT`, the heap size in the message and `use --stream for constant-memory reads, or
  raise the heap with -Xmx<size> (native image: xl -Xmx64g …)` as the hint. When `--max-size` lifts
  the default, the load is sized before a byte is parsed from the zip's central directory, in two
  bands calibrated on measured 1,000,000-row loads (dense cells need 16–20× their worksheet XML,
  the dogfood's wide text rows 33–41×, long text 2–3× its `sharedStrings.xml` bytes): a lower
  estimate of `14 × worksheet XML + 2 × shared-string XML` above the heap is hopeless and refused
  with the same code, hint and the file in `error.location` (the dogfood book's 1.09 GB of sheet
  XML on the native image's 8 GB); an upper estimate of `30 × sheet + 3 × strings` above the heap
  proceeds under `Warning[MEMORY_PRESSURE]` (or `warnings[]` in the envelope) carrying both
  figures; below both the load is silent; `diff` sizes its two books together. No measured shape
  is refused at a heap it loads in. `-Xmx` is the override: both estimates are measured against
  the heap the process actually has. The catch covers every stage that builds a large structure —
  the load, the recalculation after an edit and `recalc`, `view --eval`'s evaluation, the
  html/svg/raster renders and the serialisation (every command writes through one guarded
  `ExcelIO`); an `OutOfMemoryError` raised first on another fiber (`recalc --parallel`) can still
  be fatal, and a non-heap one is reported with the heap wording. `--max-size` below 0 — which the
  reader would have read as "no limit" — is a usage error (exit 2). The codes are in `xl schema
  --json`, `generated/error-codes.md` and the `--max-size` global's doc; every other `Error` keeps
  its `INTERNAL` classification.
- **Error literals in formulas** (#612): `#REF!`, `#N/A`, `#DIV/0!`, `#NAME?`, `#NULL!`, `#NUM!`
  and `#VALUE!` parse (case-insensitively, as Excel upper-cases them at entry) to the new
  `TExpr.ErrorLit`, print back verbatim, evaluate to the error value they name (`=IF(x, #N/A, 1)`,
  `=IFERROR(#DIV/0!, 0)`, `=ROWS(#REF!)`) and contribute no dependency edges. In a range-typed
  argument slot they are the new `RangeLocation.Error` (`SUM(#REF!)`, `COUNTIF(#REF!, x)`,
  `VLOOKUP(x, #REF!, 2)`), which evaluates to the same error. This is what a drag writes for an
  off-grid reference and what Excel writes after a delete; such formulas used to be unparseable.
  `RangeForm` is exported from `com.tjclp.xl` beside `TExpr`.
- **The CLI contract is a CI gate** (#592). A `contract` job runs the golden runner, the
  generated-docs drift check and the new `ContractSpec` explicitly, so a golden diff fails with the
  unified diff in the log, then builds the assembly JAR and runs `scripts/smoke-cli-contract.sh`
  against it: `--help`, `sheets`, `view --json`, `schema --json` and `lint` for exit codes and
  envelope shape, plus one version everywhere `xl` prints one. The release workflow runs the same
  script against every native binary with the tag as the expected version; it also runs locally
  (`scripts/smoke-cli-contract.sh - xl`). `ContractSpec` reads
  `docs/reference/generated/error-codes.md` back as table rows and holds them to `schema --json`'s
  tables, and holds every code the golden corpus records to the published table and its exit.
- **The xl-agent grader reads `--json` envelopes only**: `sheets --json` for the first sheet
  (no more `Sheet1` guess on a failed run) and `view --json --eval` for the graded cells, so a
  failure surfaces its `error.code` instead of a swallowed non-zero exit. The skill zip is locked to
  the binary's release (`FileManager.lockSkillToBinary`), pre-release tags included
  (`xl-0.21.0-RC1-linux-amd64` pairs with `xl-skill-0.21.0-RC1.zip`); a versioned binary with no
  zip of its release present fails instead of falling back to the highest zip. The grading host
  needs an `xl` that accepts the global `--json` (0.20.0 or later).
- **`xlfn-missing` lint** (#588): a post-2007 function stored without Excel's `_xlfn.` prefix, or
  a `LET`/`LAMBDA` whose parameters lack `_xlpm.` (openpyxl's `_xlfn.LET(x,1,x+1)`), anywhere in
  the package — a cell `<f>`, a conditional-formatting `<formula>`, a data-validation
  `<formula1>`/`<formula2>` or a `<definedName>` — is reported with its sites, in DOM and streaming
  lint alike. The rule is the writer's: `FormulaStorage.bareFutureCalls` runs the storage scanner
  with recording callbacks, so the lint flags exactly what `toStored` would still change. The
  finding is one line — count, names, sites, `#NAME?`, the regeneration condition — and points at
  the `xl lint` reference for the slot-by-slot semantics (#593 tracks healing on every write).
- **`FunctionFlags.volatile`** marks TODAY/NOW/RAND/RANDBETWEEN on their specs; `WorkbookAudit`
  reports volatility from the flag instead of matching names, and `xl functions --json` publishes
  it as `volatile` beside `dynamicDeps` (also the `volatile` flag in `generated/functions.md`).
- **The `Edit` algebra** (#582, ADR-017 §2.12): `com.tjclp.xl.ops.Edit` is one operation
  vocabulary for every batch op and mutating verb (49 cases), with `Loc`/`Area`/`ColSpan`/`RowSpan`
  parsers, `EditScope` (a rename updates the default sheet), `FormatHint = Inferred | Explicit`,
  `StyleOverlay`, and `EditSchema` describing each case's fields. `Edit.applyAll` applies a
  sequence all-or-nothing with the 1-based index of the failing edit, `Edit.plan` is the same fold
  keeping only the planned rows (a semantic dry-run), `Edit.validate` the static edit-local check;
  `Edit.lower` maps an edit to a `Patch` when one exists and `Patch.toEdits` goes the other way.
  `XLError.ValueCountMismatch.expected` is now a `Long`, so a values edit over an area larger than
  `Int.MaxValue` cells reports the true count. Formula-aware edits take
  a `FormulaSupport`: `FormulaSupport.textOnly` refuses shift, structural and rename edits with
  `UnsupportedCapability`; `EvalFormulaSupport` (xl-evaluator) performs them. Scripts get
  `wb.edit(edits*)`, `sheet.edit` and an explicit `given FormulaSupport = EvalFormulaSupport`. Seven
  laws hold as ScalaCheck properties: identity, fold, idempotence class, lowering coherence, desugar
  coherence, determinism, all-or-nothing.
- **`Sheet.fill`/`copy`/`sort`/`clear`/`autofit`/group/appearance methods**: the semantics moved
  from the CLI handlers into the library; the CLI verbs forward to them. `autoFit`/`autoFitAll`
  measure every column from one pass over the cells (O(cells + columns), not O(cells x columns)),
  width for width what the per-column scan produced.
- **`RowCodec` records** (#590): `final case class Order(...) derives RowCodec` reads and writes case
  classes as rows. `sheet.readRows[A](range)`, `readRowsByHeader[A](headerRow)` (any column order,
  extra columns ignored, stops at the first blank row), `columnHeaders(row)`,
  `columnOf(header, headerRow)` (named apart from page headers and `CellRange.column`), `putRows`,
  `putRowsWithHeader` and `putTable` live on `Sheet` through `rowSyntax` and the scripting prelude;
  writes are single-pass and merge codec formats through the same policy as `put`; `Option[T]`
  fields are empty cells; every read sees a formula's cached value; errors are
  `RowCodecError.Field(row, column, field, cause)`, `Missing`, `HeaderNotFound` or `Width`. A field
  without a `CellCodec` is a compile error naming the type; a record with no fields is one too.
  ADR-008 amended: primitives are hand-written codecs, rows are derived.
- **`CellRecord` and `SheetSource`** (#585): one projection of a cell (`ref, sheet, kind, value,
  formatted, formula, hidden, mergedInto, style`) behind every read verb, and one source
  abstraction with two strategies — the loaded workbook and the O(1) streaming reader — whose
  capabilities `schema --json` publishes. `view` without a range shows the used range
  (`--offset`, `--max-cols` page through it); `search`, `stats`, `cell` and `filter` gain typed
  `--json` payloads; `filter --stream` works. `filter` always carries the row number (a `--columns`
  token outside the used range selects blank cells, `null` in JSON) and refuses a repeated
  `--columns` token (`USAGE`). A property law over generated books pins that both
  sources produce byte-equal payloads for every read verb on shared capabilities (values, cached
  formulas, comments, styled-but-empty cells, openpyxl-style package-absolute rels targets).
- **Scripting completions** (#589): `Excel.writeChecked(wb, path[, RecalcOptions]): RecalcResult`
  computes only the uncached formulas (`recalculateUncached`), writes, and returns the result —
  the write for a freshly built model; `writeRecalculated` gains a `RecalcOptions` overload and
  `Excel.write` keeps its 0.19 semantics. `Excel.readSheet(path, name)` (an `XLException` whose
  `SheetNotFound(name, available)` — the case gains an `available` field — lists the sheets and
  offers the nearest as `candidates`), `Excel.readMetadata(path): LightMetadata` (its inflated parts
  held to the reader's ZIP-bomb limits), `Excel.modifyR(path)(f: Workbook => XLResult[Workbook])`
  (a `Left` aborts before any scratch file). The prelude adds `orExit(result)` / `exitMessage(err)`,
  which print `XLError.renderDiagnostic` — the one renderer the CLI's `Diagnostics` now delegates to
  (`Error: …`, indented `code:`, `did you mean:`, `hint:`) — and exit 1. `Sheet.collapseRows` /
  `collapseCols` and `expandRows`/`expandCols` (`(first, last)`, `RowSpan`/`ColSpan`, and
  `XLResult` `CellRange` forms that refuse a range of the other axis) compose hidden members with
  the collapsed summary marker through the same fold as `groupRows`/`ungroupRows` (#465, second
  half); an expand over rows/columns without properties is a no-op. Docs, examples and the
  xl-scripting skill write fresh models with `writeChecked` or `writeRecalculated`, never plain
  `write`.

### Changed

- **Breaking: `search` stops scanning at `--limit` and says so** (#637). In memory, `search` had
  reported the exact total since 0.12.6 (#351) — a 0.20.0 text-mode user with more than 50 hits
  read `Found 120 matches` and now reads `Found at least 51 matches`; by default it stops at
  `--limit` like the streaming path and needs `--total` for the exact count. The payload gains
  `totalExact`:
  `true` when the scan read every cell (`--total`, `--limit 0`, or a hit list that fit within the
  limit) and `total` is the exact count; `false` when the scan stopped at `--limit`, and `total`
  is then a lower bound (`limit + 1`: one more match was seen, so more exist). Text mode reads
  `Found at least 11 matches in Data:` with a `… showing first 10 matches; more exist (…; --total
  for the exact count)` trailer in that case, and keeps `Found 100 matches` / `… showing 10 of 100
  matches` when the total is exact. The new `search --total` flag opts into the full scan. Same
  contract from both sources; the `search-json` golden gains the field.
- **Breaking: formula AST range nodes carry their form** (#612). `TExpr.RangeRef`, `SheetRange`,
  `ExternalRange` and `RangeLocation.Local`/`CrossSheet`/`External` gained a trailing
  `form: RangeForm = RangeForm.Cells` field (their `unapply`, `copy` and constructor signatures
  changed), `TExpr` gained an `ErrorLit` case and `RangeLocation` an `Error(CellError)` case.
  Constructor calls are source-compatible; a positional pattern match on any of the six nodes needs
  one more `_`, an exhaustive match on `TExpr` or `RangeLocation` needs the new arm, and an
  already-compiled downstream artifact must be rebuilt against this `xl-evaluator`. A hand-built
  node whose form does not fit its range (`Columns` on `A1:B2`) prints and shifts as the corner
  range it addresses.
- **Breaking: a fill-drag no longer clamps at the sheet edge** (#612). `FormulaShifter.shift`,
  `FormulaOps.shift`, `Edit.DragFormula`/`Edit.Fill`, `putf <range>` and batch `putf … from` write
  `#REF!` for a reference the drag would carry off the grid (`=A1` from B2 to B1 is `=#REF!`,
  `SUM(A1:A2)` is `SUM(#REF!)`) where they used to clamp at A1 or emit a row/column that does not
  exist — an error value in the file instead of a silently different cell.
- **`--strict` on `batch` and the structural verbs no longer fails for a recalculation failure on a
  cell outside the edit's cone whose cache the written file kept** (#606). The whole-book pass
  behind those verbs still runs, but a failure it never applied to the output is not a condition of
  the write; a script that relied on `--strict` to reject a book full of cached-but-unevaluable
  formulas will now pass, as it always did for `put`/`putf`/`fill`/`copy`. Failures inside the cone
  (every authored formula) and on cells the file leaves uncached still fail it.
- `fill --no-recalc` caches uncached formulas on source rows inside the target and evaluates them
  against the fully filled sheet (previously source rows were skipped and evaluated against the
  partially filled sheet). Group/ungroup validation reports a malformed span before an invalid
  level when both are wrong. `Edit.MoveSheet.toIndex` is the sheet's final 0-based position; the
  `move-sheet` verb keeps its pre-removal index for now (#583 reconciles them).
- **Streaming `view --format json` is the typed in-memory shape** (never documented as stable).
  Under `--stream`, `cell` prints `Dependencies:` and `Dependents:` as `(not available in
  streaming mode)` (`null` in `--json`) instead of a regex-derived token list, typed records carry
  `hidden: null` where the source cannot see hidden lines (was an affirmative `false`), and
  `search` reports the same total from both sources. In-memory `search` returns hits in row-major
  order and no longer matches styled-but-empty cells (they are not occupied, so `search '^$'`
  agrees with `--stream`). `view` without a range and `filter` address the worksheet's stored-cell
  box from both sources (`filter`'s window can widen by formatted empty cells); streaming
  `view --format csv` emits every row of the window. `filter` errors are `USAGE` (exit 2) or
  `INVALID_REFERENCE` instead of `INTERNAL`; `--header-row 0` or negative is `USAGE`.
- **Breaking: column letters are parsed ASCII-only** (#542). `Column.parse` and `ARef.parse` fold
  case with an ASCII-only uppercase (`AsciiCase.upper`) instead of `toUpperCase(Locale.ROOT)`:
  `ı` (U+0131) and `ſ` (U+017F), whose full-Unicode uppercase lands in A–Z, are now rejected like
  every other non-ASCII letter. Defined-name folding (evaluator, lint) keeps the full-Unicode fold
  on purpose.
- **Breaking: `RenderUtils.toAwtFont` is removed** (#542). The public method had no consumers;
  AWT font construction now lives in `render.TextMeasure` (`private[xl]`), the one file in xl-core
  that may import `java.awt`.
- **Platform shims** (ADR-016 Wave 25 A1, #542): `java.security`, `java.awt` and `java.util.zip`
  are each isolated behind one file, ready for the Scala Native / Scala.js source split.
  `com.tjclp.xl.platform.Sha256` (MessageDigest-backed, NIST KATs) replaces the direct digests in
  `SourceFingerprint`, `SourceContext`, `ImageData`, `XlsxReader` and `XlsxWriter` — output is
  byte-identical; `render.TextMeasure` (`private[xl]`) holds the AWT font metrics and the headless
  guard and `RenderUtils.measureTextWidth` delegates to it (`toAwtFont` moved with it, see above);
  `FormatCodeParser` formats month and weekday names from hardcoded English tables instead of
  `TextStyle.getDisplayName(…, Locale.US)` (same text, pinned exhaustively);
  `PartManifestBuilder.recordZipMetadata` takes plain size/compressedSize/crc/method
  fields instead of a `ZipEntry` (xl-core's last `java.util.zip` import, `-1` still means unknown);
  `escapeCss` strips null bytes with a platform-robust filter; `RasterizerChain.defaultChain` heads
  with `PlatformRasterizers.bundled` (Batik on the JVM), chain order unchanged.

### Fixed

- **An in-memory load of a large workbook died with a raw `java.lang.OutOfMemoryError`** (#636):
  `xl -f nyc1m.xlsx --max-size 0 view A1:H20` ran for three minutes, then exited 1 with a stack
  trace on stderr and — under `--json` — an empty stdout and no envelope, two ADR-017 violations,
  because the native image's baked 8 GB heap could never hold the book. It is now `RESOURCE_LIMIT`,
  exit 3, envelope emitted — refused up front when even the lower estimate cannot fit, warned
  (`MEMORY_PRESSURE`) when only the upper one cannot (see Added). The
  docs called `--max-size 0` "unlimited": `docs/reference/cli.md`, `CLAUDE.md` and the xl-cli skill
  now say it lifts the security limit only, that the native binary's heap is capped at 8 GB unless
  `-Xmx<size>` is passed (anywhere on the command line; before `-f` to be safe: `xl -Xmx64g -f …`;
  the JAR takes `java -Xmx64g -jar`), and that a million-row book needs tens of GB in memory — use
  `--stream`.
- **`--stream search --limit N` scanned the whole sheet** (#637, a regression against 0.19.3:
  1.5 s became 56 s on a million-row sheet with 30k matches). The unreleased candidate kept
  reading after the limit to report the exact total; the scan now stops one match past `--limit`
  (the streamed sheet's SAX parser is interrupted there and a sheet after the one that filled the
  limit is never opened) and reports the total as a lower bound; `--total` restores the full scan.
- **Whole-column and whole-row references keep their form through every rewrite** (#612).
  `A:A`, `$A:$A`, `A:C`, `1:1`, `$3:$10` used to be parsed into corner ranges and printed back as
  `$A1:$A1048576`, so a `putf` drag, a batch `putf … from`, `Edit.DragFormula`/`Edit.Fill`,
  `FormulaOps.shift` and every structural insert/delete produced addresses that do not exist
  (`$A2:$A1048577`, `SUM(B1:XFE1)`) — LibreOffice opened the book and silently computed garbage.
  The AST now carries the form (`RangeForm.{Cells, Columns, Rows}` on `TExpr.RangeRef`,
  `SheetRange`, `ExternalRange` and the `RangeLocation` cases): the printer reproduces the text as
  written, a fill-drag moves a whole-column reference only along columns and a whole-row reference
  only along rows (`$` anchors as for cells), and a structural edit on the other axis leaves it
  untouched (`E:E` survives a row insert; inserting a column before E makes it `F:F`; deleting
  column E voids it; deleting a column inside `A:C` narrows it to `A:B`). A corner spelling that
  addresses every row or every column (`A1:A1048576`, `A1:XFD1`) is the whole-column / whole-row
  form too — Excel canonicalises such an entry to `A:A` / `1:1` before it reaches the file, so the
  corner text only arrives from other producers and is treated as Excel would have. A `$` on a
  whole-row part (`$3:$10`) now anchors the row, a bare row range may anchor only its end
  (`3:$10`), and a shift that makes a relative corner overtake an anchored one prints normalised
  (`E:$E` dragged right is `$E:F`).
- **A fill-drag that would carry a reference off the grid writes `#REF!`** instead of clamping at
  A1 or emitting a row/column that does not exist (#612): `=A1` copied from B2 to B1 is `=#REF!`,
  `=A1+B3` copied up one is `=#REF!+B2`, `=A1048576` dragged down is `=#REF!` — per reference, the
  rest of the formula intact, as Excel writes it. A range in a range-typed argument slot that falls
  off the grid becomes `#REF!` inside the call (`SUM(A1:A2)` → `SUM(#REF!)`, `COUNTIF(A1:A2,B5)`
  → `COUNTIF(#REF!,B4)`), again as Excel writes it.
- **An edit no longer withdraws the caches of unparseable formulas it cannot reach** (#606). A
  formula the parser rejects (an omitted argument such as `RATE(n,,pv,fv,)`, `SINGLE`, a name whose
  definition is a union) has no graph edges, and the after-edit recalculation treated every one of
  them as dirty on every edit — evaluated, failed, cache withdrawn: a `put` of a text value on a
  formula-free cover sheet printed `Recalculated 0 formulas; 273 errors`, stripped 273 caches Excel
  had written and rewrote 11 of 16 worksheet parts. `ReferenceScan` now bounds such a reader by its
  TEXT: string and error literals, numbers, operators and function names contribute nothing; cells,
  ranges, whole rows/columns, sheet qualifiers, 3-D spans and defined names (resolved with the
  evaluator's sheet-scoped shadowing, recursing textually through definitions the parser rejects)
  contribute their areas; a call to a name the registry does not know (an Excel 365 `LAMBDA`
  stored as a defined name, `MyFunc(1)`) reads through that definition; anything the scanner cannot
  classify — a structured or external reference, a missing name, a dynamic call, `ANCHORARRAY`,
  `SUMIF`/`AVERAGEIF` (whose reads exceed their argument text), a colon after a name or a call —
  leaves the reader `Unbounded` and always dirty, as before. `DependencyGraph.editCone` is the one cone both
  `recalculateAfterEdit` and the CLI's cone-scoped writes use: roots, their transitive dependents,
  then a fixpoint adding every bounded reader whose areas contain a dirty cell. A reader inside the
  cone is still evaluated, withdrawn and reported; one outside keeps the cache the file carried and
  its worksheet part rides verbatim. On the batch and structural path — a whole-book recalculation
  with cone-scoped cache writes — a failure on a cell outside the cone whose cache the written file
  kept is no longer reported in the summary or counted by `RECALC_ERRORS`; failures inside the cone
  (every authored formula included) and on cells the file leaves uncached still are, and still fail
  `--strict`. Structural edits themselves are unchanged: `StructuralEditor` keeps every unresolved
  reader stale, since a shift rewrites reference text.
- **`rename-sheet` refusals are typed, located and human-readable** (#608). A dependent formula
  that mentions the sheet but cannot be parsed still refuses the whole rename before anything is
  written, but now as `FORMULA_ERROR` (exit 3) — `INTERNAL` stays reserved for defects — with
  `location.sheet`/`location.ref` naming the offending cell, the parser's own diagnostic in the
  message (`Unknown function 'SINGLE' at position 3. Did you mean: SIGN?`, never the constructor
  text `UnknownFunction(SINGLE,3,List(SIGN))`) and a hint (`fix or replace the formula at
  Summary!I23 before renaming`). `SheetRenamer.renameLocated` carries the site (cell, conditional
  format, data validation, defined name) alongside the error. The batch `rename-sheet` and
  `add-sheet` ops raise the verb's typed refusals, so `BATCH_OP_FAILED` carries the cause's code,
  hint and location (`Summary!I23`, `opIndex`) instead of an `INTERNAL` cause with no hint. The
  `putf --from` shift refusal (`FormulaOps.shift`) and the structural editor's defined-name refusal
  report the same parser diagnostic. The other sheet verbs (`add-sheet`, `remove-sheet`,
  `move-sheet`, `copy-sheet`, `sheets hide/show`, `name rm`) no longer wrap their refusals in a
  plain exception: an unknown sheet is `SHEET_NOT_FOUND` (with did-you-mean candidates), an
  invalid name `INVALID_SHEET_NAME`, an unknown named range `OTHER`, and a `move-sheet` without
  `--to/--after/--before` is `USAGE` (exit 2) from the command-line parser, before the file is read.
  New goldens `rename-sheet-unrewritable[-json]`.
- **One `SHEET_NOT_FOUND` text.** The sheet verbs and the batch ops now report an unknown sheet
  with the wording every read verb already used — `Sheet not found: X. Available: …` — instead of
  their own `Sheet 'X' not found. Available: …`, so one code has one message an agent can match.
- **The caret block no longer repeats the formula.** A formula that does not parse (`putf`,
  `--stream putf`, batch `putf`, an `audit` unparseable finding) prints the formula, the caret and
  the parser's diagnostic — `Unknown function 'UNSUPPORTED' at position 0` — where the third line
  used to be the domain message `Formula error in 'UNSUPPORTED(1)': …`, i.e. the formula twice
  (`ParseError.formatWithContext` renders through `ParseError.describe`). Goldens re-recorded.
- **`cell` quotes sheet qualifiers the way `deps` does** (#609). `Dependencies`/`Dependents` in
  the text output and the `--json` arrays render a cross-sheet reference through the formula
  printer (`SheetName.quoteForFormula`): `'On-Premise'!G9`, not `On-Premise!G9`, so the spelling is
  a reference an agent can paste into `putf`/`eval` and the two verbs agree. Plain names stay bare
  and same-sheet references unqualified; both lists are ordered by (sheet, row, column) rather than
  by rendered text, so quoting never reorders them. `search`'s `Ref` column is spelled the same way
  (`'On-Premise'!A1`). New goldens `cell-quoted-sheet[-json]`, `search-quoted-sheet`.
- **`_xlfn.` storage prefix on conditional-formatting, data-validation and defined-name formulas**
  (#577). `CfCodec`, `DataValidationCodec` and the workbook's defined names now go through
  `FormulaStorage` like cell formulas: an Excel-authored `_xlfn.IFS(` in a rule reads bare and
  re-serialises byte-identically, and an xl-authored `IFS`/`XLOOKUP` in a rule, validation or name
  lands prefixed instead of showing `#NAME?` in Excel.
- **openpyxl-authored files read their `<dimension>`** — `WorkbookMetadataReader` resolves a
  package-absolute workbook-rels Target (`/xl/worksheets/sheetN.xml`) instead of producing
  `xl//xl/…`, so `bounds`, `sheets` and the streaming used range no longer fall back to a scan of
  non-empty cells on those files.
- **Streaming `cell` comment text equals the in-memory text** (the author-prefix run is stripped on
  both paths), and a single-cell `<dimension>` (Excel's `A1` on an empty sheet) is re-derived from
  the cells, so an empty sheet prints `(empty sheet)` from both sources.
- **The GraalVM native `xl` reported version `dev`** (#542). `--version`, the envelope's `version`
  and `schema --json` read a `version.properties` resource through `getResourceAsStream`, and that
  resource was never in the native-image resource config. The version is now a Mill-generated
  `BuildInfo` constant compiled into the binary, so every place `xl` prints a version prints the
  build version.

## [0.20.0] "Contract" - 2026-09-07

The agent-first CLI and scripting contract (ADR-017, wave 1): one sheet rule, one error
vocabulary with a 0/1/2/3 exit table, one `--json` envelope for every verb, `describe`/`audit`/
`deps`, and a schema the binary publishes — on top of three weeks of correctness work: the
Excel-parity wave (`_xlfn.`/`_xlpm.` storage, dates as serials in text, DATE overflow, AND/OR over
ranges, error-literal criteria, left-associative `^`), the calculation-integrity wave (uncached
inputs evaluated, stale caches withdrawn, scenario-table diagnostics, authored-formula validation),
the calcChain fix, Scala 3.9.0 LTS with a repo-pinned JDK, and cloud-session support. Entries led
with **Breaking:** change behaviour for existing users: the CLI exit codes and stderr channel,
`--json` payloads for `view`/`filter`/`diff`/`lint`, streaming reads requiring a sheet, `readTyped*`
on cached formulas, new `XLError` cases, case-insensitive sheet-name uniqueness, and the Scala 3.9
compiler needed to read the published TASTy.

### Added

- **Agent-first refactor, wave 1** (ADR-017, `docs/design/agent-first-architecture.md`;
  plan in `docs/plan/agent-first-refactor.md`). The CLI and the scripting prelude become
  projections of one contract: this wave lands the safety net and the first agent-facing
  capabilities; the edit algebra follows in wave 2.
- **CLI contract harness and golden corpus** (xl-cli tests). An in-process `CliHarness` runs the
  real `xl` parser and handlers with captured stdout, stderr and stdin, and the golden cases under
  `xl-cli/test/resources/golden/` pin the agent-visible contract (help and version channels, exit
  codes, output channels, JSON/CSV/markdown shapes, one `*-json.golden` envelope per shape, the
  `--stream` paths), so every later change to what an agent sees is a reviewed diff. Re-record with
  `XL_UPDATE_GOLDEN=1`. `Main` moved from decline-effect's `CommandIOApp` to `IOApp` through the
  new `Cli`/`CliIO` seams; no CLI behaviour changed (verified by replaying the corpus against the
  previous build).
- **Runtime twins for the compile-time factories** (#465, scripting). `Sheet.putAt` (plain and
  styled), `styleAt`, `mergeAt`, `commentAt` and `Workbook.named` spell `XLResult` in their
  signatures for references and names computed at runtime, so a script never hits the
  `Sheet | XLResult[Sheet]` return-type flip of the `transparent inline` forms. They accept the
  `A1`/`A1:B2` corner forms only (parse other shapes with `String.asRange`/`asCell`). Bounded
  navigation `ARef.tryShift/tryDown/tryRight/clampShift`, range slicing
  `CellRange.rows/columns/row/column`, and `CellStyle.withUnderline`.
- **Stable error codes on `XLError`** (library and CLI share one vocabulary). Every `XLError`
  case has a `code` (`SHEET_NOT_FOUND`, `INVALID_CELL_REF`, …), an optional `hint`, ranked
  `candidates` (did-you-mean), `root` and `opIndex`; `XLError.codes` enumerates them and
  `XLError` now `derives CanEqual`. New cases `EditFailed(index, op, cause)`,
  `UnsupportedCapability(op, capability, hint)` and `SheetRequired(context, available)`. New
  `com.tjclp.xl.text.Suggest.closest` (case-insensitive edit distance) is the one did-you-mean
  helper. In xl-cli, `CliError`/`ErrorCode`/`ExitCodes`/`Diagnostics` project those codes to the
  exit table and the stderr format.
- **Global `--json`: one envelope for every verb, success or failure.** `xl --json <verb> …`
  prints exactly one JSON document on stdout with seven keys, always the same:
  `{ok, exitCode, verb, version, data, warnings, error}`; `ok` is true exactly when `error` is
  null, and `exitCode` equals the process exit code. `data` is the verb's own `--format json`
  payload for `view`/`filter`/`diff`/`lint` (those bare payloads are unchanged; without an
  explicit `--format`, `--json` selects that payload — see Changed), typed objects for `sheets`,
  `names`, `bounds`, `eval`, `evala`, `functions` and `rasterizers`, `{ops: [{index, op,
  summary}]}` for `batch --dry-run` (now validated before the workbook is read), and `{text,
  saved, written}` for every prose and write verb until Wave 2 types them (`saved` is the path
  actually committed, `written:false` when an
  `-i --strict` gate rolled back). Findings and gates (`diff` differs, `lint` findings,
  `--strict`) are `ok:false` with the report kept in `data` and `error.code`
  `DIFFERENCES_FOUND`/`LINT_FINDINGS`/`RECALC_GATE`. Usage errors, unknown verbs and decline parse
  failures produce the envelope too (exit 2). Notices become `warnings[]` entries with stable codes
  (`TRUNCATED`, `HIDDEN_OMITTED`, `EVAL_FAILED`, `FLAG_IGNORED`, `READER_WARNING`) and stderr stays
  empty on success; on failure stderr carries one `Error: <message>` line. The envelope's JSON
  Schema ships in the test corpus and a `*-json.golden` case pins each envelope shape. Text-mode
  stdout is byte-identical to before for every verb (the golden corpus proves it); see "Output
  contract" in `docs/reference/cli.md`.
- **Batch ops are one registry, and every op takes a `sheet`.** `OpRegistry` (xl-cli) holds the
  32 `OpSpec`s — fields, aliases, whether an op mutates cells, whether it streams, an example —
  and `batch` parses against it: `numFormat`/`format`/`num-format`, `anchor`/`from`, `url`/`target`,
  `halign`/`align` and kebab or camel spellings are accepted without a warning, an unknown key still
  warns with the known list, and an unknown op suggests the nearest name (`Did you mean: …`). Every
  sheet-scoped op accepts `"sheet": "Other"`; the resolution rule is qualified ref, then the op's
  `sheet`, then `-s`, and a qualified ref that disagrees with `sheet` is `BATCH_OP_INVALID` naming
  the object. A `rename-sheet` of the current default retargets the ops after it. Apply-time
  failures read `Object N (op): <cause>` and carry the cause's did-you-mean candidates. `--stream
  batch` refuses ops the streaming writer cannot apply, or that target another sheet, by index
  (`ops [3 putf, 7 clear] are not supported with --stream …`, exit 2) before writing a single byte;
  qualified refs to the streamed sheet now work. `page-setup` accepts `fitToHeight: 0` /
  `fitToWidth: 0` in batch and on the CLI flags (#463). Summary lines for sheet-scoped ops carry a
  `[Sheet]` prefix; unscoped lines are unchanged.
- **`describe`, `audit`, `deps`: orient, find what is broken, trace a number — one call each.**
  `xl -f book.xlsx describe` prints the sheets (state, dimension), defined names (with `hidden`) and
  `date1904` from the workbook metadata alone, so it is identical under `--stream`; `--full` adds
  per-sheet counts (cells, formulas, uncached formulas, merges, comments, hyperlinks, hidden rows and
  columns, charts, pictures, tables, conditional formats, data validations) and `calcPr`. `xl audit`
  buckets every formula problem the evaluator can see — cached Excel error values, uncached and
  unparseable formulas, volatile and dynamic (`INDIRECT`/`OFFSET`) readers, cycles, external
  references, readers of undefined names — and `--fail-on-findings` exits 1 `AUDIT_FINDINGS` when
  the book is not clean (volatile, dynamic and external entries are informational). `xl deps
  Sheet2!B4 [--direction precedents|dependents|both] [--depth n|all]` walks the bounded dependency
  graph layer by layer with each node's formula and value. All three have typed `--json` payloads.
  In xl-evaluator, `QualifiedGraph.of(wb)` (symbolic range readers: `SUM(A:A)` is one edge, an
  empty cell inside a summed range still names its readers), `WorkbookAudit.of(wb)` and
  `WorkbookSummary.of(wb)` back them, and the prelude exports `wb.describe` / `wb.audit`. `cell`
  now uses the same bounded graph: its `Dependencies:` line lists a range's occupied cells, so a
  `SUM(A:A)` reader no longer prints a million entries and empty cells inside a range are omitted.
- **One sheet rule, and global flags anywhere on the command line.** Every verb, every batch op
  and every streaming path now pick the sheet the same way: a qualified ref (`'Data'!A1`), then
  `-s`, then (for batch) the op's `sheet`, then the only sheet of a single-sheet book, otherwise
  `SHEET_REQUIRED` (exit 3) with the available names as candidates. Single-sheet books therefore
  work without `-s` for `view`, `cell`, `stats`, `put`, `putf`, `style`, `--stream view`,
  `--stream put` and the rest; under `--json` the auto-selection is reported as a
  `SHEET_AUTOSELECTED` warning. Qualified refs now select the sheet under `--stream` writes too.
  `Resolve` (xl-cli) is the single implementation; `SheetResolver` forwards to it. Global flags
  (`-f`, `-s`, `-o`, `-i`, `--json`, `--stream`, `--strict`, `--max-size`, `--backend`,
  `--no-recalc`, `--preserve-caches`) are accepted before or after the verb — `xl view A1:B2 -f
  book.xlsx -s Data` is `xl -f book.xlsx -s Data view A1:B2` — with `--strict` after `view` staying
  view's own flag and `new`'s own `--sheet`/`--backend` untouched; everything after `--` is left
  alone. An unknown verb exits 2 with `did you mean: view`; a wrong command line prints the
  `Error:` block and one usage line instead of the 60-subcommand help.
- **The contract is published by the binary.** `xl schema` prints the verb table; `xl schema
  --json` prints `{version, exitCodes, errorCodes, warningCodes, globals, verbs, batchOps,
  functions, envelope}` — every verb with its path, summary, what it needs (file, sheet, output,
  streaming), its exit behaviour and batch twin; the 32 batch ops as JSON Schema (`xl batch
  --schema` prints that part alone, no `-f` needed); every formula function as `{name, minArgs,
  maxArgs, args, returnsDate, returnsTime, dynamicDeps, specialForm}` (`xl functions --json`, 115
  functions plus `LET`); and the envelope's own JSON Schema. `xl batch --help` lists all 32 ops
  with their aliases and `[not with --stream]` markers from the registry instead of 17 by hand.
  `docs/reference/generated/{cli-verbs,batch-ops,functions,exit-codes,error-codes}.md` are rendered
  from that schema and compared by the test suite (`XL_UPDATE_DOCS=1` rewrites them); `cli.md`
  links to them, the xl-cli skill is a routing layer (install, mental model, task→verb table, exit
  table, `Requires xl >= 0.20.0`) over the generated reference, and `FORMULAS.md` is regenerated
  from `functions --json`. CI fails when `plugin.json`'s version drifts from `build.mill`.
- **One recalculation seam for scripts** (xl-evaluator, exported by the prelude).
  `RecalcOptions(clock, rng, iterative: IterativeMode, parallelism, seedTables)` with
  `IterativeMode.FromCalcPr | Off | Force(IterativeCalc)` replaces the growing family of
  positional overloads: `wb.recalculate(options)`, `wb.recalculateAfterEdit(sheet, refs, options)`
  (targeted, the pass the CLI's write verbs run) and `wb.recalculateUncached(options)` (fill
  missing caches only). `RecalcResult.summary` is the CLI's `Recalculated …` line for scripts.
  `FormulaOps.{renameSheet, mentionsSheet, shift}` rewrite formula text without touching a
  workbook; `StructuralEditor`, `FormulaShifter` and `QualifiedRef` are exported from the formula
  surface so a script reaches them with the one prelude import.
- **Proxy-safe remote bootstrap.** `scripts/remote-setup.sh` detects a JVM truststore injected
  through `JAVA_TOOL_OPTIONS` (a TLS-intercepting egress proxy) and runs every launcher on the
  JVM: `MILL_VERSION=<.mill-version>-jvm` for `./mill`, coursier from its JAR with the canonical
  `raw.githubusercontent.com` JVM index, scala-cli as a coursier bootstrap launcher. GraalVM native
  launchers ignore that truststore and died with PKIX errors, which left cloud sessions unable to
  build.
- **`calc-chain-stale` lint** (#555): every `<c r= i=>` entry in
  `xl/calcChain.xml` must name a formula cell on the worksheet whose
  `sheetId` is `i` (`i` carries forward to entries that omit it). Entries for
  cells without `<f>`, or for a sheet id `workbook.xml` does not declare, are
  reported once per sheet id with a first-5 sample. Cells inside an
  array-formula range count as formula cells. Formula cells absent from the
  chain are not findings, and an entry for a declared sheet whose part is
  missing is left to `missing-part`. A chain that is not well-formed XML is
  one finding rather than a lint error. The check rides the existing sheet
  scan (no second pass); streaming mode reports identical findings.
- **Remote-session support for Claude Code** (#554; cloud sessions, routines, `@claude` in GitHub
  Actions): a shared `.claude/settings.json` (build/test permissions plus a SessionStart hook),
  `scripts/remote-setup.sh` (provisions JDK 25 and scala-cli inside the Ubuntu 24.04 / OpenJDK 21
  sandbox and exports them to the session), `scripts/remote-rehearsal.sh` (Docker rehearsal of
  that sandbox), always-on rules in `.claude/rules/`, and three skills in `.claude/skills/`
  (`mill-build`, `xl-scala-style`, `xl-testing`). `docs/reference/remote-sessions.md` documents
  the setup. The `@claude` GitHub Action now installs the toolchain and can push commits and open
  PRs; the automated PR review skips docs-only PRs and drafts.

### Changed

- **Breaking: typed reads see cached formula values** (#477). `readTyped`, `readTypedOpt` and
  `readTypedOr` on a formula cell now decode its cached value (`Formula(_, Some(v), _)` reads as
  `v`), so a recalculated or Excel-saved book reads like Excel shows it; existing callers that
  relied on a formula cell being `Left(TypeMismatch)` / `None` / the default get the value
  instead. An uncached formula still decodes as a `TypeMismatch` whose `actual` is the formula.
  New `Cell.effectiveValue`, `Cell.isUncachedFormula`, `CellReader.readStrict` (default = `read`)
  and `Sheet.readTypedStrict` keep the 0.19 semantics (any formula is a mismatch) for callers
  that must tell formulas from values.
- **Breaking: CLI exit codes and output channels** (for scripts that parsed stdout or tested for
  exit 1). Exit codes now mean one thing each: `0` ok; `1` completed with findings or a failed gate
  (`diff` differs, `lint` findings, a failed `--strict` gate on a write verb or on
  `view --eval --strict`) — never a failure; `2` usage (the command line is wrong: unknown verb,
  flag not accepted, `-o` missing, `-i` with `-o`, `--stream` on an unsupported verb; was `1`);
  `3` the operation failed (sheet not found, invalid reference, formula parse error, count
  mismatch, unreadable input; was `1`, and `2` for `diff`/`lint` runtime errors). Errors and
  warnings go to stderr — the first line is still `Error: <message>`, followed by indented
  `code: <CODE>`, `did you mean: …` when a near match exists, and `hint: …` — and stdout is empty
  on every failure; stdout carries results only. Reader warnings surface as
  `Warning[READER_WARNING]: <case>` on stderr. `xl --help` prints the table.
- **Breaking: `XLError` gains cases.** `EditFailed`, `UnsupportedCapability` and `SheetRequired`
  join the enum (see "Stable error codes" above), so downstream code with an exhaustive `match` on
  `XLError` gets a non-exhaustive warning until it handles them.
- **Text-mode notices are `Warning[CODE]: …` lines on stderr** for every read verb, in memory and
  under `--stream` alike (`view --format csv` truncation, `--skip-hidden` ignored under `--stream`,
  an advisory `--eval` failure). The wording after the prefix is unchanged; only the prefix is new,
  and `--stream` csv no longer prints a bare notice while in-memory csv prints a prefixed one.
  `bounds` on an unreadable file is `IO_READ` like every other verb (was `INTERNAL`). `--help`
  output lists the new `--json` flag.
- **Breaking: streaming reads on a multi-sheet book without a sheet exit 3 `SHEET_REQUIRED`**
  instead of silently reading the first sheet (`--stream view`, `--stream stats`, `--stream cell`,
  `--stream bounds`); `--stream` writes no longer reject qualified refs or refuse with "Multiple
  sheets found". Decline usage errors (missing argument, unknown flag, no verb) print the `Error:`
  block and a single usage line on stderr, exit 2; the full subcommand listing is reserved for
  `xl --help`.
- **`--json` implies the JSON payload** for `view`, `filter`, `diff` and `lint` when no `--format`
  is given: `xl --json view A1:C3` puts the `--format json` shape in `data`; an explicit text
  `--format` under `--json` still rides inside as `data.text`.
- **`audit` treats cycles as notes, not findings, when the workbook declares iterative
  calculation** (they are the model's intended state there), so `--fail-on-findings` passes an
  intentionally iterative book. The JSON report lists them under `iterativeCycles`; `cycles`
  keeps only the findings.
- **Did-you-mean suggestions for inputs of three characters or fewer require a closer match**
  (`pu` no longer suggests `cf`); a candidate is never further away than the input is long.
- **`-s` is validated on `describe`, `names` and `sheets`**: a name that is not a sheet is
  `SHEET_NOT_FOUND` (exit 3) instead of being ignored; the output is still the whole book.
- `deps` takes typed `Direction`/`Depth` arguments internally; the CLI flags are unchanged.
- **Scala 3.9.0 LTS** (#554). The build, README, quick-start, scripting docs, examples, and the
  xl-scripting skill snippets move from Scala 3.8.3 to 3.9.0, the new long-term-support line
  (maintained for at least three years; it succeeds 3.3 LTS as the recommended library
  baseline). WartRemover 3.5.6 → 3.6.1, the only plugin build published for 3.9.0; none of the
  enabled warts changed behavior. No source changes were required and all 5,455 tests pass
  unchanged. Consumers need a Scala 3.9.0+ compiler to read the published TASTy (previously
  3.8+); scala-cli scripts should pin `//> using scala 3.9.0`.
- **Toolchain pinned in the repo** (#554). `.mill-jvm-version` names Temurin 25, so `./mill` downloads
  the JDK the build needs instead of failing on whatever `java` is on PATH. The `application`
  string written to `docProps/app.xml` no longer embeds a Scala minor version
  (`XL - Pure Scala 3 Excel Library`).

### Removed

- Dead CLI scaffolding: `Session.scala` (the unused REPL session model) and the `Format`
  renderers with no callers (`batchSuccess`, `openSuccess`, `createSuccess`, `selectSuccess`,
  `saveSuccess`, `error`, `errorDetails`). The documented "Error Format" that no code path emitted
  is replaced in `docs/reference/cli.md` by the real stderr format and the exit table.

### Fixed

- **Write-side I/O failures are `IO_WRITE`** (exit 3) rather than `INTERNAL`, and a failure that
  escapes every handler still ends in the one-line `Error:` block — or the envelope under `--json`
  — through a last-resort handler.
- **User-input failures carry their own codes**: a formula the parser rejects is `FORMULA_ERROR`,
  a missing sheet `SHEET_NOT_FOUND` (including `--stream search --sheets`, `diff -s` and `new`),
  a malformed reference `INVALID_REFERENCE` (`cell A1:B2`, `--stream cell`/`stats`), a `put`
  whose values do not fit its range `VALUE_COUNT_MISMATCH`, and contradictory flags (`recalc`
  with `--no-recalc`) `USAGE` (exit 2), where these paths reported `INTERNAL`. `INTERNAL` is now
  reserved for defects.
- **Findings and gates print no `Error:` line on stderr under `--json`** (exit 1: `diff`
  differences, `lint`/`audit` findings, the `--strict` gate), matching text mode; the report is
  in `data`.
- **Every published code fires**: `STREAM_BACKEND_ONLY` (a `--stream` request answered by the
  in-memory path) and `RECALC_ERRORS` (a non-strict write whose recalculation hit errors) are
  emitted as warnings, `RASTERIZER_UNAVAILABLE` is raised when no raster backend is present, and a
  spec (`CodeReachabilitySpec`) fails when a code in the vocabulary has no emission site.
- **`-o --json` no longer selects JSON output**: a token consumed as a global flag's value is not
  read as the output mode.
- **`--json` keeps numbers exact**: pass-through payloads (`view`/`filter`/`diff`/`lint`) and
  `eval`/`evala` results are emitted as the numbers the verb computed, not re-parsed doubles.
- **Batch parse warnings carry codes**: an unknown key is `UNKNOWN_PROPERTY` and an unrecognised
  `format` hint is `FORMAT_HINT_IGNORED`, in `warnings[]` under `--json` and as `Warning[CODE]:`
  lines on stderr in text mode.
- **Streaming `batch` behaves like the in-memory path**: `style` merges into the existing style
  instead of replacing it; an op's `sheet` or a qualified ref may name the streamed sheet, and one
  naming another sheet is refused by index; an op that fails to apply is `BATCH_OP_FAILED` with
  its index; `--dry-run` indexes are 1-based like apply-time errors; a `put` carrying both `value`
  and `values` is refused.
- **Sheet names are unique case-insensitively, as in Excel**: `Workbook.rename`, `insertAt` and
  `addSheet` return `DuplicateSheet` when another sheet carries the name in any letter case, and
  `rename-sheet`, `add-sheet`, `copy-sheet` and the `add-sheet` batch op refuse with
  `DUPLICATE_SHEET` (exit 3) / `BATCH_OP_FAILED`. Before, `rename-sheet T s` beside `S` wrote two
  tabs Excel treats as one and rewrote `=T!A1` to `=s!A1`, which Excel resolves against `S`.
- **`QualifiedGraph` canonicalises sheet qualifiers case-insensitively**, so `data!A1` and
  `Data!A1` are one node for `deps`, `audit` and `cell`.
- **`RecalcOptions` compares structurally**: two records built with the same settings are `==`.
- **`rename-sheet` rewrites every formula, defined name, conditional format and data validation
  that references the renamed sheet** (#559). Before, a rename left `=Sheet1!A1` dangling
  (`#REF!` in Excel) on every other sheet. The rename is refuse-before-mutate: a formula the
  parser cannot read that mentions the sheet fails the whole command with the cell located, and no
  file is written. The summary reports the count (`Renamed: Sheet1 → Data; 3 formula(s)
  rewritten`), only the sheets whose text changed are marked modified, and typed charts keep the
  remap `Workbook.rename` already performed. Not rewritten by design, and documented in
  `docs/LIMITATIONS.md`: preserved (unparsed) payloads, hyperlink locations, 3-D ranges and
  formulas calling a function the parser does not know (the last two refuse rather than leave a
  dangling reference; known functions stored with Excel's `_xlfn.` prefix rename cleanly since
  #576).
- **Batch `put` with an explicit `format` replaces an existing custom number format** (#560).
  `[{"op":"put","ref":"A1","value":1234,"format":"#,##0"}]` on a cell formatted `0.0%_);\(0.0%\)`
  now yields `#,##0` with the font, fill and border kept; before, `Sheet.put`'s merge rule kept the
  old format because it treats any non-General format as authoritative. A detected format (no
  `format` key: `$1,234.56`, `2025-01-15`) still applies only to General cells, so a date-shaped
  string written onto a Currency cell stays Currency. The same two rules now hold under `--stream`,
  where a formatted `put`/`putf` used to replace the whole cell style (bold and borders were lost).
  The `TABLE(` steering message no longer advertises a `data-table` batch op that never existed;
  it points at `sheet.dataTable(...)` in scripts.
- **`recalculateUncached` never withdraws a cache** (#468 contract). A failing or cyclic uncached
  cell is reported in `errors`; cached cells stay byte-identical unconditionally.
- **`insert-rows`/`delete-rows` no longer duplicate property-only rows** (#558). Rows that carry
  only `ht`, `hidden`, `outlineLevel` or a row style appeared at both the old and the new index
  after a structural edit: the worksheet writer re-emitted every preserved source `<row>` with its
  original modelled attributes at its original index and then emitted the shifted domain property
  again. The domain `rowProperties` is now authoritative for every modelled row attribute
  (`ht`/`customHeight`, `hidden`, `outlineLevel`, `collapsed`, `s`/`customFormat`) on both writer
  backends; preserved source rows contribute only unmodelled attributes (`spans`, `thickBot`,
  `thickTop`, `x14ac:dyDescent`), and an emptied `columnProperties` no longer resurrects the
  source `<cols>`. Two consequences are deliberate: a replacement `RowProperties` without
  `styleId` clears a source row style (the same "None actively clears" rule `ht` already
  followed), and a row style that parses equal to the default loses its `s` on regeneration,
  exactly as cells do.
- **`--strict` validates formulas authored by `put`/`putf`/`fill`/`copy` and their affected
  dependents** (#504). Single writes retain targeted recalculation reports and evaluate formulas
  against the completed edit, so fresh self-references cannot pass with a fabricated cache.
  Declared iterative settings are honored, `-i` rolls back on strict failure, and workbook-level
  diagnostics survive structural/batch cache scoping (#508). Fixed lookup selectors contribute
  only their key and result strips to calculation ordering, avoiding false cycles through unused
  table columns/rows; impact analysis still tracks the full declared table.
- **Scenario-table seeding reports incomplete calculations** (#498, #506). Tables whose source
  cone contains dynamic references are left untouched with a named `Skipped` warning instead of
  silently seeding a flat grid. Source and cycle-member failures retain unresolved-precedent
  diagnostics, and both seeding paths count unseeded interiors. `--strict` gates on these warnings;
  the completion message no longer claims that every table was seeded.
- **Failed recalculation withdraws stale caches from the failing cell and its dependents**
  (#563), including cross-sheet and dynamic readers, while preserving genuine Excel error values
  and declared pinned caches. Structural edits invalidate unresolved named dependencies and their
  consumers on both default and `--no-recalc` paths (#507), respect local name shadowing, and
  refuse unsupported reference rewrites before changing the workbook.
- **Uncached cash-flow and array inputs are evaluated before they are consumed** (#499).
  NPV/IRR/XNPV/XIRR, array arithmetic, TRANSPOSE/SORT/UNIQUE/FILTER, and range-valued LET/names
  retain all evaluated inputs and propagate host failures. XNPV/XIRR validate values and dates
  in their original positions before skipping aligned blank rows, preventing silent re-pairing.
  Recursive range reads share the caller's clock, RNG, memo, and formula-cell context.
- **Post-2007 functions are stored with Excel's `_xlfn.` prefix** (GH-556). Excel writes
  MAXIFS, MINIFS, IFS, SWITCH, IFNA, XLOOKUP, LET, SEQUENCE, UNIQUE, ... as `_xlfn.NAME(...)`
  inside `<f>` (FILTER and SORT as `_xlfn._xlws.NAME`, and every LET/LAMBDA parameter name and
  reference as `_xlpm.NAME`: `_xlfn.LET(_xlpm.x,1,_xlpm.x+1)`); a bare `MAXIFS(` is an
  undefined name to desktop Excel and LibreOffice and shows `#NAME?` on the first
  recalculation, while the cached value, `xl lint` and `--strict` all looked fine. Every `<f>`
  writer (both in-memory backends, the streaming writer, the in-place `--stream` transform) now
  applies the prefixes from Microsoft's published future-function list via the new
  `FormulaStorage` object in xl-core, and every reader (DOM, `readStream`, single-cell) strips
  them, so the model keeps the formula-bar spelling and an Excel-authored book re-serializes
  byte-identically. The parser drops `_xlfn.`/`_xlws.` before the registry lookup, so inherited
  `_xlfn.XLOOKUP(...)` cells and their dependents parse, evaluate and keep their caches through
  structural edits. A prefix the writer would not restore (on a function outside the list, or
  `_xlpm.` outside a recognized parameter position) is carried verbatim in both directions.
  Cell formulas only: conditional-formatting, data-validation and defined-name formula text is
  #577.
- **`&` on a date yields its Excel serial, not ISO text** (GH-561). `">="&DATE(2026,1,1)`
  rendered `">=2026-01-01"`, so the COUNTIFS/SUMIFS/AVERAGEIFS/MAXIFS/MINIFS date-criteria
  idiom matched no numeric cell and cached a wrong number silently. Dates are numbers in
  Excel's value model; concatenation, CONCATENATE, LEN and every other text position now see
  `46023` (times keep their fraction, 15 significant digits), and only TEXT() formats. The
  serial is the 1900-system one like the rest of the evaluator (docs/LIMITATIONS.md): in a
  `date1904` workbook it is 1,462 days off that file's own date cells.
- **DATE() normalizes month and day overflow** (GH-562). `DATE(2026,13,1)` is 2027-01-01
  (the `=DATE(YEAR(x),MONTH(x)+1,1)` month spine no longer errors on every December);
  `DATE(2008,-3,2)` is 2007-09-02, `DATE(2008,1,35)` is 2008-02-04, years 0–1899 are offset by
  1900, and results outside the 1900 date system are `#NUM!` — Microsoft's documented rule.
- **AND and OR accept range arguments** (GH-564). `=AND(K9:K21)`, the house check-row idiom,
  was a host error ("Range must be used within a function") that left the cell and its
  dependents uncached. Ranges now fold like Excel's reference rule: logical cells count as
  themselves, numbers (dates included) as zero/non-zero, text and blanks are ignored, an error
  cell propagates, and a call with no logical value anywhere is `#VALUE!`. Date cells are
  numbers in every boolean position too (`=IF(A1,...)`, `=OR(A1)`, array conditions). NOT over
  a bare range is unchanged.
- **Criteria strings that spell an error literal match error cells** (GH-565).
  `COUNTIF(H1:H3,"#N/A")` counted cells holding the *text* "#N/A"; Excel parses the criterion
  as the `#N/A` error value. `"#N/A"`, `"#DIV/0!"`, `"#VALUE!"`, `"#REF!"`, `"#NAME?"`,
  `"#NUM!"`, `"#NULL!"` (any letter case, also after `=`) now match cells holding that error
  and never text (`"#NAME?"` is no longer a one-character wildcard), `"<>#N/A"` matches
  everything but that error, and a reference to an error cell as the criterion matches that
  error.
- **`^` is left-associative** (GH-480). `=2^3^2` is 64 in Excel — `(2^3)^2` — but parsed as
  `2^(3^2)` = 512, so a reprint could change the value of chained-pow formulas from
  Excel-authored files. The parser now folds left like every other binary operator (a signed
  exponent is one operand: `2^-3^2` is `(2^-3)^2`), and the printer parenthesizes a
  right-nested exponent (`2^(3^2)`) while a nested base prints flat, so parse ∘ print stays the
  identity and `(2^3)^2` canonicalizes to `2^3^2`.
- **The source `xl/calcChain.xml` is dropped on every write that rewrites a
  worksheet or removes a sheet** (#555). Excel validates the calculation chain
  on open: an entry naming a cell that no longer holds a formula triggers the
  repair prompt. xl never read or emitted the part, but carried the source's
  copy verbatim through `clear`, `delete-rows`, `add-sheet`, `putf`, `recalc`
  and every library write, so any edit that moved, added or removed a formula
  shipped a stale chain that LibreOffice, openpyxl and `xl lint` all accept.
  The part, its `[Content_Types].xml` Override and its `workbook.xml.rels`
  Relationship now fall together, in the in-memory writer and in the
  streaming (`--stream`) writer alike; a clean read → write still copies
  the archive byte-for-byte. Excel rebuilds the chain on its next save, and
  a missing chain does not force a recalculation on open.

## [0.19.3] "Namesake" - 2026-08-14

Patch release: one performance fix (#535, GH-536), found live on a
production lender model that could not complete a recalculation.

### Performance

- **Defined-name resolution is indexed** (#535/GH-536). Name lookup was a
  linear scan of the workbook's name table, and dynamic-name
  classification ran it for every sheet × name during graph construction
  — O(sheets × names²) per recalculation before any formula evaluated.
  Bank-authored templates carry six-figure name tables: a 96,384-name /
  28,537-formula model did not finish `recalc` in 33 minutes, with 98.5%
  of JFR execution samples inside the scan. `WorkbookMetadata` now
  derives a lazy case-insensitive index — first-declared-wins,
  per-code-point case folding, exactly the `equalsIgnoreCase` relation —
  and the same book recalculates in 8.2s; its `iterate="1"` original
  converges in 2 of 300 declared rounds in 8.4s; a 126,510-name sibling
  that exhausts all 400 declared rounds completes in 27s. Resolution
  semantics are unchanged and property-tested against the scan they
  replaced, including supplementary-plane case pairs.

Follow-ups filed: #537 (iterative-calculation costs — whole-walk
aggregate-memo disable, per-round re-parsing, no stationarity exit),
#538 (defined-name mutation matches case-sensitively while resolution is
case-insensitive).

## [0.19.2] "Fixpoint" - 2026-08-08

Wave 24: the 0.19.1 blind-regression round. Four new silent-wrong-number
bugs were found in the field, and **three of them turned out to be one
root cause** — evaluation reading a stale or unevaluated cache instead of
the value. This release fixes that root cause and the two independent
bugs beside it. The governing principle throughout: **a missing value is
always acceptable, a wrong one never is.**

Late additions (2026-08-08, from two production Excel-repair incidents
and a recalculation-latency incident): the evaluator performance stack
(#521, #523, #524) and two new lint corruption classes (#527, #530).

### Performance

- **Recalculation is 7-37x faster than 0.19.1** across the stack
  (#518/#521, #522/#523, #520/#524). Measured on JVM assembly:
  9,900 x SUM($A$1:$A$5000): 47.9s -> **1.30s** (RSS 6.0GB -> 0.71GB);
  200k-formula book: 95s -> **13.8s** (137.9s -> 10.8s at -Xmx512m);
  50k book: 8.9s -> 3.1s. The pieces: linear-allocation Kahn core
  (topological sort was 81% of recalc allocation), memoized range-edge
  expansion (range deps no longer re-materialize per formula),
  aggregate-fold memoization with single-flight (repeated SUM/AVERAGE
  over one range fold it once per calculation generation), stack-safe
  iterative Tarjan SCC engine, bounded-dependency extraction caching.
- **SIGTERM terminates a mid-recalculation process** (#519/#521): a
  finite `shutdownHookTimeout` (2s) replaces cats-effect's infinite
  default — a TERM'd xl previously computed the entire remaining recalc
  at full CPU and then discarded the result. The CPU-starvation warning
  spam is disabled with it. Staged `-o`/`-i` output commits mean a
  killed process cannot leave a torn destination (#524).
- **`recalc --parallel N` / `recalculateParallel(n)`** (#520/#524):
  wave-partitioned evaluation, equivalence-gated (bit-for-bit parity
  with sequential, 7 pinned gates). Honest assessment: ~1.0x on
  measured shapes today — the memoization above removed the redundant
  work parallelism used to attack; ships as the correctness-proven
  foundation that inherits every future serial-cost reduction.

### Added

- **`defined-name-invalid` lint** (#528): flags defined names Excel
  repairs the file over — same-scope names colliding under Excel's
  case/width/kana-insensitive comparison (`g`/`ｇ`, `html`/`ＨＴＭＬ`,
  `ぁ`/`あ`), names past the 255-char limit, whitespace/control chars.
  Both 2026-08-08 field incidents carried collision fossils; Excel
  removed the Camco ones without even logging them. Excel's full legacy
  name-character table is deliberately not emulated (corpus shows `¤`,
  `・`, `–` accepted while `†`, `€` are rejected — category rules would
  false-positive). Also whitelists the suffix-less Microsoft
  externalLinkPath rel-type variants xlStartup/xlLibrary/xlAltStartup
  (#529) that were flagged wrong-rel-type on files Excel opens fine.
- **`external-ref-dangling` lint** (#525): flags formulas and defined
  names referencing external workbook `[N]` with no N-th
  `<externalReference>` entry — the cross-workbook sheet-transplant
  class (ordinals index the SOURCE book's table, so an adopted sheet
  carries danglers verbatim). Excel repairs such a file by removing
  every offending formula plus calcChain; a field incident lost 935
  formulas across four transplanted sheets while `xl lint` reported
  clean. DOM/SAX finding-identical. Detection half of #526 (adoption
  remap API).
- **`RecalcResult.cycles` / `.unconverged` / `.certified`** (#492):
  per-cyclic-component convergence reporting. `SccReport(members,
  converged, rounds, maxDelta)` names the offenders instead of a single
  anonymous boolean, and `certified` — no cell failed to evaluate AND
  every component reached its fixpoint — is the one gate a caller can
  trust to mean "this workbook is at its global fixpoint". Source-
  compatible via defaults; binary-incompatible for `xl-evaluator`
  consumers compiled against 0.19.1, as that release was against 0.19.0.
- **`--no-recalc` / `--preserve-caches` on CLI write verbs** (#468):
  apply the edit and recalculate nothing, so externally-authored caches
  survive. The trailing recalculation of every other write verb is now
  scoped to the edit's **dirty dependency cone** rather than the whole
  book, which is what stopped unrelated writes re-poisoning correct
  caches in the first place.
- **`--strict` on write verbs** (#496): promotes recalculation errors,
  iterative exhaustion and data-table seed warnings to exit 1. Default
  stays advisory. Previously every write verb exited 0 even when
  formulas failed outright, so CI could not gate on any of it.
- **`SeedTableWarning.ErrorGuardFired` and `.ConeUnresolved`** (#494):
  a guard that resolves to its error arm during seeding, and a
  precedent the what-if cone could not re-derive, are now reported
  instead of seeded silently.
- **SEARCH, N and HYPERLINK** (#476), plus **IFNA, NA and ISNA** (#511) —
  **115 functions**. IFNA is IFERROR's discriminating sibling: it swallows
  only `#N/A`, so a `#DIV/0!` propagates instead of being masked, which is
  why lookups are guarded with it rather than IFERROR. Its absence was not
  merely a missing function — a data-table corner using IFNA seeded
  *nothing*, silently, and `DataTableSeeder`'s guard walk carried two
  unreachable branches (IFNA and ISNA) for functions that did not exist.

### Fixed

- **Re-recalculating a correct multi-SCC circular book corrupted it**
  (#491, #492, critical). Iterative recalculation split the pass three
  ways: `preOrder` / one flat Jacobi over the *entire* cyclic core /
  `postOrder`. An acyclic cell sitting **between two SCCs** is a
  transitive dependent of the first, so it landed in `postOrder` and was
  never evaluated before the fixpoint — yet the second SCC read it
  during iteration. On a fresh book that read recursively evaluated live
  and the answer was right; on a **cached** book it returned the previous
  generation's value, the pass wrote new caches, and the next pass read
  those. The result was a fixed point of the buggy pass operator:
  value-idempotent, `converged=false` forever, headline 1.3pt of MOIC
  off truth. `DependencyGraph.qualifiedCyclicNodes` compounded it by
  flattening every Tarjan component into one undifferentiated set solved
  under a single shared budget. Replaced with a **single walk of the SCC
  condensation in dependency-first order** — runs of acyclic components
  evaluate via `evalPass`, each cyclic component fixpoints via
  `jacobiFixpoint` against the threaded temp sheets. One pass now
  reaches the global fixpoint, each component gets its own budget and
  verdict, and re-recalculation is idempotent. Cross-SCC ordering is
  Gauss–Seidel by construction (most of #482); within-SCC stays Jacobi.
- **Iterative cycles cold-seeded from zero, wiping valid caches** (#469,
  critical): members now warm-start from their loaded **numeric** caches,
  zero as fallback. A deliberate, documented departure from Excel, which
  seeds from whatever the cell holds including an error — numbers are the
  only shape where warm seeding is both safe and useful.
- **Acyclic data-table seeding was silently FLAT** (#493): the acyclic
  what-if lane overlaid the input cells and evaluated the corner without
  re-deriving the intermediate cone, so any cached transitive precedent
  returned its base-case value and every interior seeded identical. Both
  lanes now evaluate their precedent cone topologically. The CLI
  `recalc --tables` lane hit this *always*, because its recalc phase
  caches everything immediately before seeding.
- **The seeder could not evaluate XIRR, seeding "NM " into every
  interior** (#494): cashflow range readers drop undecodable cells
  *silently and shorten the array*, so uncached flow/date precedents made
  XIRR's own length guard fire, `ISERROR` saw `TRUE`, and the guard's
  text arm was banked as a perfectly successful result. Guards are now
  decided by walking the **evaluated path** top-down rather than by
  comparing values, which reports non-root guards (`=IFERROR(1/A1,0)+5`)
  without false-positiving on untaken rungs that coincide numerically.
- **Structural edits through a data-table interior silently deleted the
  TABLE record** (#495): the grid degraded to constants and
  `data-table-torn` could not fire, because the lint scans for a record
  that no longer existed. Such edits are now **refused** — matching the
  authoring API, and symmetric with the input-cell guard that already set
  `del1`/`del2`. Also fixes a zero-delta bug where `insertRows(count=0)`
  reported a tear.
- **PNG raster clipped leading digits** (#459): a value wider than its
  column rendered with its *leading* digits cut — `1,234,567.9` as a
  clean-looking `4,567.9`. Numbers and dates too wide for their column
  now render `####` like Excel, in SVG and HTML alike, with the right
  anchor gated on actually fitting so genuinely overflowing text keeps
  Excel's tail-clipping.
- **`view` silently omitted hidden rows and columns** (#474) from csv,
  markdown and json, even inside an explicitly requested range.
- **`--stream batch` dropped custom numFmt codes** (#475) while
  reporting success; `StyleBuilder` now warns on suspect numFmt strings
  instead of shipping `"curency"` as a custom code.
- **VLOOKUP/HLOOKUP mis-resolved date-typed keys** (#488): routed
  through the shared `normalizeLookupValue` helpers #467 introduced.
- **`batch` ignored declared `calcPr`** (#481): it now bridges to
  iterative calculation exactly as `recalc` does.
- **The error guards missed an error cached inside a formula cell**
  (#512). `IFERROR`/`ISERROR`/`ISERR` matched only a bare
  `CellValue.Error`, but on any recalculated book a formula cell carries
  its value in `cachedValue` — so `=ISERROR(B5)` over a formula that
  evaluated to `#DIV/0!` answered **FALSE**, and `=IFERROR(B5,0)` handed
  back the error instead of the fallback. All five guards now share
  `ArrayArithmetic.carriedError`, the matcher whose scaladoc already said
  it existed so the error guards would agree.
- Docs: `xl lint`'s flagged-category list was 5 of 9 (#486); the
  xl-scripting data-table example shipped an uncached corner (#490).

### Notes

- **`--no-recalc` on structural verbs, and why it works** (#503). Four
  adversarial rounds proved that deciding "is this pre-edit cache still
  valid" by RE-ASSERTING it from local facts cannot be made sound — a
  relocated `=ROW()`, a static dependent of a dynamic cell, a rewritten
  defined name, and a multi-area name the parser cannot read each defeat
  a different guard. Restoration was removed. The sound move is the
  complement: **stop over-invalidating**. `StructuralEditor` seeded on
  every cell of the edited sheet, so an insert at row 20 invalidated a
  reader of A1. Seeds are now the cells the edit moved or removed, and a
  formula keeps its cache when its text is byte-identical, it did not
  relocate, and it sits outside that cone. Narrowing withdraws fewer
  claims and asserts nothing new, so it is sound by construction. On a
  14-formula model an edit below the data now preserves 14/14 (was 0/14)
  and an edit inside a contiguous block preserves the rows above the cut.
  Opt-in (`preserveUntouchedCaches`, default `false`) and threaded only
  from `--no-recalc`, so the default recalculating path is byte-identical.
  Volatiles above the cut keep their caches under the flag — the flag
  means do not recalculate, and Excel refreshes them on open anyway.
- Structural edits that tear a data-table interior now return a `Left`
  where they previously succeeded silently. This is a behavioural change
  by design; two tests that pinned the old silent degradation were
  rewritten.
- Follow-ups filed during the wave: #497–#509. **#499** is the general
  form of the XIRR bug — any function taking a range can still receive a
  silently-shortened array — and is the first thing to pick up next.

## [0.19.1] - 2026-08-04

Field hardening (waves 23 + 23b): the post-0.19.0 field-QC burn-down —
every silent-wrong-number and corruption bug the TJC field QC surfaced
on real banker books in one day of production forensics. No features;
additive API only where a fix demanded a signal.

### Added

- **`RecalcResult.converged` + `iterationsUsed`** (#454): iterative
  recalculation finally distinguishes convergence from `maxIter`
  exhaustion — `iterateCycles` computed both and threw them away.
  Defaults (`converged = true`, `iterationsUsed = 0`) keep every
  existing construction site and consumer source-compatible (note:
  adding case-class fields changes `apply`/`unapply`/`copy` signatures,
  so this is binary-incompatible for `xl-evaluator` consumers compiled
  against 0.19.0). The CLI
  recalc summary renders them: `; converged in N iterative round(s)`
  or `; WARNING: iterative calculation exhausted N round(s) without
  converging (last values kept)`.
- **Data-table seeding honors CalcPr on circular books** (#453): the
  seeder's per-axis what-if substitution previously pinned circular
  precedents at their loaded caches, so every interior seeded the base
  value — silently FLAT sensitivity grids. Now, when a table's corner
  depends on the workbook's cyclic core: with `<calcPr iterate="1"/>`
  declared (or an explicit `IterativeCalc`), each axis combination runs
  a narrowed Jacobi fixpoint over just the relevant cycle members
  (what-if input cells stay pinned to their axis values, breaking the
  cycle through them exactly as Excel's substitution does); without
  iterate declared, the table is skipped untouched — the interior stays
  uncached so `data-table-unseeded` lints dirty instead of shipping
  flat. New `seedDataTablesReport()` returns
  `DataTableSeedReport(workbook, warnings)` with `CircularNotIterated`
  (naming the cycle) and `NotConverged` warnings; explicit
  `seedDataTables(IterativeCalc)` overloads added. Acyclic books take a
  bit-identical fast path. `xl recalc` now auto-derives iteration from
  the file's declared calcPr (the CLI honors the file like Excel; the
  library `recalculate()` default stays opt-in), and `--tables` prints
  the seed warnings. A `Skipped` warning surfaces interiors left
  unseeded (axis/member evaluation failure, or the per-table iteration
  budget that guards against hostile `iterateCount` declarations), and
  one seeding run pins a single volatile generation — `NOW()`/`TODAY()`
  cannot straddle values mid-table.
- **`formula-leading-equals` lint** (#456): flags `<f>` text stored
  with a leading `=` (non-spec; openpyxl reads it back as `==…`) —
  re-writing the file with xl heals it. One bounded finding per sheet
  part (first 5 refs + total count), DOM/SAX finding-identical.

### Fixed

- **insert-rows dropped grouping parentheses — workbook-wide, silent,
  semantic** (#455): `FormulaPrinter` printed the right operand of
  every left-associative binary operator at the operator's own
  precedence with a strict `>` paren guard, so right-nested
  same-precedence children lost their parens on reprint:
  `=E13/(E12*E14)` → `=E15/E14*E16` (1.0 → 4.0) after a structural
  edit. Right operands now print one level tighter, fixing
  insert/delete-rows/cols, `putf --from` dragging, `copy`, `batch`,
  and the streaming writer in one pass. The `parse ∘ print = id`
  round-trip law is now pinned by a recursive expression generator
  (the old property only used flat literal operands). Chained
  comparisons now parse left-associatively (`(a=b)=c`, Excel parity).
  Belt-and-braces: structural edits no longer reprint formulas on
  sheets that neither are the edit target nor reference it — untouched
  formula text rides byte-identical at the model level, while cached
  values of formulas transitively dependent (cross-sheet, through any
  chain) on the edited sheet are invalidated so no stale `<v>` can
  ship.
- **Native image could not open name-bloated real workbooks** (#457):
  legacy banker books carrying 37k–110k `definedName` entries (multi-MB
  single-line workbook.xml) tripped JAXP's 100KB
  `maxGeneralEntitySizeLimit` on every verb, and `-Djdk.xml.*` has no
  effect on the native binary. The shared `XmlSecurity` parser factory
  now raises the size limits on the parser itself to a finite 2GB
  fail-closed ceiling (safe: doctype is already disallowed, so
  entity-expansion attacks remain structurally impossible), covering
  all SAX sites and `parseSafe`; the one drifted
  inline factory in the CLI streaming path was collapsed onto it. The
  release workflow gained a native smoke gate that reads a
  120k-definedNames book.
- **Scripting formula writer emitted a leading `=` inside `<f>`**
  (#456): `fx"=B4*2"` serialized as `<f>=B4*2</f>` while the CLI path
  wrote clean; all `<f>` emission sites (DOM, SAX, streaming) now strip
  the leading `=` — one canonical serialization for both authoring
  paths, and re-writing legacy files heals them.
- **lint false-positived Excel's xlPathMissing external links**
  (#458): the Microsoft external-link-path variants (`xlPathMissing`,
  `xlLibraryPath`, `xlStartupPath`, `xlAltStartupPath`) — which Excel
  itself writes for broken/special external-book paths — now resolve as
  valid `externalBook` targets instead of `wrong-rel-type` findings,
  so "lint must exit 0" ship gates stop false-alarming on pass-through
  edits of real books.
- **Comparison criteria with text operands silently matched nothing**
  (#466): `CriteriaMatcher` degraded `"<>x"` / `">m"` to an exact match
  of the whole criteria string (operator included), so
  SUMIFS/COUNTIFS/COUNTIF cached 0 with no error. Text operands now
  compare with Excel semantics: case-insensitive not-equal (blanks
  match `"<>text"`, and the bare `"<>"` non-blank idiom falls out
  naturally), case-insensitive text ordering (type-segregated — numbers
  and booleans never satisfy `">m"`), and `"<>pattern"` negated
  wildcards. Numeric and equality criteria unchanged.
- **MATCH/XLOOKUP comparator fall-through matched blanks to everything**
  (#467): the lookup comparator returned "equal" for any unhandled type
  pair, so exact MATCH stopped at the first blank (positions looked
  compacted), date-typed lookups matched position 1, and cell-ref
  lookup values mis-resolved. MATCH and XLOOKUP now share total
  `normalizeLookupValue`/`matchesLookupExact` helpers (cell-ref
  dereference incl. cached formulas; DateTime→serial per #449;
  case-insensitive text); approximate modes stop coercing blanks/text
  to zero-valued candidates.
- **`copy(sheets = …)` reductions were silently ignored under
  preservation** (#470): the writer re-emitted the source's sheet set,
  shipping "removed" sheets — a redaction hazard. `SourceContext` now
  reconciles the model's sheet set (and defined names) before strategy
  dispatch: sheets dropped via `copy` are marked deleted exactly like
  `wb.remove()` and their parts pruned.
- **Fresh writes desynced the style plane after a read** (#471):
  cellXfs kept SOURCE numFmt ids while the rebuilt `<numFmts>`
  renumbered to 164+ (cells fell back to General — or worse, collided
  into date builtins), and preserved CF rules re-emitted dxfIds the
  rebuilt `<dxfs>` no longer contained. Fresh writes now re-map every
  cellXf numFmtId through the rebuilt registry keyed by format CODE and
  carry+renumber the dxfs preserved CF rules reference.
- **Structural edits could shift data past sheet bounds** (#472):
  ranges were clamped at the caps in 0.16 (#428) but data cells and
  `<dimension>` still shifted past row 1,048,576 / col XFD with exit 0
  — desktop Excel refuses such files. `StructuralEditor.edit` now
  refuses the edit with a typed `OutOfBounds` error and leaves the file
  untouched.
- **Structural edits did not rewrite general defined names** (#473):
  print areas/DV/tables/autoFilter shifted since 0.16 (#429) but plain
  `definedName` refs stayed put, pointing at stale cells after a row
  insert. All defined names now ride the same rewrite plane (only refs
  sheet-qualified to the edited sheet move; constants and external refs
  untouched; deleted targets become `#REF!`).
- **`-i` error paths could name the deleted temp file** (#483): every
  user-facing message across the five `saveSuffix` sites now names the
  target path.
- **Structural reprints emitted `", "` argument separators** (#484):
  rewritten formulas now serialize in Excel's file form (bare `,` at
  join points, string literals untouched) via
  `FormulaPrinter.printFileForm`; human-facing pretty-printers keep
  their spacing.
- **`-i` success messages printed the temp file** (#464): every
  in-place verb (`recalc`, `put`, `putf`, … ~40 commands) reported
  `Saved: ./.xl-inplace-….xlsx` — a path that no longer exists after
  the atomic move — instead of the target. `runWithOutput` now threads
  the display path, fixing the whole family at one seam.

## [0.19.0] "Canon" - 2026-08-03

Tracker-zero release: the wave-21 epilogue (col/row default styles, sheet
view modes, byte-canonical XML) plus a full sweep of everything that
remained on the board — DateTime arithmetic, data-table tear/seed lints +
`xl recalc --tables`, and the two deferred #430 fidelity halves.

### Added

- **Column/row default styles** (#445): `ColumnProperties.styleId` /
  `RowProperties.styleId` now emit on BOTH writer backends
  (`<col style=>`, `<row s= customFormat="1">`), remapped through
  StyleIndex exactly like cell styleIds — and the reader parses them
  back, so read→modify→write no longer silently drops a source's
  column styles. New `Sheet.withColumnStyle` / `Sheet.withRowStyle`
  intern into the StyleRegistry and merge with existing col/row
  properties. This is the mechanism professional workbooks use for a
  sheet-wide body font without touching the Normal style.
- **Sheet view modes + zoom variants** (#446): `SheetView.view`
  (`normal | pageBreakPreview | pageLayout`, validated),
  `zoomScaleNormal`, `zoomScaleSheetLayoutView`, and `topLeftCell` are
  authorable (set-or-remove on write, the zoomScale precedent), parsed
  back, and unknown foreign view values ride preservation. Finance
  books conventionally ship in page-break preview so the print extent
  is visible while editing.
- **Data-table lints + `xl recalc --tables`** (#442): `data-table-torn`
  flags a `<f t="dataTable">` record whose grid stopped holding together
  (a non-record formula inside the interior, `del1`/`del2` set by a
  structural delete, a ref with no room for its corner formula and axes,
  a required input gone without a del flag, a top-left that lost the
  record); `data-table-unseeded` flags an uncached interior in a
  `calcMode="autoNoTable"` book (opens BLANK — the #419 calc-mode
  doctrine), suppressed for records the seeder would skip. Both run in
  lint's raw-zip plane through the shared `FormulaKindCodec`, DOM/SAX
  finding-identical, O(1) in streaming mode. `xl recalc --tables` wires
  `DataTableSeeder` into the CLI recalc path — seeding runs after
  recalculation so tables substitute freshly computed precedents; the
  default pinned-cache path (#353/#430) is untouched.

### Changed

- **Excel-canonical XML forms** (#448): integral `sz` without a
  decimal point (`sz="10"`), theme tints in Excel's
  ≤17-significant-digit plain form with `tint="0"` omitted entirely,
  the mandatory gray125 placeholder fill written bare, and
  `sheetFormatPr` outline summary attributes (`outlineLevelRow/Col`)
  derived from actual row/col outline levels (graduated from preserved
  to modeled, the zoomScale precedent).

### Fixed

- **DateTime arithmetic over date cells** (#449): `=C28-C27` over two
  date cells failed with "Expected Numeric, got DateTime" — three
  numeric boundaries refused DateTime while two others already coerced.
  `TExprDecoders.decodeNumeric` (scalar operands, unary minus, percent,
  the Aggregate fold), `ArrayArithmetic.cellValueToNumeric` (broadcast
  operands), and `FunctionSpecsBase.extractNumericValue`/`coerceToNumeric`
  (SUM/MIN/MAX/COUNT/AVERAGE folds, SUMPRODUCT) now all reuse
  `CellValue.dateTimeToExcelSerial` — the writer's own conversion — so
  day counts, `=date+30` offsets, and aggregates over date columns
  evaluate. Arithmetic over dates yields a serial `Number` (Excel's
  model: date-ness is a number format, not a value type); booleans stay
  skipped in range aggregates, also Excel's behavior. Date constructors
  (DATE/EDATE/EOMONTH/DATEDIF) are untouched.
- **Theme-index swap on the SAX path** (#448): `DirectSaxEmitter` and
  `Comments` serialized theme colors via `slot.ordinal`, which swaps
  the dark/light pairs relative to OOXML theme indices — a Dark2 tab
  written through the streaming path came out Light2. Both paths now
  go through `themeSlotToIndex`.
- **`ca`/`aca` and `del1`/`del2` formula-record fidelity** (#435): the two
  deferred halves of #430 close. Plain formulas now carry their own
  CT_CellFormula calc flags (`FormulaKind.Normal(aca, ca)`), so a volatile
  `<f ca="1">NOW()</f>` survives dirty sheet regeneration on every reader and
  writer instead of losing the marking; boolean attrs still normalize, so
  LibreOffice's explicit `aca="false"` noise re-emits omitted (the schema
  default). A structural delete that removes a data-table input cell now keeps
  the record and sets `del1`/`del2` with that input omitted and the interior
  caches intact — Excel's own behavior — rather than degrading the cell to its
  cached constant; only an edit tearing the interior still degrades.
  **Source-breaking**: `FormulaKind.Normal` takes parameters now, so a bare
  `FormulaKind.Normal` value becomes `FormulaKind.Normal()` and
  `case FormulaKind.Normal =>` becomes `case _: FormulaKind.Normal =>`.

## [0.18.0] "Quill" - 2026-07-29

Authoring wave (wave 21, burn-down finale): the house sensitivity engine
becomes authorable, the last CLI surface gaps close, and the style model
learns the house dialect.

### Added

- **Two-variable Data Table authoring** (#419): `sheet.dataTable(range,
  rowInput, colInput)` authors native `<f t="dataTable">` interiors (the
  design-panel-verified Excel record placement) with cached-value seeding
  so `calcMode="autoNoTable"` books open clean; oversized interiors are
  guarded; `putf` still rejects raw `TABLE(` and steers to the API. Built
  on 0.16.0's `FormulaKind` preservation substrate — the field QC's
  "single biggest gap for house-dialect fidelity" closes.
- **AutoFilter CLI surface** (#432): `xl autofilter A1:M29` /
  `--clear` + batch twins over the wave-19 `AutoFilterState` tri-state —
  clear actively strips even a source-preserved filter; authored filters
  shift under structural edits. Replaces the zip-injection field recipe.
- **Row/column outline grouping** (#421): `group-rows 10:20 [--level N]
  [--collapsed]` / `group-cols E:H` / `ungroup-*` + four batch twins over
  the existing outline model, with Excel-faithful collapse semantics
  (members hidden, summary marker carried; ungroup clears markers without
  resurrecting preserved outlines). Batch operations: 27 → 32.
- **`CELL()` — the house self-label idiom** (#424): volatile, with the
  corpus arms `"filename"` (empty pre-save, path+sheet post-save),
  `"address"`, `"row"`, `"col"`; unsupported arms yield clean per-cell
  errors. 109 registry functions.
- **Accounting underline variants** (#423, **breaking**):
  `Font.underline: Boolean` → `Underline` enum (`None | Single | Double |
  SingleAccounting | DoubleAccounting`) across parse/emit/DXF/renderers —
  the period-role band idiom (`singleAccounting`) round-trips typed. A
  `@deprecated withUnderline(Boolean)` bridge and the dsl `.underline`
  keep 0.17.0 sources compiling.
- **Configurable workbook Normal font** (#425):
  `WorkbookMetadata.defaultFont` drives font 0 + the xfId-0 cellStyleXf on
  both backends with a read path — generated house books default to Times
  New Roman instead of Calibri; books with a non-default Normal keep it.
- **Pie per-slice colors** (#418): `--series-colors` on pie charts maps
  tokens to explicit `<c:dPt>` solid fills via the new typed
  `Series.pointFills` (round-trips; fewer colors than slices fall back to
  the accent cycle).

### Fixed

- **Name→name chains resolve in range slots** (#411): `=SUM(alias)` where
  `alias` refers to another name now resolves (cycle-guarded) instead of
  `#VALUE!`; the zero-consumer `given cellRange: ArgSpec[CellRange]` is
  deprecated with the `rangeLocation` migration hint; `shiftChartRefs` no
  longer drops series fills (latent, fixed in passing by #418's model
  work).

## [0.17.0] "Parity" - 2026-07-29

CLI & fidelity correctness wave (wave 20): display parity between every
numFmt path, batch/CLI ergonomics, sheet-lifecycle bookkeeping, and the
remaining comment/sheet-default round-trip gaps.

### Fixed

- **Streaming styles emit canonical builtin numFmt ids** (#408):
  `StylePatcher.findOrAddNumFmt` hand-rolled its own table with three
  wrong mappings — Decimal wrote id 4 (thousands separators appeared),
  Percent wrote 10 (`12%` gained decimals), Currency wrote 44 (accounting
  semantics leaked in). Every non-Custom arm now delegates to the
  canonical `NumFmt.builtInId` (Decimal→2, Percent→9, Currency→7), so the
  streaming path — including `--stream put` detected formats from #431 —
  renders identically to the in-memory writer.
- **Built-in display arms unified onto FormatCodeParser** (#410):
  `NumFmtFormatter`'s enum arms hand-rolled rendering that diverged from
  the same format code through `FormatCodeParser` — `PercentDecimal`
  showed `15.6%` where Excel shows `15.60%`. Built-in arms now render via
  `FormatCodeParser(NumFmt.formatCode(fmt))`, property-tested identical
  to the file-declared path for every built-in variant.
- **Batch `put` values[] honors the op-level `format`** (#416):
  `{"op":"put","ref":"A1:A2","values":[1,2],"format":"0.00%"}` silently
  wrote General cells (the field was accepted-and-ignored). The op-level
  format now threads into every element with exact single-put semantics —
  native numbers carry it, strings parse according to it (including the
  #438 explicit-date rejection), booleans/nulls stay bare — on both the
  in-memory and streaming batch paths.
- **Sheet-scoped defined names survive sheet order mutations** (#434):
  `removeAt`/`insertAt`/`reorder` never remapped
  `DefinedName.localSheetId`, so sheet-local names (and verbatim-preserved
  print names) attached to the wrong sheet after any add/remove/reorder.
  All three now remap scopes (names scoped to a removed sheet are
  dropped, matching Excel).
- **remove-sheet prunes its orphaned chart/drawing parts** (#417):
  deleting a sheet carrying charts left `xl/charts/*`, `xl/drawings/*`,
  their `.rels` and `[Content_Types]` overrides as dead weight. Parts
  reachable only via the removed sheet's relationship closure are pruned;
  anything referenced by a surviving part (shared images) survives.
- **Comment round-trip fidelity** (#433): a file-authored comment whose
  first run already spells the author prefix no longer gains a second
  synthesized prefix, and run colors (`<color indexed=…>`) survive —
  raw rPr payloads now ride through rewrite byte-faithfully.
- **Usage errors name their flags** (#422): every write verb without
  `-o` now says `<verb> requires -o <out.xlsx> (or -i to modify in
  place)` instead of `Error: Internal: output required`, and `xl lint
  <file>` accepts the positional file form.

### Added

- **`<sheetFormatPr>` write path** (#426): `Sheet.defaultRowHeight` /
  `defaultColumnWidth` now emit on both writer backends (and populate on
  read), so from-scratch books can set sheet-default grid metrics (house
  grids want 12.75); unmodeled attrs of a preserved `sheetFormatPr` ride
  through dirty writes.
- **`Sheet.named(name): XLResult[Sheet]`** (#420): the documented
  dynamic-name factory beside the literal-specializing transparent-inline
  `Sheet.apply`, ending the literal-vs-dynamic return-type surprise in
  scripts; scripting docs and skills now explain the split.

## [0.16.0] "Bedrock" - 2026-07-29

Structural-integrity wave (wave 19) plus two follow-through fixes: the
2026-07-22 field-gotcha audit's corruption/degradation class closed —
structural edits no longer poison files (and re-bake fresh caches before
writing), formula records survive rewrites, bytes reads preserve like
path reads, positional `put` detects like batch, and `xl lint` catches
what Excel refuses.

### Fixed

- **Positional `put` uses smart type detection** (#431): `xl put A1
  2026-03-31` previously stored TEXT (only batch `put` detected), silently
  breaking XIRR/EOMONTH-class formulas downstream. Positional values now
  route through the same currency/percent/ISO-date/number/boolean
  detection as batch — including the `--stream` path, which also gained
  detected-format style writing that preserves existing cell styling —
  with `--no-detect` for literal-text parity with batch `detect:false`.
  Explicit batch `format:"date"/"datetime"/"time"` on an unparseable
  string is now an **error** instead of a Text cell wearing a date format.
  Detection stays deliberately ISO-date-only (`m/d/yyyy` remains text;
  documented in LIMITATIONS).

- **Structural edits no longer poison rewritten sheets** (#427):
  `insert-rows`/`delete-rows`/`insert-cols`/`delete-cols` re-printed every
  formula on every sheet with a leading `=` inside `<f>` (openpyxl read
  them back as `==A4*2`). Shifted formulas now re-print equals-free (the
  model's canonical form) and their caches are deliberately invalidated —
  a structural edit can change referenced aggregates (a delete that
  shrinks a `SUM` range) and position-sensitive results (`ROW()`), so a
  preserved cache could ship silently-wrong values. A formula whose
  reference is fully deleted degrades to `#REF!`. The four structural CLI
  commands then end with one global recalculate before writing (the #352
  batch contract: failing cells stay uncached, the file is written
  regardless) — so `insert-rows` output carries fresh-correct `<v>`, never
  stale or absent ones. Library API callers use `recalculate()` /
  `writeRecalculated` for the same effect.
- **Range shifts clamp at the sheet edge** (#428): a full-height range
  (CF sqref `A1:XFD1048576`, DV, merges) shifted past row 1,048,576 /
  column XFD on insertion — `A144:XFD1048578`-class output that **Excel
  refuses as corrupt** (LibreOffice opens it silently). `shiftRangeOnAxis`
  and `FormulaShifter` now clamp range ends at the sheet maxima (a range
  whose start passes the edge drops; formula refs shifted past it go
  `#REF!`), mirroring the existing `SharedFormula.shiftedIndex` idiom.
- **Excel-authored dataValidations, print areas, tables, and autoFilter
  shift under structural edits** (#429): the DV typed parse rejected any
  validation carrying `showInputMessage`/`showErrorMessage` (Excel stamps
  both on virtually every one) into an inert `Preserved` payload, and
  `shiftAxis` skipped pageSetup print areas, tables, and preserved
  autoFilter entirely — validations silently detached from their data. A
  new `SqrefShift` engine shifts preserved-payload sqref/ref tokens
  (prologue-aware, clamped per #428), print areas extend like Excel's, and
  the writer's clean-passthrough check correctly goes dirty when anything
  shifted.
- **Array and data-table formula records survive rewrites** (#430):
  `<f t="array" ref=…>` lost its CSE marker and `<f t="dataTable" …/>`
  interiors **baked to static constants** on any sheet rewrite — the
  GH-370 failure class applied to two-variable Data Tables (the house
  sensitivity engine). `CellValue.Formula` gained
  `kind: FormulaKind` (`Normal | ArrayFormula | DataTable`) carrying
  `ref`/`dt2D`/`dtr`/`r1`/`r2` through read → model → dirty write on both
  writer backends, with structural edits shifting record payload geometry.
  Display renders a derived `TABLE(r1, r2)` text; evaluator treats
  uncached data-table cells as totals-safe. Follow-ups filed as #435.
- **Bytes-based reads preserve like path reads** (#412):
  `XlsxReader.readFromBytes` constructed no `SourceContext`, so
  read-bytes→write dropped every preserved-but-unmodeled workbook child
  (`externalReferences`, `workbookProtection`, `pivotCaches`, …) and
  unknown part. Bytes reads now carry a bytes-backed source, and
  `write(read(path)) ≡ write(readFromBytes(bytes))` is law-tested
  byte-identically. (API change: `SourceContext.sourcePath: Path` →
  `content: SourceContent` — `SourceContent.OnDisk(path) | InMemory(bytes)`;
  `SourceContext.fromFile` unchanged.)
- **ExcelIOSpec wall-clock flake** (#414): the "single-pass is faster than
  auto-detect" timing race (the suite's only known parallel-load flake) is
  replaced by structural assertions — byte-identical hinted output plus a
  mid-stream probe proving the hinted path streams to the destination in
  one pass. Verified 100/100 under saturated load where the original
  failed 3–4/25.

### Added

- **`xl lint` extensions** (#413): chartsheet/dialogsheet child-order
  tables, the externalLink part's own `<externalBook r:id>` chain,
  `[Content_Types].xml` registration for present-and-referenced parts, an
  O(1) SAX scanning mode — and a new `ref-out-of-bounds` check flagging
  any `sqref`/`ref`/`dimension` past row 1,048,576 / column XFD (the #428
  corruption class Excel refuses; lint previously reported such files
  clean).

## [0.15.0] "Fidelity" - 2026-07-17

Field-hardening from the first production QA cycle (FinAgent LBO build):
every open issue closed — the numFmt round-trip corruption, the
post-round-trip XIRR poisoning, blank-arg parity, names in lookup
positions, LibreOffice-invisible charts, and an Excel-repair-class lint.

### Fixed

- **Custom numFmt round-trip corruption** (#404): a `<numFmt>` declaration
  whose formatCode equals a built-in (`"0.00%"`, `"#,##0"`, …) no longer
  degrades to `formatCode="General"` on read→write. The reader now keeps
  `<numFmts>` declarations verbatim as `Custom(code)`, and the writer
  gained a total `NumFmt.formatCode` inverse (shared with DxfCodec) so the
  `"General"` fallback is gone from both backends. Round-trip laws cover
  built-in-colliding codes (the property generators previously dodged them
  deliberately), plus a corpus law over every committed fixture. Whole-code
  `"General"` (ECMA-376 §18.8.30) renders as General, fixing
  `TEXT(n,"General")` too. Display deltas (deliberate, Excel-correct):
  file-declared `"0.00%"` renders `15.60%` (was `15.6%` via the collapsed
  enum arm); ThousandsSeparator/ThousandsDecimal/Currency enum arms now
  round HALF_UP on the exact BigDecimal, matching Excel (`1234.5` under
  `#,##0` → `1,235`).
- **XIRR/XNPV date ranges accept raw serial Numbers** (#405): the
  range-date decode used by XIRR/XNPV (and NETWORKDAYS/WORKDAY holiday
  ranges) now coerces serials like the nine scalar date functions have
  since #385 — a write→read→recalculate cycle no longer poisons returns
  blocks whose date anchors re-read as serial Numbers (mixed
  serial/DateTime ranges coerce uniformly; blank/invalid cells still
  error, cashflow strictness untouched).
- **Variadic direct blank args are ignored, not coerced to 0** (#395):
  `=COUNT(A1, A2)` with blank A2 returns 1 (was 2), `=AVERAGE` no longer
  inflates its denominator, direct text/bool refs follow the same
  range-triage as range args, and `=AVERAGE(blank, blank)` yields
  `#DIV/0!`. `=COUNTBLANK(A1)` on a blank stays 1 — and `=COUNTBLANK(5)`
  wrongly returning 1 is fixed as a bonus.
- **Decoder coercion parity** (#396): `decodeAsInt` gained the
  Empty→0, numeric-text, and cached-formula arms its ScalarCoercion mirror
  already had (`=LEFT("hello", A1)` with blank A1 returns `""`);
  `decodeAsDate`/`coerceDate` gained Empty and Bool arms
  (`=YEAR(A1)` on a blank returns 1900, matching Excel's serial-0;
  `DAY(blank)` returns 1 — Excel's phantom "January 0" is unrepresentable,
  documented). 1904 date system remains out of scope.
- **Cross-sheet range args read the target sheet** (#394, latent bug):
  INDEX/MATCH/XLOOKUP/XIRR/NPV over a sheet-qualified range previously
  read the formula's own sheet silently; they now resolve the qualified
  target.
- **Internal hyperlink targets normalize a leading `#`** (#406):
  `{"op":"hyperlink"}` (and `Cell.withHyperlink`) with `"#Sheet1!A1"`
  writes `location="Sheet1!A1"`; external URLs with fragments untouched.
- **Preserved CT_Workbook children re-emit in schema position** (#397):
  `externalReferences`, `workbookProtection`, `pivotCaches`, … no longer
  land after `extLst` on rewrite (an Excel-repair-class violation xl
  itself produced); a `WorkbookPreservationInvariantSpec` now guards the
  slotting.

### Added

- **Defined names and sheet-qualified refs in range-typed argument slots**
  (#394): `=VLOOKUP(x, named_table, 2)`, `=SUMIF(named_range, ">1")`,
  `=XIRR(S!A1:B1, S!A2:B2)` (context-free/ad-hoc eval), and sheet-scoped
  names (`=Model!case`) all parse and evaluate. `RangeLocation.Name` and
  `TExpr.SheetNameRef` are new (additive) enum cases — downstream
  exhaustive matches need new arms, as with `NameRef` in 0.13.0. Names
  may contain `.` and `\` (`Sales.Total`). Non-range name targets in
  range slots produce clean error values, never crashes. External-workbook
  ranges in these slots now parse and follow the cached-external pinning
  (#353) instead of being rejected.
- **Per-series chart styling** (#407): every emitted series carries
  explicit type-appropriate `<c:spPr>` — bar/column fills, line strokes
  (`a:ln`), pie per-slice `dPt` fills — cycling the modern theme accents
  (now exposed as `DefaultTheme.accents`) so LibreOffice renders
  chart-add output out of the box. `--series-colors "#307FE2,#005670"` on
  `chart add`, a new `chart` batch op mirroring it, and `<c:tx>` always
  emitted (default "Series N"). Chart self-coherence law is now
  `emit∘parse∘emit == emit` plus exact round-trip on fully-explicit
  charts.
- **`xl lint`** (#397): validates raw package structure — CT_Workbook /
  CT_Worksheet child-order violations and r:id references that are
  unresolvable, wrong-typed, or target missing parts (the classes Excel
  repairs loudly and every lenient reader accepts silently). Runs on raw
  zip parts (never the parsed model), `--format text|json`, exit codes
  0 clean / 1 findings / 2 error. xl's own output lints clean.

## [0.14.0] "Candor" - 2026-07-16

Errors tell the truth now: Excel error values are first-class evaluation
results (the #344 typed-result refactor — the campaign's final deliberate
divergences closed), and full calcPr authoring retires tjc-modeling's last
zip patch. This completes the replication-campaign roadmap: W1–W7 shipped
across 0.12.7, 0.13.0, and 0.14.0.

### Added

- **Full calcPr authoring** (#400): `CalcPr` models `calcMode`
  (manual/auto/autoNoTable), `fullCalcOnLoad`, and `calcId` alongside the
  iterate triple — a from-scratch workbook can author the TJC house
  `<calcPr calcId="191029" calcMode="autoNoTable" iterate="1"/>` exactly,
  retiring tjc-modeling's last post-write zip patch. Reader populates the
  new fields; preserved-but-unmodeled attrs (`refMode`, `concurrentCalc`,
  …) still ride through byte-faithfully, and a `None` field never strips a
  preserved attribute. Freshly-authored calcPr attributes now emit in
  deterministic ascending order on both writer backends.

### Changed

- **Excel error VALUES are first-class evaluation results** (#344): `=1/0`
  now evaluates to `Right(CellValue.Error(#DIV/0!))` — catchable by
  IFERROR/ISERROR, cached by `recalculate()` (written as `t="e"` cells),
  rendered by the CLI as `#DIV/0!` — instead of failing the whole formula.
  Aggregates propagate error elements per Excel policy (SUM/MIN/MAX/AVERAGE/
  SUMPRODUCT propagate — including raw ranges and SUMIF-matched cells —
  while COUNT skips and COUNTA counts); AND/OR/NOT evaluate arguments
  eagerly and return the first error; scalar comparisons AND equality
  propagate (`=1=#REF!` no longer swallows to FALSE); numeric domain
  failures carry op-level Excel codes (`=2^1024` → `#NUM!`, SQRT/LOG/LN
  domains → `#NUM!`, `MOD(x,0)` → `#DIV/0!`, RANK → `#N/A`); mismatched
  broadcast dimensions pad with `#N/A` per Excel; literal `"TRUE"`/`"FALSE"`
  text coerces in condition positions. Host failures (parse errors, missing
  sheets, cycles) remain loud `Left`s — the boundary is law-tested, and
  `RecalcResult` distinguishes cached error values (`excelErrors`) from
  host failures (`errors`). Design record: `docs/design/error-propagation.md`.

### Fixed

- **xl-agent robustness** (#344 items 7–9): `pause_turn` stops auto-resume
  with bounded re-sends (usage summed across resumes, container id
  preserved past strategy request configuration — a real bug found by
  adversarial review); errored tasks now count in benchmark summary totals
  (reported distinctly, never as passes); the engine's last-resort trace
  writer never overwrites a skill-saved trace (fallback lands suffixed).

## [0.13.0] "Fixpoint" - 2026-07-16

The replication-campaign feature train (waves 13–16): professional models
now parse (`=+`, `%`, defined names), compute (coercion parity, opt-in
iterative recalculation for circular schedules), author (data validation,
calcPr, comments/CF via Patch, text rotation, tab colors, scrolled panes),
and finish (appearance/print-setup/cf CLI) — end to end, no XML surgery.

### Added

- **Sheet appearance & print-setup CLI commands** (#358, completing the
  issue): `sheet-view --gridlines on|off --zoom N [--tab-selected]`,
  `tab-color <color>|--clear` (hex, named, `rgb()`, and new
  `theme:<slot>[:<tint>]` syntax), `page-setup --orientation --scale
  --fit-to-width/--fit-to-height/--fit-to-page`, and `header-footer`
  (odd/even/first) — each with a batch-op twin. The full deliverable
  finish (gridlines off, zoom 85, tab colors, landscape + fit, confidential
  footer) is one batch file with zero XML patching.
- **Conditional-formatting CLI** (#324): `xl cf add --range A1:A10 --rule
  'cellIs:greaterThan:100' --bold --bg #FFC7CE` (+ `cf list` and a batch
  `cf` op) — colon rule DSL covering cellIs/between/expression/colorScale/
  dataBar/top10/text families with clean errors; priorities auto-stamp.
- **Batch `putf` format field** (#356): `{"op":"putf","ref":"C1",
  "value":"=A1*2","format":"#,##0.0"}` applies the numFmt with the formula
  in all three variants (single, `values[]`, `from`-dragging), on both the
  in-memory and streaming batch paths — no more second `style` pass.
- **Rasterizer diagnostics** (#359): failed PNG/PDF exports now name the
  probed backend chain, point at `xl rasterizers`, and say when you're on
  the native binary (where Batik is unavailable by design) with one-liner
  installs; `xl rasterizers` gains explicit native-image awareness.

### Changed

- **JSON formula cells carry a dedicated `formula` field** (#357):
  `view --format json` now always emits `{ref, type:"formula", formula,
  value, formatted}` — `value`/`formatted` hold the computed/cached value.
  Previously, under `--formulas`, `value` held the formula *text* and the
  computed value was absent; consumers keying on `value` there were reading
  the misfeature this fixes. CSV/markdown behavior is unchanged.

- **Defined-name resolution in formulas** (#384): `=IF(case=2,…)`,
  `=entry_mult*ltm_ebitda`, `=SUM(rev_range)` parse, evaluate, and
  round-trip byte-faithfully via a dedicated name AST node — workbook- and
  sheet-scoped names (sheet-scoped shadows global per OOXML), constants,
  ranges, and name→name chains with a cycle guard; unresolvable names are
  clean per-cell errors. Names contribute dependency edges, so
  `recalculate()` orders name-gated formula families correctly — on one
  real LBO gold this class was 926 of 1,571 recalc-probe rejections.
- **Opt-in bounded iterative recalculation** (#373, completing part b):
  `recalculate(IterativeCalc(maxIter, maxChange))` Jacobi-fixpoints
  declared cycles (seeded at 0, per-Excel keep-last-values on maxIter,
  dependents evaluate off converged values, clock pinned across
  iterations, per-cell containment inside the loop); default
  `recalculate()` still isolates cycles as errors.
  `IterativeCalc.fromCalcPr` bridges the workbook's authored calcPr.
  Circular LBO debt schedules now verify end-to-end.
- **MROUND** (#386): the 108th registry function —
  `multiple × ROUND(number/multiple)`, `MROUND(x, 0) = 0`, sign-mismatch
  errors — the standard term-loan sizing idiom.

### Fixed

- **Coercion parity with Excel** (#385): raw serial `Number` cells coerce
  in date positions (YEAR/MONTH/DAY/EOMONTH/EDATE/DATEDIF/NETWORKDAYS/
  WORKDAY/YEARFRAC — professional workbooks store dates exclusively as
  serials), and blank cells coerce to 0 in scalar numeric positions
  (`=A1+1`, `=-A1`, `=A1%`) — while range aggregates still skip blanks and
  error cells still propagate. Two real-model recalc-probe rejection
  classes eliminated.

- **Data-validation authoring** (#375): typed list dropdowns —
  `sheet.withDataValidation(range, DataValidation.list("\"Yes,No\""))` or a
  range-ref formula — with allowBlank/showDropdown (OOXML's inverted
  `showDropDown` handled), multi-range sqref, structural-edit range
  shifting, and read-side parse into the model (read→edit→write keeps
  validations on rewritten sheets); unmodeled validation kinds survive
  byte-faithfully as `Preserved`, mirroring conditional formatting.
- **calcPr authoring** (#373, part a): `WorkbookMetadata.calcPr` /
  `Workbook.withCalcPr(CalcPr(iterativeCalculation, maxIterations,
  maxChange))` emits `<calcPr iterate iterateCount iterateDelta/>` on
  scratch builds and overlays onto preserved calcPr (calcId/refMode
  survive) — from-scratch replicas of circular models open in Excel with
  iterative calc ON. Bounded iterative evaluation (part b) remains open.
- **Patch comment + conditional-format cases** (#379):
  `Patch.SetComment` / `Patch.SetConditionalFormat` with DSL operators
  (`ref.comment(...)`, `range.conditionalFormat(rule)`) — section builders
  composed as patches can now attach provenance comments and CF rules;
  auto-priority stamping routes through `Sheet.conditionalFormat`.
- **Text rotation** (#380): `Align.textRotation` (0–180 + 255 stacked, with
  `CellStyle.rotated(deg)` accepting Excel-UI negative degrees) — rotated
  sensitivity-grid captions author, serialize on both backends, stream
  through `StylePatcher`, and participate in style dedup correctly.
- **Runtime column handles** (#361): `Column.parse("D")` and a total
  `RefType.col` — column-oriented builders can fold over runtime letters
  (`Column.parse(c)` → `setColumnProperties`) with no compile-time literal.
- **Recalculating write** (#360): `Excel.writeRecalculated(wb, path)` (xl
  aggregator/scripting prelude) recalculates, writes the cached workbook,
  and returns the `RecalcResult` — the one-call answer to the
  "wrote blanks because nothing recalculated" footgun; formula errors are
  data (the file still writes; inspect `result.errors`).

- **Excel percent postfix operator** (#355): `=A1*10%`, `=10%`, `=(1+5%)^2`
  parse, evaluate (`10%` → exact `0.1`), broadcast over ranges (`=A1:C1%`),
  and print back byte-identically (never rewritten to `/100`); precedence
  matches Excel (`2^3%` ≡ `2^(3%)`), and deep `%` chains respect the
  parser's nesting guard.
- **Leading unary plus preserved through print** (#374): `=+A1`,
  `=+Model!B2`, `=++A1`, `=2^+2` round-trip byte-for-byte via a dedicated
  identity AST node — replicated formula text now matches professional-model
  sources exactly. This deliberately reverses #271's printer normalization
  (`=+A1` no longer prints as `=A1`); evaluation is unchanged (pure
  identity), and references under `+`/`%` still shift on drag and
  structural edits and contribute dependency edges.
- **Freeze panes read into the model** (#372): the reader populates
  `Sheet.freezePane` from `<pane>` (frozen and frozenSplit states), so
  read→modify→write keeps freeze state through model regeneration and
  typed dumps see it; `SheetView` gains `tabSelected`. Unmodified sheets
  still round-trip byte-identically.
- **Scrolled frozen panes** (#382): `FreezePane.At` carries an optional
  scroll target (`freezeAt(anchor, scrolledTo)`), representing
  `<pane ySplit="9" topLeftCell="F40"/>` — frozen at one row, scrolled to
  another; structural edits shift both refs.
- **Sheet tab color, model half** (#358): `Sheet.tabColor: Option[Color]`
  (rgb and theme+tint forms) with `withTabColor`, read + write on both
  writer backends with preserve-if-None semantics and schema-correct
  `sheetPr` child order. CLI exposure remains open in #358.

## [0.12.7] "Integrity" - 2026-07-16

File-integrity wave from the tjc-modeling byte-exact replication campaign
(#327, #328, #378, #381, #383, #387, #388): every workaround that campaign
shipped as post-write zip surgery is now unnecessary — packages are
self-consistent, schema-valid, and `recalculate()` is total.

### Fixed

- **Property-only rows survive scratch-build writes** (#381): rows carrying
  only `RowProperties` (height/hidden/outline via `setRowProperties`, no
  cells) now emit their `<row>` element on the default writer backend —
  spacer-row heights and collapsed outline groups no longer vanish. The
  streaming (SaxStax) backend already handled this; backends now agree,
  pinned by cross-backend parity tests.
- **Formula cells keep cached DateTime results** (#378): `=TODAY()`,
  `=EDATE(...)`, `=EOMONTH(...)` cells written after `recalculate()` now
  carry their cached value as an Excel serial in `<v>` (with `t="n"`) on all
  three writer backends, so `data_only` readers, pandas, and previewers see
  values instead of blanks. The cats-effect streaming writer also gained the
  missing `t="str"` mapping for cached text.
- **Comment rich runs are schema-valid** (#383): run properties in
  `xl/comments*.xml` (and freshly-authored shared-string/inline rich runs)
  emit `<rFont val=…/>` per CT_RPrElt instead of the styles.xml `<name>`
  shape — strict parsers (openpyxl) can open XL-authored comments again.
  The reader now parses `<rFont>` (real Excel comments no longer silently
  lose their font) while still accepting legacy `<name>` files.
- **Modified sheets keep their source part names** (#327): on source-backed
  writes, a modified sheet's output part, its rels, and the workbook-rels
  reconciliation all derive from one identity-resolved source path — writes
  against Excel-reordered files no longer fail with a duplicate-zip-entry
  `IOError` when an index-derived name collides with an unmodified
  neighbor's part.
- **Removing a sheet's last comment prunes its package footprint** (#328):
  a cell-edit write that drops a sheet's final comment no longer leaves the
  orphan comments/VML `[Content_Types].xml` overrides, dangling sheet rels,
  or `legacyDrawing` reference behind; other sheets' comments survive, and
  foreign part dialects (openpyxl naming) prune by resolved path.
- **Scratch workbooks with theme colors ship a theme part** (#387): writing
  a from-scratch workbook whose styles (or conditional-formatting dxfs)
  reference `Color.Theme` now emits a default Office `xl/theme/theme1.xml`
  plus its content-type override and workbook relationship — packages are
  self-consistent for strict consumers. RGB-only workbooks gain nothing;
  source-backed writes keep preserving the original theme.
- **Financial-function divergence is contained per-cell** (#388): `IRR()`
  Newton divergence (and the same overflow class in XIRR/XNPV/NPV and the
  TVM family) returns a per-cell evaluation error instead of throwing
  `ArithmeticException` out of `recalculate()`; a defense-in-depth backstop
  in the workbook evaluator guarantees recalculation is total even if a
  future function forgets to guard.

## [0.12.6] "Fieldwork" - 2026-07-15

Production-feedback hardening from agent-fleet use on real deal workbooks
(#349–#354, PRs #363–#368): external-workbook references parse and keep their
Excel caches, batch writes recalculate, output truncation is visible,
DOCTYPE-bearing workbooks read, the native binary reports real parse errors,
and linux-arm64 binaries ship.

### Added

- **`xl recalc` command** (#352): recalculate any workbook from the CLI
  (`xl -f model.xlsx -i recalc`), reporting per-cell formula errors without
  failing the write.
- **Truncation reporting** (#351): `view`/`search` now say when `--limit`
  (default 50) clips output — a `… showing N of M rows` trailer in markdown,
  a stderr notice for csv (stdout stays machine-parseable), and
  `truncated`/`totalRows` fields in json; `--limit 0` means unlimited, and
  `search` reports its true match total.
- **linux-arm64 native binaries** (#354): the release matrix builds on
  `ubuntu-24.04-arm` with arch-safe cache keys and a per-platform binary smoke
  test; the generated installer maps `Linux-aarch64` and fails loud when an
  asset is missing instead of installing an error page.

### Fixed

- **External-workbook references parse and pin their Excel caches** (#353):
  `[2]Book1!A1` / `'[3]Sheet Name'!B2` forms parse to a dedicated AST node
  with exact printer round-trip and anchor-aware shifting; they contribute no
  dependency edges, `recalculate()` preserves the Excel-written cached value
  of external-formula cells verbatim (dependents compute from those caches),
  uncached external cells report a clear per-cell error instead of
  `UnexpectedChar([`, and one such formula no longer poisons evaluation of
  the rest of the workbook. Resolving external workbooks / reading
  `externalLinks` cache parts remains future work.
- **Batch writes recalculate** (#352): cell-mutating `batch` runs end with one
  global recalculation, so `putf` cells carry cached `<v>` values (previously
  blank in `data_only` readers, pandas, and previewers); formula errors are
  surfaced in the batch summary without aborting the write. Also fixes a
  latent core bug: recalculated caches now survive surgical writes of
  disk-read workbooks (the modification tracker never saw cache-only changes,
  so the writer preserved stale worksheet XML verbatim); sheets whose caches
  are unchanged still ride byte-for-byte preservation.
- **Benign leading DOCTYPE no longer rejects core parts** (#350): a
  `<!DOCTYPE …>` prolog (with or without an internal subset) on
  workbook/sheet/styles/sharedStrings parts is stripped by a conservative
  scanner before parsing — the parser itself stays fully locked down
  (doctype disallowed, external entities off) — and core-part parse errors
  now carry line/column plus the offending construct. A hostile-but-valid
  fixture joins the corpus laws.
- **Native-image parse diagnostics** (#349): the JDK-internal Xerces/Xalan
  message bundles are registered for native-image, so the shipped binary
  reports real parse errors (line/column and reason) instead of
  `Could not load any resource bundle by …XMLMessages`; the release workflow
  now smoke-tests every native binary against a valid and a malformed
  workbook.

### Docs

- **Skill field-gotchas refresh** (#362): production-verified gotchas,
  warning triage, and 0.12.5 recalculation notes in the `xl-cli` and
  `xl-scripting` skills (updated again in this release for the fixes above).

## [0.12.5] "Memo" - 2026-07-13

Kills an exponential blowup in the formula evaluator on recursive multi-branch
models (the LBO debt-schedule shape) — hours of CPU down to milliseconds — and
moves whole-workbook recalculation onto a single workbook-level dependency
order.

### Fixed

- **Recursive uncached-reference evaluation is memoized per pass** (#346): an
  uncached formula reference (`CellValue.Formula(_, None)`) was recursively
  re-evaluated once per *path* through the dependency graph — exponential on
  multi-branch recursive chains (an LBO debt schedule at ~800 formulas ran for
  hours at 100% CPU; the repro in `RecalcPerfSpec` never finished at n=24
  periods). A pass-local memo (`Evaluator.EvalMemo`, keyed by sheet identity
  then ref) threads through recursive evaluation, `EvalContext`, and the
  aggregate/array uncached-cell readers, so each distinct cell evaluates at
  most once per top-level evaluation — Excel's own one-computation-per-cell
  semantics. Errors memoize too (a cycle no longer re-burns the depth guard
  per path). The n=24 repro drops from unbounded to milliseconds.
- **`Workbook.recalculate()` orders cells workbook-level, not per sheet**
  (#346): recalculation now builds one qualified (sheet!cell) dependency graph
  (`DependencyGraph.fromWorkbookBounded`, ranges bounded by each *target*
  sheet's used range), prunes cycles with a workbook-level Tarjan pass, and
  evaluates a single global topological order threading the partially
  evaluated workbook — every precedent, same-sheet or cross-sheet, is computed
  exactly once before its dependents instead of being re-derived on demand
  against the original uncached snapshot. Consequences: mutually-referencing
  sheets recalculate in linear time; cross-sheet aggregates over uncached
  formula cells read computed values regardless of sheet order; **cycles that
  span sheets are now detected and reported as circular** (participants
  circular, downstream blocked, acyclic remainder evaluates) instead of
  surfacing as depth-guard evaluation errors. The GH-274/GH-301 dynamic
  (INDIRECT/OFFSET) evaluate-last bucket and cache-strip semantics are
  preserved, with the closure now workbook-level.

## [0.12.4] "Carriage" - 2026-07-09

Wave 11: elementwise error semantics through array operations, and loud benchmark
failure diagnostics. Follow-up divergences tracked in #344.

### Fixed

- **Errors carry elementwise through array operations** (#337): comparisons and
  arithmetic over arrays containing error values produce the error *as that element*
  (`=10/A1:A3` with a zero spills `{10, #DIV/0!, 5}`) instead of failing the whole
  formula. Left operand's error wins for binary ops; per-element division by zero
  yields `#DIV/0!`; uncoercible text yields `#VALUE!`. New invariant, property-tested:
  broadcast operations return a formula error only for dimension mismatch.
- **Unused IF/IFS branch errors no longer poison the array path** (#339):
  `=SUM(IF(A1:A2>0,A1:A2,1/0))` on all-positive data evaluates — branch failures
  demote to error elements that unselected positions discard, per Excel CSE.
  Scalar-path branch laziness is unchanged and pinned.
- **Aggregates fail loudly on carried errors instead of silently mis-summing**:
  SUM/MIN/MAX/AVERAGE/SUMPRODUCT over expression arrays containing an error value
  return a formula error naming the Excel code (previously SUMPRODUCT coerced error
  elements to 0 — a silently wrong number). COUNT keeps Excel's ignore-errors
  behavior; the guards remain IFERROR-catchable.
- **Benchmark truncations are loud** (#340, internal xl-agent): the agent loop now
  captures `stop_reason` — `max_tokens`/`refusal`/`pause_turn` turns surface as case
  errors in reports, glyphs, and traces instead of reading as clean completions;
  default per-iteration output cap raised to 32,768 with a new `--max-tokens` flag;
  partial usage is recovered from completed turns; engine-level failures leave a
  metadata trace; all-errored tasks render red; stream lines carry the skill name.

### Changed

- New `EvalError → CellError` demotion table (`#DIV/0!`, `#REF!`, `#VALUE!`);
  circular references remain fatal formula errors. Documented divergences from
  Excel (pow-overflow `#VALUE!` vs `#NUM!`, AND/OR error aborts, scalar error
  refusals, aggregate error-value returns) are enumerated in #344.

## [0.12.3] "Parity" - 2026-07-09

Waves 10–11: evaluator correctness gaps found by live SpreadsheetBench dogfooding, plus the
xl-agent benchmark refresh that found them.

### Fixed

- **Excel comparison semantics** (#335): ordered comparisons (`<` `<=` `>` `>=`) no longer
  raise `TypeMismatch` on text operands. Comparisons now follow Excel's total order — text
  compares case-insensitively and lexicographically, cross-type rank is
  `number < text < logical` with `FALSE < TRUE`, dates compare by their Excel serial,
  and empty cells coerce to the other operand's zero value (`0` / `""` / `FALSE`) — uniformly
  in scalar and array/broadcast paths (`=SUMPRODUCT((B1:B2<"z")*1)` works).
- **Array-aware IF; evaluator crash family eliminated** (#333): `=MIN(IF(range>0,range,99))`
  and friends no longer escape the total-function boundary with a `ClassCastException`
  (a raw GraalVM stack trace in the native CLI). IF broadcasts array conditions elementwise
  per Excel CSE semantics; scalar IF keeps lazy branch selection.
- **AND/OR aggregate over array conditions; NOT and IFS broadcast** (#338): logical
  functions fold arrays per Excel (AND=forall, OR=exists) instead of silently collapsing to
  the top-left element; `=NOT(range>0)` spills elementwise; IFS array conditions follow CSE
  chaining. Cross-argument short-circuit and scalar laziness are preserved.
- **Benchmark failure diagnostics preserved** (#334, internal xl-agent): per-case errors now
  serialize into reports and partial conversation traces survive mid-run failures.

### Changed

- **Equality semantics** (`=`, `<>`, `SWITCH`) now equate `Empty` with `0`/`""`/`FALSE` and
  dates with their Excel serial (Excel-correct; previously type-strict).
- **Numeric-looking text no longer parses as a number under ordered comparisons**
  (`="2">100` is `TRUE`, matching Excel's type ranking).

### Internal (xl-agent benchmark harness, #332)

- Claude 5 model registry (`claude-sonnet-5` agent default, `claude-opus-4-8` grader),
  anthropic-java 2.11.1 → 2.48.0, code-execution tool `20260521`, typed container uploads.
- Prompt caching on code-execution requests (−52–59% cost per benchmark task) and
  cache-token capture end-to-end (traces price by the model that actually ran).
- Version-agnostic release-asset resolution (auto-download of the latest binary/skill now
  works); Skills API drift fixes (`files[]` form field, list pagination, flat-zip layouts).

## [0.12.2] "Interop" - 2026-06-11

Wave 9: the LibreOffice edit-corruption fix and the writer follow-ups it surfaced.

### Fixed (wave 9)

- **Editing LibreOffice-produced workbooks no longer corrupts them** (#320):
  `workbook.xml.rels` regenerates in the same pass as `workbook.xml` — sheet rIds stay
  consistent with their rels (LO maps rId1 to the theme; any edit previously made the first
  sheet resolve to `theme1.xml`), preserved workbook-level elements survive the regeneration,
  and multi-add/multi-rename allocates distinct sheetIds. Verified end-to-end: xl and
  openpyxl both read edited LO files correctly; the wave-7 CfPreservationSpec workaround is
  undone (full re-reads assert directly).
- **Comment content-type registration follows actual emitted paths** (#321 — proven already
  fixed by the GH-315 rework; falsifiability-tested regression guard committed).
- **No dangling [Content_Types] overrides for dropped writer-owned parts** (#322): deleted
  sheets' worksheet/comment/VML overrides are pruned from the preserved merge; exotic
  non-writer-owned overrides still survive.
- **New sheets join surgical SST accounting** (#323): `Workbook.put` of a fresh sheet on a
  source-backed workbook references the combined SST (`t="s"`) with exact counts instead of
  re-inlining its strings.

## [0.12.1] "Clean Sweep" - 2026-06-11

Wave 7: every remaining open issue closed in one wave — conditional formatting lands as
the headline feature alongside twelve fidelity, writer-internals, and polish fixes.

### Added (clean-sweep wave 7)

- **Conditional formatting** (#136): typed model for cellIs / expression / colorScale /
  dataBar / top10 / text-operator rules with dxf differential formats, `sheet.conditionalFormat`
  authoring with auto-priority (saturating), structural row/column edits shift rule ranges,
  unmodeled rule families ride namespace-self-contained `Preserved` payloads — x14/extLst
  blocks (LibreOffice dataBars) survive dirty writes byte-faithfully. Joins the generative
  round-trip law; openpyxl fixture in the corpus.
- **activeTab serialization** (#294): `Workbook.activeSheetIndex` round-trips through
  `bookViews/workbookView` both directions; equivalence un-ignores it.
- **fitToPage tri-state** (#284): `PageSetup.fitToPage: Option[Boolean]` — `Some(false)`
  actively strips a preserved flag; `None` keeps the 0.11.1 derived behavior.

### Fixed (wave 7)

- **openpyxl comments surface in the model** (#292): comment parts resolve via worksheet
  relationship type instead of path patterns — `xl/comments/comment1.xml` (subdirectory
  dialect) now populates `Sheet.comments`.
- **RichText SST keying** (#303): rich-text entries key by run structure, not plain text —
  a RichText whose plain text equals an existing plain string no longer collides; RichText
  cells now generate in the round-trip law.
- **Exact surgical SST counts** (#304): edits that remove or duplicate references to existing
  strings recount the modified sheets' contributions exactly.
- **Content_Types preservation** (#314): metadata-modified writes merge the preserved
  `[Content_Types].xml` (exotic overrides survive) instead of rebuilding from minimal.
- **Namespace-URI rel detection** (#316): preserved drawing fragments binding the
  relationships namespace to exotic prefixes are detected as rel-bearing.
- **Identity-keyed source mappings** (#315): drawing/comment path mappings and SST
  modified-sheet accounting key by stable sheet name instead of index — sheet deletion or
  reordering combined with drawing/comment edits in one write now regenerates correctly
  (the wave-6a skip-guard is gone); fresh comment parts allocate collision-free paths and
  register their actual emitted paths in [Content_Types].xml.
- **`Cell.comment` deprecated and wired** (#295): the never-serialized field now
  write-throughs into `Sheet.comments` on `put`; lenient sheet-ref parsing pinned as
  intentional (#281).

### Changed (wave 7)

- **Codec put paths 2.4x faster** (#297): style registration fused into the codec put
  pipeline — chained codec puts 2.44x, varargs 1.56x (smoke-mode JMH, `SheetPutBenchmark`).
- **Dead writer paths deleted** (#313): `regenerateAll`/`writeZip*` and unused async
  static-part helpers removed (−455 lines, zero callers).

## [0.12.0] "Visual" - 2026-06-11

The Visual release: embedded pictures and typed charts with hybrid preservation —
the drawing layer xl could previously only carry verbatim is now a first-class,
law-governed part of the model. Closes the original 0.12.0 theme (#221, #222).

### Added (Visual wave 6b)

- **Typed chart model** (#222): `com.tjclp.xl.charts.Chart` — bar, line, pie with series
  (name/categories/values as sheet-qualified ranges), title, legend; charts anchor through the
  6a drawing layer (`Drawing.ChartFrame`). Typed read of the supported subset with `Preserved`
  fallback for everything else (stacked/scatter/3D round-trip byte-faithfully — pinned by new
  `chart-stacked.xlsx`/`chart-scatter.xlsx` fixtures). Deterministic `xl/charts/chartN.xml`
  emission with series formulas quoted via `SheetName.quoteForFormula` and value caches filled
  from live cells. **Structural row/column edits rewrite chart series ranges** like formulas.
  Charts join the generative round-trip law (`genChart`, dedicated `ChartRoundTripSpec` laws).
- **CLI**: `xl chart add --type bar --data B2:D10 --categories A2:A10 --title "Revenue" --at
  F2:K15` and `xl add-image logo.png --at B2` (#222, #221 surface).

### Added (Visual wave 6a)

- **Embedded pictures** (#221): new pure `com.tjclp.xl.drawings` package — `Drawing` enum
  (`Picture` + `Preserved` for unmodeled content), `DrawingAnchor` (OneCell/TwoCell/Absolute
  over the `Emu` unit type), `ImageData` (7 formats with total magic detection and
  png/gif/jpeg/bmp dimension sniffing, content-addressed sha256). `Sheet.addImage` (4
  overloads incl. natural-size), `pictures`, `removeDrawing`; structural row/column edits
  remap picture anchors like comments. Full OOXML round-trip on both writer backends:
  deterministic drawing/media part emission, sha-deduplicated media, relationship-preserving
  hybrid regeneration (clean drawings ride byte-preservation — the wave-2 corpus and the #291
  namespace machinery hold by construction). Streaming envelope documented (in-memory writes
  only). Pictures join the generative round-trip law (`genPicture`).

## [0.11.3] "Robustness" - 2026-06-11

Waves 4+5 of the backlog burn-down: streaming/OOXML robustness (docProps, streaming SST,
1904 dates, fraction/conditional formats, reader parity, the drawing-corruption fix that
unblocks 0.12.0 Visual) and the CLI/evaluator batch (import-md, diff, filter; implicit
intersection and the totality sweep).

### Added (CLI & evaluator totality, wave 5)

- **`import-md`** (#159): GFM pipe-table import (file or stdin) with smart per-cell type
  detection (currency/percent/date via `FormattedParsers.detect`), `--start`/`--new-sheet`/
  `--skip-header`/`--no-type-inference`, alignment markers map to cell alignment.
- **`diff`** (#137): compare two workbooks — cells (value/formula/resolved-style), sheets,
  merges, comments, hyperlinks; markdown + stable JSON output; diff-tool exit codes
  (0 identical / 1 differs / 2 error).
- **`filter`** (#134, phase 1): `--where` row predicates (comparisons, AND/OR/NOT, LIKE,
  BETWEEN, IN, IS EMPTY; `--header` name resolution; `--columns`/`--limit`;
  markdown/csv/json) — total evaluation, type mismatch = no match, never an error.
- **Font-metric autofit** (#156): column auto-fit measures real AWT font metrics
  (family/size/bold) with the heuristic as headless fallback.
- **Batik-first rasterization** (#86): pure-JVM Batik is the documented default; subprocess
  backends (incl. ImageMagick) are explicit opt-ins; best-effort native-image configs added.
- **Scheduled law fuzzing** (#308): weekly random-seed runs of the generative law at 2000
  cases (`law-fuzz.yml`), seeds printed for replay via `-Dxl.roundtrip.seed`.

### Fixed (wave 5)

- **Default display strategy prefers cached formula values** (#282) — xl-core-only consumers
  see numbers, not formula text, for already-evaluated files.
- **SVG renderer** (#298): shared-edge borders resolve by weight (heavier wins, one line per
  edge); clipPath ids keyed by cell ref (no duplicate ids in hidden ranges).
- **Evaluator totality sweep** (#302, #306, #307, #301, #280): ArrayResult collapses to its
  top-left value in scalar argument AND operator positions (implicit intersection —
  `IFERROR(INDIRECT("A1"), x)` works); cross-type call-result coercion per cell-decoder
  conventions (`=UPPER(SUM(...))`, `=IF(SUM(...),1,2)`); integer-argument coercion
  total-with-error across the date-function family (toInt sweep); OFFSET joins INDIRECT's
  deferred-partition recalc semantics (dynamicDeps parity); internal diagnostics quote
  cell-ref-shaped sheet names.
- **CLI border merging delegates to core `Border.merge`** (#279) — CLI semantics can no
  longer drift from the library's.
- **Test sources join the scalafmt gate** (#296): CI and pre-commit run `checkFormatAll
  __.sources`; the 130-file formatting backlog cleared.

### Added (streaming & OOXML robustness, wave 4)

- **docProps emission** (#242): `docProps/core.xml` + `app.xml` written from `WorkbookMetadata`
  (deterministic — only modeled fields, no GUIDs or wall-clock stamps); reader parses them back;
  the model wins over preserved verbatim parts; metadata fields un-ignored in the generative
  equivalence.
- **Streaming SST + style registry** (#223): two-pass streaming writes emit a real
  `sharedStrings.xml` (first-occurrence order, per-reference counts) and `styles.xml` instead of
  inline strings everywhere — per the smart-streaming design; SST accumulator created per run
  (referential transparency: re-running the same compiled `IO` no longer reuses a dirty
  accumulator).
- **1904 date system** (#243): `workbookPr date1904` parsed into `WorkbookMetadata`, preserved on
  write, epoch-aware serial conversion (no phantom-leap-day in the 1904 system); streaming-edit
  envelope documented.
- **Fraction + conditional formats** (#243, #285): Excel fraction rendering (`# ?/?`, `# ??/??`,
  fixed denominators; continued-fraction nearest under the digit budget, total for BigDecimal
  beyond Double range) and `[>100]`-style condition-prefix section routing.

### Fixed (wave 4)

- **Date display gaps** (#283): General + date value renders the serial (Excel behavior);
  custom date codes route through sections (`;;;` hides dates).
- **Streaming reader parity** (#293, #305): inlineStr cells keep their `s=` style indices;
  `<f>` formula text trimmed like the DOM reader; `_xHHHH_` escapes decode per-run (bare `<t>`
  ignored when rich runs present, matching DOM).
- **StyleParser totality** (#278): malformed `<sz val>` (and sibling numeric attributes) no
  longer throw through Font's domain guard on read.
- **Drawing corruption on modify** (#291): namespace prefixes (`xmlns:r`) stay bound when
  regenerating worksheets with preserved drawings — bindings retained at capture AND hoisted at
  re-emission; modifying cells in chart/image sheets now produces valid workbooks (unblocks the
  0.12.0 Visual theme).

## [0.11.2] "Laws & Functions" - 2026-06-10

Waves 2+3 of the backlog burn-down: the test-infrastructure release that ships its laws
together with everything those laws caught, plus the evaluator-breadth batch (LET, RAND,
INDIRECT, YEARFRAC parity, format inheritance — registry 104 → 107).

### Added (evaluator breadth, wave 3)

- **LET** (#193): `LET(name1, value1, ..., calculation)` lexical bindings with let* semantics —
  new `TExpr.Let`/`BindingRef` AST nodes, parser-level lexical scope, total coercion of bindings
  in typed argument positions, range-valued bindings via parse-time substitution. Divergences
  from Excel documented in LIMITATIONS.md.
- **RAND / RANDBETWEEN** (#115): randomness as an explicit `Rng` capability mirroring `Clock` —
  `Rng.system` by default, `Rng.seeded(seed)` for deterministic scripts/tests, threaded through
  explicit `@targetName` overloads (`evaluateFormula(f, clock, rng)`, `recalculate(clock, rng)`).
- **INDIRECT** (#274): dynamic text-to-reference resolution riding the OFFSET `ArrayResult`
  mechanism — composes with aggregates (`=SUM(INDIRECT("A1:A"&B1))`), sheet-qualified and quoted
  names, full-column clamping; `recalculate()` defers INDIRECT-bearing cells and their dependents
  to an evaluate-last partition with cache stripping. R1C1 mode documented-unsupported.
  Registry: 104 → **107 functions**.
- **Format inheritance for formulas, opt-in** (#184): `sheet.putFormulaInheriting(ref, formula)`
  applies the referenced cells' number format to General-formatted targets (Excel's behavior on
  formula entry), via `FormulaFormatting.inferFormatFromReferences`.

### Fixed (wave 3)

- **YEARFRAC Excel parity** (#93): full US/NASD 30/360 rules for basis 0 (Feb end-of-month before
  day-31 rules, in Excel's order) and Excel's actual basis-1 algorithm (366 only when the span
  includes Feb 29; average-year-length for multi-year spans); start > end normalizes positive for
  all bases.
- **Round-trip defects found by the wave-2 generative law** — fixed and the corresponding
  generator exclusions removed, so the law now locks them: schema-invalid lowercase border/fill
  enum tokens → canonical ECMA-376 camelCase (#287); CR in cell text lost → `_x000D_` ST_Xstring
  escaping on every writer/reader path including streaming (#288); SST collapsed NFC-equivalent
  strings → exact-string dedup, original codepoints preserved (#289); comment author whitespace
  corrupted text on read → author canonicalized (trimmed) at write time (#290); surgical SST
  combine orphaned the SST on no-new-strings writes, stored NFC-normalized text, and undercounted
  references (#277).
- **Cross-sheet array stringification** (latent, found during #274): a reference that recursively
  evaluates to an array no longer collapses to `Text("ArrayResult(...)")` — it takes the top-left
  value per scalar-context convention.

### Added (test infrastructure, #240/#40/#47)

- **Generative round-trip law** (#240): `forAll(genWorkbook) { wb => read(write(wb)) ≈ wb }`
  over rich generated workbooks (styles, comments, hyperlinks, formulas, sheet views, page
  setup) with a documented workbook-equivalence (`WorkbookEquivalence`, fixed-seed CI runs,
  `XL_ROUNDTRIP_MIN_SUCCESS` override). Generators extended accordingly (`genCellStyle`,
  `genComment`, `genHyperlink`, `genRichSheet`/`genRichWorkbook`).
- **Real-file fixture corpus + parity laws** (#240): 10 synthetic fixtures generated by
  `scripts/generate-fixtures.py` (openpyxl + LibreOffice dialects, documented provenance,
  deterministic regeneration) under `xl-ooxml/test/resources/fixtures/`; streaming vs
  in-memory reader parity asserted over every fixture (`StreamingParitySpec`); chart/image
  preservation behavior pinned (`FixturePreservationSpec`) ahead of the 0.12.0 Visual work.
- **`SheetPutBenchmark`** (#40): JMH comparison of `Sheet.put` overloads (chained, varargs,
  pre-constructed `Cell`, `Patch` batch).
- **Renderer edge-case tests** (#47): empty range with column properties, HTML/SVG dimension
  parity, shared-edge border behavior (documented), zero-area and all-hidden ranges.

The new laws immediately surfaced 12 real defects — filed as #287–#298 (schema-invalid
border/fill enum casing, CR loss, SST NFC collapse, comment-author corruption, drawing
corruption on modify, openpyxl comment dialect, streaming parity gaps, activeTab,
vestigial `Cell.comment`, scalafmt test-source gate, put-path performance, SVG edge defects).

## [0.11.1] "Totality" - 2026-06-10

Wave 1 of the post-0.11.0 backlog burn-down: every open bug, fixed TDD-first under
adversarial review (each new test proven to fail without its fix).

### Added

- **Leading unary plus in formulas** (#271): `=+A1`, `=+SUM(A1:B2)`, chained `=++A1`, and
  exponent positions (`=2^+2`) now parse — the ubiquitous banker idiom from real bank-built
  models. Unary plus is identity: it parses to the same AST as the bare expression, so the
  printer normalizes (`=+A1` prints `=A1`) and the parse∘print round-trip law is untouched.
  Deeply chained `+` counts against the recursion budget (`NestingTooDeep`, never overflow).
- **Even/first-page headers & footers + fitToPage** (#266): `HeaderFooter` gains
  `evenHeader/evenFooter/firstHeader/firstFooter` and `differentOddEven/differentFirst`;
  setting `fitToWidth`/`fitToHeight` now also emits `<sheetPr><pageSetUpPr fitToPage="1"/>`
  (without which Excel ignores fit-to-page). Full write→read round-trip.

### Fixed

- **Sheet names that look like cell refs are now quoted** (#263): a sheet named `Q1`, `A1`,
  or `R1C1` previously produced unquoted, ambiguous formulas (`Q1!$A$1:$B$2`) in printed
  formulas, `toA1`, and `_xlnm` print names. One shared predicate (`SheetName.needsQuoting` /
  `SheetName.quoteForFormula`) now drives `RefType`, `FormulaPrinter`, and `PrintNames` —
  including `TRUE`/`FALSE` as sheet names, which the parser would otherwise re-read as booleans.
- **Trailing empty format sections preserved** (#262): `"0.0;;"` (the hide-zero idiom) now
  splits into three sections and empty sections render as empty string instead of falling
  back to General. `";;;"` (hide-everything) works.
- **Evaluating display strategy prefers cached formula values** (#275): after
  `wb.recalculate()`, cross-sheet formulas display their cached values in `excel""` /
  `displayCell` output instead of raw formula text.
- **Streaming `StylePatcher` totality** (#264): malformed `indent="-2"` (and other invalid
  numeric attributes) in styles.xml no longer throw through `Align`'s domain guard during
  streaming style patches — hardened to match the DOM-side parser exactly.
- **Streaming writer emits sheet metadata for fresh sheets** (#265): `DirectSaxEmitter` now
  writes `sheetPr`, `sheetViews` (freeze panes, gridline settings), `pageMargins`,
  `pageSetup`, `headerFooter`, and `hyperlinks` in schema order — previously all silently
  dropped on the SaxStax path; also fixes orphaned hyperlink relationships.

### Changed

- **`SheetEvaluator` is now var-free** (#48): the two mutable accumulation blocks were
  refactored to `foldLeft`, removing the last `@SuppressWarnings(Var)` exemptions in the
  evaluator's hot path. Behavior is identical (locked by the existing suite + new
  equivalence pins).
- **SST whitespace preservation through surgical writes pinned by regression spec** (#17):
  investigated with a falsifiability protocol (three hypothesized bug classes injected, each
  caught) — the 2025-11 report is not reproducible on the current write path; a permanent
  regression spec now guards it.

## [0.11.0] "Scripting" - 2026-06-10

The scripting release: one-import prelude, total-by-semantics APIs, whole-workbook
recalculation with per-cell error reporting, the xl-scripting Claude Code skill with
compile-verified snippets, and the render/style fidelity needed to reproduce professional
(banker-grade) templates exactly. The new gate machinery (external-consumer probes, examples
CI, adversarial reviews, property seeds) surfaced and fixed eight pre-existing bugs.

### Added (render & style fidelity, #254-#260)

- **Per-side border DSL + range outlines** (#257): `CellStyle.borderTop/borderBottom/borderLeft/
  borderRight` builders (with color overloads) merging into the existing border, and
  `range.outlined(style[, color])` — an edge-correct outline patch built on the new
  `Patch.MergeBorder` case (apply-time border overlay preserving font/fill/numFmt; note for
  exhaustive matchers: `Patch` gains a case).
- **Alignment indent DSL** (#260): `CellStyle.indent(n)` shortcut (model + OOXML round-trip
  already existed); style dedup and round-trip now covered by tests; styles parser hardened
  against negative `indent` attributes in malformed files.
- **Sheet view settings** (#258): `SheetView(showGridLines, zoomScale)` on
  `Sheet.viewSettings`, serialized into the same `sheetView` element as freeze panes; SVG
  renderer suppresses gridlines when a sheet disables them.
- **Print setup** (#259): `PageSetup` gains `headerFooter` (odd header/footer with `&P`/`&N`
  codes), `margins`, `printArea`, and `repeatRows` — emitted in schema order and round-tripped;
  print area/titles ride the defined-names pipeline as sheet-scoped `_xlnm` names. Follow-ups
  (even/first headers, `fitToPage` flag) tracked separately.

### Fixed (render & style fidelity, #254-#260)

- **Custom number formats: zero routed to the negative section** (#254): two-section codes
  (`pos;neg`) now format zero through the positive section per Excel's rule — `$0.0`, not
  `($0.0)`. One unified section-selection site covers display, HTML/SVG, CLI, and `TEXT()`.
- **SVG cell fonts silently overridden** (#255): the embedded `.cell-text` CSS rule's
  font-family/font-size outranked per-cell presentation attributes in every CSS-aware
  rasterizer (and the attribute value carried CSS-style quotes fontconfig can't match). Class
  rules no longer declare fonts; every text path emits explicit, unquoted font attributes.
- **SVG underline dropped** (#256): `Font.underline` now emits `text-decoration="underline"`
  on SVG text (HTML already had it), so underlined headers survive PNG/PDF export.
- **Parser ate keyword-prefixed names** (#268): `=SUM(Notes1!A1:A2)` parsed as
  `=SUM(NOT(es1!A1:A2))` — logical keywords (NOT/AND/OR) now require a word boundary; sheets
  literally named `NOT`/`AND`/`OR` parse as references.
- **Verbatim copy always failed** (#261): the read digest stopped at the ZIP central directory
  while the copy check hashed the whole file, so writing an untouched workbook to a new path
  errored loudly. Untouched copies are byte-identical again; tampering is still refused.
- **excel"" printed raw formulas through the prelude**: the evaluator's `evaluating` display
  strategy never survived wildcard export; the prelude now selects it explicitly, so scripts
  display computed, NumFmt-formatted values.

### Changed

- Reading a workbook now populates `Sheet.pageSetup` for any sheet with `<pageMargins>`
  (virtually all real files) — previously only sheets with `<pageSetup>`; modelable
  `_xlnm.Print_Area`/`_xlnm.Print_Titles` defined names are lifted into `pageSetup` instead of
  surfacing in `metadata.definedNames`.

### Added (scripting hardening, #252)

- **Scripting prelude** `com.tjclp.xl.scripting.{*, given}`: one import for scripts — core API,
  DSL, compile-time literals, formula evaluation, sync `Excel`, streaming `ExcelIO` + `RowData`,
  smart detection sugar (`String.toFormatted`), and the `.unsafe` boundary. The plain
  `com.tjclp.xl.{*, given}` import stays 100% pure.
- **Range fill**: `range := value` puts the value in every cell (Excel Ctrl+Enter semantics) —
  new `:=` overloads on `CellRange`, total `:=` on `RefType`.
- **Total ARef navigation**: `down`/`up`/`right`/`left` (default 1) for Either-free loops.
- **`Workbook.upsert(name, f)`**: total update-or-create counterpart of `update` (string
  literals compile-time validated; runtime strings return `XLResult`).
- **Typed read helpers**: `Sheet.readTypedOr(ref, default)` and `Sheet.readTypedOpt(ref)`.
- **Workbook-level evaluation**: `wb.evaluateFormula(formula, onSheet)` wires cross-sheet
  context automatically.
- **`Workbook.recalculate(clock)`**: total whole-workbook recalculation returning
  `RecalcResult` (cached workbook + per-sheet values + per-cell `CellEvalError`s); reference
  cycles are isolated (participants circular, downstream dependents blocked) while the acyclic
  remainder evaluates.
- **`FormattedParsers.detect`**: total smart value detection (currency/accounting/percent/ISO
  date/number/boolean/text) promoted from CLI-internal code; the CLI delegates.
- **xl-scripting skill** (`plugin/skills/xl-scripting/`): SKILL.md + API reference + 7 runnable
  recipes; packaged as `xl-scripting-skill-<version>.zip` on release with a version-pin gate.
- **Anti-rot CI**: `scripts/test-examples.sh` (compiles every `examples/*.sc` against the local
  build, runs a curated subset) and `scripts/verify-skill-snippets.sh` (compiles every complete
  snippet in the skill), wired into GitHub Actions (`examples` job, `skill-verify` workflow).

### Fixed (scripting hardening, #252)

- **Opaque-type extensions unusable outside the package**: export forwarders for extension
  methods and companion factories on opaque types (`ARef.toA1/shift/col/row`, `Column`/`Row`
  arithmetic, `SheetName.value`, style units) produced path-dependent proxy types or failed
  extension lookup for any consumer outside `com.tjclp.xl` (e.g. `Column.from0(0).toLetter` in
  `examples/demo.sc` did not compile against 0.10.0). Fixed via explicit alias + singleton-val
  pairs in `api`, de-inlined opaque extensions/factories (still static methods on primitives),
  and companion-scope resolution. Guarded by new external-consumer probes
  (`xl/test/src/xlprelude/`).
- **`withCachedFormulas` uncached entire sheets**: one failing formula dropped caching for the
  whole sheet, and cross-sheet formulas always failed (no workbook context), silently uncaching
  their sheet. Now per-cell and cross-sheet aware (implemented on `recalculate`).
- **Silent no-op `range := value`**: previously returned `Patch.empty` (documented wart); now
  fills the range. Code relying on the no-op behavior must filter ranges explicitly.
- **Scripts hung at exit after `toHtml`/`toSvg`**: render text measurement initialized
  non-headless AWT, whose non-daemon AWT-Shutdown thread kept the JVM alive after main
  completed. AWT now defaults to headless unless the embedder set `java.awt.headless`
  explicitly (font metrics don't need a display).

## [0.10.0] "Trust & Author" - 2026-06-09

A correctness-and-authoring release: fix defects that silently corrupted data or
falsified flagship guarantees, close the read↔write asymmetry, and broaden the
formula library. See `docs/archive/plan/v0.10.0-triage.md` for rationale.

#### Added

- **Structural editing** (#128, #129) — `insert-rows` / `delete-rows` /
  `insert-cols` / `delete-cols` CLI verbs and a `StructuralEditor` workbook API.
  Shifts cells, merges, row/column properties and freeze panes, then rewrites
  every affected formula (including cross-sheet) with correct `#REF!` generation
  and range shrinking. Pure `Workbook => Workbook`, byte-identical on re-run.
- **16 formula functions** (#76, #120, #122) — IFS, SWITCH, CHOOSE, LARGE, SMALL,
  RANK, PERCENTILE, QUARTILE, HLOOKUP, MAXIFS, MINIFS, OFFSET, and the dynamic-array
  functions SEQUENCE, SORT, UNIQUE, FILTER. **Registry 88 → 104.** OFFSET returns a
  range (spills standalone, collapses to a scalar when 1×1) and composes with
  aggregates — `SUM(OFFSET(...))` works.
- **XLOOKUP binary-search modes** (#55) — `search_mode` 2 (ascending) and -2
  (descending) now accepted with correct iteration direction.
- **Named ranges** — `DefinedName` serialization (previously read-only) plus a
  CLI `name add` / `name rm` verb.
- **Hyperlinks** — `Cell.hyperlink` is now serialized to `<hyperlinks>` and
  populated on read; added a `hyperlink` batch op.

#### Fixed

- **Silent data loss on modify** (C1) — inline worksheet elements
  (`dataValidations`, `hyperlinks`, `sheetProtection`, `autoFilter`, …) were
  excluded from the unknown-part catch-all but never captured, so any sheet edit
  dropped them. Now preserved through the modify path.
- **`=A1=B1` / `=IF(A1=B1,…)` "Unresolved PolyRef"** (C2) — bare cell-ref
  operands in equality are now resolved during parsing.
- **Case-insensitive scalar text equality** (C3) — `="A"="a"` now matches Excel
  and the array/XLOOKUP/criteria paths.
- **1900 leap-year** (C4) — pre-1900-03-01 dates and serial 60 now convert with
  Excel parity; Scaladoc corrected.
- **Deterministic serialization** (C5) — XML-illegal control characters are
  sanitized identically across backends, and numerics emit plain decimals (no
  `1.0E+10`) in `<v>`.

### Changed

- **Scala 3.7.4 -> 3.8.3** — Language upgrade with betterFors stabilization and VarHandle-based lazy vals
- **Mill 1.1.0-RC3 -> 1.1.5** — Stable release with Scala 3.8 support
- **WartRemover 3.4.1 -> 3.5.6** — Required for Scala 3.8.3 compiler plugin compatibility

### Fixed

- **Option2Iterable WartRemover violations** — Replaced `.toSeq` on `Option` with `.toList` in Comments, Table, StyleSerializer, and StylePatcher (newly caught by WartRemover 3.5.6)

---

## [0.9.7] - 2026-04-15

### Added

- **`formula` alias for `putf` batch ops + `--dry-run` flag** (#224)
  - Batch JSON `putf` operations now accept `"formula"` as an alias for `"value"`, matching natural user intent
  - New `--dry-run` flag validates batch JSON without reading or writing files

### Fixed

- **Resolve worksheet paths via workbook relationships** (#226, GH-225)
  - Streaming reader now resolves worksheet paths from `xl/workbook.xml.rels` instead of assuming `xl/worksheets/sheet{N}.xml` naming convention
  - Fixes failures on workbooks with non-standard worksheet paths (e.g., files produced by third-party tools)

---

## [0.9.6] - 2026-02-19

### Added

- **Batch completeness — 17 operations** (#219, GH-88)
  - 10 new batch ops: `comment`, `remove-comment`, `clear`, `col-hide`, `col-show`, `row-hide`, `row-show`, `autofit`, `add-sheet`, `rename-sheet`
  - Makes `batch` the primary interface for atomic multi-step workbook modifications
  - Streaming mode supports col/row visibility ops; other new ops require full workbook mode with clear error message
  - SAX-based `readExistingWorksheetMetadata` preserves col/row properties (widths, outline levels, styles, visibility) during streaming writes

### Fixed

- **Significant digit counting in `formatGeneral`** (#218)
  - Now counts significant digits (not characters) to match Excel's General format threshold
  - Fixes edge case where `countSignificantDigits` returned 0 for `"0"` input

- **Repeatable `--with` flag** (#218)
  - `eval`/`evala` commands now support multiple `--with` flags

- **Domain row/col hidden properties override original XML** (#219)
  - `applyDomainRowProps` used OR logic making it impossible to unhide rows once hidden; domain properties now always override preserved XML attributes

- **Preserve styles on untouched sheets during metadata writes** (#220, TJC-751)
  - `StyleIndex.fromWorkbookWithSource` only created style remappings for modified sheets, but metadata-only changes (add-sheet, reorder) regenerate all sheets — unmodified sheets silently lost all styling
  - Now generates remappings for all sheets unconditionally when full regeneration is triggered, with a performance guard skipping unmodified sheets in the normal surgical path

---

## [0.9.5] - 2026-02-08

### Fixed

- **move-sheet silent data corruption** (#207, #213)
  - `move-sheet` reordered sheet names but left cell data in original positions, causing cross-sheet formula references to point to wrong data
  - Surgical writer now regenerates all sheets when reorder flag is set

- **Multi-hop same-sheet formula evaluation** (#208, #214)
  - Formulas referencing cells containing uncached formulas (e.g., `=C1` where C1=`B1+50`, B1=`A1*2`) now recursively evaluate instead of failing with `TypeMismatch`
  - Mirrors the cross-sheet recursive evaluation pattern already in place

- **`cell` command scientific notation** (#211, #216)
  - `NumFmtFormatter.formatGeneral` now uses `toPlainString` instead of `toString`, preventing BigDecimal from producing scientific notation like `5.809440E-01`

- **`eval` requires `-s` for fully-qualified formulas** (#210, #216, #217)
  - `=SUM(Revenue!A1:A3)` no longer requires `--sheet` flag since all references are qualified
  - New `containsUnqualifiedCellReferences` method distinguishes qualified vs unqualified refs

- **Style log says "(merge)"** (#210, #216)
  - Changed to "(additive)" to avoid confusion with cell merging

- **`rasterizers` returns exit code 1** (#210, #216)
  - Informational command now always returns exit code 0

### Changed

- **Documentation updates** (#209, #212, #215)
  - Function count corrected from 81 to 82
  - Added shell quoting guide for sheet names with spaces
  - Added accounting format, custom format string, and rasterizer install examples
  - Clarified `putf` vs `put`, batch JSON `numFormat` key, HTML export limitations
  - Added `move-sheet` cross-sheet reference warning

---

## [0.9.4] - 2026-02-06

### Fixed

- **Batch `put` now supports `values` array** (TJC-740, #206)
  - `{"op":"put","ref":"A1:C1","values":["Q1","Q2","Q3"]}` works like CLI `put A1:C1 "Q1" "Q2" "Q3"`
  - Per-element smart detection for numbers, booleans, dates, currency, percent
  - Consistent with existing `putf` `values` support

- **Sort now moves comments with data rows** (TJC-741, #206)
  - `Sheet.comments` (rich comments with author) are remapped to follow data during sort
  - Cell styles were already correctly preserved (confirmed via new tests)

### Added

- **SVG date rendering regression tests** (TJC-742, #206)
  - Verified date formatting works correctly in SVG output for both `Number` with `NumFmt.Date` and `DateTime` values

### Changed

- **SKILL.md documentation improvements** (#206)
  - Added batch JSON style property mapping table (CLI flags → JSON property names)
  - Documented batch `put` with `values` array

---

## [0.9.3] - 2026-02-04

### Fixed

- **Surgical write comment file path mapping** (#205)
  - Excel numbers comment files sequentially (comments1.xml, comments2.xml...) across only sheets that have comments, NOT by sheet index
  - XlsxWriter was incorrectly using sheet indices, causing Content_Types.xml to reference non-existent files
  - Fixed by preserving original comment file paths in SourceContext during read

- **Theme color serialization** (#205)
  - ThemeSlot enum ordinals didn't match OOXML spec indices (Light1/Dark1 were swapped)
  - Caused black backgrounds to appear where light fills should be
  - Fixed by adding themeSlotToIndex() for correct mapping during write

---

## [0.9.2] - 2026-02-04

### Added

- **`--strict` flag for `--eval` error handling** (#204)
  - `xl view --eval --strict` fails with non-zero exit code on formula evaluation errors
  - Default behavior unchanged: warnings to stderr, shows original formula
  - Useful for CI/CD pipelines and scripts requiring reliable error detection

- **xl-agent benchmark module** (#194)
  - LLM skill comparison framework for Excel manipulation tasks
  - Parallel execution of benchmark work units
  - Conversation tracing for debugging agent behavior

- **Exponentiation operator** (#203)
  - Formula parser now supports `^` for exponentiation: `=2^10` → 1024

- **Sheet hide/show commands** (#201)
  - `xl sheets hide <name>` and `xl sheets show <name>`
  - Support for `veryHidden` sheets (only visible via code)

### Fixed

- **Issues triaged and closed**: #192, #196, #197, #178, #179, #180, #182

---

## [0.9.1] - 2026-02-02

### Added

- **Boolean coercion and SUMPRODUCT array expressions** (#199)
  - SUMPRODUCT now supports array conditions: `=SUMPRODUCT((A:A="X")*(B:B))`
  - Boolean-to-numeric coercion: TRUE→1, FALSE→0 in arithmetic contexts
  - Enables Excel-style conditional aggregation patterns

### Changed

- **Eliminate WartRemover warnings across codebase** (#200)
  - All `var`/`while` constructs refactored to tail-recursive functions
  - Replaced `.head`/`.tail` with `.headOption` or pattern matching
  - Silenced legitimate uses in macros with `@SuppressWarnings`

---

## [0.9.0] - 2026-01-30

### Added

- **Cross-sheet SUMIFS with full-column optimization** (#195)
  - SUMIFS, COUNTIFS, AVERAGEIFS now work correctly with cross-sheet references
  - Full-column references (A:A) optimized via bounds computation to avoid iterating 1M+ rows
  - Cell references as criteria now resolve correctly (e.g., `=SUMIFS(Sheet2!D:D, Sheet2!A:A, A1)`)
  - Fixed PolyRef resolution in criteria evaluation

- **Array formula support with TRANSPOSE and broadcasting** (#191)
  - TRANSPOSE function for array transposition
  - Array arithmetic with broadcasting (scalar, row, column operations)
  - `evala` command for array formula evaluation with optional spill to cells

### Fixed

- **Formula cell type detection** (#190)
  - ROW() and COLUMN() with zero arguments now correctly use formula position
  - Proper cell type inference for formula results

---

## [0.8.1] - 2026-01-28

### Fixed

- **Aggregate functions**: Evaluate uncached formulas in SUM, AVERAGE, COUNT, etc. (#188)
  - Formula cells with no cached value are now evaluated before aggregation
  - Fixes incorrect results when aggregating ranges containing unevaluated formulas

- **INDEX function**: 2-argument form now correctly treats second arg as column number for single-row arrays (#189)
  - `INDEX(D2:G2, 4)` now returns the 4th column (was incorrectly treating as row number)
  - Fixes header lookup patterns like `=INDEX($D$2:$G$2, MATCH(MAX(D3:G3), D3:G3, 0))`
  - Single-column arrays still correctly treat second arg as row number

---

## [0.8.0] - 2026-01-27

### Added

- **Streaming writes** with O(1) memory via SAX→StAX architecture (#183)
  - Write 1M+ rows with constant memory using `excel.writeStream(path, sheetName)`
  - Early-abort optimization for efficient large file generation
  - Compatible with fs2 Stream pipelines

- **Enhanced JSON batch syntax** with typed values and format hints (#185)
  - Native JSON types: numbers, booleans, null parsed directly
  - Smart detection: currency (`$1,234.56`), percent (`45.5%`), dates (`2025-01-15`)
  - Explicit format hints: `{"value": 0.455, "format": "percent"}`
  - Formula dragging with `from` parameter for fill-down patterns
  - Opt-out smart detection with `"detect": false`

### Changed

- **12-180x streaming performance improvement** via chunked batching and range-bounded reads (#176)
  - Streaming operations now use chunked batching for optimal throughput
  - Range-bounded streaming avoids scanning entire files

- **API rename**: `writeStreamTrue` → `writeStream` for clarity (#175)

### Fixed

- Plugin structure fixes for Claude Code marketplace compatibility

---

## [0.7.0] - 2026-01-23

### Added

- **Plugin marketplace support**: Repository now functions as a Claude Code plugin marketplace
  - Install via `/plugin marketplace add TJC-LP/xl` then `/plugin install xl-cli@xl`
  - Upload `xl-plugin-*.zip` to Claude.ai via Settings > Features
  - Extensible structure for future plugins (xl-scripting, etc.)

- **Self-documenting CLI**: Comprehensive `--help` for high-value commands
  - `view`: formats, output flags, raster options, examples
  - `style`: font, fill, alignment, borders, colors, examples
  - `import`: options, type inference, limitations
  - `put`: modes (single/fill/batch), negative numbers
  - `putf`: formula dragging, anchor modes, running totals
  - `sort`: options, behavior details

- **Batch styling operations** in JSON batch commands (#88)
  - Full style properties: bold, italic, underline, bg, fg, fontSize, fontName
  - Alignment: align, valign, wrap
  - Number formats: numFormat (general, number, currency, percent, date, text)
  - Borders: border, borderTop/Right/Bottom/Left, borderColor
  - Replace mode: `"replace": true` to overwrite instead of merge

### Changed

- **SKILL.md reduced 54%**: From 861 to 406 lines by moving reference content to CLI help
- **Auto-latest installation**: SKILL.md now auto-detects latest release from GitHub API
- **Skill location**: Moved from `.claude/skills/` to `plugin/skills/xl-cli/` (distributed via plugin marketplace)

### Fixed

- **Sheet rename preserves styles**: Renaming sheets no longer loses cell formatting
- **Batch JSON parsing**: Migrated to uPickle for more robust JSON handling (#67)

---

## [0.6.1] - 2026-01-22

### Added

- **`xl rasterizers` command**: List available SVG-to-raster backends with status (#158)
  - Shows availability, notes, and delegate info for each rasterizer
  - Exits with code 1 if no rasterizers available (useful for CI/automation)
  - Parallelized checks for faster execution

- **ImageMagick SVG delegate detection** (#160)
  - Detects when ImageMagick's SVG delegate (rsvg-convert) is missing
  - Falls back to v6 if v7 delegate is broken
  - Prevents confusing "delegate failed" errors in containerized environments

### Fixed

- **CSV `--no-header` type inference**: Numeric columns now correctly detected when using `--no-header` on a CSV that has a header row (#170)
  - Changed from unanimity-based to majority-based (80% threshold) type inference
  - Individual cells that can't parse gracefully fall back to Text

---

## [0.6.0] - 2026-01-21

### Added

- **7 new CLI commands** for data manipulation and formatting:
  - `csv` - Import CSV files with automatic type detection (#149)
  - `comment` - Add, view, and remove cell comments (#151)
  - `clear` - Clear cell ranges (contents, styles, and/or comments) (#152)
  - `fill` - Excel-style fill down/right with formula shifting (#154)
  - `sort` - Sort rows by one or more columns (#157)

- **CLI enhancements**:
  - Batch `put` with smart mode detection: single cell, fill pattern, or batch values (#150)
  - `--auto-fit` flag for automatic column width calculation (#155)
  - `&` concatenation operator in formulas (#152)

### Fixed

- **Cross-sheet formula evaluation**: References to formula cells on other sheets now correctly evaluate the formula instead of returning the cached value (#162)
- **Eager recalculation**: Dependent formulas now recalculate immediately when upstream cell values change via `put`, `putf`, or `fill` commands (#164)

---

## [0.5.0] - 2026-01-12

### Fixed

- **SVG text overflow**: Added clip-path constraints to prevent text from overflowing beyond cell boundaries in SVG/PNG exports (GH-146)
  - Text properly clips when adjacent cells have content
  - Maintains Excel-like overflow behavior into empty cells
  - All raster formats (PNG, JPEG, WebP, PDF) benefit from fix

### Documentation

- **CLI skill 100% parity**: Added missing documentation for `functions` command, `--backend` flag, `--value` flag, and performance guide
  - Achieves complete coverage of all CLI features
  - Better guidance for LLM agents using xl

### Changed

- **36-39% faster streaming writes** via SaxStax backend and DirectSaxEmitter (PR #145)
  - New `DirectSaxEmitter` bypasses intermediate XML construction
  - Optimized attribute handling and string building
  - Benchmarked against Apache POI with consistent improvements

### Added

- **34 new formula functions** bringing total to 81:
  - **Financial (TVM)**: PMT, FV, PV, RATE, NPER - time value of money calculations
  - **Statistical**: MEDIAN, STDEV, STDEVP, VAR, VARP - descriptive statistics
  - **Type checking**: ISNUMBER, ISTEXT, ISBLANK, ISERR, ISERROR - value type inspection
  - **Conditional aggregation**: AVERAGEIF, AVERAGEIFS - conditional averaging
  - **Count/Reference**: COUNTBLANK, ROW, COLUMN, ROWS, COLUMNS, ADDRESS - cell reference utilities
  - **Math**: SQRT, MOD, POWER, LOG, LN, EXP, FLOOR, CEILING, TRUNC, SIGN, INT - numeric operations

- **Variadic aggregate functions**: SUM, COUNT, AVERAGE, MIN, MAX, MEDIAN, STDEV, VAR now support Excel-compatible variadic syntax
  - `=SUM(1,2,3)` - individual values
  - `=SUM(A1:A5, B1:B5)` - multiple ranges
  - `=SUM(A1, 5, B1:B3)` - mixed ranges and values

- **Dynamic `xl functions` command**: Now shows all 81 functions from registry instead of hardcoded list
- **Formula system refactored**: Reorganized into modular traits for better maintainability

### Security

- **Formula injection guards** complete (WI-31)
- **ZIP bomb detection** complete (WI-30)
- **XXE prevention** verified

---

## [0.5.0-RC2] - 2025-12-27

### Changed

- **36-39% faster streaming writes** via SaxStax backend and DirectSaxEmitter (PR #145)
  - New `DirectSaxEmitter` bypasses intermediate XML construction
  - Optimized attribute handling and string building
  - Benchmarked against Apache POI with consistent improvements

### Documentation

- Cleaned up internal planning docs, consolidated roadmap
- Removed 14 obsolete planning documents

---

## [0.5.0-RC1] - 2025-12-25

### Changed

- **36-39% faster streaming writes** via SaxStax backend and DirectSaxEmitter (PR #145)
  - New `DirectSaxEmitter` bypasses intermediate XML construction
  - Optimized attribute handling and string building
  - Benchmarked against Apache POI with consistent improvements

### Documentation

- Cleaned up internal planning docs, consolidated roadmap
- Removed 14 obsolete planning documents

---

## [0.5.0-RC1] - 2025-12-25

### Added

- **34 new formula functions** bringing total to 81:
  - **Financial (TVM)**: PMT, FV, PV, RATE, NPER - time value of money calculations
  - **Statistical**: MEDIAN, STDEV, STDEVP, VAR, VARP - descriptive statistics
  - **Type checking**: ISNUMBER, ISTEXT, ISBLANK, ISERR, ISERROR - value type inspection
  - **Conditional aggregation**: AVERAGEIF, AVERAGEIFS - conditional averaging
  - **Count/Reference**: COUNTBLANK, ROW, COLUMN, ROWS, COLUMNS, ADDRESS - cell reference utilities
  - **Math**: SQRT, MOD, POWER, LOG, LN, EXP, FLOOR, CEILING, TRUNC, SIGN, INT - numeric operations

- **Variadic aggregate functions**: SUM, COUNT, AVERAGE, MIN, MAX, MEDIAN, STDEV, VAR now support Excel-compatible variadic syntax
  - `=SUM(1,2,3)` - individual values
  - `=SUM(A1:A5, B1:B5)` - multiple ranges
  - `=SUM(A1, 5, B1:B3)` - mixed ranges and values

- **Dynamic `xl functions` command**: Now shows all 81 functions from registry instead of hardcoded list

### Changed

- **Formula system refactored**: Reorganized into modular traits for better maintainability
  - Split `FunctionSpecs.scala` into focused modules (Aggregate, Financial, Lookup, etc.)
  - Extracted `TExpr` helpers into dedicated traits
  - Deduplicated range extraction and criteria parsing helpers

### Fixed

- **Formula parsing edge cases**: Fixed scientific notation, date arithmetic, cross-sheet dependencies
- **WartRemover compliance**: Added `@SuppressWarnings` annotations for intentional type casts in formula DSL

---

## [0.4.3] - 2025-12-19

### Added

- **Rasterizer fallback chain**: Multiple SVG-to-raster backends for native image support in environments where Batik/AWT is unavailable (like Claude.ai)
  - Batik (built-in), cairosvg, rsvg-convert, resvg, ImageMagick
  - Automatic fallback tries each rasterizer in order until one succeeds
  - New `--rasterizer <name>` flag to force a specific backend

- **Targeted range evaluation**: `--eval` now only evaluates formulas within the viewed range (plus their dependencies) instead of the entire sheet
  - Significantly faster for small ranges on large sheets
  - Complexity: O(R + D) where R = range cells, D = dependencies vs O(N) for all formulas

### Fixed

- **Cross-sheet formula evaluation**: Fixed `--eval` flag to work correctly with cross-sheet references like `='Sheet2'!A1`
- **CairoSvg JPEG handling**: Now explicitly rejects JPEG format to allow fallback chain to find appropriate rasterizer

### Breaking Changes

- **`--use-imagemagick` flag removed**: Replaced with `--rasterizer <name>` option for specifying rasterizer backend
  - Migration: `--use-imagemagick` → `--rasterizer imagemagick`

---

## [0.4.2] - 2025-12-19

### Added

- **PI() function**: Mathematical constant (3.14159...) now available in formulas
- **Headless formula evaluation**: `xl eval "=PI()*2"` works without a file for constant formulas
- **`xl functions` command**: Lists all 47 supported formula functions with categories and descriptions
- **Cross-sheet formula references**: `=Sheet1!A1` syntax now fully supported in evaluator

### Fixed

- **PolyRef type safety**: Eliminated unsafe `asInstanceOf` casts in formula evaluator by resolving polymorphic references at parse time
- **VLOOKUP text lookup**: Text lookups now correctly return text results
- **Nested formula evaluation**: Formula cells with cached values now properly extract values during evaluation
- **Wildcard pattern matching**: `Widget*` patterns in SUMIF/COUNTIF now match correctly (TJC-353)
- **Addition with cell references**: Fixed regression where `=A1+B1` failed to evaluate

---

## [0.4.0] - 2025-12-17

### Added

- **Pure JVM rasterization** (PR #91): Apache Batik-based SVG to PNG/JPEG conversion
  - No external ImageMagick dependency required
  - Falls back to ImageMagick in GraalVM native images (AWT unavailable)
  - `--use-imagemagick` flag for explicit ImageMagick usage

- **Indexed color support**: Proper handling of legacy Excel indexed colors
  - Maps indices 0-63 to RGB values per ECMA-376 specification
  - Preserves indexed colors during read/write round-trips

- **Per-side border styling**: New CLI flags for individual border control
  - `--border-top`, `--border-right`, `--border-bottom`, `--border-left`
  - Border merging is now per-side (matches Excel behavior)

- **Date calculation functions**: 6 new Excel-compatible date functions
  - `EOMONTH` - End of month N months from start date
  - `EDATE` - Same day N months from start date
  - `DATEDIF` - Difference between dates (Y/M/D/MD/YM/YD units)
  - `NETWORKDAYS` - Working days between dates (excludes weekends/holidays)
  - `WORKDAY` - Date N working days from start (excludes weekends/holidays)
  - `YEARFRAC` - Year fraction between dates (5 day-count conventions)

### Changed

- **Mill upgraded to 1.1.0-RC3**: Improved Scala 3.7.3 support and build performance
  - Tested across all CI platforms (Linux/macOS/Windows)

- **Style merging is now default**: `xl style` command merges with existing styles
  - Use `--replace` flag for previous replacement behavior
  - Preserves existing formatting when adding new properties

- **Formula evaluation warnings**: `--eval` flag now prints warnings to stderr when formulas fail to evaluate instead of silently continuing

### Breaking Changes

- **`xl style` command now merges by default**: Style commands now merge with existing cell styles instead of replacing them entirely. Use `--replace` flag for the previous behavior.
  - Before: `xl style A1 --bold` replaced entire cell style with just bold
  - After: `xl style A1 --bold` adds bold to existing style
  - Migration: Add `--replace` flag to scripts that rely on replacement behavior

### Fixed

- **Batik @SuppressWarnings scope**: Moved annotation from object level to method level for tighter suppression

- **DRY forkArgs**: Extracted shared JVM options to `BuildConfig.lazyValsJvmArgs` constant

- **Partial file cleanup**: Batik rasterizer now cleans up partial files on failure using idiomatic `Using`

---

## [0.3.0] - 2025-12-13

### Added

- **Financial Functions** (PR #77): 2 new date-aware financial functions
  - `XNPV` - Net present value with irregular dates
  - `XIRR` - Internal rate of return with irregular dates

- **Security Hardening** (PR #78): Protection against malicious files
  - ZIP bomb detection with configurable thresholds
  - Formula injection guards (escape `=`, `+`, `-`, `@` prefixes)
  - Configurable via `SecurityConfig` in read/write operations

### Fixed

- **Style components not rendering** (PR #80): When adding new styles (bold, fill color) to existing files, font/fill/border components weren't being added to `styles.xml`. New styles now correctly include their component definitions.

- **Column widths lost on save** (PR #80): Column properties set via API/CLI were overwritten by preserved XML on subsequent operations. Domain properties now take priority over preserved XML.

---

## [0.2.3] - 2025-12-07

### Changed

- **GraalVM upgraded to 25.0.1 LTS**: Native image builds now use JDK 25
  - 22% heap reduction from Compact Object Headers (JEP 519)
  - Up to 8x faster String::hashCode for constant keys
  - Better Vector API support for numeric operations

### Added

- **Formula validation**: `CellValue.formula()` smart constructor validates:
  - Non-empty expression (OOXML requirement)
  - Cached value is not a nested Formula (illegal state)
- **Render constants documented**: Magic numbers extracted to `RenderUtils`
  - `IndentPxPerLevel` (21px) - Excel indent spacing
  - `InterRunGapPx` (4px) - Rich text run spacing
- **Enhanced scaladocs**: Union return type pattern explained
  - Documents `transparent inline` type narrowing behavior
  - Examples for compile-time vs runtime validation paths

---

## [0.2.2] - 2025-12-06

### Fixed

- **WartRemover warnings eliminated**: All 82 compile-time warnings resolved
  - Source code: Refactored `isInstanceOf` to pattern matching in `PutLiteral.scala`
  - Source code: Added `@nowarn` for unreachable `PolyRef` case in `FormulaShifter.scala`
  - Test code: Added class-level `@SuppressWarnings` annotations following project policy

### Changed

- **Release workflow improved**: `/release-prep` command now creates annotated tags with CHANGELOG extraction
  - Ensures GitHub releases display proper release notes instead of commit messages
  - Tags are now annotated (`git tag -a`) with message extracted from CHANGELOG.md

---

## [0.2.1] - 2025-12-05

### Added

- **`xl` aggregate package**: Single artifact bundling all modules for simpler onboarding
  - Depend on `com.tjclp::xl:0.2.1` instead of 4 separate modules
  - Individual modules (`xl-core`, `xl-ooxml`, `xl-cats-effect`, `xl-evaluator`) remain available for minimal footprint
- **`/release-prep` slash command**: Streamlined version bump workflow for releases

### Changed

- Documentation updated with simplified single-dependency examples
- Examples now use aggregate package by default

---

## [0.2.0] - 2025-12-05

Major CLI enhancement release with 38 commits across 8 PRs.

### Added

- **CLI Sheet Management Commands** (PR #63)
  - `rename` - Rename sheets
  - `move` - Reorder sheets within workbook
  - `copy` - Duplicate sheets
  - `merge` - Combine multiple sheets
  - `add-sheet` - Add new sheet with optional positioning (`--before`, `--after`)
  - `remove-sheet` - Delete sheets
  - `stats` - Sheet statistics (cell count, ranges, formulas)
  - `names` - List defined names/named ranges
  - Qualified reference support: `Sheet1!A1:B10` syntax

- **Formula Dragging** (PR #64)
  - Excel-style formula dragging with `$` anchoring support
  - `putf` command supports `--from` flag for formula range application
  - Per-endpoint anchor modes: relative (`A1`), absolute (`$A$1`), mixed (`$A1`, `A$1`)
  - Example: `xl putf B2:B10 "=SUM($A$1:A1)" --from B2`

- **CLI Syntax Improvements** (PR #65)
  - Map syntax for batch `put` and `style` operations with compile-time validation
  - `--eval` flag for formula caching in repeated evaluations
  - Improved batch operation duplicate detection

- **Repeatable `--sheet` Flag** (PR #69)
  - Create multiple sheets in one command: `xl new out.xlsx --sheet Data --sheet Summary`
  - Backward compatible with existing `--sheet-name` option

- **Example Improvements** (PR #66)
  - Shebang support for direct script execution (`#!/usr/bin/env -S scala-cli shebang`)
  - Centralized dependency management via `project.scala`
  - Standardized naming conventions (underscores instead of hyphens)

### Fixed

- **AVERAGE in Nested Formulas** (PR #68)
  - Dedicated `TExpr.Average` case prevents crash in expressions like `=SUM(A1)+AVERAGE(B1:B2)`
  - Single-pass optimization for MIN/MAX/AVERAGE using foldLeft
  - Added iterator consumption regression tests

- **CLI Batch Performance** (PR #66)
  - O(N) batch operations using grouped sheet updates (was O(N²))
  - File descriptor leak prevention in `BatchParser`

- **Excel File Corruption** (PR #62)
  - Fixed corruption during surgical modification operations
  - Improved release body generation from tag messages

### Changed

- **CLI Architecture Refactor** (PR #66)
  - Split command handlers into focused modules for maintainability
  - Extracted helper modules: `SheetResolver`, `ValueParser`, `StyleBuilder`, `BatchParser`
  - Extracted enum types: `CliCommand`, `ViewFormat`
  - Extracted shared renderer utilities: `RendererCommon`

- **CLI Behavior**
  - Requires explicit `--sheet` flag for unqualified ranges (prevents ambiguity)
  - Clearer error messages for empty range evaluations

- **Documentation**
  - Updated xl-cli skill with full CLI capabilities
  - Clarified unsafe import usage in README

---

## [0.1.4] - 2025-12-04

### Fixed

- Multiple native binary build improvements
- Release asset naming consistency

---

## [0.1.3] - 2025-12-04

### Added

- **GraalVM Native Image Support**
  - Zero-dependency native binaries for macOS (Intel/ARM) and Linux
  - `xl` CLI runs without JDK installation
- **Windows Support**
  - Native Windows binary (`xl.exe`)
  - `mill.bat` for Windows build compatibility
- **Release Automation**
  - CLI tarball included in GitHub releases
  - Versioned skill package in releases

### Fixed

- Dynamic version from `PUBLISH_VERSION` environment variable
- Windows native image build shell configuration

---

## [0.1.2] - 2025-12-04

### Added

- **Maven Central Publishing**
  - Automated publishing via GitHub Actions
  - GPG signing with Mill's `SonatypeCentralPublishModule`

### Fixed

- Release workflow environment variable conventions
- GPG key import process

---

## [0.1.1] - 2025-12-04

### Fixed

- **OOXML Compatibility**
  - Bind `r` namespace in sheet elements for openpyxl compatibility
  - Prevent chained write corruption with atomic temp file strategy

---

## [0.1.0] - 2025-12-04

Initial public release of XL - the pure functional Excel library for Scala 3.

### Added

- **Core Domain Model** (`xl-core`)
  - Pure functional Excel types: `Cell`, `Sheet`, `Workbook`, `CellValue`
  - Opaque types with zero overhead: `Column`, `Row`, `ARef` (packed 64-bit), `SheetName`, `CellRange`
  - `Patch` and `StylePatch` monoids for composable modifications
  - `CellStyle` with font, fill, border, number format, alignment
  - Compile-time validated macros: `ref"A1"`, `fx"=SUM(A1:A10)"`, `money"$1,000"`
  - DSL operators: `:=` for assignment, `++` for patch composition

- **OOXML Read/Write** (`xl-ooxml`)
  - `XlsxReader` and `XlsxWriter` for .xlsx files
  - Shared strings table (SST) with intelligent caching
  - Style deduplication via `CellStyle.canonicalKey`
  - Canonical XML output for byte-identical, diffable files
  - Surgical modification with byte-perfect preservation of unmodified parts

- **Cats Effect Integration** (`xl-cats-effect`)
  - `Excel[F]` type class and `ExcelIO` convenience object
  - SAX-based streaming reads for O(1) memory consumption
  - `fs2` streaming write support for large workbooks
  - `ExcelR[F]` for explicit error handling without exceptions

- **Formula Evaluator** (`xl-evaluator`)
  - `TExpr[A]` GADT for typed formula AST
  - 30 Excel functions: SUM, COUNT, AVERAGE, MIN, MAX, IF, AND, OR, NOT, CONCATENATE, LEFT, RIGHT, LEN, UPPER, LOWER, TODAY, NOW, DATE, YEAR, MONTH, DAY, NPV, IRR, VLOOKUP, SUMIF, COUNTIF, SUMIFS, COUNTIFS, SUMPRODUCT, XLOOKUP
  - `DependencyGraph` with cycle detection (Tarjan's SCC algorithm)
  - Round-trip verified `FormulaParser` and `FormulaPrinter`

- **CLI** (`xl-cli`)
  - Commands: `view`, `cell`, `search`, `put`, `putf`, `batch`, `export`, `new`, `sheets`
  - Export formats: CSV, JSON, TSV, HTML, SVG, Markdown
  - LLM-optimized output with `--format` options

- **Additional Features**
  - Cell-level codecs for 9 types: String, Int, Long, Double, BigDecimal, Boolean, LocalDate, LocalDateTime, RichText
  - Auto-format inference: LocalDate → Date, LocalDateTime → DateTime, BigDecimal → Decimal
  - RichText DSL: `"Bold".bold.red + " normal " + "Italic".italic.blue`
  - HTML export with inline CSS preservation
  - Optics library (Lens, Optional) with zero external dependencies
  - Row/column properties: height, width, hidden, outline level

- **High-Fidelity Rendering**
  - SVG renderer with all 14 Excel border styles
  - HTML renderer with content-aware alignment
  - Theme color resolution from OOXML theme XML
  - Text overflow into adjacent empty cells

### Performance

- **Streaming reads**: 35% faster than Apache POI at 1k rows, competitive at 10k rows
- **O(1) memory**: SAX-based streaming maintains constant memory regardless of file size
- **Surgical writes**: 11x speedup for unmodified workbooks (verbatim copy optimization)
- **Partial modification**: 2-5x speedup when only some sheets are modified

### Testing

- 731+ tests across all modules
- Property-based law verification for Monoid, Lens, and round-trip laws
- ScalaCheck generators for all core types
