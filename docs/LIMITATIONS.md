# XL Current Limitations and Future Roadmap

**Last Updated**: 2026-06-15
**Current Phase**: Core domain + OOXML + streaming I/O complete; formula system complete (**108 functions** + cross-sheet support + dynamic arrays); structural editing (insert/delete rows & columns with formula rewriting); named-range & hyperlink authoring; tables + benchmarks complete; row/column serialization complete; **security hardening complete** (ZIP bomb detection, XXE prevention, formula injection guards in both in-memory and streaming writes); scripting prelude + whole-workbook recalculation + print setup authoring (0.11.0); typed bar/line/pie charts + embedded pictures (0.12.0); conditional formatting (0.12.1); LibreOffice-edit interop fixes (0.12.2).

> **Note (through 0.12.2):** Sections below largely predate the 0.10.0 "Trust & Author", 0.11.0 "Scripting", and 0.12.0–0.12.2 ("Visual"/"Clean Sweep"/"Interop") releases and may understate current capabilities. **Charts, drawings/pictures, and conditional formatting now ship** — see §12, §13, and §10 below. Hyperlinks (#9) and named ranges (#15) are **supported**; inline worksheet elements like data validation (#11) are **preserved through edits**, and **list-dropdown authoring shipped in 0.13.0** (#375); print setup is **partially supported** as of 0.11.0 (#16). 0.11.0 also added the scripting prelude (`com.tjclp.xl.scripting`), whole-workbook `recalculate` with per-cell errors, per-side borders/outlines, and sheet view settings — see the [CHANGELOG](../CHANGELOG.md). For the 0.10.0 rationale, see [archive/plan/v0.10.0-execution.md](archive/plan/v0.10.0-execution.md).
>
> **Known open issues**: the issues previously listed here (#262–#266, #271) were closed in the v0.11.1 "Totality" wave, and charts (#222) / drawings (#221) shipped in 0.12.0. For the current open set, see [GitHub Issues](https://github.com/TJC-LP/xl/issues).

This document provides a comprehensive overview of what XL can and cannot do today, with clear links to future implementation plans.

---

## What Works Today ✅

### Core Features
- ✅ **Type-safe addressing**: Column, Row, ARef with zero-overhead opaque types
- ✅ **Compile-time literals**: `ref"A1"` / `ref"A1:B10"` validated at compile time
- ✅ **Immutable domain model**: Cell, Sheet, Workbook with persistent data structures
- ✅ **Patch Monoid**: Declarative updates with lawful composition
- ✅ **Complete style system**: Fonts, colors, fills, borders, number formats, alignment
- ✅ **OOXML I/O**: Read and write valid XLSX files
- ✅ **SharedStrings Table (SST)**: Deduplication and memory efficiency
- ✅ **Styles.xml**: Component deduplication and indexing
- ✅ **Multi-sheet workbooks**: Read and write multiple sheets
- ✅ **All cell types**: Text, Number, Bool, Formula, Error, DateTime
- ✅ **Streaming Write**: True constant-memory writing with fs2-data-xml (100k+ rows)
- ✅ **Streaming Read**: True constant-memory reading with fs2-data-xml (100k+ rows)
- ✅ **Arbitrary sheet access**: Read/write any sheet by index or name
- ✅ **Excel Tables**: Structured data ranges with headers, AutoFilter, and styling (WI-10)
- ✅ **Elegant syntax**: Given conversions, batch put macro, formatted literals
- ✅ **Performance optimizations**: Inline hot paths, zero-overhead abstractions
- ✅ **Style Application**: Full end-to-end formatting with fonts, colors, fills, borders
- ✅ **DateTime Serialization**: Proper Excel serial number conversion
- ✅ **1904 date system** (GH-243, #970): `<workbookPr date1904="1"/>` (legacy Mac Excel) is read into `WorkbookMetadata.date1904`, preserved on write, and `DateTime` cells are serialized with the 1904 epoch; epoch-aware conversions via `CellValue.excelSerialToDateTime(serial, date1904 = true)` and `DateSystem`. Formula evaluation works in the book's own system, as Excel does (#970): a stored serial, a `DateTime` cell, a date a function returns (`DATE`, `EDATE`), date text (`DATEVALUE`, `VALUE`, `"1/1/2028"+0`, the XIRR dates range; XNPV refuses date text in every file, as Excel does, #985) and a date's text form (`">="&A1`) are all 1904 serials there, so mixing the file's serials with in-memory date cells or xl-computed dates gives Excel's answers. This applies when the evaluator is given the workbook (recalculation, the CLI, `evaluateFormula(..., workbook = Some(wb))`); a sheet evaluated alone uses the 1900 system. Display is the book's system where xl knows the book: the CLI's reads and renders, `HtmlRenderer.toHtml`/`SvgRenderer.toSvg` given a `DateSystem`, and `EvaluatingFormulaDisplay.forWorkbook(wb)`. Still 1900-only: the Sheet-only display paths (`sheet.toHtml`/`toSvg`, the default `excel` interpolator strategy), typed codec reads — interpret raw serials with the metadata flag for 1904 files — and a formula's printed text when it inlines a `DateTime` value. **Streaming-edit exception**: streaming writes (CLI `--stream put` or `--stream batch` via `StreamingTransform`) still serialize *new* date values with the 1900 epoch while the output keeps `date1904="1"`, so those cells land 1,462 days off — avoid streaming date puts into 1904-system files; in-memory writes (the default, via `XlsxWriter`) are epoch-correct.
- ✅ **Security Hardening**: ZIP bomb detection, XXE prevention, formula injection guards (WI-30)
- ✅ **Formula records** (GH-430, GH-435): `<f t="array" ref>` (legacy CSE), `<f t="dataTable" ref dt2D dtr r1 r2 del1 del2 ca/>` and the plain-formula calc flags `<f ca="1">` / `<f aca="1">` are modeled per cell (`FormulaKind` on `CellValue.Formula`, flags on `FormulaKind.Normal`) and re-emit byte-exactly through dirty sheet regeneration on every writer; data-table caches are pinned during evaluation/recalc (the `TABLE(...)` expression is derived display text, never parsed). A structural delete that removes a data-table input cell keeps the record and sets `del1`/`del2` with that input omitted, like Excel; only an edit tearing the interior itself degrades the cell to its cached constant. **Not covered**: evaluating/reseeding `TABLE()` results and data-table *authoring* sugar (GH-419); non-anchor group member cells stay cached constants and render un-braced (per-cell faithfulness — files that only mark the anchor and files that mark every interior cell both round-trip); shared-formula `si`/`bx` re-emission still expands per GH-370 and carries no record attrs; boolean record attrs normalize, so LibreOffice's explicit `aca="false"` re-emits omitted (the schema default).

### Developer Experience
- ✅ **Mill build system**: Fast, reliable builds
- ✅ **Scalafmt integration**: Consistent code formatting
- ✅ **GitHub Actions CI**: Automated testing
- ✅ **Comprehensive docs**: README, CLAUDE.md, reference + design guides under `docs/`
- ✅ **Property-based testing**: ScalaCheck generators for all core types
- ✅ **Law verification**: Monoid laws, round-trip laws, invariants

---

## Recently Completed ✅

### Style Application End-to-End
**Completed**: 2025-11-10 (P4 Days 1-3)
- Added `StyleRegistry` for coordinated style tracking
- High-level API: `sheet.withCellStyle(ref, style)`, `withRangeStyle(range, style)`
- Automatic registration and deduplication
- Unified style index with per-sheet remapping
- **Result**: Formatted cells now appear correctly in Excel!

### DateTime Serialization
**Completed**: 2025-11-10 (P4 Day 4)
- Implemented Excel serial number conversion
- Accounts for Excel epoch (1899-12-30) and fractional days for time
- **Result**: Date cells display correctly in Excel (no more "1899-12-30")

---

## Known Limitations (Categorized by Impact)

### 🔴 High Impact (Blocks Some Large-File Use Cases)

#### 1. Streaming Updates of Existing Workbooks Not Supported
**Status**: Not implemented as a first‑class API.

**What works today**:
- You can **read an existing workbook**, modify it in memory using the pure domain APIs (`Workbook.update`, `Sheet.put`, patches), and then write it back with `XlsxWriter`.
- When the workbook was read from a file, `SourceContext` + `ModificationTracker` enable *surgical modification*: unchanged parts are copied verbatim, changed sheets are regenerated, and unknown parts (charts, images, comments) are preserved.

**What is still missing**:
- A **streaming‑style “update this workbook in place” API** (e.g. “replace Sheet X with a new `Stream[RowData]` without loading all other sheets into memory”).

**Impact**:
- For very large multi‑sheet workbooks where you only want to append/replace one sheet, you currently need to either:
  - Use the in‑memory API (which loads all sheets), or
  - Implement custom ZIP‑level manipulation yourself.

**Workaround**:
- Use `XlsxReader.read(path)` → domain transforms → `XlsxWriter.writeWith(wb, path, config)` for correctness and preservation of unknown parts.

---

### 🟡 Medium Impact (Reduces Functionality)

#### 4. Merged Cells in Pure Row-Stream Writes
**Status**: Fully supported in the in‑memory OOXML path and `writeWorkbookStream`; not available in pure row-stream generation.

**Current State**:
- In‑memory:
  - `Sheet.mergedRanges: Set[CellRange]` tracks merged regions.
  - `OoxmlWorksheet.toXml` emits `<mergeCells>` / `<mergeCell>` for those ranges.
- In-memory workbook SAX/StAX write (`writeWorkbookStream`):
  - Delegates to the full OOXML writer and preserves merged cell metadata.
- Pure row-stream write (`writeStream`, `writeStreamsSeq`):
  - Writes rows from `Stream[RowData]`; there is no API for supplying merged cell metadata.

**Impact**:
- In‑memory read/write and CLI workbook writes preserve merges.
- Pure streaming‑generated workbooks will not contain merged ranges.

---

#### 5. Column/Row Properties ✅ NOW SERIALIZED
**Status**: Complete (via DirectSaxEmitter)
**Impact**: Column widths, row heights, hidden state, outline levels are preserved on write

**What Works**:
- `<cols>` element generated with width, hidden, outlineLevel, collapsed attributes
- `<row>` attributes include ht, customHeight, hidden, outlineLevel, collapsed
- Full round-trip preservation

---

#### 6. Formula System ✅ **PRODUCTION READY**
**Status**: Complete (WI-07, WI-08, WI-09a-h + TJC-351 cross-sheet formulas)
**Features**: Parser, evaluator, **108 functions** (including SUMIF, COUNTIF, SUMIFS, COUNTIFS, XLOOKUP, HLOOKUP, INDEX, MATCH, OFFSET, INDIRECT, XIRR, XNPV, and dynamic arrays SEQUENCE/SORT/UNIQUE/FILTER), dependency graph, cycle detection, cross-sheet references
**Phase**: WI-07, WI-08, WI-09a/b/c/d Complete + Financial Functions + Cross-Sheet Formulas

**What Works** (Production Ready — 1198 xl-evaluator tests):
```scala
import com.tjclp.xl.formula.{FormulaParser, FormulaPrinter, Evaluator}
import com.tjclp.xl.formula.SheetEvaluator.*

// Parse formulas to typed AST
FormulaParser.parse("=SUM(A1:B10)") // Right(TExpr.Call(FunctionSpecs.sum, TExpr.RangeLocation.Local(...)))
FormulaParser.parse("=IF(A1>0, \"Positive\", \"Negative\")") // Right(TExpr.Call(FunctionSpecs.ifFn, (...)))

// Evaluate formulas against sheets
sheet.evaluateFormula("=SUM(A1:A10)") // XLResult[CellValue]
sheet.evaluateCell(ref"B1") // Evaluates formula in B1 if present

// Whole-workbook evaluation in dependency order; circular references are isolated per cell
val result = Workbook(sheet).recalculate()
result.evaluated(sheet.name) // All formulas evaluated in correct order
result.errors                // cycle members ("Circular reference") and their blocked dependents

// Cross-sheet formula evaluation (TJC-351)
main.evaluateFormula("=Sales!A1+10", workbook = Some(wb)) // XLResult[CellValue]
main.evaluateFormula("=SUM(Sales!A1:A10)", workbook = Some(wb)) // Cross-sheet SUM

// Cross-sheet cycle detection
QualifiedGraph.of(workbook).sccs.filter(_.cyclic) // each cyclic component, across sheets
```

**Capabilities**:
- ✅ **Parsing** (WI-07): Typed GADT AST (TExpr), FormulaParser, FormulaPrinter, round-trip laws (57 tests)
- ✅ **Evaluation** (WI-08): Pure functional evaluator, total error handling, short-circuit semantics (58 tests)
- ✅ **108 Built-in Functions** (complete current registry, verified against `xl functions`):
  - **Aggregate** (12): SUM, COUNT, COUNTA, COUNTBLANK, AVERAGE, MEDIAN, MIN, MAX, STDEV, STDEVP, VAR, VARP
  - **Statistical** (5): LARGE, SMALL, RANK, PERCENTILE, QUARTILE
  - **Conditional** (9): SUMIF, COUNTIF, SUMIFS, COUNTIFS, AVERAGEIF, AVERAGEIFS, MAXIFS, MINIFS, SUMPRODUCT
  - **Logical / Selection** (13): IF, IFS, IFERROR, SWITCH, CHOOSE, AND, OR, NOT, ISNUMBER, ISTEXT, ISBLANK, ISERR, ISERROR
  - **Text** (12): CONCATENATE, LEFT, RIGHT, MID, LEN, UPPER, LOWER, TRIM, FIND, SUBSTITUTE, TEXT, VALUE
  - **Date** (13): TODAY, NOW, DATE, DATEVALUE, YEAR, MONTH, DAY, EOMONTH, EDATE, DATEDIF, NETWORKDAYS, WORKDAY, YEARFRAC
  - **Math** (17): ABS, ROUND, ROUNDUP, ROUNDDOWN, INT, MOD, MROUND, POWER, SQRT, LOG, LN, EXP, FLOOR, CEILING, TRUNC, SIGN, PI
  - **Random** (2, GH-115): RAND, RANDBETWEEN — volatile; deterministic via the `Rng.seeded` capability
  - **Financial** (9): NPV, IRR, XNPV, XIRR, PMT, FV, PV, RATE, NPER
  - **Lookup / Reference** (12): VLOOKUP, HLOOKUP, XLOOKUP, INDEX, MATCH, OFFSET, INDIRECT, ROW, COLUMN, ROWS, COLUMNS, ADDRESS
  - **Dynamic Arrays** (5): TRANSPOSE, SEQUENCE, SORT, UNIQUE, FILTER
- ✅ **Dependency Graph** (WI-09d - 52 tests):
  - Tarjan's SCC algorithm: O(V+E) cycle detection
  - Kahn's algorithm: O(V+E) topological sort
  - Precedent/dependent queries: `QualifiedGraph.of(wb)` (`precedentsOf`, `dependentsOf`, layered `precedents`/`dependents`)
  - Safe evaluation API: `Workbook(sheet).recalculate()` (cycles isolated per cell; the sheet-level `evaluateWithDependencyCheck` was removed in #891)
  - Performance: 10k formula cells in <10ms
- ✅ **Operators**: +, -, *, /, <, <=, >, >=, =, <>, &, AND, OR, NOT
- ✅ **Scientific notation**: 1.5E10, 2.3E-7
- ✅ **Round-trip**: parse ∘ print = id (property-tested)
- ✅ **Cross-sheet formulas** (TJC-351, TJC-352 - 30 tests):
  - Single cell refs: `=Sales!A1`, `=Data!B2`
  - Range refs with aggregates: `=SUM(Sales!A1:A10)`, `=MIN(...)`, `=MAX(...)`, `=AVERAGE(...)`
  - VLOOKUP with cross-sheet tables: `=VLOOKUP(A1,Lookup!A1:B10,2,FALSE)` (TJC-352)
  - Arithmetic: `=Sales!A1 + Revenue!B1`
  - Workbook-level cycle detection: `QualifiedGraph.of(wb).sccs` (`fromWorkbook`/`detectCrossSheetCycles` removed in #891)

**Future Extensions** (Not Critical):
- ⏳ Extended function library (300+ Excel functions) - WI-09e+
- ⏳ Array formulas - Future work
- ⏳ Structured references (Table[@Column]) - Requires WI-10 integration
- ✅ Quoted sheet names in formulas (`='Q1 Report'!A1`) are parsed and printed; quoting of sheet names *shaped like cell refs* is tracked in #263
- ✅ Leading unary plus (`=+A1`, `=++A1`, `=2^+2`) parses and is **preserved through print** (0.13.0, #374) — round-trips byte-for-byte via a dedicated identity AST node (reverses #271's earlier normalization); evaluation is pure identity
- 🛡️ **Formula depth cap (GH-56 totality guard):** nesting is capped at 128 levels so pathological input returns `ParseError.NestingTooDeep` instead of `StackOverflowError`, and a formula holds at most 1024 binary operators (`ParseError.TooManyOperators`). Excel allows 64 nesting levels and no operator-chain limit (within 8192 chars); see "Operator chains (GH-680)" below.

**INDIRECT — dynamic references (GH-274)**: `INDIRECT(ref_text, [a1])` resolves A1-style text — `"B5"`, `"A1:B10"`, `"$A$1:B10"`, `"A:A"`, `"Sheet2!A1"`, `"'My Sheet'!A1:C3"` — at evaluation time and returns that reference, like OFFSET: whole to aggregates (`=SUM(INDIRECT("A1:A"&B1))`), counted by ROWS and COLUMNS without reading it (`ROWS(INDIRECT("B:B"))` is 1048576), materialized for array arithmetic and spill (`evala`), and intersected in a plain cell's value position. Unresolvable, out-of-grid, defined-name, external-workbook, or structured-reference text evaluates to `#REF!` (a value — total, never throws). Materializing clamps full column/row text to the sheet's used range and caps the result at 1,048,576 cells.

**Dependency semantics (differs from Excel):** the static graph sees INDIRECT's *arguments* (e.g. A1 in `=INDIRECT(A1)`), not its resolved *targets*. `recalculate()` evaluates INDIRECT-bearing formulas and their dependents after all other formulas (stable evaluate-last partition), and resolves not-yet-evaluated targets on demand with the same depth-100 recursion guard as cross-sheet references — so INDIRECT chains compute fresh values. Dynamic circular references (INDIRECT resolving into its own dependents) are not pre-detected by Tarjan; they surface as per-cell recursion-guard errors (cells left uncached) while the rest of the workbook still evaluates. Static cycle detection is unchanged (zero new false positives). xl's `recalculate()` is always full-workbook, so Excel's "volatile" marking is moot there; the targeted `recalculateAfterEdit` treats INDIRECT-bearing cells as always dirty.

**Not supported (v1):** R1C1 mode (`a1=FALSE`) returns an evaluation error and leaves the cell uncached (Excel computes it on open) — deliberately not `#REF!`; consequently `INDIRECT(ADDRESS(..., FALSE), FALSE)` does not compose. Direct INDIRECT and OFFSET calls now resolve in range-typed slots (GH-723), as do defined names and LET names bound to those calls (GH-710: `COUNTIF(dyn,">2")` with `dyn = INDIRECT("Sheet1!A1:A10")`). INDIRECT returns a reference, like OFFSET and INDEX: its values in an array formula, the whole range as an aggregate's argument, and in a plain cell's value position (a scalar argument, an operand) the cell implicit intersection picks — `=INDIRECT("A1:A10")*2` in row 5 reads A5 (see "Plain cells" below); `IFERROR(INDIRECT("A1"), x)` and `LEFT(INDIRECT("B1"), 2)` work for valid references. Structural row/column edits do not rewrite text inside INDIRECT strings (Excel parity — that is INDIRECT's purpose).

**Scenario-table seeding (GH-498/GH-506):** `seedDataTablesReport` and `xl recalc --tables` leave a table untouched and report `Skipped` when its source or precedent cone contains dynamic references — a call such as INDIRECT or OFFSET, a defined name that reaches one, or a SUMIF/AVERAGEIF whose criteria or sum range is a LET name or a defined name computing its reference (GH-710: the range it sums is resized at evaluation, so the static graph cannot see every cell it reads; `xl audit` lists these cells under `dynamic`). A SUMIF/AVERAGEIF over defined names bound to plain ranges — `SUMIF(Categories,"Rent",Amounts)` — is static: the graph resolves the names and records the resized target (#733), so such a table seeds. A name whose definition is any other formula counts as computing its reference, even when it only computes a value: `SUMIF(A1:A3,">0",amt)` with `amt = Sheet1!$C$1*1` moves to the dynamic schedule (listed by `audit`, skipped by seeding, always dirty), a conservative over-approximation. A constant (`rate = 0.05`) does not. The warning names the affected cells; dynamic formulas outside the cone and input formulas replaced by axis values do not block seeding. Source/axis/cycle-member failures report the number of unseeded interiors, and unresolved-precedent diagnostics survive even when the source also fails. `--strict` fails on these warnings. Ordinary formula evaluation of INDIRECT/OFFSET remains supported.

**LET — lexical bindings (GH-193)**: `LET(name1, value1, ..., calculation)` is supported with let* semantics: each binding sees prior bindings; names are case-insensitive, must start with a letter or underscore, and must not be cell-ref-shaped; inner LETs shadow outer. Bindings used in typed argument positions (text, integer, boolean, number, date) coerce totally per the cell-decoder conventions — e.g. `LET(k, 2, LEFT("hey", k))` and `LET(d, A1, YEAR(d))` work, and uncoercible values produce a clean per-cell error, never an exception. Known divergences from Excel: (a) range-valued bindings work via parse-time substitution of literal ranges (`LET(r, A1:A10, SUMIF(r, ">5"))` works); a binding whose value is a reference — a cell, a name, OFFSET, INDIRECT, INDEX, IF/CHOOSE over references — binds that reference, so it works in a range slot too (GH-710: `LET(r, dyn, COUNTIF(r, ">2"))`, `LET(r, OFFSET(A1,0,0,10,1), MATCH(7, r, 0))`), and INDEX indexes a binding that holds an array (`LET(x, SEQUENCE(3), INDEX(x, 2))` is 2); a binding holding any other value is `#VALUE!` in a range slot; (b) re-printed or structurally-shifted LET formulas show range bindings substituted into the body — `=LET(r, A1:A3, SUM(r)/COUNT(r))` reprints as `=LET(r, A1:A3, SUM(A1:A3)/COUNT(A1:A3))`, so structural row/column edits rewrite stored formula text with the literal ranges in place of the body's `r` usages (AST law and semantics preserved); (c) LET is a parser special form, not a registry function: it does not appear in `FunctionRegistry.allNames`, so CLI `functions` listings omit it; (d) dependency extraction over-approximates: binding values contribute their cell refs even when the binding is unused in the body, and `LET(t, C1, SUMIF(A1:A3,">0",t))` is scheduled as dynamic though its geometry is static, because a cell-reference binding is not substituted by the parser and the slot holds a LET name (a conservative over-approximation: it costs only dynamic scheduling); (e) duplicate-name rebinding is allowed (Excel rejects), dotted names (Excel-legal) are rejected.

**Omitted arguments (GH-603)**: an empty argument slot — `RATE(nper,,pv,fv,)`, `IF(cond,,x)`, `INDEX(rng,,2)` — parses to an explicit `TExpr.Missing`, Excel's blank. A typed slot coerces it like a blank cell (`LEFT("abc",)` is `""`, `SUM(1,,2)` is 3, `DATE(2024,,1)` is December 2023); a value slot reads it as 0 (`IF(TRUE,,5)` is 0, as in Excel); a range slot refuses it; an optional slot holds it as a *present* blank (GH-654): `VLOOKUP(x,rng,2,)` is an exact match, `MATCH(x,rng,)` exact, `RATE(…,,)` starts its iteration at 0, `LOG(10,)` is an error (base 0), `INDEX(rng,,2)` is the whole column. The dynamic-array and reference functions — OFFSET, SEQUENCE, SORT, UNIQUE, FILTER, XLOOKUP — read the empty slot as omitted, as Excel does (`SORT(rng,,-1)` sorts by its first column; `XLOOKUP(x,a,b,,0)` is `#N/A` on no match). An empty *range* slot (`SUMIF(rng,crit,)`) is absent — Excel reports an error there. Every slot prints back empty, trailing ones included; the human-facing form spells an empty slot as `,,` rather than `, ,`. Functions whose xl arity is stricter than Excel's (LEFT/RIGHT require two arguments) accept the empty slot but not its absence. Rules verified against LibreOffice's recalculation.

**Two-argument IF, INDEX over a value, ROWS of an error (#723, #725)**: `IF(test, value_if_true)` with a false test is the logical FALSE (`IF(FALSE,5)` is FALSE, `IF(FALSE,5)+1` is 1; an empty third argument is still a blank, so `IF(FALSE,5,)` is 0); over an array test the unmatched elements are FALSE, which SUM, COUNT and MAX skip and COUNTA counts. INDEX's first argument may be any value, indexed as an array, a scalar as a 1x1 one: `INDEX(5,1)` is 5, `INDEX(5,2)` `#REF!`, `INDEX(1+2,1)` 3, and so is a defined name or LET name bound to a value or an array (`INDEX(konst,1)`, `LET(x,5,INDEX(x,1))`, `INDEX(arrThree,2)` with `arrThree = {1,2,3}`); the result is that value, not a reference. A call that returns a reference there (OFFSET, INDIRECT, IF, CHOOSE, XLOOKUP) is still a parse error (#723). ROWS and COLUMNS of an argument that evaluates to an error value are that error (`ROWS(OFFSET(A1,-1,0,10,1))` is `#REF!`, `ROWS(NA())` `#N/A`), while a reference to an error cell is still a reference (`ROWS(A6)` is 1, `ROWS(LET(x,A6,x))` too) and an array keeps its shape whatever it holds, written, named or LET-bound (`ROWS({1,#N/A;2,3})` is 2, `ROWS({#N/A})` 1). Values pinned against desktop Excel.

**`@` — implicit intersection (GH-604)**: Excel 365's `@x` is stored as `_xlfn.SINGLE(x)`; the model keeps the formula-bar spelling, `FormulaStorage` maps the two at every formula-text boundary (cell `<f>`, conditional-formatting and data-validation formulas, `<definedName>`) for any operand the parser accepts — a reference, name, call, literal, parenthesized expression or nested `@`, rescanned so `@INDEX(@rng,1)` maps whole — the parser accepts both spellings, and the printer emits `@x`. Semantics per Excel: a single cell or scalar is itself, a column vector yields the cell in the formula's row, a row vector the cell in its column, a 2-D range or a vector the formula's row/column does not cross is `#VALUE!`; a reference a defined name, a LET name or a function (OFFSET, INDIRECT, INDEX, IF, CHOOSE…) evaluates to intersects the same way, so `@f` in a plain cell is `f`; an array *value* (SEQUENCE, FILTER, arithmetic) collapses to its top-left element. A multi-cell `@range` evaluated without a cell position (`xl eval`) is a per-cell error rather than a guess. Not modeled: `@` before anything other than one primary (`@-A1` is a parse error).

**Plain cells are legacy formulas (implicit intersection)**: a plain formula cell — an `<f>` without `t="array"`, which is what `putf`, batch `putf`, `fx"…"`, openpyxl and most writers produce — is a legacy formula to Excel 365: Excel evaluates it with implicit intersection wherever the legacy evaluation applied it (and shows `@` there). xl evaluates it the same way, at its own cell:
- **A reference in a value position is intersected** with the formula's cell. Value positions are the operands of `+ - * / ^ % &` and the comparisons, scalar function arguments, criteria and lookup values, the IF/IFS condition, the CHOOSE index, NOT's operand, and the whole formula. A column reads the formula's row, a row reads its column, and anything the formula's row or column does not cross — a 2-D range included — is `#VALUE!`, an error value IFERROR and ISERROR see. `=A1:A10*2` in row 5 is A5*2; `=A:A` over a blank row is 0.
- **A reference-class argument takes a reference whole, but evaluates an expression as a value.** This covers the arguments of SUM, COUNT, COUNTA, COUNTBLANK, AVERAGE, MIN, MAX, MEDIAN, STDEV, STDEVP, VAR and VARP, of AND and OR, and of ROWS and COLUMNS. `=SUM(A1:A10*B1:B10)` in row 5 is A5*B5, and `#VALUE!` outside rows 1–10 (`=STDEV(A1:A10*1)` sees one value there, so it is `#DIV/0!`, as in Excel). The array sum needs `SUMPRODUCT(A1:A10*B1:B10)` or an array formula (Excel 365 saves a typed `=SUM(A1:A10*B1:B10)` as one; xl cannot write one from the CLI yet). A value passed to an aggregate follows Excel's rule for a typed argument: TRUE is 1, `"5"` is 5, other text is `#VALUE!`, COUNT skips it, COUNTA counts `""`. COUNTBLANK takes a reference only (#731): an array or a value is `#VALUE!` (`COUNTBLANK(IF({TRUE,FALSE},A1:A3,B1:B3))`, `COUNTBLANK(IF(TRUE,5,6))`), as Excel computes it in a single cell. A reference that IF, CHOOSE, INDEX, OFFSET, INDIRECT, LET or XLOOKUP returns is counted, and so is a spill reference (`D1#`: the spill's cells that hold `""`); an error value is that error (`COUNTBLANK(INDIRECT("zzz"))` is `#REF!`). Excel spills an array of `#VALUE!` for a dynamic-array entry, which xl does not; Excel refuses to load `COUNTBLANK(5)` or `COUNTBLANK(A1:A3+0)` at all, and xl gives `#VALUE!` for them.
- **References stay references until a position reads them.** A single cell is a reference; IF, IFS, CHOOSE and SWITCH return the reference they select; OFFSET, INDIRECT, INDEX and XLOOKUP (GH-713) return the reference they compute, and the range operator `:` the bounding range of its operands; a name bound to a range, or computing one (OFFSET, INDIRECT, INDEX, IF or CHOOSE over references — a dynamic range, a scenario switch), is that reference, and so is a LET name bound to one. A reference position reads it whole: `SUM(IF(A1:A10>2,A1:A10,0))` in row 5 is the whole-range sum when A5 > 2, `SUM(IF(TRUE,C1,0))` skips a text C1 as `SUM(C1)` does, `AND(C1)` ignores it as `AND(C1:C1)` does (`#VALUE!` when nothing is logical), `ROWS(OFFSET(A:A,0,1))` is 1048576 without reading a cell, and OFFSET moves from it (`OFFSET(dyn,0,1)`, `OFFSET(INDEX(A:B,0,2),1,0)`). A value position intersects it: `=IF(TRUE,A1:A10,0)` in row 5 is A5, and `=@IF(TRUE,A1:A10,0)` too — `@` intersects a returned reference exactly as the plain cell does.
- **References stay references until a position reads them.** A single cell is a reference; IF, IFS, CHOOSE and SWITCH return the reference they select; OFFSET, INDIRECT and INDEX return the reference they compute; a name bound to a range, or computing one (OFFSET, INDIRECT, INDEX, IF or CHOOSE over references — a dynamic range, a scenario switch), is that reference, and so is a LET name bound to one — in a range slot too (GH-710: `COUNTIF(dyn,">2")`, `INDEX(dyn,3)`, `MATCH(7,dyn,0)`, `VLOOKUP(7,dyn,1,FALSE)`, SUMIF(S), LARGE, RANK, NPV, TRANSPOSE; the error the name's formula evaluates to is the slot's error, `#REF!` for an OFFSET off the grid). A reference position reads it whole: `SUM(IF(A1:A10>2,A1:A10,0))` in row 5 is the whole-range sum when A5 > 2, `SUM(IF(TRUE,C1,0))` skips a text C1 as `SUM(C1)` does, `AND(C1)` ignores it as `AND(C1:C1)` does (`#VALUE!` when nothing is logical), `ROWS(OFFSET(A:A,0,1))` is 1048576 without reading a cell, and OFFSET moves from it (`OFFSET(dyn,0,1)`, `OFFSET(INDEX(A:B,0,2),1,0)`). A value position intersects it: `=IF(TRUE,A1:A10,0)` in row 5 is A5, and `=@IF(TRUE,A1:A10,0)` too — `@` intersects a returned reference exactly as the plain cell does.
- **References stay references until a position reads them.** A single cell is a reference; IF, IFS, CHOOSE and SWITCH return the reference they select; OFFSET, INDIRECT and INDEX return the reference they compute; a name bound to a range, or computing one (OFFSET, INDIRECT, INDEX, IF or CHOOSE over references — a dynamic range, a scenario switch), is that reference, and so is a LET name bound to one. A reference position reads it whole: `SUM(IF(A1:A10>2,A1:A10,0))` in row 5 is the whole-range sum when A5 > 2, `SUM(IF(TRUE,C1,0))` skips a text C1 as `SUM(C1)` does, `AND(C1)` ignores it as `AND(C1:C1)` does (`#VALUE!` when nothing is logical), `ROWS(OFFSET(A:A,0,1))` is 1048576 without reading a cell, and OFFSET moves from it (`OFFSET(dyn,0,1)`, `OFFSET(INDEX(A:B,0,2),1,0)`). A value position intersects it: `=IF(TRUE,A1:A10,0)` in row 5 is A5, and `=@IF(TRUE,A1:A10,0)` too — `@` intersects a returned reference exactly as the plain cell does. A reference position reads the reference whole in an array context too — a formula evaluated without a cell position (`xl eval`), a CSE record, a conditional-format rule (GH-711): `AND(IF(TRUE,B:B,A:A))` ignores B's blanks as `AND(B:B)` does, and an aggregate, AND or OR folds a selected whole column within the used range rather than reading a million rows; a reference function lifted over an array stays the array of its values there (`SUM(INDEX(B1:B3,{1,3}))` is B1+B3).
- **COUNTBLANK counts empty text as blank** (#731), as Excel does: a constant `""`, a formula whose value is `""` (cached or not) and rich text with no characters. A space, 0, FALSE, an error and a formula giving 0 are not blank; COUNTA still counts every `""` cell, and `ISBLANK("")` is FALSE.
- **COUNTBLANK counts every blank cell of a whole column or row** (GH-711), as Excel does, in a plain cell and in an array context alike, whether the column is written, selected (`IF(TRUE,B:B,A:A)`) or computed (`INDEX(A:B,0,2)`). The aggregates read a whole column or row within the sheet's used range, and COUNTBLANK adds the blank cells outside it, above it as well as below it: `COUNTBLANK(B:B)` is 1048573 with B1:B3 filled and with B5:B7 filled, `COUNTBLANK(1:1)` with A1:B1 filled is 16382. The `""` cells inside the used range count too: `COUNTBLANK(C:C)` is 1048576 when C holds only `""` cells. COUNTIF and COUNTIFS do the same for a criterion that matches a blank cell (`""`, `"="`): `COUNTIF(B:B,"")` counts every blank cell of the column, `COUNTIF(B:B,"<>")` and `COUNTIF(B:B,0)` none past the used range; SUMPRODUCT too, see **SUMPRODUCT over whole columns** below.
- **An array value** (TRANSPOSE, SEQUENCE, FILTER) reads its top-left element in a value position and folds whole as an aggregate's argument (`SUM(SEQUENCE(3))` is 6).
- **An array constant is a value, never intersected** (GH-669): an operator over array constants and single cells keeps its array, and a lifted function lifts over one, as Excel's legacy evaluation does without CSE — `=SUM({1,2}*2)` is 6, `=SUM(ABS({-1,-2}))` is 3, `=SUM(COUNTIF(A1:A10,{1,2,3}))` counts three values; the cell shows an array result's top-left element (`={1,2}` is 1).
- **The operands of `,` (union) and ` ` (intersection) are reference positions** (GH-669): implicit intersection applies once, to the operator's result — `=A1:C10 B1:B10` in row 5 is B5, in row 12 `#VALUE!` — never to its operands.
- **LET never changes a value**: a binding evaluates in the cell's mode, and one that denotes a reference binds the reference, so `LET(x, e, b)` is `b` with `e` written in for `x` (`LET(r,nmRef,SUM(r))` is `SUM(nmRef)`, `LET(r,nmRef,r*2)` in row 5 is the row's cell doubled). A named formula (a name bound to a formula) is an array context, as Excel evaluates defined names.

Array contexts keep dynamic-array semantics: array formulas (CSE `{=…}` records and dynamic-array anchors, in an iterative cycle too), `evala`, SUMPRODUCT's arguments, FILTER's include, named formulas, conditional-format formulas (Excel evaluates them as arrays), and a formula evaluated without a cell position (`xl eval`, `sheet.evaluateFormula(f)`: the formula as typed into a new Excel 365 cell, showing its top-left value). `evaluateFormula(f, clock, wb, Some(cell))` is that plain cell's evaluation; the raw `Evaluator.eval` without a cell treats a value-position range as the loud `@` failure. `PlainCellIntersectionSpec` pins xl to LibreOffice's recalculation of 359 plain cells, inside a range's rows and outside them, and pins separately the shapes where xl follows Excel against LibreOffice.

Where xl differs from legacy Excel (as Excel 365 recalculates the plain `<f>` xl writes):
- SUMPRODUCT passes the array class down into IF, IFERROR and TRANSPOSE: `=SUMPRODUCT(IF(A1:A10>2,1,0))` counts, as LibreOffice and a formula typed into Excel 365 do, while legacy Excel — and Excel 365 opening this plain `<f>` — needs CSE there and computes the formula row's value. Inside SUMPRODUCT write conditions as factors: `=SUMPRODUCT(--(A1:A10>2))`, `=SUMPRODUCT((A1:A10>2)*A1:A10)`.
- TRANSPOSE's argument reads its whole range.
- `A1#` in a plain cell is an array value, read at its top-left in a value position.
- ROW and COLUMN over a multi-cell range return its first row or column number in every context: `=SUM(ROW(A1:A10))` in a plain cell is 1, as in legacy Excel, but `=SUMPRODUCT(ROW(A1:A10))` is 1 where Excel folds 55.
- XLOOKUP's result is a value, not a reference.
- An intersected error criterion is `#VALUE!` in COUNTIF, as in LibreOffice; Excel may count the matching error cells.

**Array error fallbacks (GH-754):** IFERROR and IFNA retain the whole selected fallback array in
array contexts. An array primary uses positional replacement with broadcasting; a successful scalar
never expands to the fallback's shape, and an entirely unused fallback is not evaluated.
SUMPRODUCT trims whole-column fallback references to its shared extent. For A5:A7 = 1,2,3,
`SUMPRODUCT((A:A>0)*IFNA(NA(),ROW(A:A)))` is 18, matching the Excel observation recorded in
#754. That issue reports LibreOffice 24.2 giving #N/A for the IFNA case. A fresh check with
LibreOfficeDev 26.8.0.0.alpha0 matches all twelve IFERROR/IFNA table results when IFNA uses its
required OOXML `_xlfn.IFNA` storage prefix; the reported 24.2 discrepancy is kept separate from
these Excel expectations.

Where xl differs from LibreOffice, following Excel's rule (not verified against Excel itself):
- A named formula evaluates as an array formula: `=SUM(nm)` over `nm = IF(Sheet1!$A$1:$A$10>2,1,0)` counts every row (LibreOffice intersects the condition with the referencing cell).
- A reference's logical and numeric-text cells are skipped by SUM (Microsoft: "only numbers in that array or reference are counted"): `=SUM(C1)` and `=SUM(IF(TRUE,C1,0))` over a TRUE C1 are 0 (LibreOffice counts 1).
- A 2-D reference is `#VALUE!` even from another sheet (LibreOffice intersects both axes there).
- ROW and COLUMN over a multi-cell reference are an array (GH-712) — ROW the column of its row numbers (`ROW(A1:B3)` is `{1;2;3}`), COLUMN the row of its column numbers — and so are they over the reference a name, OFFSET, INDIRECT, INDEX, IF or CHOOSE denotes. An array context folds it (`=SUMPRODUCT(ROW(A1:A10))` is 55, `=SUMPRODUCT((MOD(ROW(r),2)=0)*r)` sums every other row, `evala "=ROW(A1:A3)"` spills 3×1), but a plain cell keeps the array's first number wherever it reads it, never the intersected one: `=ROW(A3:A10)` is 3 in any row, and `=SUM(ROW(A1:A10))`, `=MAX(ROW(A1:A10))` and `=ROWS(ROW(A1:A10))` are 1 (LibreOffice folds 55, 10 and 10; legacy Excel needs CSE for the sum).
- `+range` is an operand, so it is intersected (Excel's operand class; LibreOffice drops the plus).

**Criteria and `~` (GH-765, #773, #774)**: in SUMIF(S), COUNTIF(S), AVERAGEIF(S), MINIFS and MAXIFS, a criterion operand (after any `<>` or `=`) with no `*` and no `?` is compared as written, so `~` is an ordinary character there: `"a~~b"` matches only `a~~b`, as desktop Excel does (LibreOffice folds `~~` to `~`). An operand with a `*` or `?` reads `~x` as a literal `x` for every character `x`, as desktop Excel does: `"a~b*"` matches `abc` and `ab`, not `a~bc`; a `~` at the end is a literal tilde. `"=op"` reads `op` exactly as the bare operand, wildcards included (`"=a*"` is `"a*"`); a bare `"="` matches truly empty cells only. XLOOKUP/XMATCH match_mode 2 read every lookup value with the escape grammar, wildcard or not (`"a~~b"` finds `a~b`, `"~4"` the text `4`), and match its wildcards against text keys only; so do MATCH type 0 and exact VLOOKUP/HLOOKUP (see **Exact lookups** below). SEARCH reads only `~*`, `~?` and `~~` as escapes. To make a text key match itself, leave it as is when it has no `*` or `?`, and otherwise escape every `~`, `*` and `?`.

**Exact lookups (#724, #775, #693)**: MATCH type 0, XMATCH and XLOOKUP match_mode 0 and 2, and VLOOKUP/HLOOKUP with range_lookup FALSE share one exact test, as desktop Excel computes them. Numbers, text and logicals never cross: `"10"` finds only the text `10`, `1` only the number 1 (not TRUE), text compares case-insensitively, a date compares by its serial, rich text is its plain text, an error key never matches and empty text (`""`, cached `=""` too) finds empty text but never a blank cell. MATCH type 0 and exact VLOOKUP/HLOOKUP apply wildcards, XMATCH/XLOOKUP only in match_mode 2: `MATCH("a*",r,0)` and `VLOOKUP("1?",t,2,FALSE)` match, `XMATCH("a*",r)` finds only the text `a*`. A wildcard matches text keys only (`"*"` skips numbers, logicals and blanks, and finds `""`). Such a lookup value reads `~x` as `x` for every character `x`, and a `~` with nothing after it drops: `"a~"` finds `a`, and a lone `"~"` finds only empty text (the match_mode 2 reading of a trailing `~` follows MATCH type 0; it was not checked in Excel). MATCH, VLOOKUP and HLOOKUP read a blank lookup value as the number 0 (`MATCH(A6,r,0)` over a blank A6 finds the 0 key); XLOOKUP, XMATCH and LOOKUP leave it matching nothing. MATCH over a range with more than one row and more than one column is `#N/A` in every match_type, as in Excel (LibreOffice: `#VALUE!`); XMATCH and XLOOKUP answer such a range `#VALUE!`. Not yet: an array constant as MATCH's lookup_array (`MATCH("x",{"a";"x"},0)` is a parse error, #723), and LOOKUP with a result_vector shorter than the match — Excel reads past the vector's end from its top-left cell in its own orientation (`LOOKUP(3,M1:M4,N1:N2)` is N3), xl answers `#N/A` because the cells past the end are not dependencies of the formula.

**Array lifting — arrays in scalar function arguments**: Excel 365 applies a scalar function to each element of an array passed where it expects one value, and xl does the same for 74 functions (`FunctionFlags.lift`, implemented once at the call node): `=ABS(C2:C4+D2:D4)` is `{2;2;3}` under `evala`, `=SUMPRODUCT(--(B2:B4>0),ABS(C2:C4+D2:D4))` is 5, `=SUMPRODUCT(--ISNUMBER(B2:B4))` counts, `=SUMPRODUCT(1/COUNTIF(r,r))` counts distinct values (exactly so for a bounded `r` without blanks: a blank criterion counts zeros, so a blank in `r` adds 1/COUNTIF(r,0) or is `#DIV/0!`, as in Excel; for whole columns see the trimming note below). Lifted: ABS, SIGN, SQRT, INT, TRUNC, ROUND, ROUNDUP, ROUNDDOWN, CEILING, FLOOR, MOD, POWER, EXP, LN, LOG; LEN, LEFT, RIGHT, MID, UPPER, LOWER, TRIM, SUBSTITUTE, FIND, SEARCH, TEXT, VALUE, CONCATENATE; ISNUMBER, ISTEXT, ISNONTEXT, ISBLANK, ISERROR, ISERR, ISNA, N, ERROR.TYPE, and IFERROR/IFNA on their value only (`IFERROR(5,A1:A3)` is 5); DATE, DATEVALUE, YEAR, MONTH, DAY, DATEDIF; PMT, PV, FV, NPER, RATE, RRI; VLOOKUP, HLOOKUP, MATCH, INDEX, XLOOKUP (its lookup value only) — the two reference-returning ones lift under an aggregate too, per element as values (GH-713: `SUM(INDEX(B1:B3,{1;2}))` is B1+B2, as LibreOffice computes it, and `SUM(XLOOKUP({1;2},A1:A3,B1:B3))` folds both matches), while a scalar position keeps the reference whole; the criteria of SUMIF, COUNTIF, AVERAGEIF, SUMIFS, COUNTIFS, AVERAGEIFS, MAXIFS, MINIFS; the k of LARGE, SMALL, PERCENTILE, QUARTILE, the number of RANK, NPV's rate. The Analysis ToolPak lineage (EDATE, EOMONTH, WORKDAY, NETWORKDAYS, YEARFRAC, MROUND) lifts over an array but answers `#VALUE!` for a multi-cell range *reference* in a scalar argument, as Excel does: `EOMONTH(A2:A10,0)` is `#VALUE!`, `EOMONTH(+A2:A10,0)` spills. Not lifted, each for its own reason: IF, IFS, SWITCH, CHOOSE, NOT, AND, OR (their own array semantics); the aggregates and SUMPRODUCT (they take arrays); TRANSPOSE, SORT, UNIQUE, FILTER, SEQUENCE, ANCHORARRAY, SINGLE (array producers); ROW, COLUMN, ROWS, COLUMNS, CELL, OFFSET, INDIRECT, ADDRESS, HYPERLINK (reference-shaped); IRR, XIRR, XNPV; RAND, RANDBETWEEN; the no-argument functions — those keep the typed top-left collapse below. Arrays broadcast like the operators (an axis of extent 1 repeats; a shorter extent pads `#N/A`); a 1×1 array is its element; each lifted argument is evaluated once (`RAND()` inside draws once); a per-element result that is itself an array keeps its top-left element (`INDEX(B2:D4,SEQUENCE(2),0)` is `{B2;B3}`). Per element, an Excel error keeps its code and a value that fails to coerce is `#VALUE!`; the functions' own domain errors are Excel's error values too — FIND not finding its text, LEFT/RIGHT/MID/SUBSTITUTE out of their domain are `#VALUE!`, a CEILING/FLOOR/MROUND sign mismatch `#NUM!` — so `SUMPRODUCT(IFERROR(FIND("p",A1:A5),0))` and `SUMPRODUCT(--ISNUMBER(FIND("p",A1:A5)))` count per element, as in Excel; a host failure (a missing sheet, the recursion guard) fails the whole call loudly. The lifting law — element *i* of `f(range)` is `f(cell_i)` — is pinned as a property for every lifted slot over numbers, the texts `abc`, `a` and the empty string, blanks, booleans, `#N/A`, `#DIV/0!` and a date. Two known divergences sit outside that domain, both in the single-reference decoders that predate lifting, and in both the lifted element is Excel's answer: a numeric-text cell (`'5`) lifts to its number (`SUMPRODUCT(ABS(A1:A2))` over two `'5` cells is 10) while a single reference to it in a numeric argument is a loud type mismatch (`=ABS(A1)`, like `=A1+0`); and a single reference to a cached formula cell in a text argument reads the formula's text when evaluated through the library (`=LEN(A1)` over `=1+1` cached as 2 is 3; the CLI evaluates precedent formulas first and does not show it) while the lifted element reads the cached value (`LEN(A1:A2)` starts with 1). Where lifting happens: every array context — `evala`, SUMPRODUCT's arguments, FILTER's include and, inside those, IF conditions and both IF branches under an array condition (where they broadcast against it), named formulas, spill anchors, conditional-format formulas, a formula evaluated without a cell position — and ArrayFormula records (`{=…}` CSE and dynamic-array anchors), which evaluate as arrays and cache element (0,0), the Excel anchor. A plain (Normal-kind) formula cell does not spill: it is a legacy formula, evaluated by the rules in "Plain cells are legacy formulas" above — a multi-cell reference in a lifted argument, or under an operator inside one, reads the cell in the formula's row (`=ABS(C2:C4)` and `=ABS(C2:C4+D2:D4)` in row 3 read row 3; outside the range `#VALUE!`; the ToolPak functions `#VALUE!`), while an array value there keeps its top-left element. IF branches are array contexts only under an array condition: a scalar condition selects one branch, which evaluates in the IF's own mode; inside an array context the selected branch is array-aware (`=SUMPRODUCT(IF(TRUE,ABS(C2:C4),0))` is 8). SUMPRODUCT's used-extent trimming of whole columns (GH-192) reaches inside lifted arguments, powers and `&`, so `SUMPRODUCT(--(A:A>0),ABS(B:B))` sizes match. The trimming drops the rows past the sheet's used extent, so a lifted function's value at a blank is not counted for them — the same divergence as the operators' `SUMPRODUCT(--(A:A=""))`: `SUMPRODUCT(--ISBLANK(A:A))` counts only the blanks inside the used extent (0 when column A is filled to it) where Excel counts every blank row, and `SUMPRODUCT(1/COUNTIF(A:A,A:A))` is the distinct count when A is filled to the used extent where Excel's whole-column value adds 1/COUNTIF(A:A,0) for every blank row (or is `#DIV/0!` when A has no zeros) — bound the range when its blanks must count; elsewhere in an array context a whole-column reference in a lifted argument materializes every row, as the operators do, so an array formula lifting a lookup or criteria function over one (`{=SUM(COUNTIF(A:A,A:A))}`) costs rows × used rows — bound the range; in a plain cell the criterion is intersected, so it is one COUNTIF. The `&` operator broadcasts too: `=B2:B4&"x"` is an array in array contexts and intersected in a plain cell, like any operand. Array constants (`{1;2;3}`, GH-669) lift like any array, in a plain cell too — except in INDEX, VLOOKUP, HLOOKUP and XLOOKUP, which keep the constant's first element in a plain cell, as Excel's legacy evaluation does (#1154: `=SUM(INDEX(B1:B3,{1,3}))` is B1, not B1+B3; MATCH and XMATCH lift, and an array formula lifts all of them). Not modeled: lifting over the other XLOOKUP slots; IF, IFS, CHOOSE and SWITCH over a selector that is not an array constant written in the formula (`CHOOSE(ROW(A1:A2),…)`, a name or a LET binding holding an array), or outside an aggregate argument (#1111, #1154); an array constant behind a call, `INDEX(r,ABS({1,3}))` (an error where Excel keeps the first element); the same four functions inside SUMPRODUCT, which lift in xl and keep the first element in an Excel plain cell (`=SUMPRODUCT(XLOOKUP({1;2},A1:A3,B1:B3))` is 30 in xl, 10 in Excel); and the lift policy in `xl functions --json`.

**IF, IFS, CHOOSE and SWITCH over an array constant in a plain cell (#1111, #1161)**: an array constant in the condition of IF or IFS, the index of CHOOSE, or the target or a case of SWITCH, makes the call pick element by element in a plain cell when an aggregate reads it, as Excel's legacy evaluation does (measured on Excel for Mac 16.115.3 with A1:A3 = 1, 2, 3 and B1:B3 = 10, 20, 30): `=SUM(CHOOSE({1,2},A1:A3,B1:B3))` is 66, `=SUM(IF({1,0,1},10,20))` is 40, `=SUM(IFS({TRUE,FALSE},1,{FALSE,TRUE},2))` is 3, `=SUM(SWITCH({1,2},1,5,2,6))` is 11 (as an array formula SWITCH spills `{5,6}`). Under an operator the call stays a value and its range intersects (`=SUM(IF({1,0,1},10,20)+1)` is 11, as in Excel). INDEX, VLOOKUP, HLOOKUP and XLOOKUP, by contrast, keep an array constant's first element in a plain cell (#1154: `=SUM(INDEX(B1:B3,{1,3}))` is 10 in Excel and in xl), and so do they when the constant is held in a defined name (#1166: with `Ks` = `{1,3}`, `=SUM(INDEX(B1:B3,Ks))` is 10).

**Text in a typed scalar argument (#709)**: a numeric, integer or date argument, the IF/IFS condition, NOT's operand and a computed AND/OR value read text as Excel does.

- Numeric text is its number (`=ABS(A1)` over `'5` is 5, `=YEAR("45000")` is 2023), and date text is its serial (#953: `="12/31/2028"+0`, `=VALUE("12/31/2028")` and `=DATEVALUE("12/31/2028")` are 47118, `=YEAR("31-Dec-2028")` is 2028); the text TRUE or FALSE is a logical in a logical slot, and only there; any other text is `#VALUE!`, an error value the cell caches and IFERROR, ISERROR and ERROR.TYPE see, never a recalculation error. Plain text, rich text and a formula's cached text read alike.
- Over a text A1, `=ABS(A1)`, `=A1+0`, `=ROUND(A1,0)`, `=DATE(2024,A1,1)`, `=YEAR(A1)`, `=IF(A1,1,0)`, `=NOT(A1)` and `=AND(A1&"")` are `#VALUE!`, and so is `=ABS(A1:A10)` in the row of a text placeholder, as LibreOffice computes them. A reference's text is still ignored by AND and OR (`=AND(A1,TRUE)` is TRUE), and by SUM and COUNT (`=SUM(A1)` over `'5` is 0).
- A host failure — a missing sheet, a cycle, no workbook — stays a loud per-cell error.
- Only a single value reads numeric or date text as a date: a range fold does not, so a NETWORKDAYS or WORKDAY holiday held as the text `'44935` or `'1/9/2023` is not a holiday, and a typed aggregate argument (`=SUM("12/31/2028")`) is `#VALUE!`. The XIRR and XNPV dates range is the exception for date text (#956): a cell holding `12/31/2028`, typed or returned by a formula, is that date, as in Excel; numeric text there (`'45000`) is still `#VALUE!`.
- Date text (#953) is read in Excel's US forms: `m/d/yyyy`, `m-d-yyyy`, `m/d/yy` (00–29 is 20yy, 30–99 is 19yy), `yyyy-m-d`, `yyyy/m/d`, `d-mmm-yyyy`, `d mmm yyyy`, `d-mmm-yy`, `mmm d, yyyy`, and `mmm yyyy` (the first of the month), with three-letter or full month names in any case. The date must exist and lie in 1900–9999; `"2/29/1900"` is Excel's phantom serial 60. Not modeled: a time part (`"12/31/2028 10:30"`, `"10:30"`), a date without a year (`"12/31"`, `"31-Dec"`, `"Dec-28"`), which Excel reads in the current year, and day-first or other locale orders — all `#VALUE!`.
- Out of range, on every path (a literal, a reference to a number or to numeric text, a computed value): a date serial outside 0 to 2958465 (9999-12-31) is `#NUM!` — `=YEAR(-5)`, `=YEAR("-5")`, `=YEAR(A1)` over `-5` or `'-5` (#726); an integer argument outside the integer range is `#VALUE!` (`=LEFT("abc",1E10)`, or over `'1e2147483647`), which LibreOffice also refuses.
- Not modeled: text Excel converts beyond plain numbers and dates — a time (`"10:30"`), currency (`"$5"`), a percentage (`"50%"`), thousands separators — is `#VALUE!` in these slots, where Excel and LibreOffice read its value (VALUE() reads the currency and percentage forms, and dates). Numeric text in scalar slots and arithmetic uses one trimmed ASCII grammar: an optional sign, decimal digits and point, and an optional signed `e`/`E` exponent. Nonzero magnitudes must lie between 2.2250738585072014E-308 and 1.7976931348623157E+308 (Excel's normal double range); zero is accepted and canonicalised. Full-width digits, floating-point suffixes, hex, non-finite values and magnitudes outside that range refuse as `#VALUE!` before decimal scaling. This bounds text coercion; numeric cells and formula numeric literals retain the library's BigDecimal model. [Microsoft documents Excel's numeric range and lack of denormalised numbers](https://learn.microsoft.com/en-us/office/troubleshoot/excel/floating-point-arithmetic-inaccurate-result).
- Following Excel's rule where LibreOffice converts more (not verified against Excel itself): text in a logical slot is `#VALUE!` unless it is TRUE or FALSE, so `=IF("5",1,0)` and `=NOT("5")` are `#VALUE!` (LibreOffice: 1 and FALSE), and the text TRUE is not a number, so `=ABS("TRUE")` is `#VALUE!` (LibreOffice: 1).

**Array lifting — arrays in scalar function arguments**: Excel 365 applies a scalar function to each element of an array passed where it expects one value, and xl does the same for 74 functions (`FunctionFlags.lift`, implemented once at the call node): `=ABS(C2:C4+D2:D4)` is `{2;2;3}` under `evala`, `=SUMPRODUCT(--(B2:B4>0),ABS(C2:C4+D2:D4))` is 5, `=SUMPRODUCT(--ISNUMBER(B2:B4))` counts, `=SUMPRODUCT(1/COUNTIF(r,r))` counts distinct values (exactly so for a bounded `r` without blanks: a blank criterion counts zeros, so a blank in `r` adds 1/COUNTIF(r,0) or is `#DIV/0!`, as in Excel; for whole columns see the trimming note below). Lifted: ABS, SIGN, SQRT, INT, TRUNC, ROUND, ROUNDUP, ROUNDDOWN, CEILING, FLOOR, MOD, POWER, EXP, LN, LOG; LEN, LEFT, RIGHT, MID, UPPER, LOWER, TRIM, SUBSTITUTE, FIND, SEARCH, TEXT, VALUE, CONCATENATE; ISNUMBER, ISTEXT, ISNONTEXT, ISBLANK, ISERROR, ISERR, ISNA, N, ERROR.TYPE, and IFERROR/IFNA on their value only (`IFERROR(5,A1:A3)` is 5); DATE, DATEVALUE, YEAR, MONTH, DAY, DATEDIF; PMT, PV, FV, NPER, RATE, RRI; VLOOKUP, HLOOKUP, MATCH, INDEX, XLOOKUP (its lookup value only); the criteria of SUMIF, COUNTIF, AVERAGEIF, SUMIFS, COUNTIFS, AVERAGEIFS, MAXIFS, MINIFS; the k of LARGE, SMALL, PERCENTILE, QUARTILE, the number of RANK, NPV's rate. The Analysis ToolPak lineage (EDATE, EOMONTH, WORKDAY, NETWORKDAYS, YEARFRAC, MROUND) lifts over an array but answers `#VALUE!` for a multi-cell range *reference* in a scalar argument, as Excel does: `EOMONTH(A2:A10,0)` is `#VALUE!`, `EOMONTH(+A2:A10,0)` spills. Not lifted, each for its own reason: IF, IFS, SWITCH, CHOOSE, NOT, AND, OR (their own array semantics); the aggregates and SUMPRODUCT (they take arrays); TRANSPOSE, SORT, UNIQUE, FILTER, SEQUENCE, ANCHORARRAY, SINGLE (array producers); ROW, COLUMN, ROWS, COLUMNS, CELL, OFFSET, INDIRECT, ADDRESS, HYPERLINK (reference-shaped); IRR, XIRR, XNPV; RAND, RANDBETWEEN; the no-argument functions — those keep the typed top-left collapse below. Arrays broadcast like the operators (an axis of extent 1 repeats; a shorter extent pads `#N/A`); a 1×1 array is its element; each lifted argument is evaluated once (`RAND()` inside draws once); a per-element result that is itself an array keeps its top-left element (`INDEX(B2:D4,SEQUENCE(2),0)` is `{B2;B3}`). Per element, an Excel error keeps its code and a value that fails to coerce is `#VALUE!`; the functions' own domain errors are Excel's error values too — FIND not finding its text, LEFT/RIGHT/MID/SUBSTITUTE out of their domain are `#VALUE!`, a CEILING/FLOOR/MROUND sign mismatch `#NUM!` — so `SUMPRODUCT(IFERROR(FIND("p",A1:A5),0))` and `SUMPRODUCT(--ISNUMBER(FIND("p",A1:A5)))` count per element, as in Excel; a host failure (a missing sheet, the recursion guard) fails the whole call loudly. The lifting law — element *i* of `f(range)` is `f(cell_i)` — is pinned as a property for every lifted slot over numbers, the texts `abc`, `a` and the empty string, blanks, booleans, `#N/A`, `#DIV/0!` and a date. A single reference agrees with the lifted element outside that domain too: a numeric-text cell (`'5`) is its number either way (`=ABS(A1)` and `=A1+0` are 5, `SUMPRODUCT(ABS(A1:A2))` over two `'5` cells is 10; #709), other text is `#VALUE!` either way (see "Text in a typed scalar argument" above), and a cached formula cell in a text argument reads its cached value (`=LEN(A1)` over `=1+1` cached as 2 is 1, as `LEN(A1:A2)` starts with 1; #671). Where lifting happens: every array context — `evala`, SUMPRODUCT's arguments, FILTER's include and, inside those, IF conditions and both IF branches under an array condition (where they broadcast against it), named formulas, spill anchors, conditional-format formulas, a formula evaluated without a cell position — and ArrayFormula records (`{=…}` CSE and dynamic-array anchors), which evaluate as arrays and cache element (0,0), the Excel anchor. A plain (Normal-kind) formula cell does not spill: it is a legacy formula, evaluated by the rules in "Plain cells are legacy formulas" above — a multi-cell reference in a lifted argument, or under an operator inside one, reads the cell in the formula's row (`=ABS(C2:C4)` and `=ABS(C2:C4+D2:D4)` in row 3 read row 3; outside the range `#VALUE!`; the ToolPak functions `#VALUE!`), while an array value there keeps its top-left element. IF branches are array contexts only under an array condition: a scalar condition selects one branch, which evaluates in the IF's own mode; inside an array context the selected branch is array-aware (`=SUMPRODUCT(IF(TRUE,ABS(C2:C4),0))` is 8). SUMPRODUCT's used-extent trimming of whole columns (GH-192) reaches inside lifted arguments, powers and `&`, so `SUMPRODUCT(--(A:A>0),ABS(B:B))` sizes match. The trimming drops the rows past the sheet's used extent, so a lifted function's value at a blank is not counted for them — the same divergence as the operators' `SUMPRODUCT(--(A:A=""))`: `SUMPRODUCT(--ISBLANK(A:A))` counts only the blanks inside the used extent (0 when column A is filled to it) where Excel counts every blank row, and `SUMPRODUCT(1/COUNTIF(A:A,A:A))` is the distinct count when A is filled to the used extent where Excel's whole-column value adds 1/COUNTIF(A:A,0) for every blank row (or is `#DIV/0!` when A has no zeros) — bound the range when its blanks must count; elsewhere in an array context a whole-column reference in a lifted argument materializes every row, as the operators do, so an array formula lifting a lookup or criteria function over one (`{=SUM(COUNTIF(A:A,A:A))}`) costs rows × used rows — bound the range; in a plain cell the criterion is intersected, so it is one COUNTIF. The `&` operator broadcasts too: `=B2:B4&"x"` is an array in array contexts and intersected in a plain cell, like any operand. Array constants (`{1;2;3}`, GH-669) lift like any array, in a plain cell too — except in INDEX, VLOOKUP, HLOOKUP and XLOOKUP, which keep the constant's first element in a plain cell, as Excel's legacy evaluation does (#1154: `=SUM(INDEX(B1:B3,{1,3}))` is B1, not B1+B3; MATCH and XMATCH lift, and an array formula lifts all of them). Not modeled: lifting over the other XLOOKUP slots; IF, IFS, CHOOSE and SWITCH over a selector that is not an array constant written in the formula (`CHOOSE(ROW(A1:A2),…)`, a name or a LET binding holding an array), or outside an aggregate argument (#1111, #1154); an array constant behind a call, `INDEX(r,ABS({1,3}))` (an error where Excel keeps the first element); the same four functions inside SUMPRODUCT, which lift in xl and keep the first element in an Excel plain cell (`=SUMPRODUCT(XLOOKUP({1;2},A1:A3,B1:B3))` is 30 in xl, 10 in Excel); and the lift policy in `xl functions --json`.
**Array lifting — arrays in scalar function arguments**: Excel 365 applies a scalar function to each element of an array passed where it expects one value, and xl does the same for 74 functions (`FunctionFlags.lift`, implemented once at the call node): `=ABS(C2:C4+D2:D4)` is `{2;2;3}` under `evala`, `=SUMPRODUCT(--(B2:B4>0),ABS(C2:C4+D2:D4))` is 5, `=SUMPRODUCT(--ISNUMBER(B2:B4))` counts, `=SUMPRODUCT(1/COUNTIF(r,r))` counts distinct values (exactly so for a bounded `r` without blanks: a blank criterion counts zeros, so a blank in `r` adds 1/COUNTIF(r,0) or is `#DIV/0!`, as in Excel; for whole columns see the trimming note below). Lifted: ABS, SIGN, SQRT, INT, TRUNC, ROUND, ROUNDUP, ROUNDDOWN, CEILING, FLOOR, MOD, POWER, EXP, LN, LOG; LEN, LEFT, RIGHT, MID, UPPER, LOWER, TRIM, SUBSTITUTE, FIND, SEARCH, TEXT, VALUE, CONCATENATE; ISNUMBER, ISTEXT, ISNONTEXT, ISBLANK, ISERROR, ISERR, ISNA, N, ERROR.TYPE, and IFERROR/IFNA on their value only (`IFERROR(5,A1:A3)` is 5); DATE, DATEVALUE, YEAR, MONTH, DAY, DATEDIF; PMT, PV, FV, NPER, RATE, RRI; VLOOKUP, HLOOKUP, MATCH, INDEX, XLOOKUP (its lookup value only); the criteria of SUMIF, COUNTIF, AVERAGEIF, SUMIFS, COUNTIFS, AVERAGEIFS, MAXIFS, MINIFS; the k of LARGE, SMALL, PERCENTILE, QUARTILE, the number of RANK, NPV's rate. The Analysis ToolPak lineage (EDATE, EOMONTH, WORKDAY, NETWORKDAYS, YEARFRAC, MROUND) lifts over an array but answers `#VALUE!` for a multi-cell range *reference* in a scalar argument, as Excel does: `EOMONTH(A2:A10,0)` is `#VALUE!`, `EOMONTH(+A2:A10,0)` spills. Not lifted, each for its own reason: IF, IFS, SWITCH, CHOOSE, NOT, AND, OR (their own array semantics); the aggregates and SUMPRODUCT (they take arrays); TRANSPOSE, SORT, UNIQUE, FILTER, SEQUENCE, ANCHORARRAY, SINGLE (array producers); ROW, COLUMN, ROWS, COLUMNS, CELL, OFFSET, INDIRECT, ADDRESS, HYPERLINK (reference-shaped); IRR, XIRR, XNPV; RAND, RANDBETWEEN; the no-argument functions — those keep the typed top-left collapse below. Arrays broadcast like the operators (an axis of extent 1 repeats; a shorter extent pads `#N/A`); a 1×1 array is its element; each lifted argument is evaluated once (`RAND()` inside draws once); a per-element result that is itself an array keeps its top-left element (`INDEX(B2:D4,SEQUENCE(2),0)` is `{B2;B3}`). Per element, an Excel error keeps its code and a value that fails to coerce is `#VALUE!`; the functions' own domain errors are Excel's error values too — FIND not finding its text, LEFT/RIGHT/MID/SUBSTITUTE out of their domain are `#VALUE!`, a CEILING/FLOOR/MROUND sign mismatch `#NUM!` — so `SUMPRODUCT(IFERROR(FIND("p",A1:A5),0))` and `SUMPRODUCT(--ISNUMBER(FIND("p",A1:A5)))` count per element, as in Excel; a host failure (a missing sheet, the recursion guard) fails the whole call loudly. The lifting law — element *i* of `f(range)` is `f(cell_i)` — is pinned as a property for every lifted slot over numbers, the texts `abc`, `a` and the empty string, blanks, booleans, `#N/A`, `#DIV/0!` and a date. Two known divergences sit outside that domain, both in the single-reference decoders that predate lifting, and in both the lifted element is Excel's answer: a numeric-text cell (`'5`) lifts to its number (`SUMPRODUCT(ABS(A1:A2))` over two `'5` cells is 10) while a single reference to it in a numeric argument is a loud type mismatch (`=ABS(A1)`, like `=A1+0`); and a single reference to a cached formula cell in a text argument reads the formula's text when evaluated through the library (`=LEN(A1)` over `=1+1` cached as 2 is 3; the CLI evaluates precedent formulas first and does not show it) while the lifted element reads the cached value (`LEN(A1:A2)` starts with 1). Where lifting happens: every array context — `evala`, SUMPRODUCT's arguments, FILTER's include and, inside those, IF conditions and both IF branches under an array condition (where they broadcast against it), named formulas, spill anchors, conditional-format formulas, a formula evaluated without a cell position — and ArrayFormula records (`{=…}` CSE and dynamic-array anchors), which evaluate as arrays and cache element (0,0), the Excel anchor. A plain (Normal-kind) formula cell does not spill: it is a legacy formula, evaluated by the rules in "Plain cells are legacy formulas" above — a multi-cell reference in a lifted argument, or under an operator inside one, reads the cell in the formula's row (`=ABS(C2:C4)` and `=ABS(C2:C4+D2:D4)` in row 3 read row 3; outside the range `#VALUE!`; the ToolPak functions `#VALUE!`), while an array value there keeps its top-left element. IF branches are array contexts only under an array condition: a scalar condition selects one branch, which evaluates in the IF's own mode; inside an array context the selected branch is array-aware (`=SUMPRODUCT(IF(TRUE,ABS(C2:C4),0))` is 8). SUMPRODUCT's used-extent trimming of whole columns (GH-192) reaches inside lifted arguments, powers, `&` and the reference of ROW and COLUMN (never into another call or a named formula: `SUMPRODUCT((A:A>0)*MAX(ROW(A:A)))` takes MAX over every row, 1,048,576, as Excel does), so `SUMPRODUCT(--(A:A>0),ABS(B:B))` and `SUMPRODUCT((A:A="x")*ROW(A:A))` sizes match. A lone `SUMPRODUCT(ROW(A:A))` sums 1 through 1,048,576 and `SUMPRODUCT(COLUMN(1:1))` sums 1 through 16,384, including unused positions (#732). In a plain cell `=ROW(A:A)` is 1 wherever the used range starts. In a product with a mask, trimming drops the rows past the sheet's used extent, so a lifted function's value at a blank is not counted for them — the same divergence as the operators' `SUMPRODUCT(--(A:A=""))`: `SUMPRODUCT(--ISBLANK(A:A))` counts only the blanks inside the used extent (0 when column A is filled to it) where Excel counts every blank row, and `SUMPRODUCT(1/COUNTIF(A:A,A:A))` is the distinct count when A is filled to the used extent where Excel's whole-column value adds 1/COUNTIF(A:A,0) for every blank row (or is `#DIV/0!` when A has no zeros) — bound the range when its blanks must count; elsewhere in an array context a whole-column reference in a lifted argument materializes every row, as the operators do, so an array formula lifting a lookup or criteria function over one (`{=SUM(COUNTIF(A:A,A:A))}`) costs rows × used rows, while ROW or COLUMN over a whole column or row keeps a constant-storage position sequence (#735); folds and known-pure dense comparisons/arithmetic read its numbers on demand, and only explicit dense materialization (printing or spilling) builds every position; in a plain cell the criterion is intersected, so it is one COUNTIF. The `&` operator broadcasts too: `=B2:B4&"x"` is an array in array contexts and intersected in a plain cell, like any operand. Array constants (`{1;2;3}`, GH-669) lift like any array, in a plain cell too — except in INDEX, VLOOKUP, HLOOKUP and XLOOKUP, which keep the constant's first element in a plain cell, as Excel's legacy evaluation does (#1154: `=SUM(INDEX(B1:B3,{1,3}))` is B1, not B1+B3; MATCH and XMATCH lift, and an array formula lifts all of them). Not modeled: lifting over the other XLOOKUP slots; IF, IFS, CHOOSE and SWITCH over a selector that is not an array constant written in the formula (`CHOOSE(ROW(A1:A2),…)`, a name or a LET binding holding an array), or outside an aggregate argument (#1111, #1154); an array constant behind a call, `INDEX(r,ABS({1,3}))` (an error where Excel keeps the first element); the same four functions inside SUMPRODUCT, which lift in xl and keep the first element in an Excel plain cell (`=SUMPRODUCT(XLOOKUP({1;2},A1:A3,B1:B3))` is 30 in xl, 10 in Excel); and the lift policy in `xl functions --json`.
**Array lifting — arrays in scalar function arguments**: Excel 365 applies a scalar function to each element of an array passed where it expects one value, and xl does the same for 74 functions (`FunctionFlags.lift`, implemented once at the call node): `=ABS(C2:C4+D2:D4)` is `{2;2;3}` under `evala`, `=SUMPRODUCT(--(B2:B4>0),ABS(C2:C4+D2:D4))` is 5, `=SUMPRODUCT(--ISNUMBER(B2:B4))` counts, `=SUMPRODUCT(1/COUNTIF(r,r))` counts distinct values (exactly so for a bounded `r` without blanks: a blank criterion counts zeros, so a blank in `r` adds 1/COUNTIF(r,0) or is `#DIV/0!`, as in Excel; for whole columns see **SUMPRODUCT over whole columns** below). Lifted: ABS, SIGN, SQRT, INT, TRUNC, ROUND, ROUNDUP, ROUNDDOWN, CEILING, FLOOR, MOD, POWER, EXP, LN, LOG; LEN, LEFT, RIGHT, MID, UPPER, LOWER, TRIM, SUBSTITUTE, FIND, SEARCH, TEXT, VALUE, CONCATENATE; ISNUMBER, ISTEXT, ISNONTEXT, ISBLANK, ISERROR, ISERR, ISNA, N, ERROR.TYPE, and IFERROR/IFNA on their value only (`IFERROR(5,A1:A3)` is 5); DATE, DATEVALUE, YEAR, MONTH, DAY, DATEDIF; PMT, PV, FV, NPER, RATE, RRI; VLOOKUP, HLOOKUP, MATCH, INDEX, XLOOKUP (its lookup value only); the criteria of SUMIF, COUNTIF, AVERAGEIF, SUMIFS, COUNTIFS, AVERAGEIFS, MAXIFS, MINIFS; the k of LARGE, SMALL, PERCENTILE, QUARTILE, the number of RANK, NPV's rate. The Analysis ToolPak lineage (EDATE, EOMONTH, WORKDAY, NETWORKDAYS, YEARFRAC, MROUND) lifts over an array but answers `#VALUE!` for a multi-cell range *reference* in a scalar argument, as Excel does: `EOMONTH(A2:A10,0)` is `#VALUE!`, `EOMONTH(+A2:A10,0)` spills. Not lifted, each for its own reason: IF, IFS, SWITCH, CHOOSE, NOT, AND, OR (their own array semantics); the aggregates and SUMPRODUCT (they take arrays); TRANSPOSE, SORT, UNIQUE, FILTER, SEQUENCE, ANCHORARRAY, SINGLE (array producers); ROW, COLUMN, ROWS, COLUMNS, CELL, OFFSET, INDIRECT, ADDRESS, HYPERLINK (reference-shaped); IRR, XIRR, XNPV; RAND, RANDBETWEEN; the no-argument functions — those keep the typed top-left collapse below. Arrays broadcast like the operators (an axis of extent 1 repeats; a shorter extent pads `#N/A`); a 1×1 array is its element; each lifted argument is evaluated once (`RAND()` inside draws once); a per-element result that is itself an array keeps its top-left element (`INDEX(B2:D4,SEQUENCE(2),0)` is `{B2;B3}`). Per element, an Excel error keeps its code and a value that fails to coerce is `#VALUE!`; the functions' own domain errors are Excel's error values too — FIND not finding its text, LEFT/RIGHT/MID/SUBSTITUTE out of their domain are `#VALUE!`, a CEILING/FLOOR/MROUND sign mismatch `#NUM!` — so `SUMPRODUCT(IFERROR(FIND("p",A1:A5),0))` and `SUMPRODUCT(--ISNUMBER(FIND("p",A1:A5)))` count per element, as in Excel; a host failure (a missing sheet, the recursion guard) fails the whole call loudly. The lifting law — element *i* of `f(range)` is `f(cell_i)` — is pinned as a property for every lifted slot over numbers, the texts `abc`, `a` and the empty string, blanks, booleans, `#N/A`, `#DIV/0!` and a date. Two known divergences sit outside that domain, both in the single-reference decoders that predate lifting, and in both the lifted element is Excel's answer: a numeric-text cell (`'5`) lifts to its number (`SUMPRODUCT(ABS(A1:A2))` over two `'5` cells is 10) while a single reference to it in a numeric argument is a loud type mismatch (`=ABS(A1)`, like `=A1+0`); and a single reference to a cached formula cell in a text argument reads the formula's text when evaluated through the library (`=LEN(A1)` over `=1+1` cached as 2 is 3; the CLI evaluates precedent formulas first and does not show it) while the lifted element reads the cached value (`LEN(A1:A2)` starts with 1). Where lifting happens: every array context — `evala`, SUMPRODUCT's arguments, FILTER's include and, inside those, IF conditions and both IF branches under an array condition (where they broadcast against it), named formulas, spill anchors, conditional-format formulas, a formula evaluated without a cell position — and ArrayFormula records (`{=…}` CSE and dynamic-array anchors), which evaluate as arrays and cache element (0,0), the Excel anchor. A plain (Normal-kind) formula cell does not spill: it is a legacy formula, evaluated by the rules in "Plain cells are legacy formulas" above — a multi-cell reference in a lifted argument, or under an operator inside one, reads the cell in the formula's row (`=ABS(C2:C4)` and `=ABS(C2:C4+D2:D4)` in row 3 read row 3; outside the range `#VALUE!`; the ToolPak functions `#VALUE!`), while an array value there keeps its top-left element. IF branches are array contexts only under an array condition: a scalar condition selects one branch, which evaluates in the IF's own mode; inside an array context the selected branch is array-aware (`=SUMPRODUCT(IF(TRUE,ABS(C2:C4),0))` is 8). SUMPRODUCT trims whole columns to the used extent and adds the blank rows back, see **SUMPRODUCT over whole columns** below; elsewhere in an array context a whole-column reference in a lifted argument materializes every row, as the operators do, so an array formula lifting a lookup or criteria function over one (`{=SUM(COUNTIF(A:A,A:A))}`) costs rows × used rows — bound the range; in a plain cell the criterion is intersected, so it is one COUNTIF. The `&` operator broadcasts too: `=B2:B4&"x"` is an array in array contexts and intersected in a plain cell, like any operand. Array constants (`{1;2;3}`, GH-669) lift like any array, in a plain cell too — except in INDEX, VLOOKUP, HLOOKUP and XLOOKUP, which keep the constant's first element in a plain cell, as Excel's legacy evaluation does (#1154: `=SUM(INDEX(B1:B3,{1,3}))` is B1, not B1+B3; MATCH and XMATCH lift, and an array formula lifts all of them). Not modeled: lifting over the other XLOOKUP slots; IF, IFS, CHOOSE and SWITCH over a selector that is not an array constant written in the formula (`CHOOSE(ROW(A1:A2),…)`, a name or a LET binding holding an array), or outside an aggregate argument (#1111, #1154); an array constant behind a call, `INDEX(r,ABS({1,3}))` (an error where Excel keeps the first element); the same four functions inside SUMPRODUCT, which lift in xl and keep the first element in an Excel plain cell (`=SUMPRODUCT(XLOOKUP({1;2},A1:A3,B1:B3))` is 30 in xl, 10 in Excel); and the lift policy in `xl functions --json`.

**SUMPRODUCT over whole columns (GH-192, GH-711)**: SUMPRODUCT reads a whole column (or whole row) argument only within the shared used extent of every sheet its arguments read, then adds back the rows it dropped — and, GH-746, a range that reaches the sheet's last row (column) from below its first (`A2:A1048576`), which keeps its own start and loses only its blank rows below that extent, so it lines up with INDEX or XLOOKUP over the same rows (`SUMPRODUCT(A2:A1048576*INDEX(B2:B1048576,0))`) and ranges of different heights stay `#VALUE!` (`SUMPRODUCT(A2:A1048576,B:B)`). Such a range is trimmed only when every range of more than one row in the call reaches the edge; beside one that stops short (`B1:B1048575`, a bounded criteria range) nothing along that axis is trimmed and every row is read. Where the blank rows below it cannot be added back (the cases listed under "Where the blank rows are not added", such as `SUMPRODUCT((A2:A1048576="")*ROW(A2:A1048576))`), SUMPRODUCT also reads every row of it, as before GH-746, unless that fails to line up with INDEX or XLOOKUP over the same rows — then the trimmed sum stands, as for whole columns (a `#N/A` such a formula would genuinely meet in those blank rows, where INDEX or XLOOKUP reads an edge range, is lost with it); any other error from those rows stands, as in Excel (`SUMPRODUCT((1/A2:A1048576)*ROW(A2:A1048576))` is `#DIV/0!`). An argument that draws a random number, or that reads an edge range anywhere the shared bound does not reach (OFFSET, INDIRECT, a defined name, FILTER or SORT over it, a lookup or criteria range such as `MATCH(…,C:C,0)`), reads every row once, as before; beside it INDEX or XLOOKUP over an edge range still misaligns (`SUMPRODUCT(A2:A1048576*INDEX(B2:B1048576,0)*(RAND()>=0))` is `#N/A` where Excel sums). When the used extent is a single row, the every-row read takes INDEX over an edge range at that row's value rather than blank (`SUMPRODUCT((A2:A1048576="")*INDEX(B2:B1048576,0)*ROW(A2:A1048576))` with only A2 and B2 filled counts B2 for every blank row; Excel gives 0), as xl 0.25.0 did; the blank tail reads it as its written range since #755 (`SUMPRODUCT(--(A2:A1048576="")*INDEX(B2:B1048576,0))` is 0, as in Excel):
- **The trimming** reaches inside lifted arguments, powers and `&`, and into IF, IFS, CHOOSE and SWITCH (`SUMPRODUCT(IF(TRUE,B:B,A:A))` reads B's used extent, as `SUMPRODUCT(B:B)` does), so `SUMPRODUCT(--(A:A>0),ABS(B:B))` and `SUMPRODUCT(IF(A:A>4,B:B,A:A),A:A)` sizes match.
- **The blank rows count, as in Excel.** Every dropped row is blank in every argument, so each adds the same product; SUMPRODUCT reads the arguments once over one blank row and adds that product times the number of dropped rows. Any argument that is non-zero, or an error, at a blank row therefore counts every blank row past the used range: `SUMPRODUCT(--(A:A=""))`, `SUMPRODUCT(--ISBLANK(A:A))`, `SUMPRODUCT(IF(A:A="",1,0))` and `SUMPRODUCT(--(A:A<5))` count them; `SUMPRODUCT(--(MONTH(A:A)=1))` and `--(YEAR(A:A)=1900)` count them too, a blank being Excel's date 0 in January 1900 (LibreOffice's day 0 is 30 December 1899, so it counts none); `SUMPRODUCT(B:B/C:C)` is `#DIV/0!`, as are `SUMPRODUCT(1/A:A)` and `SUMPRODUCT(1/COUNTIF(A:A,A:A))` when A holds no zeros (a blank criterion counts zeros). Bound the range when only the data rows should count (`SUMPRODUCT(1/COUNTIF(A1:A100,A1:A100))`); the blank-safe distinct count `SUMPRODUCT((A:A<>"")/COUNTIF(A:A,A:A&""))` stays exact over whole columns. COUNTIF and COUNTIFS count the blank cells past the used range the same way, for a criterion that matches a blank (see COUNTBLANK above). #755: a whole column, or a range reaching the last row, computed by a reference whose range is known before evaluation counts its blank rows the same way — INDEX at literal positions (`SUMPRODUCT(--(INDEX(A:A,0)=""))`, `INDEX(A:B,0,2)`, `INDEX(Other!A:A,0)`, `INDEX(A2:A1048576,0)`) and a `:` range of such operands (`SUMPRODUCT(--(A1:INDEX(A:A,1048576)=""))`, `A2:INDEX(A:A,1048576)`, `INDEX(A:A,1):INDEX(A:A,1048576)`).
- **Whole sheets (#758)**: when every trimmed range covers a whole sheet (`A:XFD`) and each argument gives a single product on a blank cell, XL adds that product once for every cell outside the shared used rectangle. `SUMPRODUCT((A:XFD="")*1)` counts 17,179,869,184 cells on an empty sheet. This requires scalar inputs or element-wise operations over the sheet. Computed LET bindings inside an argument, independent multi-cell arrays and calls whose shape XL cannot establish use only the shared used area. For example, `SUMPRODUCT(LET(t,A:XFD*1,t/SUM(t)))` keeps the original denominator. A scalar factor bound outside SUMPRODUCT still works. The audit also checks enclosing LET bindings. It warns when it cannot establish that a referenced binding is scalar without evaluating it. The same restrictions on random draws and position readers apply.
- **Where the blank rows are not added**, the sum covers the used extent only, where Excel counts every row: an argument that reads a whole column as a value the trimming leaves whole (`SUMPRODUCT((A:A="")*ROW(A:A))`; a whole column in a range slot, SUM's or COUNTIF's range, is one reference and does not stop the tail: `SUMPRODUCT((A:A="")*SUM(B:B))` adds SUM(B:B) for every blank row, as Excel does, and `SUMPRODUCT(SUM(A:A))` is SUM(A:A) once), an argument that draws a random number, directly or through a defined name (`SUMPRODUCT((A:A="")*(RAND()>=0))`, RANDBETWEEN, a name whose formula calls RAND: the blank row would be a second draw, and `RAND()` draws once; TODAY and NOW read the evaluation's one clock, so `SUMPRODUCT(--(A:A<TODAY()))` counts the blank rows like `--(A:A<46307)`), an argument that also reads a bounded range of more than one row beside a whole column (`SUMPRODUCT(IF(A1>0,B:B,C1:C5))`: another height, which no single blank row stands for), an argument at another extent, separate whole columns mixed with whole rows (`SUMPRODUCT(--(A:A=""),--(1:1=""))`), a whole column behind a defined name, and a whole column computed by a reference only evaluation can place (#755: OFFSET, INDIRECT, XLOOKUP, INDEX at a position read from a cell or from the formula's own cell: `SUMPRODUCT(--(OFFSET(A:A,0,0)=""))`, `SUMPRODUCT(--(INDEX(A:A,ROW()):A1048576=""))`) or bound to a LET name (`SUMPRODUCT(LET(t,INDEX(A:A,0),--(t="")))`, which the body may also read in a range slot; `LET(t,A:A,…)` counts them).
- **Cost**: the blank row re-evaluates each argument's non-range parts (a lookup, a criteria count) once per SUMPRODUCT, not per row.

**Whole-column and whole-row arrays (#750)**: in array evaluation — a dynamic or CSE array formula, `evala`, a positionless `eval`, a conditional-format rule, a defined name — a whole-axis range keeps its declared shape (`ROWS(A:A*1)` is 1,048,576) and is held as its box of populated cells plus a fill for every other cell — one value, or one value per column (or per row) when a vector broadcasts along the whole axis (`A:A*{1,2,3}`, `{1;2;3}*(1:1)`) — so `SUM((A:B="")*1)`, `SUM((A:A="")*{1,2,3})`, `AND(A:XFD="")` and `R:KHI>0` evaluate exactly, in time and memory proportional to the populated cells and the axis lengths. A positionless `=A:XFD` is its top-left value, as `=A1:B3` is; a plain cell intersects as before (`=R:KHI` in B2 is `#VALUE!`).
- **Refused, never built**: a box is read position by position, so it costs no more than reading the whole range did before (the box is inside the range), and only cells that hold a value make it — a style-only record (a formatted blank in XFD1) reads as the Empty fill does and widens nothing. Ordinary tables evaluate: a header row in A1:J1 over 200,000 rows of column A makes `A:J` a 2,000,000-cell box. A box, or a broadcast's computed rectangle, past 16,777,216 cells (`ArrayResult.MaxBoxCells`: sixteen full columns, about 134 MB of references for the box; the sheet's own cell count when that is larger) is a loud evaluation error instead of a value. Three shapes reach that bound: populated cells far apart (one cell in A1 and one in XFD1048576 make `A:XFD` a 17-billion-cell box; one in A1 and one in Q1048576 make `A:Q` a 17,825,792-cell box), a whole row times a whole column whose cells outside the populated box vary along both axes, when the populated band along each axis is past that bound (`(1:1="")*(A:A="")` is exact while A's populated rows span at most 1,024 rows — 1,024 × 16,384 cells — or row 1's populated cells 16 columns; past both it is refused, where LibreOffice refuses the 17-billion-cell matrix with Err:538 and Excel runs out of resources), and a lifted call over a whole-axis array that draws a random number per cell (`IFERROR(A:B/0,RAND())`) past 1,048,576 cells. A spill (`evala`, `putf --array`) of more than 1,048,576 cells is refused as too large, and one past XFD1048576 as Excel's `#SPILL!`, both from the shape before a cell is built.
- **Still read cell by cell**: SORT, UNIQUE and FILTER's array argument read every position of their range (one full column is at most 1,048,576 cells).

**Reference operators — union `,` and intersection ` ` (GH-669)**: `SUM((A1,A2))`, `INDEX((A1:B2,D1:E2),1,1,2)`, `AREAS((A1,B1))`, `A1:C3 B2:D4`, `SUM(A:A 3:3)` and two names (`Jan Sales`) parse, print back (one space for an intersection; a bare `,` in both the human and the file form; LibreOffice's xlsx spelling `(A1~A2)` is read as `,` and never written) and evaluate as Excel does. Precedence is Excel's: `:` > space > `,` > negation > `%` > `^` > the rest, so `-A1:B2 B1:C2` negates the intersection. The operators are unregistered calls: `=UNION(…)` stays an unknown function and `xl functions` does not list them; `AREAS` is registered. Semantics:
- **Union**: the variadic aggregates (SUM, COUNT, COUNTA, AVERAGE, MIN, MAX, MEDIAN, STDEV, STDEVP, VAR, VARP) fold every area — overlaps count twice (`SUM((A1,A1))` is 2×A1), nested unions flatten, errors in an area are triaged by the aggregate's rule as one argument (`COUNT((#REF!,A1))` is 0, `SUM((#REF!,A1))` `#REF!`); INDEX's fourth argument, area_num, picks an area (omitted or empty 1, below 1 `#VALUE!`, past the last `#REF!`); AREAS counts them. A union anywhere else is `#VALUE!` — a value position (`=(A1,A2)`, `ABS((A1,A2))`, `@(A1,B1)`), ROWS/COLUMNS (Excel answers `#REF!`), OFFSET's base, COUNTBLANK (one range), and a union IF, CHOOSE, SWITCH or LET passes to an aggregate (Excel sums it). A defined name whose definition is a union (#942; `nmU` = `Sheet1!$B$1,Sheet1!$D$1`, stored without parentheses as Excel writes it, or parenthesized) reads as its areas in the same consumers — the variadic aggregates, INDEX's area_num, AREAS, a name chained to it — in a plain cell and an array formula, and is `#VALUE!` everywhere else, as a written union is. A union's areas must share a sheet (`SUM((A1,Other!A1))` is `#VALUE!`, where LibreOffice sums).
- **Intersection**: the cells two references share, pairwise over a union's areas (`SUM((A1:A5,C1:C5) A3:C3)` sums A3 and C3). One area is an ordinary reference in every position; several are `#VALUE!` outside the multi-area consumers; none is `#NULL!` (`ISERROR`/`ERROR.TYPE` = 1/`IFERROR` see it). The operands must share a sheet (`#VALUE!`). Its dependency edges are the shared cells, so `C3: =SUM(A1:C3 A1:A3)` is not circular.
- **Range operator `:` (GH-713)**: between reference-valued operands — `A1:INDEX(A:A,COUNTA(A:A))` (the non-volatile dynamic range), `INDEX(r,1):INDEX(r,2)`, `B1:XLOOKUP(k,ids,B:B)`, `Start:Finish` (two names), `A1:IF(…)`, `B1:B3:A2` — `:` is the smallest range holding every area of both operands (a union operand contributes all its areas: `SUM((A1,C3):A1)` is A1:C3), evaluated left to right, the first error winning (`A1:INDEX(B1:B3,5)` is `#REF!`, `A1:INDEX(B1:B3,NA())` `#N/A`); an operand that evaluates to a value is `#VALUE!` (`A1:CHOOSE(1,5,B2)`); the result is one area, so a plain cell intersects it (`=B1:INDEX(B1:B3,3)` in row 2 is B2, in row 5 `#VALUE!`), array mode reads it whole and every reference position takes it (SUM, ROWS, OFFSET's base, INDEX's array, AREAS, LET). Values pinned against LibreOffice 24.2. Following Excel against LibreOffice: the two operands must be on one sheet (`#VALUE!`; LibreOffice spans the sheets). The lexical range keeps its meaning wherever it applies (`A1:B2`, `A:A`, `1:5`, `Jan:Dec` as columns, `Sheet1!A1:Sheet1!B2`); `:` binds tighter than every other operator, so `@A1:INDEX(…)` is `@(A1:INDEX(…))` (printed with its parentheses) and `-A1:INDEX(…)` negates the range. It prints back as written, with the grouping parentheses re-reading needs (`(INDEX(r,1):B5):C6`, `A1:(B2:C3)`) — except two single cells, which fold into the lexical range they spell: `(B2):A1` prints as `A1:B2`, the same range but not the same text. Refused, as before: whitespace around `:` (`A1 : B2`), a qualified end after a local start (`A1:Sheet2!B2`; `Sheet1:Sheet3!A1` is a 3-D reference), a whole-row start (`1:INDEX(…)`), a name spelled like a column or row as an operand after a token (`A1:B` stays a typo, and a defined name such as `Rev` — which Excel cannot define, but other tools write — is refused in `Start:Rev`; group the left operand, `(Start):Rev`, to use it), an external-workbook operand. Computed references in range-typed slots now resolve through GH-723 (`SUMIF(A1:INDEX(A:A,3),…)`, VLOOKUP/MATCH/XLOOKUP arrays, NPV/IRR). Dependencies: a range whose operands all denote fixed cells depends on its whole bounding range (`SUM(A1:B1:C3)` reads B2), and one whose bounding range lies inside one operand's own edges (`A1:INDEX(A:A,…)`, `INDEX(r,1):INDEX(r,2)`, `B1:XLOOKUP(k,A1:A3,B1:B3)`) needs nothing more — both stay static and non-volatile; anything else (`B1:INDEX(D:D,3)`, an OFFSET, INDIRECT, LET-name or name operand) is a dynamic reference, evaluated last and always recalculated, as INDIRECT is. INDEX at a position written with literals, `ROW()` and `COLUMN()` (with `+`, `-`, `*`) depends only on the cells it selects for the formula that holds it (#743), so `=SUM(B1:INDEX(B:B,ROW()-1))` in B5 reads B1:B4 and is no cycle, while `=SUM(B1:INDEX(B:B,ROW()))` reads B5 itself and is circular; any other position keeps INDEX's whole array as its edges. So does an INDEX the formula reads through a defined name (a name body is expanded once for every reader, so `prev` = `INDEX($B:$B,ROW()-1)` in `=SUM(B1:prev)` in B5 depends on B:B) or under a `:` operand that is not a fixed reference (`=SUM(B1:CHOOSE(1,INDEX(B:B,ROW()-1)))`, whose range is classified without a reader); both are reported as (false) circular references where Excel gives the sum.
- **Operands** are references: cells, ranges, names, LET names, `#REF!` (a deletion writes `A1:B2 #REF!`), unions and intersections, and the reference IF, IFS, CHOOSE, SWITCH, OFFSET, INDIRECT, INDEX, XLOOKUP and `:` return; a literal, arithmetic, `@x`, `x#` or an array constant is a parse error, as in Excel. A space is the operator only between two such operands, spaces only (a tab or line feed never is), and never before xl's lenient infix `AND`/`OR`; `A1 (B1:C2)` is an intersection unless the name is a function (`LOG (x)` stays a call).
- **Not yet**: a union or intersection in a range-typed slot (SUMIF, COUNTIF, VLOOKUP, MATCH, LARGE, SMALL, RANK, PERCENTILE) and multi-area support in PRODUCT, SUBTOTAL, AGGREGATE, LARGE/SMALL/RANK, FREQUENCY, AND/OR and SUMPRODUCT — parse errors or `#VALUE!`, never a wrong number; a top-level bare union is accepted only as a defined name's definition (a cell formula `=A1,B1` stays a parse error, as in Excel); `INDEX(IF(…),…)`.

**XLOOKUP returns a reference (GH-713)**: the matched row of `return_array` for a one-column `lookup_array` of its height, or the matched column for a one-row `lookup_array` of its width (a 1×1 lookup array beside a one-row return array returns that row) — so `=XLOOKUP(2,A1:A3,B1:C3)` spills `{20,200}` under `evala`, `ROWS(…)` is 1, `SUM(XLOOKUP(key,ids,B:M))` folds a year's row, and `B1:XLOOKUP(…)` is a range. The row or column keeps the reference's shape, blanks included — `XLOOKUP(2,G1:G3,A1:E3)` over empty columns A and B spills five cells under `evala`, two empty and then 200, 20 and 2, so `SUMPRODUCT(XLOOKUP(…)*{1,2,3,4,5})` lines up — except that an axis running to the sheet's last row or column (`A:A`, `B5:B1048576`, `2:2`) stops at the used range, so a whole-column result costs the data; INDEX's whole row or column follows the same rule. A plain cell reads the row through the implicit intersection, as Excel 365 shows `=@XLOOKUP(…)`: in column C that formula is 200, in column E `#VALUE!`; a one-cell result reads the same everywhere. Any other shape, a 2-D `lookup_array` included, is `#VALUE!` (previously a same-shaped 2-D pair was searched cell by cell). A miss is the typed `#N/A`; `if_not_found` is a value, never a reference (`SUM(XLOOKUP(miss,…,B1),1)` counts a logical B1 as a value would; Excel's own behavior for a reference there is not pinned). Because the result is a reference, `SUM` skips a matched logical or text cell (`SUM(XLOOKUP(1,A1:A1,B1:B1),1)` over a TRUE B1 is 1, as `SUM(B1,1)`). A matched blank reads as INDEX over that blank does. An array key lifts, and each match's row keeps only its first cell, Excel's rule for an array inside a lifted array: `SUM(XLOOKUP({1;2},A1:A3,B1:C3))` is B1+B2 (LibreOffice keeps each row whole when it lifts the INDEX equivalent, `SUM(INDEX(B1:C3,{1;2},0))`). The evaluated values follow Excel's documentation (LibreOffice 24.2 has no XLOOKUP). Not modeled: `if_not_found` as a reference or an array — Excel returns `XLOOKUP(k,ids,B:C,D1:E1)`'s miss as D1:E1 (spilled, or read whole by `SUM`), xl always evaluates it to one value; binary-search performance for search modes ±2 (answered by the linear search); and a whole-column `lookup_array`'s materialization.

**Array constants, `TRUE()`/`FALSE()`, the name `NOT` and repeated-sheet ranges (GH-669)**: `{1,2;3,4}` (`,` between columns, `;` between rows; numbers, negative numbers, text, TRUE/FALSE and error values; rows of equal width; a reference or expression inside is a parse error, as in Excel) is an array value everywhere, including `INDEX({1,2;3,4},2,1)` and the cash-flow arguments of IRR, NPV, XIRR and XNPV (`IRR({-100,50})`, #964; other array-valued expressions there stay parse errors, #940); lookups over one (`MATCH(2,{1,2,3},0)`, `VLOOKUP(…,{…},…)`) remain parse errors. `TRUE()` and `FALSE()` are the zero-argument calls LibreOffice writes and print back as written. A bare `NOT` at the end of a formula or before a binary operator, a closer or a separator is a defined name (`=NOT+1`), not the prefix operator. `Sheet1!A1:Sheet1!B2` is the range `Sheet1!A1:B2` (printed that way); two different sheets there is a 3-D reference, still a parse error.

**Operator chains (GH-680)**: the 128-level nesting budget counts nesting — function arguments, parentheses, prefix and postfix operators, and each intersection space and range-operator `:` (GH-669, GH-713: `A1 A1 A1…` and `INDEX(r,1):INDEX(r,1):…` build a nested spine of operator calls, so a chain of more than 128 is `NestingTooDeep`) — not the length of a flat binary-operator chain: `=B2+B3+…` and `=A1&A2&…` of any length parse, evaluate and print (the evaluator, printer, shifter and dependency walkers take a chain's left-nested spine in one loop). A postfix `%` and an intersection cost levels only within the one operand they build: `=1%%%…` and `=A1 A1 A1…` past 128 steps are `NestingTooDeep`, but their levels are never summed across a flat chain's terms, so `=1%+1%+…`, `=A1*5%+A1*5%+…` and `=A1 A1+A1 A1+…` of any length parse like `=B2+B3+…`. A formula holds at most 1024 binary operators (`TooManyOperators`, with the position of the first over the limit) — a guard on what still recurses along a spine, eight times the chains generated books carry.

**`x#` — the spill reference (GH-655)**: Excel 365's `A1#` is stored as `_xlfn.ANCHORARRAY(A1)`; the model keeps the formula-bar spelling, `FormulaStorage` maps the two at every formula-text boundary (nesting under `@`), the parser accepts both, and the printer emits `x#`. The value is the array the anchor's formula spills: the file's `<f t="array" ref>` span read through its cached cells when it has a cache — so a spill from a function xl does not evaluate still reads, and a legacy CSE array record (`{=…}`, the same `t="array"` record without the `cm` dynamic-array marker) reads the same way where Excel would say `#REF!` — else the anchor's formula evaluated as an array at the anchor's position (#803: a formula that does not spill is its own one cell, so a scalar or error result is the 1x1 array of the value the cell stores). During a recalculation (and `eval`/`evala`'s precedent pass) an anchor the pass has already evaluated reads as the array it just computed, not its recorded cells (#695), so a changed input reaches `x#` readers; the spill cells themselves still hold the file's values until Excel recalculates. A constant, a blank, a spilled non-anchor cell, or a range before the `#` is `#REF!`. Readers are dynamic-dependency cells: the static graph sees the anchor, not its extent, so they recalculate last and targeted recalculation treats them as always dirty. A plain `putf A1 "=SORT(B1:B3)"` is stored as a plain `<f>`, which Excel 365 opens as a legacy formula — it shows `=@SORT(B1:B3)`, returns one value and does not spill (Microsoft, "Formula vs Formula2") — and xl evaluates it the same way, as a plain cell; `A1#` readers still evaluate such an anchor's formula as an array, where Excel has no spill to read (`#REF!`).

**Dynamic arrays (GH-714)**: the `cm` cell attribute and its `xl/metadata.xml` XLDAPR block are modeled — `FormulaKind.ArrayFormula(…, mode = ArrayMode.Dynamic())`, `formulaKind: "dynamicArray"` in JSON, shown without braces.

- **Preservation**: a dynamic-array anchor survives every in-memory write. The metadata part is reused, extended append-only (rich-value `vm` indices never move) or generated with its Override and relationship; a relationship naming a missing part gets the part generated at its target. A `cellMetadata` block is reused only when its sole record is the dynamic-array one, so an anchor read through a block shared with another metadata type is written through a block of its own and drops that other record. A metadata part that is not readable XML is kept as it was and not extended: an anchor authored into such a book is written without `cm` (a legacy array in Excel), with a `DYNAMIC_ARRAY_DOWNGRADED` warning. `vm` (images in cells) is not modeled on regenerated sheets.
- **Authoring**: `putf --array A1 "=SORT(B1:B3)"` (batch `"array": true`) evaluates the formula as an array at the anchor; the anchor's `ref` is the spill extent and the other cells of the extent hold the values as constants, Excel's own on-disk shape; a scalar result is a 1×1 record (`=SUM(A1:A10*B1:B10)` with no implicit intersection). `--array` takes one cell and one formula (no range target, no CSE authoring). A spill Excel would block — occupied cells (an empty string counts, a style-only cell does not), a merge, another array record's range, a table, the grid edge — is refused as `FORMULA_ERROR` and nothing is written; xl does not model `#SPILL!` as a value. A spill of more than 1,048,576 cells (one full column, the SEQUENCE/INDIRECT array guard) is refused rather than materialised; a full column spills. The cap bounds what is written, not evaluation: the array is built before its size is checked (the CLI reports an exhausted heap as `RESOURCE_LIMIT`). A formula that reads its own spill range — its anchor (`=A1:A3` at A1) or a cell its spill fills — is a circular reference: it is written as an uncached 1×1 record (the write reports it as not evaluated) rather than spilled; Excel shows 0 with its circular-reference warning, and xl writes no cached 0. A reference qualified with the anchor's own sheet (`=Sheet1!A1:A3`, `='My Sheet'!A1:A3`, in any case) or a defined name that reaches the spill counts as well; a dynamic reference (`INDIRECT`, `OFFSET`) that resolves into the spill does not, so such a formula spills where Excel reports a circular reference.
- **Writes over spills**: an in-memory `put`, `putf`, `copy`, `fill` or contents `clear` (batch included) over a dynamic anchor clears the rest of its spill, as Excel does. A write into a spill cell whose anchor it leaves in place is refused as `FORMULA_ERROR` naming the anchor — Excel would keep the value and show `#SPILL!`, which xl does not write (xl policy, not Excel's). A `copy` that includes a whole spill pastes it with its extent, and is refused when that extent meets a merge, a table, another array record or a cell the copy does not overwrite (Excel would show `#SPILL!`). A `copy` of a multi-cell anchor without its whole spill writes a 1×1 dynamic record holding only its top-left value: its spill is unsized until Excel recalculates (#737).
- **Clears**: a contents clear into a spill whose anchor stays changes nothing in Excel, so xl leaves those cells as they were, clears the rest of the range and warns `SPILL_CELLS_SKIPPED`; `--styles`/`--comments` (and those parts of `--all`) apply to spill cells too.
- **Structural edits and fill**: a structural delete that removes an anchor removes its spill: the spill cells outside the deleted band are emptied (styles kept), as Excel does. A row or column inserted inside a spill widens its extent by an empty band, and a delete inside it shrinks it, until Excel recalculates. A `fill` that copies a dynamic anchor whose last spill runs along the fill direction warns `FILLED_SPILLS_OVERLAP`: each copy is its own anchor, and in Excel their spills overlap (`#SPILL!` in all but the last); xl writes each copy's top-left value (#737). A fill whose first copy lands in the source's own live spill is refused like any write there.
- **Known limits**: workbook recalculation refreshes the cells and readers of a dynamic spill when the result still matches its saved dimensions (#737). Some CLI writes can also re-establish a 1×1 anchor. General resizing and collision recovery are incomplete. When a multi-cell spill changes shape, its old extent and child values can remain until Excel recalculates. A book xl creates carries no `calcId`, so Excel recalculates it on open; a book Excel saved keeps its `calcPr` (with its `calcId`, and no `fullCalcOnLoad` added), so Excel may trust the written values until a recalculation (F9). `sort` refuses data rows intersecting a multi-cell dynamic spill; `--stream` content writes refuse live spill cells and release overwritten anchors' spills, while style-only patches preserve metadata (#738). `--stream` still refuses `--array`. All `ExcelIO` row writers now emit dynamic anchors with `cm` and generated XLDAPR metadata (#749). Row streams carry values and formula kinds, not the source package metadata: their output is a fresh package. Package transforms retain existing metadata bytes and indices. Row writers consume each input once into temporary worksheet bodies before assembling the ZIP; they use O(worksheet XML) temporary disk space, selected with `withSpillDir`, while retaining bounded row memory.
- **Advisory**: an in-memory `putf`/batch `putf` whose plain-cell value differs from its array value raises the informational `IMPLICIT_INTERSECTION` warning (never a `--strict` reason; not checked for `put`, `fill`, `copy` or streaming writes; only formulas with an array source in a value position are evaluated twice, at most 1000 per command, so a longer drag's warning is a sample and says so, and a sample with no divergence says that it sampled (the informational `INTERSECTION_SAMPLED` note); a function whose array result comes from a range-slot argument, such as `XLOOKUP` returning several columns of its `return_array`, is not a candidate).

**Operator precedence (GH-578)**: negation binds tighter than `^`, as in Excel: `=-2^2` is 4, `=-A1^2/2` carries Excel's sign, `=0-2^2` (binary subtraction) is -4, `=-(2^2)` keeps its grouping. Before 0.23.0 xl read `-2^2` as `-(2^2)`; a file written by an older xl that reprinted `(-2)^2` re-parses to the same tree and reprints flat as `-2^2`.

**Lenient sheet-reference parsing (GH-281, intentional)**: the formula parser accepts unquoted cell-ref-shaped sheet references (`=Q1!A1`) that Excel itself rejects (Excel requires `='Q1'!A1`). Printing always canonicalizes to the quoted form, so anything xl writes re-parses everywhere; the leniency only widens what xl can READ. Pinned by a named parser test.

**External-workbook references — closed-workbook pinning (GH-353)**: formulas referencing another workbook (`=[2]Book1!A1`, `=SUM([2]Consolidation.xlsx!D5:D9)`, `='[3]Sheet Name'!B2`) parse, print (round-trip exact), and participate in dependency graphs (contributing **no edges** — the target lives outside the workbook). xl does **not** load external workbooks or read the `xl/externalLinks/*` cache parts (they ride as preserved parts); instead, Excel's closed-workbook model is approximated by **pinning**: a formula cell whose expression touches an external workbook keeps its Excel-written cached value verbatim — never re-evaluated, never overwritten — and dependents compute from that cache like from any cached precedent. Known divergences and conventions:

- **Defined names into another workbook (#961)**: a CACHED formula whose own text does not name the external book but reaches it through a defined name (`ExtText` → `[1]Data!$B$1`, a chain of names, a name bound in `LET`, an array formula, or a member of a circular reference under iterative calculation) is evaluated; when evaluation reaches the external reference, the cell keeps its saved value instead of failing, and dependents compute from it. Because it is evaluated rather than pinned, a branch that does not reach the name computes normally (`=IF(A1=1,ExtText,A2)` with `A1` = 2 gives `A2`), but a cell that newly reaches the name keeps whatever it was saved with — `=IF(A1=2,A2,ExtText)` saved as 7 keeps 7 after `A1` changes to 5, where Excel shows the external value — and `IFERROR(ExtText,"x")` catches the unresolvable reference and gives `"x"` where Excel gives the external value. An uncached such formula is the per-cell error below.
- **Stale pins on mixed formulas (differs from Excel)**: a cached formula mixing local and external precedents (`=A1+[2]Book1!B1`) is pinned verbatim even when its LOCAL precedents change — Excel would recompute the cell using the externalLink cached values, which xl carries but never reads. Editing a precedent of such a cell leaves the pin (and everything downstream of it) serving the pre-edit number until the file is recalculated in Excel.
- **Uncached external cells are a loud per-cell evaluation error, deliberately not `#REF!`** ("External workbook reference … cannot be resolved"; the cell stays uncached, dependents receive the error, and the rest of a `recalculate()` pass completes — `view --eval` likewise keeps the cell's file value and names it in its one `EVAL_FAILED` warning, while the fail-fast `xl eval` surfaces the same message as the command's failure). This follows the R1C1-INDIRECT precedent above rather than the external-INDIRECT-*text* convention (which yields `#REF!` as a value): under #344 semantics raw-range aggregates *skip* error cells, so a `#REF!`-valued external cell would make `SUM` over it silently return a partial sum — a wrong number instead of a visible failure. Note the asymmetry is intentional: `INDIRECT("[Book1]Sheet1!A1")` *text* still evaluates to `#REF!`; a direct `[2]Book1!A1` reference errors.
- **Range-typed argument slots accept external ranges** (`SUMIF([2]Book1!A1:A9, ">0")`, SUMIFS/COUNTIF(S)/AVERAGEIF(S), VLOOKUP/HLOOKUP tables, SUM/MIN/MAX/…, SUMPRODUCT). Slots requiring a LOCAL literal range at parse time (XLOOKUP/MATCH/INDEX array slots — the same envelope as INDIRECT/OFFSET) reject external ranges with a message naming the construct; a CACHED cell bearing such a shape is still pinned (lexical `[n]` fallback), so `recalculate()` stays clean for it.
- **INDIRECT/OFFSET combined with an external ref** puts the cell in the dynamic evaluate-last bucket, whose caches are deliberately stripped for the pass — the cell then reports the external error on **every** recalculation even when Excel wrote a cache; failed recalculation now clears that stale cache and its affected dependents (GH-563).
- **Structural row/column edits** in this workbook never shift or void external refs (the coordinates belong to the other workbook); plain fill-drag `shift` moves them anchor-aware like sheet-qualified refs.
- `putf` accepts external formulas and stores them **uncached** (Excel computes on open) — so an xl-written external formula reports the uncached error on recalc until Excel has cached it once.

**Add-in functions — saved-value pinning (#962)**: xl does not load add-ins, so a worksheet function from one (stored in the `_xll.` namespace, `=_xll.SomeAddin.FETCH("x",1)`) does not parse. A CACHED formula that calls one keeps the value the file was saved with, as Excel does when the add-in is not loaded; `recalculate()` never re-evaluates or overwrites it, its dependents compute from it, and `xl recalc` names the cells in one informational `ADDIN_CACHE_KEPT` warning (never a `--strict` reason). The match is lexical (the text mentions `_xll.` in any case and does not parse), so the whole formula is pinned, including any local part (`=A1+_xll.F()` keeps its saved value when `A1` changes, the stale-pin divergence external references have). An UNCACHED add-in call is still a per-cell evaluation error that blocks its dependents.

  **Functions xl lacks, by bare name (#1125)**: the same pin covers a CACHED formula that calls a function the registry does not hold, whether an Excel function xl has not implemented (`FORMULATEXT`, `SIN`) or an add-in or user-defined function called by its bare name. A full `recalculate()`/`xl recalc` keeps its saved value and names the cell in `ADDIN_CACHE_KEPT`. Unlike an add-in, Excel recalculates these functions, so the saved value is only kept while no edit can reach the cell: an edit (`put`, `putf`, `batch`, a structural edit, a name change) whose reach touches the cell's text drops the value, and the cell and its readers are the per-cell error they were before. The reach is the blind-reader scan used for any formula xl cannot parse (sheet qualifiers and defined names resolved; INDIRECT/OFFSET read anything). An UNCACHED call, or a formula that fails to parse for another reason, stays an error.

**RAND/RANDBETWEEN — volatile functions (GH-115)**: `RAND()`/`RANDBETWEEN(bottom, top)` are supported. Volatility: xl re-evaluates volatile formulas on every `recalculate`/`withCachedFormulas` pass, so cached values change per recalculation (matching Excel). Determinism: randomness is an explicit `Rng` capability (Clock pattern) — pass `Rng.seeded(seed)` to the rng-taking overloads (`sheet.evaluateFormula(f, clock, rng)`, `wb.recalculate(clock, rng)`, ...) for reproducible output; default paths use `Rng.system`. RANDBETWEEN tightens fractional bounds inward (bottom rounds up, top down) and errors when bottom > top.

**Iterative calculation — circular models (GH-373, 0.13.0; GH-492 global fixpoint, 0.20.0; GH-482 Gauss–Seidel sweep, GH-537 stall exit, 0.23.0)**: professional schedules (interest on average debt) are circular by design. `recalculate(IterativeCalc(maxIter, maxChange))` opt-in fixpoints declared cycles — each cyclic component is swept until every member's |Δ| < maxChange, or maxIter rounds, or (GH-537) a round consumes no randomness and replays the previous one exactly because a member fails; non-convergence keeps the last values with NO error (Excel's semantics). Within a component the sweep is **Gauss–Seidel by default** (GH-482): members evaluate in `DependencyGraph.withinComponentOrder` — Kahn on the component's induced subgraph, cutting at the top-left remaining member (sheet name, then row, then column: Excel's documented left-to-right, top-to-bottom sweep, never the A1 text, so A10 never precedes A2) when stuck — and each value is published before the next member reads it, Excel's iteration model (`A1 = B1+1`, `B1 = A1` reaches 100/100 after 100 iterations in xl; Jacobi's previous-round reads gave ~50/50). The sweep order is xl's graph order, not a calc chain read from the file; whether Excel's own chain lands on the same member for a given book has not been checked against Excel. `IterativeCalc(…, scheme = IterationScheme.Jacobi)` reproduces the 0.13.0–0.22.x trajectories. Default `recalculate()` still isolates cycles as errors. `IterativeCalc.fromCalcPr` bridges a file's authored `<calcPr>`; `Workbook.withCalcPr(CalcPr(iterativeCalculation = true, maxIterations = Some(100), maxChange = Some(BigDecimal("0.001"))))` authors it on scratch builds.

Since 0.20.0 (GH-492) the pass walks the **SCC condensation** in dependency-first order instead of splitting pre-order / one flat Jacobi over the whole cyclic core / post-order. Every precedent is a freshly computed value before anything reads it, so:

- **`converged` is a global certificate.** It is `cycles.forall(_.converged)`, and by induction over the condensation order a `true` verdict means one more whole-workbook pass would change nothing. Two caveats survive: per-component tolerances compose across the DAG only up to error amplification, and dynamic (INDIRECT/OFFSET) cycles are invisible to Tarjan, so they are neither iterated nor covered by the flag.
- **`maxIter`/`maxChange` are per component**, not per workbook. Worst-case total work is unchanged (`maxIter × |cyclic core|`) and usually far lower; `RecalcResult.cycles` carries a per-component `SccReport(members, converged, rounds, maxDelta, stalled, errorValued)` so an exhausted cycle can be named instead of counted. `stalled` (GH-537) marks a component whose loop stopped early because a round consumed no randomness and replayed the previous one exactly while a member kept failing (a missing sheet, an unresolvable name — host failures, never error values): with the random sequence untouched, every further round would have been the same replay, so the engine stops instead of burning `maxIter` (the 126k-name field book spent ~20 s of every recalculation replaying 400 identical rounds). A stalled component is not converged, its failing member is in `errors`, and `iterationsUsed` can then be below `maxIter` with `converged = false`; `render`/`summary` say "stalled after N round(s)" rather than "exhausted".
- **Re-recalculating a cached circular book is safe again.** Before 0.20.0, an acyclic cell sitting BETWEEN two SCCs was evaluated only in the post-order phase, so the downstream SCC iterated against the previous generation's cache: a cached multi-SCC book walked one SCC of wavefront per pass and, on interleaved topologies (year cycles + tax-bank SCCs), parked in a stationary WRONG state reporting `converged = false` forever with `errors` empty (GH-491). The field doctrine "never re-recalculate a cached circular multi-SCC book" is **retracted** — `recalculate(IterativeCalc)` is now idempotent on a converged book: every component recognises the input as its fixpoint in round 1, and the pass is bit-exact under cold seeding (`seedFromCaches = false`) and moves by strictly less than `maxChange` — toward the true fixpoint — under the default warm seeding.
- **One iterative recalculation is one volatile generation.** `TODAY()`/`NOW()` agree inside the fixpoints and in the acyclic cells between them (previously the fixpoint pinned the clock but the pre/post phases did not). The non-iterative path is deliberately unchanged here.
- **Iterative-path values may move by less than `maxChange`** versus 0.19.x: solving per component is Gauss–Seidel *between* components, reaching the same fixpoint on a different trajectory and stopping at a different point inside the tolerance ball. Seeded-`Rng` draw sequences shift on the iterative path for the same reason. Byte-identity is claimed for the non-iterative path only.
- **The within-component sweep order is observable (GH-482).** Under the default Gauss–Seidel scheme the order members evaluate in changes the trajectory, the round count and — for a non-convergent cycle — the last values kept (the `1-B1`/`A1` oscillator's round 10 lands on (0,0), where Jacobi's landed on (1,1); a `1-B2`/`1-B1` pair now *converges* to (1,0), as a sequential sweep in that order does — whether Excel's own chain order lands on (1,0) or (0,1) has not been checked against an engine here). The order is `DependencyGraph.withinComponentOrder`, a pure function of the graph, so results stay deterministic and independent of sheet/cell insertion order, and a seeded `Rng` is repeatable. Convergent cycles reach the same fixpoint within `maxChange`, typically in fewer rounds (the average-balance idiom: one sweep propagates the whole schedule). A round-count or last-value pin from 0.22.x needs `scheme = IterationScheme.Jacobi` to reproduce.

**Iterative warm start (GH-469, 0.20.0)**: cycle members now seed from their **loaded cached value** when they have one — a number, and since #910 text, TRUE/FALSE or a date (0 for an error, and as the fallback) — Excel's semantics, iterative calculation starts from the current cell values. Before 0.20.0 every member seeded to 0, which on a mutually `IF(ISERROR(…))`-guarded pair sitting at a valid numeric fixpoint made round 1 see `0/0` = `#DIV/0!`, flipped both members to the guard's text branch, and — because that text is itself a fixpoint — reported convergence with `errors` and `excelErrors` both empty while two valid caches were destroyed. Consequences:

- **`recalculate(wb) != recalculate(stripCaches(wb))` for a circular book** is now a real, documented property. For a contraction the two agree; for a genuinely multi-fixpoint nonlinear cycle they need not. That is Excel's exposure and Excel's answer.
- **Error caches never seed.** A member carrying a stale error cache seeds 0 and heals exactly as it did before 0.20.0. This is a deliberate departure from literal Excel parity: arithmetic propagates an error unchanged (`#DIV/0! * 0.5 + 10` is `#DIV/0!`), so an error seed is its own fixpoint — a perfectly healthy cycle would wedge at the poison and report `converged = true` with `errors` empty, which is precisely the silent-failure shape GH-469 was filed about.
- **Text, TRUE/FALSE and date caches seed (#910)**, as in Excel, so a latch (`=IF(B1=76,C1,A1)`) keeps the value it holds instead of resetting to 0. (The `""` placeholder xl's XLSB writer stores for an uncached formula, flagged to recalculate, is not a held value and does not seed.) This reverses the text half of the 0.20.0 safeguard on purpose: a stale text cache in an arithmetic cycle now persists as `#VALUE!` (`"junk" * 0.5`), as it does in Excel, where 0.20.0–0.28 healed it from 0. `seedFromCaches = false` restores that healing in the scripting API; the CLI has no switch for it (`recalc`, `put` and `batch` honour the book's `calcPr` with seeding on), so there the fix is to clear the stale cache, for example by re-entering the member's formula.
- A book whose cyclic members carry stale but NUMERIC caches (for example one poisoned by the 0.19.1 GH-491 bug) warm-starts **from those numbers**. `IterativeCalc(maxIter, maxChange, seedFromCaches = false)` is the supported cold-start escape hatch.
- Members whose caches the dynamic (INDIRECT/OFFSET) deferral bucket strips seed 0 regardless — those caches are declared stale for the pass.
- Fresh (uncached) books are bit-identical to 0.19.x on this axis: there is nothing to warm-start from.
- `DataTableSeeder`'s circular what-if fixpoints stay **cold-seeded** on purpose: under what-if substitution the loaded caches are stale by construction.

**Number → text conversion (GH-665)**: `&`, CONCATENATE, text-typed arguments, numeric literals in text positions and `TEXT(x,"General")` render Excel's width-independent General text — 15 significant digits, trailing zeros stripped, plain while the unsigned form fits in 20 characters (`1E19` → `10000000000000000000`, `0.000123456789012346`), E notation beyond (`1E+20`, `1.23456789012346E-05`), two-digit minimum exponent. The stored value keeps its full BigDecimal precision (DECIMAL128 `1/3` stays 34 digits in the cell, in `Raw:` output and in `--json`); only the text rendering rounds. LibreOffice's `&` conversion differs above roughly 1E15 (it switches to E notation earlier and pads exponents to three digits), so it is an oracle only for the plain range; xl follows Excel's 20-character rule. The cell-display General (`xl view`, `displayCell`) is a separate rule, below.

**Cell-display General (GH-672)**: what a General cell shows follows Excel's 11-character rule, the sign uncounted — plain while the exponent is in [-4, 10], rounded to the decimals that fit (`12345678.901` → `12345678.9`, `1/3` → `0.333333333`), E notation otherwise with the significant digits that fit (`123456789012` → `1.23457E+11`, `0.000012345` → `1.2345E-05`, `1.23456789E+100` → `1.2346E+100`); the switch reads the exponent after rounding, as `%G` does (`0.0000999999999999` → `0.0001`). The shrinking Excel applies to columns narrower than 11 characters is not modelled. LibreOffice's General differs (it shows `0.000012345` and `123456789012` in full), so it is not the oracle here; the five-digit mantissa for three-digit exponents follows from the 11-character rule and awaits an Excel spot-check. The `General` keyword inside a format code follows the rule of where it is rendered: in a cell's format the display rule above, inside a `TEXT` format code the text rule (so `TEXT(123456789012,"General;-General")` is `123456789012`, as `TEXT(123456789012,"General")` is).

**Commas in number formats (GH-666, #672)**: a comma after a digit placeholder groups when an integer-part placeholder follows it and otherwise scales by 1000, so `#,##0,.0` and `0,,.0` scale as `#,##0,` does (Excel's documented rule: "a comma that follows a digit placeholder scales the number by 1,000"). LibreOffice 25.8 refuses those before-the-point codes (it renders them General) — a divergence where xl follows Excel. A comma after anything else — a literal, a space, `%`, the decimal point, `General`, or nothing at all (`,0` → `,1234`) — is literal text (`0"x",` → `12345678x,`, LibreOffice-verified; Excel unverified for the leading comma). A literal comma after `@` is verified only for the fourth (text) section of a four-section code: cell display of a text cell does not apply its format at all, so under a single-section `@,` code the cell shows `abc` where LibreOffice shows `abc,` (pre-existing); a scaling comma in a scientific or fraction section is inert. A section mixing `General` with digit placeholders (`General0`) renders the General value once; Excel leaves such codes undefined.

**Extreme stored exponents in number formats (#689)**: a file can carry a value no Excel double can hold (`<v>1E-2147483647</v>`, `<v>1E+2147483647</v>`), and every format renders it without throwing, in bounded time and memory. A value too small for the pattern's decimals renders like any other value that rounds to zero (`0.00` → `0.00`); scientific patterns print the exponent in full (`0.00E+00` → `1.00E-2147483647`); percent and scaling commas move the exponent exactly. A digit pattern spells the integer part out in full up to 32,767 characters, Excel's limit on a cell's text, grouping commas included, so every number Excel can store (and far beyond: `0` on `1E400` is all 401 digits) renders exactly; past it the digit block, or a fraction's whole part, renders in General form with the section's literals kept (`"$"#,##0.00` on `1E+2147483647` → `$1E+2147483647`), under the cell-display or the `TEXT` rule as for the `General` keyword. Excel cannot hold such values, so no Excel behaviour is being matched there.

**`@` in a numeric section (#689)**: a text placeholder in a section that numbers reach renders the number in General form, as the `General` keyword does, when nothing else in the section renders it — no digit placeholder, decimal point or `General` keyword. So `TEXT(123456789012,"@;@")` is `123456789012`, like `TEXT(123456789012,"@")` (it was the empty string), and `@;0` renders positives the same way. This follows SheetJS/SSF, which emits the value for `@`; Excel unverified. Beside digits or `General` the `@` renders nothing, so `0.00 @;0` on 1.5 is `1.50 ` and `General @;0` shows the value once. The trailing `@` text arm of a numeric code (`0;@`) still never receives numbers.

**No workarounds needed** - formula system is complete and production-ready!

---

#### 7. Theme Colors ✅ **RESOLVED**
**Status**: Implemented — theme color resolution works via `ThemePalette`
**Phase**: P5 (Complete)

**Current State**:
```scala
val theme = ThemePalette.default // or a parsed palette
Color.Theme(ThemeSlot.Accent1, tint = 0.5).toResolvedArgb(theme) // resolves slot → base RGB → tint → ARGB
Color.Theme(ThemeSlot.Accent1, tint = 0.5).toResolvedHex(theme)  // "#RRGGBB"
```

`ThemePalette.resolve(palette, slot, tint)` performs the slot lookup and applies the tint transformation per RGB component. Note: bare `Color.toArgb` / `toHex` (no palette) still throw on a `Theme` color by design — callers must resolve theme colors through `toResolvedArgb(theme)` / `toResolvedHex(theme)`.

---

#### 8. Shared Strings Table (SST) in Streaming Write ✅ NOW SUPPORTED (GH-223)
**Status**: Implemented — streaming writes deduplicate strings through an SST by default
**Impact**: Plain-text cells are emitted as `t="s"` index references; `xl/sharedStrings.xml` is
written after the worksheets with correct `count` (references) / `uniqueCount` (distinct) values.

**How it works** (two-pass design from `design/smart-streaming.md`):
- Pass 1: while rows stream, an `SstAccumulator` assigns SST indices in first-occurrence order —
  an index is final the moment it is assigned, so the worksheet body needs no second pass
- Pass 2: after the worksheet entries, the accumulated table is emitted as `sharedStrings.xml`

Applies to `writeStream`, `writeStreamWithAutoDetect`, `writeStreamsSeq` (one workbook-global SST
shared across sheets), `writeStreamsSeqWithAutoDetect`, `writeStreamStyled` and
`writeStreamStyledWithAutoDetect`.

**Styles** (GH-223 phase 2, GH-675): `ExcelIO.writeStreamStyled(path, sheet, styles)` and its
two-pass sibling `ExcelIO.writeStreamStyledWithAutoDetect(path, sheet, styles)` (which also computes
the `<dimension>`) take a `Vector[CellStyle]` table; `StyledRowData.cellStyles` values index into
it. The table is deduplicated into `xl/styles.xml` up front (cellXf 0 = default, then first
occurrence) and cell `s=` attributes are remapped to the emitted indices; an index that is
negative, past the table, or names a default-equal style emits no `s=` (the cell takes the
default). Every declared style is emitted whether or not a row uses it (valid OOXML — a streamed
CSV with no dates carries one unused Date xf). The component tables come from the in-memory
writer's builder, so custom formats are declared at 164+ and a stale source `numFmtId` is
re-pointed at its declaration (GH-471 parity). Formatted 100k+ row files no longer require the
in-memory path. The unstyled writers ignore `RowData.cellStyles` (source-workbook xf indices, as
readers produce them). CSV import's O(1) branch (`ImportCommands`, taken only for a workbook with
no sheets) writes through `writeStreamStyledWithAutoDetect`, so a detected ISO date column displays
as dates. The `xl` verb does not reach that branch today: `import` requires `-f` and a loaded book
always has a sheet, so `import --stream` takes the in-memory path (`STREAM_BACKEND_ONLY`), whose
date formatting #667 already fixed.

**Remaining envelope / limitations**:
- Memory is O(distinct strings) for the accumulator — the accepted envelope per the design doc
  (100k rows with 100 distinct strings keeps exactly 100 entries; 1M unique strings ≈ tens of MB)
- `SstPolicy.Never` (`WriterConfig`) keeps the previous inline-string dialect; `Auto`/`Always`
  both deduplicate (streaming cannot pre-scan, so `Auto` opts into SST — note this changes the
  default streaming output dialect from inline strings to SST as of GH-223)
- RichText cells stay `inlineStr` even in SST mode (mixed dialects are valid OOXML)
- Merged-cell emission from streaming writers (phase 3 of GH-223) is still future work
- **Shared strings on a surgical write (#567, #768)**: the unified writer drops the
  `xl/sharedStrings.xml` entries its edit left unreferenced (a replaced, cleared or deleted cell's
  text, a removed sheet's strings). An untouched sheet keeps its bytes, so an entry before a
  position it references becomes an empty `<si>` rather than shifting later entries; entries the
  source already carried unreferenced stay unless every sheet is regenerated.
  `WriterConfig.compactSharedStrings` (CLI `--compact-strings`) drops every unreferenced entry,
  rewriting the untouched sheets that reference a later position; only a part xl does not model
  (a macro sheet, a revision log's cell values) still pins positions with empty entries.
  Residual: a `--stream put` writes `inlineStr` and copies the table verbatim, so text it replaces
  stays in the table (`--compact-strings` is refused with `--stream`); `xl lint` reports that as
  `shared-string-orphan` (count + first five indices, never the text) at severity `hygiene`, and
  an in-memory write of the output with `--compact-strings` removes it
  (`xl -f out.xlsx -o clean.xlsx recalc --compact-strings`)

---

### 🟢 Low Impact (Nice to Have)

#### 9. Hyperlinks ✅ NOW SUPPORTED (0.10.0)
**Status**: Implemented
**Impact**: `Cell.hyperlink` is serialized to `<hyperlinks>` + relationships and populated on read; a `hyperlink` batch op is available. Previously the model existed but write was a silent no-op.

---

#### 10. Conditional Formatting ✅ TYPED RULES SUPPORTED (#136) — with scoped limitations
**Status**: Six rule families are fully modeled: `cellIs` (all eight operators incl. between/notBetween), `expression`, 2/3-point `colorScale`, `dataBar`, `top10`, and the four text rules (contains/notContains/beginsWith/endsWith). Read into `Sheet.conditionalFormats` (typed `ConditionalFormat.Rules` envelopes with `CfRule` rules), authored via `Sheet.conditionalFormat(range, CfRule.cellIs(...), ...)` with differential formats (`Dxf`: font deltas, solid fills, borders, numFmts), and round-tripped on both writer backends. Priorities are assigned at append (`max(existing)+1, +2, ...` — above Preserved rules' priorities too); explicit priorities pass through unvalidated. The read path is typed-parse-or-Preserved at TWO granularities: an unmodeled **rule** (iconSet, timePeriod, aboveAverage, duplicate/uniqueValues, containsBlanks/Errors, any rule with a child `extLst` or out-of-whitelist attr/dxf) rides `CfRule.Preserved` verbatim while its **envelope stays typed** (sqref still shifts under structural edits); an unparseable **envelope** rides `ConditionalFormat.Preserved` whole. The write path is a reparse dirty-gate: an untouched cf model re-emits the source elements verbatim (untouched sheets stay byte-identical); a changed model regenerates with canonical emission and **append-only** dxf-table merging (existing dxf indices never move, so dxfIds baked into Preserved rules and tables stay valid). Structural edits shift typed envelopes with the merged-ranges clamp/split/drop algebra and rewrite typed rule formulas (`#REF!` on full deletion, rule kept); text-rule formulas are derived at emission so they auto-correct.

**Scope fence (v1 OUT — all ride `Preserved` byte-faithfully)**:
- No typed iconSet, timePeriod, aboveAverage, duplicate/uniqueValues, containsBlanks/Errors, autoMin/autoMax data bars, or any x14 extension content (gradient/negative/axis data bars, custom icon sets); worksheet-level `extLst` untouched.
- No dxf alignment/protection/gradient fills/font name/size; double-underline degrades to Preserved. `NumFmt.Currency` in a dxf emits but reads back as `Custom` (no distinct format-code retraction).
- **Rendering only, no recalculation role** (#497): the HTML/SVG renders and every raster built from SVG (`view --format html|svg|png|jpeg|webp|pdf`, `sheet.toSvg(range, sheet.conditionalFormatOverlay(range))`) paint cellIs, expression, text, top10, colour-scale and 2007-style data-bar rules, plus the blanks/errors/time-period rules through a render-only lift; icon sets, above/below average, duplicate/unique values and x14 data bars are not painted and are named in `CF_NOT_RENDERED`. Rules do not participate in `SheetEvaluator`/`DependencyGraph`, and the table outputs (`view --format markdown|csv|json`, `cell`) show base styles only.

**Behavioral limitations (by design)**:
- **Preserved staleness under structural edits**: `CfRule.Preserved` payload formulas and `ConditionalFormat.Preserved` sqref do NOT shift (the `Drawing.Preserved` precedent); typed envelopes around Preserved rules DO shift.
- No priority renumbering or overlap validation of explicit priorities; authoring never merges into existing blocks (a new block is appended per call, as Excel itself does).
- No streaming-path cf (`readStream` surfaces none; `writeStream` emits none); fresh-sheet SaxStax writes with cf route through the DOM-equivalent worksheet builder (DirectSaxEmitter cf deferred).
- No CLI/batch op in this wave (follow-up issue covers `xl cond-format` + batch op + skill doc).
- **Source-compat**: `Sheet` gained a 15th field (`conditionalFormats`) — source-compatible, not binary-compatible with 0.12.x.

---

#### 11. Data Validation Authoring ✅ LIST DROPDOWNS SUPPORTED (0.13.0, #375)
**Status**: List dropdowns author via `Sheet.withDataValidation(range, DataValidation.list("\"Yes,No\""))` (or `DataValidation.listOf("Yes", "No")`, or a range-ref formula), with `allowBlank`/`showDropdown` (OOXML's inverted `showDropDown` handled), multi-range sqref, structural-edit range shifting, and read-side parse into the model (read→edit→write keeps validations on rewritten sheets). Existing `dataValidations` are still **preserved through edits** since 0.10.0; unmodeled kinds (whole/decimal/date/custom, operators, prompt/error messages) survive byte-faithfully as `DataValidation.Preserved`.
**Impact**: List dropdowns are authorable programmatically; other validation kinds are preserved but not yet authorable.
**Formula restriction (#1175)**: Excel refuses reference operators and array constants in validation formulas — a union, an intersection, a `:` with an operand that is not a cell reference (`$T$34:INDEX($T$34:$T$45,COUNT($T$34:$T$45))`), or `{…}` — and removes the validation on open. xl stores validation formulas verbatim and writes such a formula as given; `xl lint` and `Excel.lint` report it as `dv-formula-rejected`. Put the dynamic range in a defined name (`Workbook.withDefinedName`) and point the validation at the name.
**Remaining**: typed whole/decimal/date/textLength/custom authoring (list-only in v1); no CLI/batch op yet.

---

#### 12. Charts ✅ TYPED BAR/LINE/PIE SUPPORTED (#222) — with scoped limitations
**Status**: Bar (clustered/stacked/percent-stacked, column or horizontal), line, and pie charts are fully modeled: read into `Drawing.ChartFrame(anchor, Chart, name)` (`Sheet.charts`), authored (`Chart.validated`/`Chart.bar`/`line`/`pie` + `Sheet.addChart`, CLI `chart add`), and round-tripped. The read path is a typed-parse-or-Preserved hybrid: a chart parses to the typed model only when its entire `chartN.xml` fits the strict whitelist; ANY out-of-fence construct keeps the whole anchor as `Drawing.Preserved` and the part rides byte-preservation — never half-typed. Structural edits (`insertRows`/`deleteColumns`/... and the evaluator's `StructuralEditor`) shift typed chart data references, including cross-sheet; `Workbook.rename` remaps typed chart references.

**Scope fence (v1 OUT — all ride `Preserved` byte-faithfully)**:
- Scatter/area/combo/doughnut/radar/bubble/stock/3D charts; secondary axes; pivot charts; sparklines; chartex; chartsheets.
- A user-facing Axis model (titles, bounds, numFmt, date axes): axes are write-time constants derived from the chart type.
- Data labels, per-point `dPt`, trendlines, error bars, series/chart colors and `spPr` styling, real line markers, smooth lines, multi-level categories, external-workbook refs.
- **Excel-authored charts stay Preserved** (they carry `c:style`, colors/style part rels, etc.) — byte-faithful round-trip exactly as before; to change one, delete it and re-author.

**Behavioral limitations (by design)**:
- **Stale caches on clean charts**: an untouched chart's part is byte-preserved even when the cells it references changed — its embedded value cache goes stale (same as Excel-without-recalc; Excel recalculates on open). Any edit to the sheet's drawings regenerates the part with fresh caches from STORED cell values (no evaluator).
- **Full deletion drops series, not `#REF!`**: deleting all rows/columns under a series' values removes the series (categories fall back to 1..N, a deleted name cell clears the name). Excel would keep a broken `#REF!` stub; the typed model has no broken-ref state.
- **Orphaned chart parts on degenerate reorder+edit**: moving a chart to a different anchor index AND editing it in one write allocates a fresh `chartN.xml`; the old part stays on disk (never deleted — the media GC policy; orphaned parts are legal OOXML).
- **Rename and references** (#559, 0.20.0): `rename-sheet` (verb and batch op) and `SheetRenamer.rename` rewrite the sheet qualifier in cell formulas on every sheet, defined names, and typed conditional-format and data-validation formulas, preserving cached values; `Workbook.rename` alone stays tab-only (it remaps typed `ChartFrame` references and nothing else). Still not rewritten: `Preserved` chart, CF and DV payloads (opaque XML re-emitted verbatim) and hyperlink locations. A dependent text that mentions the sheet but cannot be parsed refuses the rename before anything is written — today that is 3-D ranges (`SUM(Sheet1:Sheet3!A1)`, refused for either end) and unknown functions (a name the registry does not know, with or without Excel's `_xlfn.` prefix). Known functions stored with the prefix (`_xlfn.XLOOKUP(Sheet1!A1,…)`, the form every modern file uses for post-2007 functions) rename cleanly since #576: the reader strips `_xlfn.`/`_xlws.` and the parser drops them before the registry lookup. Safe, but a file with a 3-D range or an unknown function needs that dependent rewritten by hand before the rename.
- **`_xlfn.` storage prefixes** (#556, #577, 0.20.x): the model holds the formula-bar spelling (`IFS(…)`) and the file holds Excel's storage form (`_xlfn.IFS(…)`, `_xlfn._xlws.FILTER(…)`, `_xlpm.` on LET/LAMBDA parameters) at every formula-text boundary xl writes — cell `<f>`, conditional-formatting `<formula>` and `<cfvo type="formula">`, data-validation `<formula1>`/`<formula2>`, and `<definedName>` — mapped by `FormulaStorage` on read and write, so an Excel-authored book re-serializes byte-identically. Two caveats. A file from a bare-writing producer (openpyxl) reads correctly, and any in-memory write that regenerates the worksheet heals its cells, CF blocks and DV container while every non-clean write heals `<definedName>` bodies (`workbook.xml` is always regenerated): the writer's clean-compare gates treat bare text as dirty through the same `bareFutureCalls` rule (#593), so a `put` on the sheet is enough. Not healed: text inside an unmodeled rule or validation (a `CfRule.Preserved` / `DataValidation.Preserved` payload is re-emitted verbatim as captured), x14 `<xm:f>` bodies, an untouched worksheet (copied verbatim), and every slot a `--stream` write does not patch. `xl lint` reports the bare text as `xlfn-missing` either way — the finding is short by design; this paragraph and the [`xl lint` reference](reference/cli.md#xl-lint) carry the slot-by-slot semantics. Its rule is the writer's own (`FormulaStorage.bareFutureCalls` runs the storage scanner with recording callbacks), so it also catches a half-prefixed `_xlfn.LET(x,1,x+1)` whose parameters lack `_xlpm.` — the case Excel reports as unreadable content rather than `#NAME?`. And the lint inspects those four sites plus x14's `<xm:f>` only — table-part `<calculatedColumnFormula>`/`<totalsRowFormula>` and chart references are not scanned.
- Reading a stacked bar chart requires `overlap="100"` (Excel/openpyxl write it; without it stacked bars visibly misrender, so such charts stay Preserved). Reading an empty-series pie chart (possible after structural deletion + rewrite) falls back to Preserved on the next read.
- CLI `--series-names` are literals only (cell-sourced names are library-API-only); batch JSON chart ops and streaming-write charts are out of v1. HTML/SVG/PNG rendering does not draw charts.

---

#### 13. Drawings & Images ✅ PICTURES SUPPORTED (#221) — with scoped limitations
**Status**: Embedded pictures are fully modeled: read (`Sheet.drawings`/`Sheet.pictures`), authored (`Sheet.addImage` — png/jpeg/gif/bmp natural-size sniffing; tiff/emf/wmf with an explicit `Extent`), and round-tripped with all three anchor forms (`DrawingAnchor.OneCell`/`TwoCell`/`Absolute`, `editAs`). Non-picture drawing anchors (charts, shapes, group shapes, connectors, pictures with crops/rotation/effects/hyperlinks) are captured as `Drawing.Preserved` and re-emitted verbatim in z-order; untouched drawing parts are byte-preserved whole. Media parts are content-addressed (sha-256): identical bytes never produce two media parts in one write.

**Remaining limitations (by design, GH-221 scope fence)**:
- **Streaming envelope**: drawings are an **in-memory** feature. `ExcelIO.readStream` surfaces no drawings (rows only); the streaming row writer (`writeStream`) emits none. Use `read`/`write`.
- **Fresh emission of rel-referencing fragments**: writing a workbook **without** a `SourceContext` (programmatic build, or `Drawing.Preserved` values copied onto a new sheet) drops Preserved fragments that contain relationship references (`r:embed`/`r:id`/`r:link`) — their targets only exist in the source package. Rel-free fragments (plain shapes) are emitted.
- **Orphan media is never garbage-collected**: removing pictures rewrites the drawing part but keeps all source media parts (orphans are legal OOXML).
- **Preserved anchors are not shifted** by `insertRows`/`deleteColumns`/... (typed Picture anchors are; a deleted anchor index clamps instead of dropping — Excel keeps pictures). EditAs-aware size recomputation is not attempted.
- **Accepted-and-dropped on dirty regeneration**: `a:blip/@cstate`, plain `a:xfrm`, `cNvPicPr` content (e.g. `a:picLocks`). The loss only materializes when a sheet's drawings vector actually changes; untouched parts are byte-identical.
- ~~Sheet delete/reorder + drawing edits in one write~~ **lifted (#315)**: source mappings (drawings, comments, worksheet parts, SST accounting) are keyed by sheet NAME as read — stable under delete/reorder, re-keyed by `Workbook.rename` — so structural edits combine freely with drawing/comment edits in a single write. Fresh comment parts allocate numbers above everything the source claims (never colliding with a surviving sheet's identity-mapped part). API note: `SourceContext` changed shape for this — per-sheet mappings are `Map[SheetName, _]`, a new `sheetPathMapping` field, and `markSheetDeleted(Int, SheetName)` — source- and binary-incompatible with 0.12.x for code constructing or pattern-matching `SourceContext` directly.
- **Source-/binary-compat**: `Sheet` gained a 14th field (`drawings`) — source-compatible, not binary-compatible with 0.11.x.
- Deferred, tracked: typed Chart/Shape cases (#222), SVG (svgBlip), crop/rotation/effects, picture hyperlinks, pHYs DPI sizing, media GC, `Patch` case, CLI `add-image`, DirectSaxEmitter drawing emission, string-ref `addImage` overload.

---

#### 14. Pivot Tables Not Supported
**Status**: Not implemented
**Impact**: Cannot create Pivot Tables
**Plan**: see [plan/roadmap.md](plan/roadmap.md)

**Note**: Excel Tables (structured data ranges with headers, AutoFilter, styling) are ✅ **fully supported** as of WI-10.

**Effort**: 10-15 days (for Pivot Tables only)
**LOC**: ~700

---

#### 15. Named Ranges ✅ NOW SUPPORTED (0.10.0)
**Status**: Implemented
**Impact**: `WorkbookMetadata.definedNames` is serialized to `<definedNames>` (previously read-only), with a CLI `name add` / `name rm` verb. Since 0.13.0 (#384), defined names also **resolve in formula evaluation** — `=IF(case=2,…)`, `=entry_mult*ltm_ebitda`, and `=SUM(rev_range)` evaluate against workbook- and sheet-scoped names (sheet-scoped shadows global) via a dedicated `TExpr.NameRef` node, contribute dependency edges so `recalculate()` orders name-gated families correctly, and round-trip byte-faithfully; unresolvable names are clean per-cell errors. A chain of names referring to names resolves at most **100 names deep** (#691): following it past the cap produces a `Defined name chain too deep` per-cell error; its reader is unresolved in `xl audit`, and the graph adds no dependency edges past the cap. Static name walks do not recurse per name. Dynamic and volatile classification conservatively retains any call found, even when another chain is too deep: `IF` may skip that branch and `IFERROR` may recover from its error, so a formula that succeeds still needs fresh dynamic targets. Within one name's evaluation, a name reached along several paths (each name reading the next twice) is evaluated once, unless its value drew from `RAND`/`RANDBETWEEN` or a cycle or the cap refused a name during that evaluation. Each reference to a random name still draws anew (`Rnd-Rnd` is not 0), so a random diamond of names stays exponential, as does a diamond whose definitions catch a refused name with `IFERROR`. Structured references (`Table[@Column]`) inside formulas remain future work.
- **Source-/binary-compat**: `DefinedName` gained 12 defaulted fields (every ECMA-376 attribute, #696): source-compatible, not binary-compatible with 0.23.x.

---

#### 16. Print settings and page setup

`Sheet.pageSetup` supports scale, orientation, fit, margins, odd/even/first headers and
footers, print area, repeat rows and repeat columns. In the Scala API, use `PaperSize` for Letter, Tabloid,
Ledger, Legal, Executive, A3, A4 and A5, and `PrintOptions` for printed gridlines, headings
and centering. These settings apply independently of the on-screen sheet view.

```scala
import com.tjclp.xl.sheets.{PageSetup, PaperSize, PrintOptions, RepeatColumns}

val setup = PageSetup(
  paperSize = Some(PaperSize.A4),
  printOptions = PrintOptions(gridLines = Some(false), horizontalCentered = Some(true))
)

val withTitles = RepeatColumns.parse("A:B").map { columns =>
  setup.copy(repeatRows = Some((1, 2)), repeatColumns = Some(columns))
}
```

When editing a sheet, use `copy` on its setup and print options to retain the other fields.
An unspecified print flag preserves the source setting. Unsupported paper codes remain in
the source XML or binary records. XLSB stores flags together, so absent flags in a new
print-options record read back as false. Its page setup record defaults to Letter.

Rows and columns share one sheet-local `_xlnm.Print_Titles` name. XL reads one absolute
span per axis in either order and writes columns first. A sheet edit moves only the affected
span. Deleting it leaves the other span intact. A name with extra attributes or an unsupported
formula stays in workbook metadata. Explicitly replacing that title overrides the entire name.
XLSB edits that move a defined name require a workbook-level structural edit.

Manual page breaks still lack typed authoring. The CLI and batch
interfaces do not expose paper sizes, printed flags or dedicated repeat-column settings yet ([#685](https://github.com/TJC-LP/xl/issues/685)).
PDF export still produces a single image ([#686](https://github.com/TJC-LP/xl/issues/686)).

---

#### 17. Document Properties Not Written
**Status**: Not implemented
**Impact**: Missing metadata (author, title, creation date)
**Plan**: see [plan/roadmap.md](plan/roadmap.md)

**Current**:
- No `docProps/core.xml` (core properties)
- No `docProps/app.xml` (application properties)
- Excel auto-generates defaults on open

**Effort**: 1 day
**LOC**: ~80

---

### 🟣 Security & Safety (WI-30 - Production Ready)

#### 18. ZIP Bomb Protection ✅
**Status**: Implemented (WI-30)
**Impact**: Malicious XLSX files are detected and rejected

**Configuration** (`XlsxReader.ReaderConfig`):
```scala
val config = XlsxReader.ReaderConfig(
  maxCompressionRatio = 100,        // Max 100:1 ratio (default)
  maxUncompressedSize = 100_000_000L, // 100 MB max (default)
  maxEntryCount = 10_000,           // 10k files max (default)
  maxCellCount = 10_000_000L,       // 10M cells max (default)
  maxStringLength = 32_768          // 32 KB per string (default)
)

// Use permissive config for trusted files
XlsxReader.read(path, XlsxReader.ReaderConfig.permissive)
```

**Protection**:
- Compression ratio validation (detects highly compressed ZIP bombs)
- Uncompressed size tracking (prevents memory exhaustion)
- Entry count limits (prevents archive bomb variants)
- Fails early with `XLError.SecurityError` when limits exceeded

**Tests**: 10+ security tests in `ZipBombSpec.scala`

---

#### 19. XXE (XML External Entity) Protection ✅
**Status**: Implemented
**Impact**: External entity resolution is completely disabled

**Protection** (in `XmlSecurity.scala`):
```scala
// All XML parsing uses secure parser factory
factory.setFeature(XMLConstants.FEATURE_SECURE_PROCESSING, true)
factory.setFeature("http://xml.org/sax/features/external-general-entities", false)
factory.setFeature("http://xml.org/sax/features/external-parameter-entities", false)
factory.setFeature("http://apache.org/xml/features/disallow-doctype-decl", true)
```

**Tests**: XXE protection tested in `SecuritySpec.scala`

---

#### 20. Formula Injection Guards ✅
**Status**: Implemented (WI-30, TJC-339)
**Impact**: Untrusted data can be safely written to Excel (both in-memory and streaming writes)

**API** (`CellValue.escape()` and `WriterConfig.secure`):
```scala
// Manual escaping for individual strings
CellValue.escape("=SUM(A1)")  // Returns: "'=SUM(A1)"
CellValue.escape("+1234")     // Returns: "'+1234"
CellValue.escape("-danger")   // Returns: "'-danger"
CellValue.escape("@import")   // Returns: "'@import"
CellValue.escape("Normal")    // Returns: "Normal" (unchanged)

// Automatic escaping via WriterConfig.secure (in-memory writes)
XlsxWriter.writeWith(workbook, path, WriterConfig.secure)
// All text cells starting with =, +, -, @ are automatically escaped

// Streaming writes also support formula injection escaping (TJC-339)
excel.writeStream(path, "Sheet1", config = WriterConfig.secure)(rows)
excel.writeStreamsSeq(path, sheets, config = WriterConfig.secure)
```

**Escaping Rules**:
- Text starting with `=` → `'=...` (prevents formula execution)
- Text starting with `+` → `'+...` (prevents formula prefix)
- Text starting with `-` → `'-...` (prevents formula prefix)
- Text starting with `@` → `'@...` (prevents DDE commands)
- Already-escaped text unchanged (idempotent)
- Formula cells (`CellValue.Formula`) are NOT escaped (they're real formulas)

**Unescape for Reading**:
```scala
CellValue.unescape("'=SUM(A1)")  // Returns: "=SUM(A1)"
```

**Tests**: 22 security tests in `FormulaInjectionSpec.scala`

---

#### 21. File Size Limits (Partial)
**Status**: Configurable limits in `ReaderConfig`
**Impact**: Resource exhaustion prevented via configurable limits

**Implemented**:
- `maxCellCount`: Maximum cells to process (default: 10M)
- `maxStringLength`: Maximum string length (default: 32KB)
- `maxUncompressedSize`: Maximum total uncompressed data (default: 100MB)

**Usage**:
```scala
val strictConfig = XlsxReader.ReaderConfig(
  maxCellCount = 1_000_000L,    // 1M cells max
  maxStringLength = 10_000,     // 10KB per string
  maxUncompressedSize = 50_000_000L  // 50MB max
)
XlsxReader.read(path, strictConfig)
```

---

### 🔵 Advanced Features (P6-P10)

#### 22. No Type-Class Derivation for Codecs
**Status**: Not implemented
**Impact**: Manual row/cell conversion required
**Plan**: see [plan/roadmap.md](plan/roadmap.md)

**What's Missing**:
```scala
// WANT: Automatic codec derivation
case class Person(name: String, age: Int, salary: BigDecimal)

given Codec[Person] = Codec.derived

// Read: Stream[F, RowData] → Stream[F, Person]
excel.readStream(path).through(Codec[Person].decode)

// Write: Stream[F, Person] → XLSX
people.through(Codec[Person].encode)
  .through(excel.writeStream(path, "People"))
```

**Effort**: 7-10 days
**LOC**: ~500 (type-class derivation, header binding, testing)

---

#### 23. No Path Macro for Named Cell References
**Status**: Not implemented (named ranges themselves are supported since 0.10.0 — see #15)
**Impact**: Cannot use compile-time symbolic names for cells
**Plan**: see [plan/roadmap.md](plan/roadmap.md)

**Want**:
```scala
object Paths:
  val totalRevenue = path"Summary!B10"
  val salesTable = path"Sales!A1:D100"

sheet.put(Paths.totalRevenue, formula"=SUM(${Paths.salesTable})")
```

**Effort**: 3-4 days
**LOC**: ~200

---

#### 24. No Style Literal for Inline Styling
**Status**: Not implemented (the builder DSL — `.bold`, plus 0.11.0's `.borderTop(...)`, `.indent(n)`, `range.outlined(...)` — covers most cases)
**Impact**: No single-string style literal
**Plan**: see [plan/roadmap.md](plan/roadmap.md)

**Want**:
```scala
val headerStyle = style"font-weight: bold; background: #CCCCCC; border: all thin"
```

**Effort**: 2-3 days
**LOC**: ~150

---

#### 25. XLSM Macros Not Preserved
**Status**: Not implemented
**Impact**: Opening XLSM files strips macros
**Plan**: see [plan/roadmap.md](plan/roadmap.md)

**Current**: Reading `.xlsm` treats it as `.xlsx` (ignores `vbaProject.bin`)

**Mitigation**: Should NEVER execute macros (security risk), but should preserve for round-tripping

**Effort**: 2-3 days
**LOC**: ~100

---

#### 26a. `Option[T]` Record Fields See Empty-String Cells as Present (#617)
**Status**: By design; documented
**Impact**: `derives RowCodec` decodes an `Option[String]` field as `None` only for an absent or `CellValue.Empty` cell. A cell holding the empty string — SheetJS and some exporters write `<v></v>` text cells for "blank" — is `Some("")` (and a `TypeMismatch` for `Option[Int]`), so a "sparse" column written that way is never `None`. Excel itself distinguishes `""` from blank (`ISBLANK` is FALSE, `COUNTA` counts it), so the codec does too.
**Workaround**: normalise with `.filter(_.nonEmpty)` after the read, or clear such cells (`clear --all` on the range) before reading.

#### 26b. Childless `inlineStr` Cells Read as Blank (#460)

**Impact**: openpyxl serializes `value=""` as a childless `<c t="inlineStr"/>` — out of schema
(CT_Cell wants an `<is>` with content or a `<v>`). Excel, openpyxl and xl's streaming readers treat
the cell as blank; the in-memory reader used to fail the whole workbook read with `inlineStr cell
missing <is> element and <v> element` while `xl lint` passed the same file. Since #460 the
in-memory reader reads such a cell (and a childless `<c t="str"/>`) as `CellValue.Empty`, keeping
its style index, and `xl lint` reports the shape as `empty-inline-str`. An `<is/>` that is present
but has no `<t>`/`<r>` is different: it is an inline string that is empty — `CellValue.Text("")`,
like `<is><t></t></is>` and exactly what the streaming reader returns (Excel distinguishes `""`
from blank, see #617 above) — so it is neither a read failure nor a finding. A write that
regenerates the sheet emits the blank without a `t` attribute (the writer derives `t` from the
value), healing the shape; an untouched sheet is copied verbatim.

#### 26. Named Cell Styles: Preserved, Not Yet Modeled (#610)
**Status**: Preservation fixed in 0.22.0 ([#610](https://github.com/TJC-LP/xl/issues/610)); no typed named-style model yet
**Impact**: A workbook's Cell Styles gallery, recent-colours palette and styles `extLst` survive every write; named styles cannot be authored from xl

**Fixed in 0.22.0**: a source workbook's `cellStyleXfs`, `cellStyles`, `tableStyles`, `colors` (`mruColors`/`indexedColors`) and styles-level `extLst` ride through every write of the in-memory writer verbatim — byte-identical on the default DOM backend, attribute-sorted on the StAX backend — the same opaque-passthrough contract as `dxfs`. Every `cellXf` keeps the `xfId` of the named style it derives from: the reader registers a source's cellXfs positionally in each sheet's `StyleRegistry`, so two xfs that differ only in `xfId` ("Comma 2" applied vs the same formatting typed by hand) stay two xfs through a regenerating write. A style xl authors is appended with `xfId="0"` (`Normal` + direct formatting) unless an equal direct xf already exists, which it shares; when only a named-style twin exists, the cell shares that twin. Source `cellXfs` records are emitted verbatim (`applyX` flags, `quotePrefix`, `<protection>` and attribute order intact); only the xfs xl adds are regenerated. An empty `<cellStyleXfs count="0"/>` or an out-of-range `xfId` in the source is repaired to `Normal`. An xl-authored workbook, or one written after its `sourceContext` is dropped, still emits exactly one `Normal`. `--stream put`/`putf`/`style` patch the source `styles.xml` in place and never dropped these sections.

**Remaining**:
- No typed `NamedStyle` model: a named style cannot be created, renamed, modified or applied from the API or CLI, and a cell xl restyles becomes direct formatting on `Normal` even when its source xf derived from a named style (the API cannot tell — `CellStyle` carries no `xfId`).
- cellXf-level flags are not modeled: the xfs xl itself adds carry only `applyAlignment` (no `applyFont`/`applyFill`/`applyBorder`/`applyNumberFormat`/`applyProtection`, `quotePrefix` or `<protection>`); source xfs keep theirs verbatim.
- xl-added `cellXfs` derive `fontId`/`fillId`/`borderId` by value (first equal table entry); `x14ac:knownFonts` on `<fonts>` is dropped; fonts lose attributes the `Font` model does not carry (`family`, `scheme`, `charset`).
- The streaming writer of an in-memory workbook (`ExcelIO.writeStream`) is a fresh write and emits one `Normal`.

**Mitigation**: author and modify named styles in Excel; xl preserves them.

---

## Architecture Limitations

### 27. No Streaming for Multi-Sheet Write (Requires Sequential)
**Status**: By design
**Impact**: Must write sheets in order, cannot write in parallel
**Plan**: N/A (fundamental to ZIP format)

**Why**: ZIP files are sequential - cannot write `sheet2.xml` while `sheet1.xml` is being streamed

**Current API**:
```scala
excel.writeStreamsSeq(
  path,
  Seq("Sheet1" -> rows1, "Sheet2" -> rows2)  // Sequential consumption
)
```

**Alternative Considered**: Materialize all but last sheet (breaks streaming guarantee)

**Verdict**: ACCEPTED LIMITATION (ZIP format constraint)

---

### 28. SST Materialized During Read
**Status**: By design (acceptable tradeoff)
**Impact**: SST size contributes to memory overhead
**Plan**: N/A (optimal for 95% of use cases)

**Why**:
- SST is typically small (<10MB even for 1M row files)
- Contains deduplicated strings (not all cell values)
- Needed for O(1) cell value resolution

**Memory Profile**:
- SST: ~1-10MB (worst case: 1M unique strings = ~50MB)
- Parser buffer: ~40MB
- Total: ~50-100MB constant (still excellent for large files)

**Alternative Considered**: LRU cache with on-demand loading (complex, marginal benefit)

**Verdict**: ACCEPTED TRADEOFF (pragmatic design)

---

### 29. No Concurrent Sheet Processing
**Status**: By design
**Impact**: Cannot read multiple sheets in parallel
**Plan**: N/A (would require materializing metadata)

**Current**:
```scala
// Sequential access only
excel.readStreamByIndex(path, 1)  // Sheet 1
excel.readStreamByIndex(path, 2)  // Sheet 2 (separate call)
```

**Why**: Maintaining streaming guarantee requires sequential ZIP access

**Workaround**: For parallel processing, use `excel.read()` to materialize full workbook

**Verdict**: ACCEPTED LIMITATION (streaming guarantee more valuable)

---

### 30. Unbounded `--stream view` Streams (#635, resolved in 0.22.0)
**Status**: Resolved — `--stream view --limit 0` writes its rows as the reader produces them, for csv, json (bare and inside the `--json` envelope) and markdown, in constant memory; the bytes are those of the gathered table (a property law holds every generated window in both output modes). On the 1,000,000 × 41 dogfood book the csv dump used to run 57 minutes and 13.8 GB and print nothing.

**What remains, by design**:
- **Two reads for markdown, and for csv under `--skip-empty`**: the column widths and the empty columns are facts about every row, so the window is folded once (O(columns) memory) and streamed a second time. Under `--stream` that is two passes over the worksheet — the shared-string table and the styles are parsed once and shared. Prefer csv or json for a whole-sheet dump.
- **`--json` streams too**: a JSON document is spliced into `data` element by element, and a csv or markdown table's `data.text` is escaped line by line as `ujson` escapes one string — nothing is gathered, whatever the window.
- **Nothing is written before the first row has been read**, so a source that fails before it has one (the shared-string table over `--max-size`, a worksheet the parser rejects at once) fails as every other run does — the diagnostics on stderr, the `ok: false` envelope under `--json`. **A failure after the first byte** (a worksheet rejected mid-sheet, past the 1,024-row chunk the reader delivers first) stops the output where it is and is reported on stderr with exit 3; under `--json` the envelope on stdout is left unterminated — the exit code and stderr carry the failure, and a consumer that parses stdout sees the truncation as a parse failure, never as a result.
- **A reader that closes stdout** (`xl … | head`) ends the run quietly with exit 0, as a tool killed by SIGPIPE would; a stdout that fails for another reason (no space left, an I/O error on the file it is redirected to) is `IO_WRITE`, exit 3 — the streamed bytes go through a stream of xl's own on the descriptor, so the two are told apart (a `PrintStream` would have left one sticky flag).
- `--stream cell` shares the table with `view` (#640), and every verb's `--stream` answer is published as `stream` in `xl schema --json` (#638).

---

## Roadmap to 100% Feature Parity

### Phase 4 Continuation ✅ (Complete)
**Focus**: Complete OOXML coverage for common use cases

- [x] Style application end-to-end ✅
- [x] DateTime serialization ✅
- [x] Merged cells XML ✅
- [x] Column/row properties XML ✅

**Result**: Fully functional spreadsheet library with formatting

---

### Phase 6: Codecs & Named Tuples (Priority 2)
**Effort**: 2-3 weeks
**Focus**: Ergonomic data binding

See: [plan/roadmap.md](plan/roadmap.md)

- [ ] Type-class derivation (7-10 days)
- [ ] Header row binding (3-4 days)
- [ ] Tuple/case class codecs (5-6 days)

**Result**: `Stream[F, Person]` ↔ XLSX with zero boilerplate

---

### Phase 7: Advanced Macros (Priority 3)
**Effort**: 1-2 weeks
**Focus**: Enhanced compile-time DSL

See: [plan/roadmap.md](plan/roadmap.md)

- [ ] Path macro for named references (3-4 days)
- [ ] Style literal (2-3 days)
- [ ] Formula macro with type checking (5-7 days)

**Result**: Best-in-class developer experience

---

### Phase 8: Drawings ✅ SHIPPED (0.12.0, #221)
**Focus**: Images and shapes

Embedded pictures are modeled, authored, and round-tripped (`Sheet.addImage`/`pictures`/`removeDrawing`, three anchor forms, 7-format classification, sha-deduped media); non-picture drawings (shapes, etc.) ride byte-preservation. See §13 below and [plan/roadmap.md](plan/roadmap.md) (#221). Shape *authoring* remains future.

---

### Phase 9: Charts ✅ TYPED BAR/LINE/PIE SHIPPED (0.12.0, #222)
**Focus**: Chart generation

Typed bar/line/pie charts are modeled, authored (`Chart.bar`/`line`/`pie` + `Sheet.addChart`, CLI `chart add`), and round-tripped; Excel-authored and out-of-fence charts stay byte-preserved. See §12 below and [plan/roadmap.md](plan/roadmap.md) (#222). Scatter/area/combo/3D and chart styling remain future.

---

### Phase 10: Tables & Advanced Features (Priority 6)
**Focus**: Tables ✅ (shipped), conditional formatting ✅ (0.12.1, #136 — see §10), pivot tables ⏳ (still future)

See: [plan/roadmap.md](plan/roadmap.md)

---

### Phase 11: Security & Safety ✅ (WI-30 Complete)
**Status**: Production ready (2025-12-07)
**Focus**: Security hardening

See: [plan/roadmap.md](plan/roadmap.md)

**Completed** (WI-30):
- ✅ ZIP bomb detection (`ReaderConfig` with compression ratio, size, entry count limits)
- ✅ XXE prevention (secure XML parser factory with disabled external entities)
- ✅ Formula injection guards (`CellValue.escape()`, `WriterConfig.secure`)
- ✅ Resource limits (`maxCellCount`, `maxStringLength`, `maxUncompressedSize`)

**Future work**:
- Path traversal in ZIP (currently validated but could add explicit guards)
- Fuzzing and security audit (recommended before 1.0)

---

## Feature Comparison: XL vs Apache POI

| Feature | XL Today | POI | Notes |
|---------|----------|-----|-------|
| **Core I/O** | ✅ | ✅ | XL: Pure, POI: Imperative |
| **Streaming Write** | ✅ | ✅ | XL: 88k rows/s, POI: ~30k rows/s |
| **Streaming Read** | ✅ | ✅ | XL: 55k rows/s, POI: ~40k rows/s |
| **Multi-sheet** | ✅ | ✅ | XL: Arbitrary, POI: Sequential |
| **Styles** | ✅ | ✅ | XL: Full in-memory; streaming uses minimal default styles |
| **Formulas (eval)** | ✅ | ✅ | XL: 108 functions, dependency graph, cycle detection |
| **Tables** | ✅ | ✅ | XL: Full table support with AutoFilter, structured refs |
| **Charts** | ⚠️ | ✅ | XL: typed bar/line/pie (scoped, §12); POI: full |
| **Drawings** | ⚠️ | ✅ | XL: embedded pictures (scoped, §13); POI: images/shapes |
| **Memory (100k rows)** | ✅ 50MB | ❌ 800MB | XL: 16x better |
| **Type Safety** | ✅ | ❌ | XL: Compile-time, POI: Runtime |
| **Purity** | ✅ | ❌ | XL: Pure, POI: Mutable |
| **Determinism** | ✅ | ❌ | XL: Stable diffs, POI: Non-deterministic |
| **Security** | ✅ | ⚠️ | XL: ZIP bomb, XXE, formula injection protection |

**Verdict**: XL is production-ready for data-heavy use cases (streaming, ETL) and now authors typed charts + embedded pictures (scoped — see §12/§13). POI still leads for advanced chart types, shapes, and pivot tables.

---

## Performance Benchmarks: XL vs Apache POI

*See [design/performance-investigation.md](design/performance-investigation.md) for full analysis.*

> ⚠️ **Benchmarks below were captured on an earlier release and have not been re-validated for 0.12.x — treat as indicative.** (0.12.1 additionally made codec put paths ~2.4x faster, #297.)

### Summary (Apple Silicon, JDK 21)

| Operation | 1k rows | 10k rows | 100k rows |
|-----------|---------|----------|-----------|
| **In-Memory Read** | ✅ XL +21% | ✅ XL +3% | ❌ POI +11% |
| **Streaming Read** | ✅ XL +37% | ✅ XL +2% | ❌ POI +22% |
| **Write (SaxStax)** | ✅ ~tied | ✅ XL +36% | ✅ XL +39% |

**Key Findings**:
- XL wins 5 out of 9 benchmarks, including ALL writes
- XL dominates typical workloads (<10k rows) across all operations
- 100k read gap (11-22%) is the cost of functional abstractions
- Write performance is excellent due to DirectSaxEmitter + SaxStax backend

### Root Cause: 100k Read Gap

**File**: `xl-cats-effect/src/com/tjclp/xl/io/SaxStreamingReader.scala:44`

SAX parsing is inherently synchronous - the `parser.parse()` call blocks until the entire document is parsed, then materializes all rows to a Vector before streaming begins. This adds ~15-20% overhead at scale.

**Proposed Solutions** (deferred to future work):
1. **Threaded SAX Reader**: Run parser on separate fiber with queue-based row transfer
2. **Lazy SharedStrings**: Parse SST entries on-demand during worksheet streaming

**Recommendation**: Accept current performance for v1.0. The typical workload (<10k rows) is faster across the board.

---

## Frequently Asked Questions

### Q: Can I use XL in production today?

**Yes, if your use case is**:
- Large dataset export (100k+ rows)
- ETL pipelines (streaming read/write, constant memory)
- Data generation (reports, analytics)
- Multi-sheet workbooks
- Core cell types and rich text
- Styling in in-memory workflows (full styles supported)
- Formula evaluation (108 functions, dependency graph, cycle detection)
- Excel Tables (structured data with AutoFilter, headers, styling)
- Performance-critical workloads (benchmarked vs POI)

**No/Not yet, if you need**:
- Advanced chart types (scatter/area/combo/3D), shapes, or chart styling — typed bar/line/pie charts + embedded pictures **do** ship (scoped, §12/§13)
- Pivot tables (planned), or data-validation authoring beyond list dropdowns (list dropdowns shipped in 0.13.0, #375)
- Excel macros (not planned to execute; preservation planned)

---

### Q: What's the maximum file size XL can handle?

**Streaming API**: Unlimited
- Tested: 100k rows (completes in ~3s)
- Projected: 1M rows (~30s)
- Memory: O(1) constant (~50-100MB regardless of size)
- CLI: every `--stream` read is O(1), `view --limit 0` included since 0.22.0 — its rows are written as the reader produces them (§30, #635)

**In-Memory API**: ~500k rows before OOM (8GB heap)

---

### Q: How does XL compare to other Scala Excel libraries?

**poi-scala**: Wrapper around POI (inherits memory issues)
**excel4s**: Based on POI (same limitations)
**xlsx-parser**: Read-only, not feature-complete

**XL Advantages**:
- Pure functional (no mutation)
- True streaming (constant memory)
- Type-safe (compile-time validation)
- Law-governed (property-tested)
- Deterministic (stable output)

---

### Q: How should I choose between streaming and in-memory?

- **Need full styles/metadata or random access**: use in-memory read/write (`ExcelIO`).
- **Need constant memory and sequential processing**: use streaming (`readStream`, `writeStream`); styles are minimal and strings are inline.

---

### Q: How complete is formula evaluation?

**Status**: ✅ Production Ready (as of WI-07/08/09)

**What's implemented**:
- 108 built-in functions (SUM, SUMIF, COUNTIF, XLOOKUP, HLOOKUP, INDEX, MATCH, OFFSET, INDIRECT, XIRR, XNPV, dynamic arrays, etc.)
- Full dependency graph with cycle detection
- Safe evaluation with `Workbook(sheet).recalculate()` (cycles reported per cell)
- Type coercion and error handling

**What's planned for future**:
- Extended function library (300+ Excel functions)
- Array formulas
- Structured references (Table[@Column])

**For most use cases**, the current implementation is sufficient. Let Excel recalculate for unsupported functions.

---

## Migration Path from Limitations

### If you hit a limitation today:

1. **Need advanced charts/shapes**: XL authors typed bar/line/pie charts + embedded pictures (#222, #221; scoped — see §12/§13) and preserves everything else through edits; reach for POI only for chart types XL doesn't model yet (scatter/area/combo/3D, shapes)
2. **Unsupported formula function**: Store the formula as a string and let Excel recalculate on open (XL evaluates the 108 built-ins)
3. **Streaming update of one sheet in a huge workbook**: Use the in-memory read → modify → write path (surgical modification preserves untouched parts)

---

## Contributing

Want to help implement these features? See:
- [docs/plan/roadmap.md](plan/roadmap.md) - Full implementation plan
- [CLAUDE.md](../CLAUDE.md) - Contribution guidelines
- [GitHub Issues](https://github.com/TJC-LP/xl/issues) - Per-feature tracking

---

## Summary

**XL Today**: Best-in-class for streaming large datasets with type safety and purity

**XL Tomorrow** (P4-P11): Feature parity with POI while maintaining performance advantages

**XL Vision**: The definitive pure functional Excel library for Scala 3

---

*Last updated 2026-06-15 (0.12.2 doc-truth pass: refreshed fixed/open status against the 0.12.0 "Visual" (charts/drawings), 0.12.1 "Clean Sweep" (conditional formatting), and 0.12.2 "Interop" releases; the earlier 0.11.0 pass is tracked under GH-272).*


### Computed range arguments — GH-723

Range-typed function slots accept direct OFFSET, INDIRECT, INDEX, XLOOKUP and computed `:`
reference expressions through `RangeLocation.Computed`. The result must be a single reference;
a scalar fallback is `#VALUE!`, while a reference error retains its code. Computed slots use
conservative dynamic scheduling. General array arguments (`SMALL(IF(...),k)`, `MATCH(...,ROW(...))`)
and reference selectors in range slots (`IF`, `CHOOSE`, `SWITCH`) remain outside this contribution.
The appended public enum case preserves existing ordinals; downstream exhaustive matches need
an additional branch. No new desktop Excel or LibreOffice execution was performed for this slice.

### CELL with no reference — GH-1143

`CELL(info)` with the reference omitted reports on the formula's own cell in xl: `=CELL("row")` in
`B7` is 7 and `=CELL("address")` is `$B$7`. Desktop Excel reports on the workbook's active cell
instead — the cell stored in the active sheet's `<selection>`, or `A1` when the sheet stores none —
and gives the same answer for every formula on every sheet: in a book whose active cell is `A1`,
`=CELL("row")` in `B7` is 1 and `=CELL("address")` is `$A$1`. When that active cell is on another
sheet, Excel's `"address"` is qualified (`'[Book.xlsx]Data'!$A$1`). The two agree only when the
formula sits in the active cell. xl's sheet view models no selection or active cell (only the
workbook's active tab), so it cannot read or reproduce Excel's rule; pass an explicit reference
(`CELL("row", B7)`) when the answer must match Excel. Measured on Excel for Mac 16.115.3, not on
Windows. Excel also refuses to open a file that stores `CELL` with a value or empty argument as its
reference (GH-1103); `putf` and batch `putf` refuse to author it.
