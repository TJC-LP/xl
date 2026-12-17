# XL Scripting API Reference

Start with `import com.tjclp.xl.scripting.{*, given}`. Additional imports are shown where needed.

## Key Types

| Type | Description |
|------|-------------|
| `ARef` | Cell reference (opaque, 64-bit packed). `ref"A1"` |
| `CellRange` | Inclusive rectangular range, auto-normalized. `ref"A1:B10"` |
| `RefType` | Cell \| Range \| QualifiedCell \| QualifiedRange — what runtime `ref"$s"` parses to |
| `SheetName` | Validated sheet name (≤31 chars, no `:\/?*[]`). `SheetName("Q1")` → `Either` |
| `Cell` | `(ref, value, styleId, hyperlink)` — `hyperlink: Option[Hyperlink]` (not a `String`: `Cell(ref, v, None, Some("text"))` does not compile); set with `cell.withHyperlink("https://…")`, read with `cell.hyperlink.map(_.target)` |
| `Hyperlink` | opaque link target: `Hyperlink("https://…")`, `.target: String` |
| `CellValue` | enum: `Text`, `Number(BigDecimal)`, `Bool`, `DateTime`, `Formula(expr, cached, kind)`, `RichText`, `Error`, `Empty` |
| `Sheet` | Immutable sheet: `cells: CellStore`, name, merges, comments, col/row properties |
| `Workbook` | `sheets: Vector[Sheet]` + metadata |
| `Patch` | Composable change set (monoid): `Put`, `SetCellStyle`, `SetRangeStyle`, `Merge`, `MergeBorder`, `SetComment`, `SetConditionalFormat`, `Remove`, `Batch`, ... |
| `CellStyle` | font, fill, border, numFmt, alignment (incl. `textRotation`) and cell protection |
| `SheetView` | display settings including `showGridLines`, `zoomScale` and `tabSelected` — see Sheet View & Print Setup |
| `PageSetup` | print settings: scale, orientation, fit, header/footer, margins, print area, repeat rows |
| `DataValidation` | `.Rules(ranges, kind, allowBlank, showDropdown)` \| `.Preserved` — list dropdowns via `DataValidation.list`/`listOf` |
| `CalcPr` | workbook `<calcPr>`: `(iterativeCalculation, maxIterations, maxChange, calcMode, fullCalcOnLoad, calcId)` — iterative-calc + calculation-mode authoring; `CalcMode.Manual/Auto/AutoNoTable` (0.14.0) |
| `IterativeCalc` | `(maxIter, maxChange)` — opt-in bounded circular recalc; `fromCalcPr` bridges a file's `CalcPr` |
| `NumFmt` | `General`, `Currency`, `Percent`, `Date`, `DateTime`, `Decimal`, custom |
| `Formatted` | `(value: CellValue, numFmt: NumFmt)` — value + display format pair |
| `XLResult[A]` | `Either[XLError, A]` — every fallible operation |
| `XLError` | Structured error enum (`SheetNotFound`, `InvalidCellRef`, `FormulaError`, ...) with `.message`; 0.22.0 adds `InvalidArgument(op, reason)` (`INVALID_ARGUMENT` — every workbook-free `Edit.validate` refusal, #617) and `NameNotFound(name, available)` (`NAME_NOT_FOUND`, with `did you mean` candidates like `SheetNotFound`, #626) |
| `RecalcResult` | `(workbook, evaluated, errors)` from `wb.recalculate()` |
| `RowCodec[A]` | one record ↔ one row of cells: `fields` (field names, column order — what errors carry), `headers` (the header row: the field names unless `@header("Rev ($M)")` on the field or `withHeaders(Map("rev" -> "Rev ($M)"))` renamed one, #614), `read(cells)`, `write(a)`; `final case class Order(...) derives RowCodec` (0.21.0). `withHeaders` is `XLResult[RowCodec[A]]` — an unknown field, a blank header, or two headers `columnOf` cannot tell apart (`RowCodec.headerKey`: case, whitespace, `_`, `-` ignored — `REV`/`rev`, `Unit Price`/`unit_price`) is `InvalidArgument`; as a given spell it `RowCodec.derived[Order].withHeaders(…)`, never `RowCodec[Order].withHeaders(…)` (summons itself) |
| `@header(name)` | annotation on a record field: its header text when the sheet's header is not an identifier (`@header("Portfolio Co.") portfolioCo: String`); a non-blank string literal, distinct per record under `RowCodec.headerKey` (the case/whitespace/`_`/`-`-insensitive key `columnOf` matches by, so `@header("Unit Price")` beside a field `unit_price` collides) — both compile errors (#614) |
| `RowCodecError` | `Field(row, column, field, cause)` \| `Missing(row, column, field)` \| `HeaderNotFound(header, headerRow, available)` \| `Width(expected, actual)` — `.message`, `.toXLError` (0.21.0) |
| `RowsPlaced` | `(sheet, headerRange: Option[CellRange], dataRange: Option[CellRange])` + `range: Option[CellRange]` (header ∪ data; `None` only when nothing was written) and `count` — what `putRows`/`putRowsWithHeader`/`putTable` return (0.21.0) |
| `CellEvalError` | `(sheet, ref, error)` with `.render` → `"Sales!B2: ..."` |
| `TExpr[A]` | typed formula AST from `FormulaParser.parse`. **Breaking in 0.21.0** ([#612](https://github.com/TJC-LP/xl/issues/612)): `RangeRef`/`SheetRange`/`ExternalRange` and `RangeLocation.Local`/`CrossSheet`/`External` gained a trailing `form: RangeForm = RangeForm.Cells` field (a positional match on any of the six needs one more `_`), and `TExpr.ErrorLit(err)` / `RangeLocation.Error(err)` are new arms an exhaustive match must add — error literals (`#REF!`, `#N/A`, `#DIV/0!`, …) parse to them and print back verbatim. Constructor calls are source-compatible; a downstream artifact compiled against ≤0.20.0 must be rebuilt. **Breaking in 0.24.0** ([#694](https://github.com/TJC-LP/xl/issues/694)): `ErrorLit(error, qualifier)` / `RangeLocation.Error(error, qualifier)` carry the sheet qualifier of Excel's `Sheet1!#REF!` (match `ErrorLit(e, _)`); `RangeLocation.Binding(name)` is a new case, a LET name in a range slot ([#710](https://github.com/TJC-LP/xl/issues/710)); `TExpr.xlookup` is `TExpr[ArrayResult]` (XLOOKUP returns a reference, [#713](https://github.com/TJC-LP/xl/issues/713)) |
| `RangeForm` | `Cells` (`A1:B2`) \| `Columns` (`A:A`, `$A:C`) \| `Rows` (`1:1`, `$3:$10`) \| `Cell` (`C1` in a range slot) — the whole-column / whole-row marker on range nodes, so `A:A` prints as `A:A` (not `$A1:$A1048576`) and a drag moves it only along its axis; exported beside `TExpr` (0.21.0). **Breaking in 0.22.0** ([#631](https://github.com/TJC-LP/xl/issues/631)): `Cell` is a fourth case — `SUMIF(A1:A10, ">0", C1)` parses, prints back as `C1` and drags as the cell it is; an exhaustive `match` over `RangeForm` needs the arm |
| `CellError` | the Excel error values a cell can hold or a formula can name: `Div0`, `NA`, `Name`, `Null`, `Num`, `Ref`, `Value`. **Breaking in 0.22.0** ([#630](https://github.com/TJC-LP/xl/issues/630)): seven modern cases — `Spill`, `Calc`, `Field`, `Connect`, `Blocked`, `Unknown`, `GettingData` — parse (case-insensitively, `CellError.parse`), print, evaluate and round-trip, so an Excel 365 book with a `#SPILL!` cell opens; an exhaustive `match` over `CellError` needs the arms. `error.errorTypeNumber` is `ERROR.TYPE`'s number |
| `Edit` | enum, 49 cases — the batch/CLI operation vocabulary as values (`Put`, `DragFormula`, `Fill`, `Copy`, `Sort`, `Clear`, `Style`, `Merge`, `InsertRows`, `AddSheet`, `RenameSheet`, …); `Edit.FillDir` / `Edit.SortDir` / `Edit.SortMode` / `Edit.SortKeySpec` nest in the companion (0.21.0) — see Edit algebra |
| `Loc` / `Area` | `(sheet: Option[SheetName], ref: ARef)` / `(sheet, range: CellRange)` — an edit's target; `None` = the scope's default sheet; `Loc.parse("'Q1 Data'!B7")` / `Area.parse("A1:B2")`; `Area.cell(loc)` (0.21.0) |
| `RowSpan` / `ColSpan` | inclusive, normalized `10:20` / `E:H`; `RowSpan.parse` / `ColSpan.parse` refuse the other axis; `.rows` / `.columns`, `.size`, `.render` (0.21.0) |
| `EditScope` | `(defaultSheet: Option[SheetName])` — `EditScope.none`, `EditScope.of(sheet)`, `scope.after(edit)`; the prelude's name for `ops.Scope` (0.21.0) |
| `FormatHint` | `Inferred(fmt)` (a codec's hint: fills a General format only) \| `Explicit(fmt)` (replaces the number format) (0.21.0) |
| `StyleOverlay` | partial style, every field `Option`; `++` right-biased with `StyleOverlay.empty` as identity; `.of(style)` / `.ofBorder(border)` / `.applyTo(style)`; paired with `StyleMode.Merge` \| `Replace` (0.21.0) |
| `ClearWhat` | `(contents, styles, comments)` — `ClearWhat.contents` / `.styles` / `.comments` / `.all` (0.21.0) |
| `Applied` / `Planned` | `Edit.applyAll`'s result `(workbook, planned, scope)` + `touchedBySheet`, `structural`; one `Planned(index, edit, sheet, touched)` per edit (0.21.0) |
| `EditSchema` / `EditSpec` | the algebra's own metadata: one `EditSpec(name, aliases, batchOp, cliVerb, fields, …)` per `Edit` case (49) — `EditSchema.all`, `find("putf")`, `nameOf(edit)`; the shape of the batch schema, but `xl batch --schema` prints xl-cli's `OpRegistry`, a subset (0.21.0) |
| `FormulaSupport` | the parser seam the formula-aware edits need; the prelude's `given` is xl-evaluator's, `FormulaSupport.textOnly` refuses drags/structural/rename with `UnsupportedCapability` (0.21.0) |
| `DisplayWrapper` | `(formatted: String)` with `toString = formatted` — what `sheet.displayCell` returns and what `excel""`/`s""` interpolation renders |

### Upgrading scripts to 0.29.0

- A full `wb.recalculate()` keeps saved results of unsupported functions. Dependents read
  those values, which may be stale. Calls without a cache and syntax errors still fail.
  After an edit that reaches an unsupported function, only add-ins get this fallback.
- `SheetRenamer.rename` can now update both references in `=MYADDIN(Data!A1:Data!B2)`
  without changing the rest of the text. A 3-D reference or malformed dependent can still
  cause a refusal.

Recompile clients that depend on evaluator internals or match formula and style records.

- Match `EvalError.EvalFailed(reason, context, cycle)`. The third field is an
  `Option[EvalError.CycleKind]` (`Reentry`, `CellDepth`, `SpillDepth` or `DefinedName`).
  Constructors still default the marker to `None`. Equality includes it.
- Build dependency graphs with `QualifiedGraph.of(wb)`. The public constructor, `copy` and
  pattern extractor are gone. Use `declaredPrecedentsOf` when a range should count as one
  reference. Reading `dependencies` or `rangeCells` can expand many large ranges.
- `TExpr.Aggregate(id, TExpr.RangeLocation.Computed(expr))` now resolves the computed
  reference before aggregating its cells.
- In a `Patch.Batch`, XL applies runs of four or more consecutive `Patch.Put` operations
  in one cell-store rebuild, preserving their order.
- Match `CellValue.Formula(expr, cached, kind)` and handle `FormulaKind.OpaqueBinary` for
  unsupported XLSB formula tokens. Prefer named fields over positional patterns for
  `Sheet`, `CellStyle`, `WorkbookMetadata` and `SourceContext`, which gained fields.
- Handle `SourceContent.Xlsb` when matching on workbook sources. Use `content.physical`
  to get `OnDisk` or `InMemory` for either file format.
- The `TExpr.npv`, `TExpr.irr`, `TExpr.xnpv` and `TExpr.xirr` builders keep their signatures.
  Code matching raw calls in `com.tjclp.xl.formula.functions` should use `ArgSpec.ValuesArg`
  for the range or array arguments of `IrrArgs`, `XnpvArgs` and `XirrArgs` (either `Range` or `Constant`).
  `FunctionSpecs.NpvArgs` now carries the rate, one `ArgSpec.NpvValue` and a list of further
  values. Each is `Flows` or `Direct`. Errors in referenced cells or array constants propagate.

## Compile-Time Literals (macros)

Invalid literals **fail compilation**. Runtime-interpolated forms return `Either[XLError, _]`.

| Literal | Result | Example |
|---------|--------|---------|
| `ref"A1"` | `ARef` | `ref"XFD1048576"` |
| `ref"A1:B10"` | `CellRange` | `ref"A:A"` rejected at compile time if malformed |
| `ref"A$i"` / `ref"$s"` | `Either[XLError, RefType]` | runtime validation |
| `fx"=SUM(A1:B10)"` | `CellValue.Formula("SUM(A1:B10)")` | parens/syntax checked; stores the bare expression — `CellValue.canonicalFormulaText`: trim, one leading `=` off, trim (0.23.0: the same rule at every entry, `putf` included) — display adds the `=` back; `fx""`, `fx"="`, `fx"   "` fail to compile |
| `fx"=B$i*2"` | `Either[XLError, CellValue]` | runtime validation |
| `money"$$1,234.56"` | `Formatted(Number, Currency)` | `$$` escapes `$` |
| `percent"45.5%"` | `Formatted(Number(0.455), Percent)` | stored as fraction |
| `date"2025-01-15"` | `Formatted(DateTime, Date)` | ISO format |
| `accounting"($$1,234)"` | `Formatted(Number(-1234), Currency)` | parens = negative |
| `col"A"` / `col(0)` | `Column` | |

## ARef / CellRange / Column / Row

```scala
ref"B3".toA1                 // "B3"
ref"B3".col / ref"B3".row    // Column / Row
ref"B3".shift(1, 2)          // D5 (colOffset, rowOffset) — unchecked bounds
ref"B3".down(2)              // B5   (also up/right/left, default n=1)
ref"B3".col.toLetter         // "B"
ref"B3".col.index0           // 1    (also index1)
ref"A1:B10".cells            // Iterator[ARef], row-major
ref"A1:B10".width / .height / .size
ARef.parse("C3")             // Either[String, ARef]
ARef.from0(colIdx, rowIdx)   // 0-based construction
Column.parse("D")            // Either[String, Column] — runtime column letter (0.13.0; "D1" tolerated)
RefType.parse("Sales!C2:E9").map(_.col)  // Right(C) — runtime ref's (starting) column (0.13.0)
"C3".asCell                  // XLResult[ARef]   (String helpers; also .asRange, .asSheetName)
```

## Sheet Operations

| Method | Returns | Notes |
|--------|---------|-------|
| `Sheet("Name")` | `Sheet` (literal) / `XLResult[Sheet]` (runtime string) | literal validated at compile time; the specialization is invisible at the call site — prefer `Sheet.named` for runtime names ([#420](https://github.com/TJC-LP/xl/issues/420)) |
| `Sheet.named(name)` | `XLResult[Sheet]` | THE dynamic-name factory (0.17.0): same validation as `Sheet(name)`, result type spelled in the signature — `Sheet.named(nm).map(_.put(ref"A1", 1))` |
| `sheet.put(ref"A1", value)` | `Sheet` | value: String, Int, Long, Double, BigDecimal, Boolean, LocalDate, LocalDateTime, RichText, CellValue, Formatted |
| `sheet.put(ref"A1", value, style)` | `Sheet` | put with inline style |
| `sheet.put("A1", value)` | `Sheet` (literal) / `XLResult[Sheet]` (runtime string) | |
| `sheet.put(patch)` | `Sheet` | apply a composed Patch |
| `sheet.style(ref"A1:D1", style)` | `Sheet` | merges into existing style |
| `sheet.cell("A1")` / `sheet.range("A1:B3")` | `Option[Cell]` / `Iterable[Cell]` | safe lookups |
| `sheet.cells` | `CellStore` | persistent cell store (since #891, not a `Map`): `get(ref)`, `contains`, `size`, `iterator` (cells, row-major), `refs`, `inRange(range)`, `usedRange`; build with `CellStore.of(cells*)` / `CellStore.from(cells)` / `CellStore.empty`, edit with `updated(cell)` / `removed(ref)` / `putAll(cells)` |
| `sheet.readTyped[A](ref)` | `Either[CodecError, Option[A]]` | distinguish mismatch from empty; since 0.20.0 (GH-477) a formula cell decodes as its cached value and only an uncached formula is a `TypeMismatch`; on ≤0.19.3 every formula cell is a `TypeMismatch` |
| `sheet.readTypedOr[A](ref, default)` | `A` | total; 0.20.0: cached formula → its value, uncached → default (≤0.19.3: any formula → default) |
| `sheet.readTypedOpt[A](ref)` | `Option[A]` | total, flat; 0.20.0: cached formula → `Some`, uncached → `None` (≤0.19.3: any formula → `None`) |
| `sheet.readTypedStrict[A](ref)` | `Either[CodecError, Option[A]]` | 0.20.0: like `readTyped`, but ANY formula cell is `Left(TypeMismatch(expected, formula))`, cached or not (GH-477) |
| `sheet.readRows[A](range)` | `Either[RowCodecError, Vector[A]]` | one record per row of `range`, positional (`fields(i)` ↔ column i); range width must equal the record's, else `Width`; a blank row is `Missing` unless every field is `Option` (0.21.0, needs `RowCodec[A]`) |
| `sheet.readRowsByHeader[A](headerRow)` | `Either[RowCodecError, Vector[A]]` | each field's `RowCodec.headers` entry (its name, or its `@header`/`withHeaders` text) matched to header text via `columnOf` (exact, then case/space/`_`/`-`-insensitive), any column order, extra columns ignored; reads the contiguous block under the header, stops at the first blank row (0.21.0; renamed headers #614) |
| `sheet.columnHeaders(row)` | `Vector[(Column, String)]` | header texts in `row`, left to right, verbatim (numbers/rich text as text; blanks skipped) (0.21.0) |
| `sheet.columnOf(header, headerRow)` | `Option[Column]` | the column headed `header`: exact match, else case/whitespace/`_`/`-`-insensitive, leftmost wins (0.21.0); punctuation is never dropped — `Rev ($M)` is reached by `"Rev ($M)"` or `"rev ($m)"`, not by `"rev"` (hence `@header`, #614) |
| `sheet.putRows(at, records)` | `XLResult[RowsPlaced]` | one row per record from `at`, no header; `None` fields stay empty; codec formats register like `put`; only the records' cells are written (clear a longer old block first); `OutOfBounds` past XFD/1048576 (0.21.0) |
| `sheet.putRowsWithHeader(at, records)` | `XLResult[RowsPlaced]` | `RowCodec.headers` (field names, or their `@header`/`withHeaders` text) as a header row at `at`, records below (0.21.0) |
| `sheet.putTable(at, records, name)` | `XLResult[RowsPlaced]` | `putRowsWithHeader` + an Excel table named after `name`, its columns after `RowCodec.headers`; `name` = display name, letters/digits/`_`, unique on the sheet; no records → header + one blank data row (0.21.0) |
| `TableSpec.create(name, displayName, range, columns: Vector[TableColumn], showTotalsRow = …)` / `TableColumn(id, name, totalsRowLabel = None, totalsRowFunction = None)` / `TotalsRowFunction.{Sum, Min, Max, Average, Count, CountNums, StdDev, Var, Custom(formula)}` | `XLResult[TableSpec]` | 0.23.0: a totals row survives a write (`totalsRowCount`, per-column label/function, autoFilter over header + data rows, as Excel writes it); column names must be unique case-insensitively (`Rev`/`rev` is `InvalidTableColumns`), and `putTable` enables the autoFilter ([#595](https://github.com/TJC-LP/xl/issues/595)) |
| `sheet.comment(ref, Comment.plainText("note", Some("author")))` | `Sheet` | |
| `sheet.put(sheet(ref).withHyperlink("https://example.com"))` | `Sheet` | Cell hyperlink (`"#Sheet1!A1"` or `"Sheet1!A1"` for an internal link); `clearHyperlink` removes it; `sheet(ref).hyperlink.map(_.target)` reads it |
| `sheet.setHyperlink(range, Hyperlink("https://…"))` / `sheet.removeHyperlinks(range)` / `sheet.hyperlinkAt(ref)` | `Sheet` / `Sheet` / `Option[Hyperlink]` | 0.28.0 ([#931](https://github.com/TJC-LP/xl/issues/931), [#932](https://github.com/TJC-LP/xl/issues/932)): a link over a range, written as one `<hyperlink ref="A1:A5">` (`Sheet.rangeHyperlinks: RangeHyperlinks`, an immutable indexed value: `toVector`, `at(ref)`, `RangeHyperlinks.from(…)`), as Excel writes a link applied to a selection. `hyperlinkAt` and `sheet(ref).hyperlink` report it for every covered cell without its own link (a cell's own link wins). Removing part of a range splits it, as Excel does; `put` of a cell whose `hyperlink` is `None` does NOT remove a range link: use `removeHyperlinks` |
| `sheet.toHtml(ref"A1:B10")` | `String` | inline-CSS HTML table (conditional formatting NOT painted: pass an overlay) |
| `sheet.conditionalFormatOverlay(range)` | `CfOverlay` | the sheet's conditional formatting evaluated over `range` as Excel paints it: cell-value, formula, text, top/bottom N, colour scales, 2007 data bars; precedence and Stop If True honoured; no workbook (no cross-sheet refs), system clock ([#497](https://github.com/TJC-LP/xl/issues/497)) |
| `sheet.toSvg(range, overlay)` / `sheet.toHtml(range, overlay)` | `String` | the render with the overlay painted (fills, fonts, strike, borders, number formats, data bars); the full forms take every option: `toSvg(range, includeStyles, theme, showLabels, showGridlines, overlay)`, `toHtml(range, includeStyles, includeComments, theme, applyPrintScale, showLabels, overlay)`; `CfOverlay.empty` renders byte-identically to the CF-blind call (#497) |
| `sheet.evaluateConditionalFormats(range, Some(wb), clock)` | `CfEvaluation` | `.overlay` plus `.unevaluated: Vector[CfUnevaluated]` — each rule intersecting `range` that was not painted (icon sets, above average, duplicate/unique, x14 data bars, failing formulas) or painted only where it evaluated (a formula failing for some cells: `FailedAt(cell, message, evaluatedElsewhere = true)`), with `priority`, `kind`, `ranges`, `message`. Excel's blanks/errors/dates-occurring rules paint once lifted: `sheet.copy(conditionalFormats = com.tjclp.xl.ooxml.worksheet.CfRenderLift.lift(sheet.conditionalFormats))` — render-only, never write the lifted sheet (#497). `Dxf.orElse` composes differential formats (a monoid: `higher.orElse(lower)`, the higher-precedence rule wins each conflicting property) and `dxf.applyTo(style)` lays one over a `CellStyle` |
| `sheet.usedRange` | `Option[CellRange]` | |
| `sheet.withViewSettings(view)` | `Sheet` | gridlines/zoom/tabSelected — see Sheet View & Print Setup |
| `sheet.withPageSetup(setup)` | `Sheet` | print settings — see Sheet View & Print Setup |
| `sheet.freezeAt(ref"A3")` | `Sheet` | freeze rows above + cols left; `freezeAt(anchor, scrolledTo)` sets the pane scroll target (0.13.0) |
| `sheet.withTabColor(color)` | `Sheet` | sheet tab color (rgb or theme; 0.13.0). `unfreeze` removes freeze panes |
| `sheet.withDataValidation(range, DataValidation.list("\"Yes,No\""))` | `Sheet` | list dropdown (0.13.0); also `DataValidation.listOf("Yes", "No")` and a `Vector[CellRange]` overload |
| `sheet.collapseRows(first: Row, last: Row)` / `collapseRows(rows: RowSpan)` | `Sheet` | 0.21.0 ([#465](https://github.com/TJC-LP/xl/issues/465)): hide the member rows AND mark the row after the span `collapsed` (Excel's "+" button) — the same fold as `groupRows(span, 1, collapsed = true)` / `group-rows --collapsed`; members without an outline level become a level-1 group, an existing level is kept; total (either order, no summary past the last row). Full-row spans are runtime strings: `sheet.collapseRows(orExit(RowSpan.parse("5:8")))` |
| `sheet.collapseRows(range: CellRange)` | `XLResult[Sheet]` | 0.21.0: full-row ranges only (`"5:8".asRange`); a column range or cell range is `InvalidReference`, never projected onto the row axis |
| `sheet.collapseCols(first: Column, last: Column)` / `collapseCols(cols: ColSpan)` / `collapseCols(range: CellRange): XLResult[Sheet]` | `Sheet` | 0.21.0: the column forms — `ColSpan.parse("E:H")` for a letter span (the `ref` macro takes `A1` / `A1:B2` shapes only; whole-row/column spans are runtime strings); the `CellRange` form takes full columns only |
| `sheet.expandRows(…)` / `sheet.expandCols(…)` | `Sheet` / `XLResult[Sheet]` | 0.21.0: the inverses — members unhidden, marker cleared, outline level kept; rows/columns without properties stay untouched (same overloads and axis rules) |
| `sheet.edit(edits: Edit*)` | `XLResult[Sheet]` | 0.21.0: the Edit algebra on one sheet (a one-sheet workbook under `EditScope.of(name)`), fail-fast and all-or-nothing; a target naming another sheet is `SheetNotFound`; a `RenameSheet` of this sheet is followed — see Edit algebra |

Codec types for `put`/`readTyped*`: String, Int, Long, Double, BigDecimal, Boolean, LocalDate (→ Date format), LocalDateTime (→ DateTime format), RichText.

### Records (0.21.0)

```scala
final case class Order(id: Int, customer: String, qty: Int, price: BigDecimal, note: Option[String])
  derives RowCodec                                        // fields = header names = column order

val placed = sheet.putRowsWithHeader(ref"A1", orders).unsafe // RowsPlaced(sheet, Some(A1:E1), Some(A2:E…))
placed.sheet.readRowsByHeader[Order](Row.from1(1))          // Either[RowCodecError, Vector[Order]]
placed.sheet.readRows[Order](ref"A2:E4")                    // positional, exact width
sheet.putTable(ref"A1", orders, "Orders")                   // + Excel table "Orders"

// Headers no identifier can spell (#614): @header per field, or withHeaders at runtime
final case class Deal(@header("Portfolio Co.") portfolioCo: String, @header("Rev ($M)") rev: BigDecimal, ebitda: Option[BigDecimal])
  derives RowCodec                                        // fields: portfolioCo, rev, ebitda; headers: Portfolio Co., Rev ($M), ebitda
given RowCodec[Deal] = orExit(RowCodec.derived[Deal].withHeaders(Map("ebitda" -> "EBITDA ($M)"))) // layers on @header; `derived`, not `RowCodec[Deal]`
sheet.readRowsByHeader[Deal](Row.from1(1))                  // binds Rev ($M) / EBITDA ($M) / Portfolio Co.; errors still say "rev"
```

Field types: the nine codec types and `Option` of each (an empty cell); any other type is a compile error until you add a `given CellCodec[T]`. `Option[T]` is `None` only for a cell that is absent or `CellValue.Empty`: a cell holding the empty string — SheetJS and some exporters write `<v></v>` text cells for "blank" — decodes as `Some("")` for `Option[String]` (and is a `TypeMismatch` for `Option[Int]`), because Excel itself distinguishes `""` from blank (`ISBLANK` is FALSE, `COUNTA` counts it). Normalise with `.filter(_.nonEmpty)` or clear such cells before reading (#617). Reads see cached formula values (GH-477). Errors name the cell: `RowCodecError.Field(row, column, "qty", TypeMismatch("Int", Text("three")))` → `.message` `C2 (qty): expected Int, got Text(three)`. Full rules: `docs/reference/scripting.md` → "Records".

Typed reads see through a formula's cached value (since 0.20.0; GH-477): `Formula(expr, Some(v), kind)` decodes exactly as a plain cell holding `v` would, whatever the `FormulaKind`; `Formula(expr, None, kind)` (authored, not yet recalculated) has nothing to read and is a `TypeMismatch` whose `actual` is the formula. Do not unwrap `CellValue.Formula(_, Some(v), _)` by hand — `cell.effectiveValue` (0.20.0) is the same rule when you do need a `CellValue`. `readTypedStrict` (0.20.0) is the escape hatch that rejects every formula cell. On ≤0.19.3 every formula cell is a `TypeMismatch` whatever its cache, and `effectiveValue`/`readTypedStrict` do not exist.

## Workbook Operations

| Method | Returns | Notes |
|--------|---------|-------|
| `Workbook(sheet1, sheet2)` | `Workbook` | |
| `Workbook("Name")` | `Workbook` (literal) | one named sheet |
| `Workbook.empty` | `Workbook` | contains default "Sheet1" |
| `wb.sheets` | `Vector[Sheet]` | |
| `wb("Sales")` / `wb(SheetName)` / `wb(0)` | `XLResult[Sheet]` | 0.22.0 ([#615](https://github.com/TJC-LP/xl/issues/615)): a miss is `SheetNotFound(name, available)` carrying every sheet name, so `orExit(wb("Sumary"))` prints `did you mean: Summary`; `update`/`remove`/`rename`/`setSheetState` carry the same |
| `wb.put(sheet)` | `Workbook` | add-or-replace by name, total |
| `wb.upsert("Name", f: Sheet => Sheet)` | `Workbook` (literal) / `XLResult` (runtime) | update-or-create, total |
| `wb.adopt(sheet, from = sourceWb)` | `XLResult[Workbook]` | 0.27.0 ([#526](https://github.com/TJC-LP/xl/issues/526)): add a sheet copied from another workbook, refusing what would break silently — external-reference ordinals, foreign source-backed sheets, tables/drawings/conditional formats/validations, name collisions ignoring case, differing default fonts or theme palettes. Today it accepts only source-free sheets (built in memory, not read from a file): a sheet read from a file is refused as `INVALID_WORKBOOK` ("source-backed sheet preservation requires package migration"), even with `from` set to the workbook it came from. It does not check that the sheet's formulas resolve in the destination. Raw `put` stays unchecked |
| `wb.update("Name", f)` | `XLResult[Workbook]` | fails if sheet absent |
| `wb.remove("Name")` | `XLResult[Workbook]` | can't remove last sheet |
| `wb.rename(old, new)` | `XLResult[Workbook]` | tab-only: does NOT rewrite `Sheet1!A1` in formulas — use `SheetRenamer.rename` |
| `SheetRenamer.rename(wb, from, to)` | `XLResult[Workbook]` | 0.20.0 ([#559](https://github.com/TJC-LP/xl/issues/559)): `wb.rename` plus the reference rewrite in every cell formula, defined name, CF and DV formula, caches preserved; `Left(FormulaError)` naming the first text that mentions `from` but cannot be parsed, workbook untouched |
| `SheetRenamer.renameLocated(wb, from, to)` | `Either[SheetRenamer.Refusal, Workbook]` | 0.21.0 ([#608](https://github.com/TJC-LP/xl/issues/608)): `rename` with WHERE it refused — `Refusal(site: Option[Site], error: XLError)`; `Site.Cell(sheet, ref)` \| `ConditionalFormat(sheet)` \| `DataValidation(sheet)` \| `Name(name)`, `site.describe` spells `Summary!I23`; `site` is `None` for `Workbook.rename`'s own `SheetNotFound`/`DuplicateSheet` |
| `wb.withCalcPr(CalcPr(iterativeCalculation = true, maxIterations = Some(100), maxChange = Some(BigDecimal("0.001"))))` | `Workbook` | author `<calcPr>` iterative calc (0.13.0); `wb.metadata.calcPr` reads it back |
| `wb.withDefinedName(name, refersTo)` / `wb.withDefinedName(name, refersTo, scope: SheetName)` | `Workbook` / `XLResult[Workbook]` | 0.23.0 ([#538](https://github.com/TJC-LP/xl/issues/538), [#462](https://github.com/TJC-LP/xl/issues/462)): define or REPLACE a workbook-global name / a sheet-local one (`Left(SheetNotFound)` for a missing sheet). Matching is case-insensitive like Excel — `withDefinedName("rate", …)` beside `RATE` replaces it. `_xlnm.Print_Area` / `_xlnm.Print_Titles` on a sheet sync with its `PageSetup.printArea` / `repeatRows`; the later edit wins |
| `wb.removeDefinedName(name)` / `wb.removeDefinedName(name, scope)` | `Workbook` / `XLResult[Workbook]` | 0.23.0: remove every name of that spelling (any case) at workbook scope / the sheet-local one; a scoped print name's removal clears the `PageSetup` field it was lifted into |
| `wb.metadata.definedNames` / `DefinedName(name, refersTo, localSheetId, comment, …)` / `DefinedName.sameName(a, b)` / `DefinedName.PrintArea`, `PrintTitles` | `Vector[DefinedName]` | 0.23.0: `DefinedName` is exported from the prelude; `sameName` is the case-insensitive equality every mutation uses |
| `wb.effectiveDefinedNames` | `Vector[DefinedName]` | 0.24.0 ([#674](https://github.com/TJC-LP/xl/issues/674)): the names the writer emits — `metadata.definedNames` plus the print areas and print titles a read lifts into `Sheet.pageSetup`, in the writer's order; what `wb.describe` and `xl describe --full` report. `DefinedName` keeps every ECMA-376 attribute (`function`, `vbProcedure`, `description`, `shortcutKey`, …) through a regenerated table ([#696](https://github.com/TJC-LP/xl/issues/696)) |
| `StructuralEditor.insertRows / deleteRows / insertColumns / deleteColumns(…, policy: StructuralCachePolicy)` (+ `*Checked`) | `XLResult[Workbook]` | 0.23.0 ([#509](https://github.com/TJC-LP/xl/issues/509)): what happens to formula caches under a structural edit without a recalculation — `Invalidate` (drop the dirty cone), `PreserveUntouched` (keep only caches the edit provably left unchanged; the CLI's `--no-recalc` rule), `CarryForward` (keep every pre-edit cache — cache-only readers and LibreOffice then show pre-edit numbers, so only for embedders who control the reader). The `preserveUntouchedCaches: Boolean` overloads are unchanged |
| `wb.edit(edits: Edit*)` | `XLResult[Workbook]` | 0.21.0: apply `Edit`s in order under no default sheet — fail-fast, all-or-nothing, `Left(EditFailed(index, op, cause))` names the 1-based failing edit; a `None` target resolves only on a single-sheet book (else `SheetRequired`) — see Edit algebra |
| `wb.editIn(sheet: SheetName)(edits: Edit*)` | `XLResult[Workbook]` | 0.21.0: `edit` with `sheet` as the default for every unqualified target (the CLI's `-s`) |

## Patch DSL

Patches are pure values; `++` composes (monoid, last-write-wins per cell). Apply with `sheet.put(patch)`.

```scala
(ref"A1" := "Title")            // Put — overloads: CellValue, String, Int, Long, Double, BigDecimal, Boolean, LocalDateTime
(ref"A1:C10" := 0)              // range fill: every cell gets the value (Excel Ctrl+Enter)
ref"A1".styled(style)           // style one cell
ref"A1:C1".styled(style)        // style a range
ref"A1:C1".merge                // merge cells (also .unmerge)
ref"A1:C10".remove              // clear cells
ref"A1".clearStyle
ref"A1".comment(Comment.plainText("provenance", Some("me")))          // Patch.SetComment (0.13.0)
ref"A1:C10".conditionalFormat(CfRule.cellIs(CfOperator.GreaterThan, "100", dxf))  // Patch.SetConditionalFormat (0.13.0)
ref"B2:D6".outlined(BorderStyle.Medium)                       // box the range's outer edges
ref"B2:D6".outlined(BorderStyle.Thin, Color.fromRgb(128, 128, 128))  // colored outline
Patch.empty                     // identity — fold seed
```

`outlined` is edge-correct (top row gets top, corners get both, interior untouched; 1×1 gets all
four sides) and desugars to per-cell `Patch.MergeBorder(ref, border)` — an apply-time border
overlay that preserves each cell's font, fill, numFmt, and untouched border sides. Cost is
proportional to the perimeter; prefer bounded ranges over whole columns.

Runtime `RefType` (from `ref"$s"`) supports the same `:=` / `.styled` / `.merge` / `.remove`; `:=` on a parsed range fills it.

## Edit algebra (0.21.0)

`Edit` is the operation vocabulary behind `xl batch` and every mutating CLI verb, as values — one case per op (49) — applied by one interpreter (`Edit.applyAll`) behind `wb.edit` / `wb.editIn` / `sheet.edit`. At 0.21.0 the CLI keeps its own batch path (lowering it onto `Edit.applyAll` is [#583](https://github.com/TJC-LP/xl/issues/583)) but calls the same library kernels (`Sheet.fill`/`copyRange`/`sort`/`clearRange`/`groupRows`/`autoFit`, `StructuralEditor`, `SheetRenamer`). Targets carry their sheet: `Loc(sheet: Option[SheetName], ref)`, `Area(sheet, range)`, or a `sheet: Option[SheetName]` field beside a `RowSpan`/`ColSpan`; `None` is the scope's default (THE sheet rule: qualifier > default > the only sheet of a single-sheet book > `SheetRequired`).

| Call | Returns | Notes |
|------|---------|-------|
| `wb.edit(edits*)` | `XLResult[Workbook]` | no default sheet — qualify with `Some(sheet)` or edit a single-sheet book |
| `wb.editIn(sheet)(edits*)` | `XLResult[Workbook]` | `sheet` is the default for every `None` target (the CLI's `-s`) |
| `sheet.edit(edits*)` | `XLResult[Sheet]` | one-sheet scope; another sheet's target is `SheetNotFound`; a `RenameSheet` of this sheet is followed |
| `Edit.applyAll(wb, edits: Vector[Edit], scope: EditScope)` | `XLResult[Applied]` | `Applied(workbook, planned, scope)`: the edited book, one `Planned(index, edit, sheet, touched)` per edit, the scope after the sequence; `applied.touchedBySheet`, `applied.structural` |
| `Edit.plan(wb, edits, scope)` | `XLResult[Vector[Planned]]` | the same fold, workbook discarded — a *semantic* dry-run (fails exactly where `applyAll` fails, costs the same) |
| `Edit.validate(edit)` | `XLResult[Unit]` | the *static*, workbook-free check of one edit: value counts match the area, spans/levels/widths in range, formula syntax, `MoveSheet` names exactly one destination; 0.22.0 ([#617](https://github.com/TJC-LP/xl/issues/617)): a refusal is `XLError.InvalidArgument(op, reason)` — code `INVALID_ARGUMENT`, message `<op>: <reason>` — never `XLError.Other`, and `EditFailed` supplies `opIndex` |
| `Edit.lower(edit, sheet)` / `Patch.toEdits(patch, sheet)` | `Option[Patch]` / `Option[Vector[Edit]]` | the bridge to `Patch`; `None` when formula support, another sheet or the workbook is needed |
| `Edit.put(loc, a)` / `Edit.put(ref, a)` | `Edit` | THE way to build a `Put`: lifts the codec's format as `FormatHint.Inferred` so a `LocalDate`/`BigDecimal` keeps its format, exactly like `sheet.put` |
| `EditScope.none` / `EditScope.of(sheet)` / `scope.after(edit)` | `EditScope` | the scope type (`ops.Scope`, renamed on export); a `RenameSheet` of the default sheet retargets what follows |
| `EditSchema.all` / `EditSchema.find(name)` / `EditSchema.nameOf(edit)` | `Vector[EditSpec]` / `Option[EditSpec]` / `String` | the algebra's metadata, one row per case (49; each names its `batchOp`/`cliVerb`); `nameOf(Edit.DragFormula(…))` is `"drag-formula"`. Not the document `xl batch --schema` prints (xl-cli's `OpRegistry`) |

**Semantics.** Edits apply in order, fail-fast and all-or-nothing: the first failure is `Left(XLError.EditFailed(index, op, cause))` — `index` 1-based (`err.opIndex`), `op` the kebab name, `cause` the real error (`err.root` is the innermost cause; `err.code`/`hint`/`candidates` are the cause's) — and the input workbook is never partially written. `err.message` is `op 2 (drag-formula): …` — the same 1-based position `xl batch` reports as `location.opIndex` on a `BATCH_OP_FAILED`; `orExit` prints it as the CLI's stderr diagnostic. Formula-aware cases (`DragFormula`, `Fill`, `Copy`, the structural four, `RenameSheet`) use the prelude's `given FormulaSupport` (xl-evaluator's); `FormulaSupport.textOnly` refuses them with `UnsupportedCapability`.

| Group | Cases |
|-------|-------|
| Cell content | `Put(at: Loc, value: CellValue, format: Option[FormatHint])`, `PutValues(at: Area, values: Vector[CellValue], format)` (row-major), `PutFormula(at: Loc, formula: String, format)`, `PutFormulas(at: Area, formulas: Vector[String], format)`, `DragFormula(at: Area, formula, anchor: ARef, format)`, `Fill(source: Area, target: CellRange, direction: Edit.FillDir)` (`Down`/`Right`), `Copy(source: Area, target: Loc, valuesOnly: Boolean)` (a single-cell target; batch `copy` also takes a range), `Sort(at: Area, keys: Vector[Edit.SortKeySpec], hasHeader)` (`SortKeySpec.ascending(col)`/`.descending(col)`), `Clear(at: Area, what: ClearWhat)` |
| Style & layout | `Style(at: Area, overlay: StyleOverlay, mode: StyleMode)`, `Merge(at)`, `Unmerge(at)`, `ColWidth(sheet, cols: ColSpan, width)`, `RowHeight(sheet, rows: RowSpan, height)`, `HideCols`/`ShowCols(sheet, cols)`, `HideRows`/`ShowRows(sheet, rows)`, `AutoFit(sheet, cols: Option[ColSpan])` (0.22.0, [#613](https://github.com/TJC-LP/xl/issues/613): a column is fitted to what it DISPLAYS — a formula cell by its cached value, an uncached formula contributing nothing — so fit after `recalculate`, or let `Excel.writeChecked` supply the caches and accept the values' widths) |
| Outline | `GroupRows(sheet, rows, level, collapsed)`, `GroupCols(sheet, cols, level, collapsed)`, `UngroupRows(sheet, rows)`, `UngroupCols(sheet, cols)` |
| Annotations & objects | `SetComment(at: Loc, comment)`, `RemoveComment(at)`, `Hyperlink(at: Area, target: Option[String])` (0.28.0, **Breaking**: an `Area`, so a range takes one link — wrap a cell as `Area.cell(loc)`), `AddConditionalFormat(sheet, ranges, rules)`, `AddChart(sheet, chart, anchor)`, `AddImage(sheet, image, anchor)` |
| Sheet view & print | `Freeze(at: Loc)`, `Unfreeze(sheet)`, `SetSheetView(sheet, gridlines, zoom, tabSelected)`, `SetTabColor(sheet, color)`, `SetAutoFilter(sheet, range)`, `SetPageSetup(sheet, orientation, scale, fitToWidth, fitToHeight, fitToPage)`, `SetHeaderFooter(sheet, oddHeader, oddFooter, evenHeader, evenFooter, firstHeader, firstFooter, differentOddEven, differentFirst)` |
| Structure | `InsertRows(sheet, at: Row, count)`, `DeleteRows(sheet, at: Row, count)`, `InsertCols(sheet, at: Column, count)`, `DeleteCols(sheet, at: Column, count)` — references rewritten on every sheet, `#REF!` on loss |
| Workbook | `AddSheet(name, after, before)`, `RemoveSheet(name)`, `RenameSheet(from, to)` (rewrites references), `MoveSheet(name, toIndex, after, before)` (exactly one; `toIndex` = the FINAL 0-based position — `xl move-sheet --to N` still uses the pre-removal, clamped index, [#583](https://github.com/TJC-LP/xl/issues/583)), `CopySheet(source, target)`, `HideSheet(name, veryHidden)`, `ShowSheet(name)`, `DefineName(name, refersTo, scope)`, `RemoveName(name, scope)` |

```scala
val Data = SheetName.unsafe("Data")
val edited: XLResult[Workbook] = wb.editIn(Data)(
  Edit.put(ref"D1", "Total"),
  Edit.DragFormula(Area(None, ref"D2:D9"), "=B2*C2", ref"D2", None),
  Edit.PutFormula(Loc(None, ref"D10"), "=SUM(D2:D9)", Some(FormatHint.Explicit(NumFmt.Currency))),
  Edit.Style(Area(None, ref"A1:D1"), StyleOverlay(bold = Some(true)), StyleMode.Merge),
  Edit.DeleteRows(None, Row.from1(5), 2),                     // rows 5-6; formulas on every sheet rewritten
  Edit.AddSheet(SheetName.unsafe("Summary"), after = Some(Data), before = None)
)
Excel.writeChecked(orExit(edited), "out.xlsx")                // Left → the CLI's diagnostic on stderr, exit 1
```

Full prose, two runnable scripts and the design rationale: `docs/reference/scripting.md` → "The Edit algebra".

## Styling

```scala
CellStyle.default
  .bold.italic.underline
  .size(12.0).fontFamily("Calibri")
  .red / .green / .blue / .black / .white / .yellow / .hex("FF8800") / .rgb(255, 136, 0)
  .bgBlue / .bgGray / .bgGreen / .bgRed / .bgWhite / .bgYellow / .bgHex("EEEEEE") / .bgNone
  .center / .left / .right          // horizontal align
  .top / .middle / .bottom          // vertical align
  .wrap
  .indent(2)                        // alignment indent level (~3 chars each); negatives clamp to 0
  .rotated(90)                      // text rotation (Excel-UI degrees: -90..90, 255 = stacked; 0.13.0)
  .bordered / .borderedMedium / .borderedThick / .borderNone
  .borderTop(BorderStyle.Thin)      // per-side: also borderBottom/borderLeft/borderRight
  .borderBottom(BorderStyle.Medium, Color.fromRgb(0, 0, 128))  // color overloads on each side
  .currency / .percent / .decimal / .dateFormat / .dateTime   // numFmt shortcuts
  .withNumFmt(NumFmt.Percent)
  .withFill(Fill.pattern(Color.fromRgb(0xDD, 0xDD, 0xDD), Color.fromRgb(0xFF, 0xFF, 0xFF), PatternType.LightGray))
```

Fills (0.23.0, [#566](https://github.com/TJC-LP/xl/issues/566)): `Fill.Pattern(foreground: Option[Color], background: Option[Color], pattern: PatternType)` — `None` is Excel's automatic colour, so every texture round-trips on both writer backends and under `--stream style`; `Fill.pattern(fg, bg, patternType)` wraps two concrete colours; `PatternType.token` / `fromToken` are the ST_PatternType table. `Fill.Solid(color)` is unchanged.

Per-side border builders merge into the existing border — only the named side is replaced, so
they compose: `.borderTop(BorderStyle.Thin).borderBottom(BorderStyle.Medium)`. Indentation lives
in the style (survives round-trips, keeps the stored value clean) — prefer it over leading spaces.

Rich text: `"Bold ".bold + "red".red + " plain"` → `RichText`, put directly into a cell.

Smart detection: `FormattedParsers.detect(s)` / `s.toFormatted` (prelude) — total: `"$1,234.56"` → Currency, `"45.5%"` → Percent (stored 0.455), `"2025-01-15"` → Date, `"123.4"`/`"true"` → Number/Bool (General), anything else → Text (General).

### Styles, widths and dates (0.29.0)

| API | Behavior |
|---|---|
| `Sheet.effectiveStyleId(ref)` | Returns the cell record's style or, at a missing cell, its row style then its column style. `Sheet.put` applies that inheritance to a new cell. |
| `ColumnProperties.withWidth(w)` | Marks `ColumnProperties.customWidth` true. Use this for intentional widths. `Sheet.baseColumnWidth` retains the source `baseColWidth`. |
| `SheetView.zoomScalePageLayoutView` | The remembered Page Layout zoom as an optional percentage. |
| `sheet.withSparklineGroups(groups)` | Replaces `sheet.sparklineGroups` and returns `XLResult[Sheet]`. Each `SparklineGroup` needs at least one sparkline, such as `Sparkline(ref"D4", Some("Data!A2:A6"))`. Destinations must be unique. |
| `RichText.plain("日本").withPhonetics(PhoneticText.ruby(0, 2, "ニホン"))` | Attaches a reading to the base text. Offsets count UTF-16 code units. `toPlainText` returns the base text. |
| `font.withScript(FontScript.Superscript)` and `font.withStrike()` | Set a text run's font script or strikethrough. `FontScript.Subscript` lowers the text. |
| `border.withDiagonal(DiagonalBorder.both(side))` | Add crossed lines with one `BorderSide`. Use `up` or `down` for a single line and `border.withoutDiagonal` to clear. |
| `NumFmt.excelBuiltInCodes` and `NumFmt.isBuiltInCode(id, code)` | Inspect Excel's built-in format strings and match a code to a built-in ID. |
| `NumFmtFormatter.formatGeneralWithin(n, width)` | Format a General number within a character budget. For a canonical numeric spelling use `com.tjclp.xl.cells.NumberText.canonical(n)`. |

Numeric formula results outside Excel's double range now become `#NUM!` on overflow
and zero below the smallest normal magnitude. Literal cell values keep their precision
in the model.

For a 1904 workbook, evaluate in workbook context and display with
`EvaluatingFormulaDisplay.forWorkbook(wb)`. Standalone sheet evaluation and typed codec
reads assume 1900. For a date serial, use `com.tjclp.xl.cells.DateSystem.of(wb.metadata.date1904)`
and its `dateTime(serial)` or `serialNumber(dt)`. `NumFmtFormatter.formatValue` accepts a
date system after the General rule. The `com.tjclp.xl.render` overloads of
`RenderUtils.renderedContent`, `ResolvedCell.apply`, `HtmlRenderer.toHtml` and `SvgRenderer.toSvg`
also accept a date system.

For typed formulas, pass a `TExpr` decoder such as `TExpr.decodeNumeric` to `TExpr.ref`
to use the workbook's date system. Calling the decoder directly uses 1900.
Use `com.tjclp.xl.formula.ast.DateAwareDecoder.in(decode, system)` to select the
date system explicitly for a date-aware decoder. Other decoders pass through unchanged.
`ArrayArithmetic` and `CriteriaMatcher.matches` in `com.tjclp.xl.formula.eval` accept
a contextual `DateSystem`, also defaulting to 1900.

## Sheet View & Print Setup

The four settings types live one import deeper than the prelude:

```scala
import com.tjclp.xl.sheets.{HeaderFooter, PageMargins, PageSetup, SheetView}
```

```scala
// Display: gridlines off (professional templates), zoom 10-400
// Pictures & charts (0.12.0+) — drawing layer with hybrid preservation
val image = ImageData.detect(bytes).unsafe                     // XLResult: format from magic bytes
sheet.addImage(image, ref"B2").unsafe                          // natural size (XLResult; PNG/JPEG sniffed)
sheet.addImage(image, ref"B2:D8")                              // stretched over a range — total
val chart = Chart.bar(series, title = Some("Revenue")).unsafe  // XLResult: validated; also Chart.line/pie
sheet.addChart(chart, ref"F2:K16")                             // anchored over the range — total
val branded = firstSeries.copy(fill = Some(Color.Rgb(0xFF307FE2))) // explicit series color (0.15.0, packed
                                                               // ARGB); fill = None cycles theme accents (LO-visible)
sheet.pictures; sheet.charts                                   // typed views (unmodeled drawings preserved)

// Conditional formatting (0.12.1+) — typed rules with dxf differential formats
sheet.conditionalFormat(ref"A1:A10", CfRule.cellIs(CfOperator.GreaterThan, "100", Dxf(fill = Some(Fill.Solid(Color.Rgb(0xFFFFC7CE))))))
sheet.conditionalFormat(
  ref"B1:B10",
  CfRule.colorScale3(
    CfPoint(Cfvo.Min, Color.Rgb(0xFFF8696B)),
    CfPoint(Cfvo.Percentile(50), Color.Rgb(0xFFFFEB84)),
    CfPoint(Cfvo.Max, Color.Rgb(0xFF63BE7B))
  )
)
// also CfRule.expression / dataBar / top10 / text ops; unmodeled rule families preserved byte-faithfully

sheet.withViewSettings(SheetView(showGridLines = false, zoomScale = Some(90), tabSelected = Some(true)))
// tabSelected (0.13.0): tab SELECTION/grouping, not the active sheet (that is Workbook.activeSheetIndex)

// Print/PDF setup — all fields optional with Excel defaults
sheet.withPageSetup(
  PageSetup(
    scale = 100,                                              // 10-400
    orientation = Some("landscape"),                          // or "portrait"
    fitToWidth = Some(1),                                     // pages wide (also fitToHeight; emits pageSetUpPr fitToPage)
    headerFooter = Some(HeaderFooter(
      oddFooter = Some("&CPage &P of &N"),
      firstHeader = Some("&CCONFIDENTIAL"), differentFirst = true // 0.11.1+: even/first variants
    )),                                                       // also evenHeader/evenFooter + differentOddEven
    margins = Some(PageMargins(left = 0.5, right = 0.5)),     // inches; defaults match Excel Normal
    printArea = Some(ref"A1:F40"),                            // _xlnm.Print_Area defined name
    repeatRows = Some((1, 2))                                 // 1-based rows repeated on every page
  )
)
```

Header/footer strings support Excel codes — `&P` page, `&N` total pages, `&D` date, `&T` time,
`&F` file, `&A` sheet, with `&L`/`&C`/`&R` section markers. View settings share one
`<sheetView>` element with freeze panes; print area/repeat rows ride the defined-names pipeline.

## Formula Evaluation

| Method | Returns | Notes |
|--------|---------|-------|
| `wb.evaluateFormula(formula, onSheet[, clock])` | `XLResult[CellValue]` | cross-sheet context automatic; onSheet: String or SheetName |
| `wb.recalculate([clock][, rng])` | `RecalcResult` | total whole-workbook recalc, per-cell errors, cycle isolation; `rng` (0.11.2+) seeds RAND — `Rng.seeded(42L)` for reproducible scripts |
| `wb.recalculate(IterativeCalc(maxIter, maxChange[, seedFromCaches][, scheme]))` | `RecalcResult` | 0.13.0: opt-in fixpoint for declared cycles (also `(clock, iterative)` / `(clock, rng, iterative)`); `IterativeCalc.fromCalcPr(cp)` bridges a file's `<calcPr>`. `scheme` (0.23.0): `IterationScheme.GaussSeidel` (default — Excel's sequential sweep within a cycle) or `IterationScheme.Jacobi` (previous-round reads, the pre-0.23 trajectories). `result.cycles` carries `SccReport(members, converged, rounds, maxDelta, stalled, errorValued)` |
| `result.certified` / `result.isClean` / `result.excelErrors` / `result.unconvergedVerdict` | `Boolean` / `Boolean` / `Vector[(SheetName, ARef, CellError)]` / `Option[String]` | the post-solve gate. `certified` (0.19.2) = `errors.isEmpty && converged`: a host failure (a formula that fails to parse, a missing sheet, an un-iterated cycle) or an unconverged cycle fails it. An Excel error VALUE (`#DIV/0!`, `#REF!`) is a result, not a failure (0.14.0): it sits in `excelErrors`, `certified` stays `true` — gate on `excelErrors.isEmpty` too. A cycle can converge ONTO an error value (`A1 = 1/B1`, `B1 = 1/A1`); it still certifies, and (0.24.0, #678) its `SccReport.errorValued` is `true`, `result.errorValuedCycles` lists it and the summary adds `, 1 cycle settled on error values`. `SccReport.stalled` is set for a member that evaluates but fails every round (the cycle stops early, `converged = false`); a member that fails to *parse* is a host error in `errors` and never enters `cycles` |
| `wb.withCachedFormulas([clock])` | `Workbook` | = `recalculate(clock).workbook` |
| `wb.seedDataTables()` / `wb.seedDataTables(iterative)` / `wb.seedDataTables(sheet, only, clock, iterative)` | `XLResult[Workbook]` | cache every data-table interior by replaying Excel's what-if substitution (`TABLE()` is never evaluated implicitly); iterative settings derive from the book's `<calcPr>` unless given ([#453](https://github.com/TJC-LP/xl/issues/453)) |
| `wb.seedDataTablesReport()` / `wb.seedDataTablesReport(clock, iterative)` | `XLResult[DataTableSeedReport]` | 0.19.1 ([#453](https://github.com/TJC-LP/xl/issues/453)): `DataTableSeedReport(workbook, warnings: Vector[SeedTableWarning])` — a case class, not a tuple; the warnings are `CircularNotIterated`, `NotConverged`, `Skipped`, `ConeUnresolved`, `ErrorGuardFired` |
| `sheet.evaluateFormula(formula[, clock][, workbook][, currentCell])`, `sheet.evaluateFormula(formula, clock, rng[, workbook])` | `XLResult[CellValue]` | pass `Some(wb)` iff formula references other sheets; without `currentCell` it evaluates as a formula typed into a new Excel 365 cell (dynamic array, top-left value), with `Some(ref)` as the plain (legacy) formula stored at `ref` (implicit intersection) |
| `sheet.putFormulaInheriting(ref, formula[, workbook])` | `XLResult[Sheet]` | 0.11.2+: puts the formula AND inherits the referenced cells' number format into a General target (Excel's entry behavior) |
| `sheet.evaluateForRangePerCell(range[, clock, workbook])` | `RangeEvalResult` | 0.24.0: the total, per-cell evaluation behind `xl view --eval` — `values: Map[ARef, CellValue]`, `failures: Vector[CellEvalError]` (formulas of the closure that could not evaluate), `blocked: Vector[ARef]` (dependents left unevaluated), `isClean`, one-line `summary`; never fails the whole range for one cell |
| `FormulaParser.parse("=A1+B1")` | `Either[ParseError, TExpr[?]]` | AST access; 0.21.0: range nodes carry a `RangeForm` and error literals parse to `TExpr.ErrorLit` — a **Breaking** pattern-arity change for code matching range nodes, see `TExpr` in Key Types |
| `SheetEvaluator.evaluateAt(wb, sheet, formula, at[, overrides][, clock][, rng])` | `Either[FormulaEvaluationError, CellValue]` | 0.27.0 ([#741](https://github.com/TJC-LP/xl/issues/741)): what `xl eval <formula> --at <ref>` computes — places the formula at `at`, evaluates only its precedent closure, refuses reads of the placement; `overrides: Map[ARef, CellValue]` invalidate their cached readers; a supplied sheet replaces the tab its name resolves to. Failure is `FormulaEvaluationError.Cycle(error, path)` or `Failed(error)` (`.error: XLError`, `.cycle: Option[List[ARef]]`). Positionless: `evaluateWithClosure(wb, sheet, formula[, overrides]…)`; arrays: `evaluateArrayWithClosure(wb, sheet, formula, origin…)` returns the spilled `(Sheet, CellRange)` |
| `wb.audit` / `WorkbookAudit.of(wb, clock, checkDataTables)` | `WorkbookAudit` | what `xl audit` reports; 0.27.0 ([#891](https://github.com/TJC-LP/xl/issues/891)): `checkDataTables = false` skips the stale-data-table note (`--skip-data-tables`), `audit.dataTablesChecked` records which. 0.28.0 ([#934](https://github.com/TJC-LP/xl/issues/934)): `audit.unconvergedCycles` (`Vector[SccReport]`) lists iterative cycles that do not converge under the book's settings — a finding — with `audit.unconvergedVerdict` in `recalc`'s words |
| `wb.edit(Edit.Merge(…))` (or `com.tjclp.xl.formula.eval.CellMover.merge(wb, sheetName, range)`) | `XLResult[Workbook]` | 0.28.0 ([#935](https://github.com/TJC-LP/xl/issues/935)): Excel's Merge Cells, golden-tested against Excel — the area grows over every merge it touches; a non-empty upper-left wins, else the first non-empty cell is CUT onto it (readers follow it, readers of the anchor become `#REF!`, one-row/one-column ranges grow or shrink); hidden cells are cleared; spills blocked by the merge show `#SPILL!`; arrays and data tables are refused (`InvalidRange`). Plain `sheet.merge(range)` has no formula parser: it keeps the winner where it is and clears the rest, so readers keep Excel's values but the anchor's display differs — use the workbook form for Excel's move. `sheet.unmerge(range)` unmerges every merge the range touches; `sheet.mergesIn(range)` lists them |
| `QualifiedGraph.of(wb).precedentsOf(q)` / `.dependentsOf(q)` / `.precedents(q, depth)` / `.dependents(q, depth)` / `.sccs` | `Set[QualifiedRef]` / `Vector[Vector[QualifiedRef]]` / `Vector[Scc]` | cross-sheet dependency questions (`q = QualifiedRef(sheetName, ref)`); layers, `depth <= 0` unbounded; `sccs.filter(_.cyclic)` are the circular references by declared reads: a VLOOKUP/HLOOKUP sitting inside its own table shows as a self-cycle there although recalculation (and Excel) computes it, so the errors of `recalculate()` and `xl audit` are the authority on real cycles. Replaces the sheet-level `DependencyGraph.fromSheet` and `sheet.evaluateWithDependencyCheck` (removed in #891; whole-sheet values: `Workbook(sheet).recalculate().evaluated(sheet.name)`) |
| `QualifiedGraph.of(wb).declaredPrecedentsOf(q)` / `.declaredPrecedents(q, depth)` / `.occupiedIn(range)` | `Vector[QualifiedGraph.Node]` / `Vector[Vector[Node]]` / `Set[QualifiedRef]` | 0.24.0: the view `xl deps` and `xl cell` print — a range a formula reads is ONE `Node.Range(r)` (`r.a1` is Excel's spelling, `A:A`), a cell `Node.Cell(ref)`; `occupiedIn` lists a range's value-holding cells; layers sorted by `QualifiedGraph.nodeOrder`. `QualifiedGraph` gained the `rangeCells` field: build it with `QualifiedGraph.of` |
| `Clock.system` / `Clock.fixedDate(LocalDate)` | `Clock` | deterministic TODAY()/NOW() |

`RecalcResult`: `.workbook` (successful formulas cached), `.evaluated: Map[SheetName, Map[ARef, CellValue]]`, `.errors: Vector[CellEvalError]` (0.25.0, [#767](https://github.com/TJC-LP/xl/issues/767): circular references, then cells blocked by them, each in grid order, then evaluation failures in the canonical evaluation order — dependency-first, top-left ready formula next, which seeded `RAND` draws also follow), `.isClean`, `.toEither`; 0.24.0 ([#692](https://github.com/TJC-LP/xl/issues/692)) adds `.errorCells: Vector[ErrorValueCell]` — the first 10 Excel error values with the evaluator's reason (`sheet`, `ref`, `error`, `reason: Option[String]`, `render`: `S!B2 #N/A — VLOOKUP exact match not found: …`), the cells the summary line names.

**Formula syntax notes (0.13.0)**: percent postfix `=A1*10%` / `=10%` / `=(1+5%)^2` parses, evaluates (`10%` → exact `0.1`), broadcasts over ranges, and prints byte-identically (never rewritten to `/100`). Leading unary plus is preserved through print (`=+A1`, `=++A1`, `=2^+2` round-trip; evaluation is pure identity). Defined names resolve — `=IF(case=2,…)`, `=entry_mult*ltm_ebitda`, `=SUM(rev_range)` evaluate against workbook- and sheet-scoped names (sheet-scoped shadows global) and contribute dependency edges; unresolvable names are clean per-cell errors.

The `wb.audit` report also includes notes. The `unlockedFormulas` field lists editable
formulas on protected sheets. It and the five notes introduced in 0.29.0,
`inconsistentFormulas`, `formulasOmittingCells`, `numbersAsText`, `sumproductTails`
and `staleArrayMembers` each return a `Vector[(QualifiedRef, String)]`. They leave
`audit.isClean` unchanged. Inspect the relevant vectors separately if these notes should
block delivery.

For XML workbooks, `Excel.lint` and `Excel.lintStream` now report `dv-formula-rejected`
([#1175](https://github.com/TJC-LP/xl/issues/1175)) for reference operators or array constants
Excel rejects in a validation criterion. Put the range in a defined name and use that name
in the validation. The three-argument forms of `WorkbookLint.lint`, `lintBytes`, `lintStream`
and `lintStreamBytes` accept a `WorkbookLint.ValidationFormulaCheck` as the last argument.
The existing overloads leave that check off. For example, with
`com.tjclp.xl.ooxml.lint.WorkbookLint` and `com.tjclp.xl.formula.parser.{UnparseableFormula, ValidationFormula}`
imported, call `WorkbookLint.lint(path, UnparseableFormula.check, ValidationFormula.check)`.
XLSB uses the binary package lint rules.

### Functions

The authoritative list, with arity and argument slots, is generated from the registry: `xl functions --json` or [functions.md](https://github.com/TJC-LP/xl/blob/main/docs/reference/generated/functions.md). The names below are a quick reference and may lag it.

SUM, SUMIF, SUMIFS, SUMPRODUCT, COUNT, COUNTA, COUNTBLANK, COUNTIF, COUNTIFS, AVERAGE, AVERAGEIF, AVERAGEIFS, MAXIFS, MINIFS, MEDIAN, STDEV, STDEVP, VAR, VARP, LARGE, SMALL, RANK, PERCENTILE, QUARTILE, MIN, MAX, IF, IFS, IFERROR, SWITCH, CHOOSE, AND, OR, NOT, ISNUMBER, ISTEXT, ISNONTEXT, ISBLANK, ISERR, ISERROR, N, T, CONCATENATE, LEFT, RIGHT, MID, LEN, UPPER, LOWER, TRIM, FIND, SEARCH, SUBSTITUTE, TEXT, VALUE, TODAY, NOW, DATE, DATEVALUE, YEAR, MONTH, DAY, EOMONTH, EDATE, DATEDIF, NETWORKDAYS, WORKDAY, YEARFRAC, ABS, ROUND, ROUNDUP, ROUNDDOWN, MROUND, INT, MOD, POWER, SQRT, LOG, LN, EXP, FLOOR, CEILING, TRUNC, SIGN, PMT, FV, PV, RATE, NPER, NPV, IRR, XNPV, XIRR, SLN, SYD (0.26.0), VLOOKUP, HLOOKUP, XLOOKUP, INDEX, MATCH, OFFSET, INDIRECT, HYPERLINK, PI, ROW, COLUMN, ROWS, COLUMNS, ADDRESS, CELL, AREAS, TRANSPOSE, SEQUENCE, SORT, UNIQUE, FILTER, RAND, RANDBETWEEN, RRI, LOOKUP, XMATCH (0.24.0), IFNA, ISNA, NA, ERROR.TYPE, TRUE, FALSE, SINGLE (`@`), ANCHORARRAY (`x#`) — plus LET (lexical bindings; a parser-level special form, not in the registry listing)

## IO

### Sync facade (`Excel`) — for scripts

| Method | Notes |
|--------|-------|
| `Excel.read(path: String): Workbook` | throws `XLException`/IO errors at this edge |
| `Excel.readSheet(path, name: String): XLResult[Sheet]` | 0.22.0: one sheet by exact name or a unique case-insensitive match — `Excel.read` plus the lookup, so the whole workbook is loaded (stream one sheet of a large file with `ExcelIO.readSheetStream`); a missing name is `Left(SheetNotFound(name, available))` — the message lists the available sheets, `.candidates` the nearest ("did you mean") — and a missing/corrupt/over-limit file `Left` of the reader's `IOError`/`ParseError`/`SecurityError`; unwrap with `orExit(...)` or `.unsafe`. 0.21.0 returned `Sheet` and threw `XLException` |
| `Excel.readMetadata(path): LightMetadata` | 0.21.0: `sheets` (`SheetInfo`: name, sheetId, state, dimension), `definedNames`, `date1904` — no cells loaded, instant on any file size, the inflated parts held to `Excel.read`'s ZIP-bomb limits; `XLException` on an unreadable or over-limit package. 0.26.0 ([#788](https://github.com/TJC-LP/xl/issues/788)): `preservedSheets` (`PreservedSheetInfo`: name, `kind` — `PreservedSheetKind.Macro`/`InternationalMacro`/`Chart`/`Dialog` — state, 1-based `sourceIndex`) lists the read-only macro, chart and dialog sheets the model leaves out, in tab order; `sheets` stays worksheets only |
| `Excel.write(wb, path: String): Unit` | also accepts `XLResult[Workbook]`; writes formulas with whatever cache they carry — never for a freshly built model |
| `Excel.writeChecked(wb, path: String): RecalcResult` | 0.21.0: compute ONLY the uncached formulas (`recalculateUncached`), write, return the result — every existing cache is written byte for byte; overloads take `RecalcOptions` or accept `XLResult[Workbook]` |
| `Excel.writeRecalculated(wb, path: String): RecalcResult` | 0.13.0: run a full pass + write (even on partial failure) + return the result; overloads add `Clock`, `Clock`+`Rng`, `RecalcOptions` (0.21.0), or accept `XLResult[Workbook]` |
| `Excel.modify(path)(f: Workbook => Workbook): Unit` | atomic in-place replacement |
| `Excel.modifyR(path)(f: Workbook => XLResult[Workbook]): Unit` | 0.21.0: the same replacement for a fallible transform; `Left` throws `XLException` BEFORE any write (file byte-identical, no scratch file) |
| `Excel.lint(path): XLResult[Vector[Finding]]` / `Excel.lintStream(path)` | 0.24.0 ([#674](https://github.com/TJC-LP/xl/issues/674)): the `xl lint` rule set as a library call, `formula-unparseable` included; `lintStream` SAX-scans XML sheet and table parts with identical findings. `Finding(part, category: LintCategory, locator, message, severity: LintSeverity)` — `findings.filter(_.severity == LintSeverity.Repair)` for what Excel would repair |

### XLSB and format conversion (0.29.0)

`Excel.read("model.xlsb")` opens the binary workbook for editing. Keep the source available
and unchanged until the save completes. The destination suffix selects the format. Writing
an edited workbook to a different format uses strict conversion.

| Operation | Use |
|---|---|
| `Excel.readXlsb(path)` and `Excel.writeXlsb(wb, path)` | Explicit binary I/O with string paths. Return `XLResult[Workbook]` and `XLResult[Unit]`. Use `orExit` at the script boundary. |
| `Excel.readXlsbValues(path)` | Experimental extraction into a fresh workbook. Formulas become stored results, rich text becomes plain text, and dates stay numeric. Formatting and source parts are discarded. |
| `WorkbookConversion.convert[IO](source, target)` | Import `com.tjclp.xl.io.WorkbookConversion` and `cats.effect.IO`. Takes two `Path` values and returns `IO[XLResult[WorkbookConversion.Report]]`. Strict mode refuses known losses before replacing the destination. |
| `WorkbookConversion.write[IO](wb, target, WorkbookConversion.Policy.AllowLoss)` | Requires a source-backed workbook. Use only for approved omissions. Inspect `report.copiedParts` and each loss's `part` and `feature` in `report.losses`. |

For effectful I/O use `ExcelIO.instance[IO]`. Its `readXlsb`, `readXlsbValues` and
`writeXlsb` methods use `Path` and wrap the same result types in `IO`.

XLSB formulas always store a result. For an uncached formula XL writes a provisional empty
string and requests recalculation. Use `Excel.writeChecked` for a newly authored model.
A numeric literal that cannot round-trip through binary64 is rejected. Numeric formula caches round
to the nearest representable value.

### PivotTables and connections

Import `com.tjclp.xl.io.WorkbookDataSourceIO` and `com.tjclp.xl.workbooks.DataSourceCatalog`.
`WorkbookDataSourceIO.inspect[IO](path)` returns `IO[XLResult[DataSourceCatalog]]` with
`pivotTables`, `pivotCaches` and `connections`. To change settings without refreshing data,
use `WorkbookDataSourceIO.edit[IO](source, target, edits)` with same-format paths and a
`Vector[DataSourceCatalog.Edit]`. The cases are `CacheRefreshOnOpen(id, enabled)`,
`ConnectionRefreshOnOpen(id, enabled)` and `PivotFieldList(sheet, name, enabled)`.

### Passwords and editing permissions (0.29.0)

The aggregate `xl` includes `xl-office-crypto`, which brings in Apache POI 6.0.0 for the Office
encryption container. XL handles workbook encoding and decoding. The prelude exports
`OfficeCrypto`. Its `readXlsb[IO](path, password)` and `writeXlsb[IO](wb, path, password)`
take a `java.nio.file.Path` and an `Array[Char]` supplied at run time. Both return an
`IO` containing an `XLResult`. Use the encrypted writer to keep the output password-protected.
For a streaming read, consume the plaintext path within
`OfficeCrypto.decryptedPackage[IO](path, password).use`. It is temporary and the resource
can yield a `Left`. `OfficeCrypto.encryptPackage[IO](plain, target, password)` encrypts
an existing package. The default is `OfficeCrypto.Protection.AgileAes256`. Keep passwords
out of scripts, command lines and logs.

Editing restrictions are separate from encryption. Use `wb.withProtection(WorkbookProtection(lockStructure = true))`,
`sheet.withProtection(SheetProtection().allow(SheetAction.Sort))` and
`CellStyle.default.withProtection(CellProtection(locked = false))`. Inspect the effective
cell setting with `sheet.cellProtectionAt(ref"B2")`. A read-only recommendation uses
`wb.withFileSharing(FileSharing(readOnlyRecommended = true))`.

### Streaming (`ExcelIO`)

```scala
import cats.effect.IO
import cats.effect.unsafe.implicits.global
import java.nio.file.Paths
import com.tjclp.xl.io.StyledRowData
import com.tjclp.xl.ooxml.XlsxReader

val excel = ExcelIO.instance[IO]
excel.readStream(path)                        // Stream[IO, RowData] — first sheet
excel.readSheetStream(path, "Sales")          // by name
excel.writeStream(path, "Sheet1")             // fs2.Pipe[IO, RowData, Unit]
excel.writeStreamsSeq(path, Seq("S1" -> rows1, "S2" -> rows2))  // multi-sheet, sequential
excel.writeStreamStyledWithAutoDetect(path, "Sheet1", styles) // 0.24.0 (#675): fs2.Pipe[IO, StyledRowData, Unit] — two-pass, accurate <dimension>, a style table
excel.withStreamLimits(XlsxReader.ReaderConfig.default)      // 0.24.0 (#714): the ZIP limits streaming reads apply to workbook rels + cell metadata
excel.writeWith(wb, path, com.tjclp.xl.ooxml.WriterConfig(compactSharedStrings = true)) // 0.25.0 (#768): drop every unreferenced shared string

RowData(1, Map(0 -> CellValue.Text("Header"))) // row 1, column A
```

Run effects at the script edge with `.unsafeRunSync()`.

**Memory and scratch files (0.29.0).** For a fixed workbook structure, row size and input
chunk size, the row APIs bound heap as the row count grows. XL spills large shared-string,
formula and dynamic-array indexes to disk. Writers also stage the uncompressed sheet bodies.
Use `ExcelIO.withSpillDir[IO](dir)` or `excel.withSpillDir(dir)` with an existing private,
writable directory on a disk-backed volume. Scratch files can contain plaintext. XL releases
them on completion, error or cancellation. A process kill can leave files behind.

Use `.compile.fold` or `.compile.drain` to keep the consumer bounded. A call to
`.compile.toVector` retains all emitted rows, and `excel.loadSharedStrings` explicitly
loads the table. For XLSX and XLSB, `RowData` contains a 1-based `rowIndex`, a `cells` map
keyed by 0-based columns and optional source style IDs in `cellStyles`. Ordinary
`writeStream` ignores those IDs. Use the full workbook APIs to preserve drawings,
validations and other features beyond the row data.

An in-memory XML workbook write (0.25.0, [#768](https://github.com/TJC-LP/xl/issues/768)) drops
the strings its own edit left unreferenced, so the table of an edited book can shrink and change
positions. `WriterConfig.compactSharedStrings = true` (through `excel.writeWith`; the CLI's
`--compact-strings`) also drops the unreferenced entries the source already carried; untouched
sheets that pin a later position are regenerated with their values unchanged.

## Display

```scala
given Sheet = sheet
println(excel"A1 = ${ref"A1"}")     // formats through NumFmt ($1,234.56, 45.5%, ...)
sheet.displayCell(ref"A1")          // DisplayWrapper — the NumFmt-formatted text, NOT a String
sheet.displayCell(ref"A1").toString // String ("$1,234.56"); .formatted is the same field
s"A1 = ${sheet.displayCell(ref"A1")}"            // interpolation renders it via toString
sheet.displayCell(ref"A1").toString.padTo(12, ' ') // String methods need the unwrap first (.padTo on the wrapper does not compile)
sheet.displayFormula(ref"A1")       // String: the formula text ("=SUM(A1:A3)"), or the formatted value for a non-formula cell
NumFmtFormatter.generalText(BigDecimal("1070.0")) // "1070" — Excel's number → text rule (0.23.1, #665): 15 significant
                                                  // digits, trailing zeros stripped, plain up to 20 characters then E form;
                                                  // what `&`, CONCATENATE, text arguments and TEXT(x,"General") produce.
                                                  // Cell DISPLAY General (displayCell) is the column-width rule, a different function.
```

Custom number formats (0.23.1, [#666](https://github.com/TJC-LP/xl/issues/666)): the `General`
keyword inside a section renders the value (`General"A"` on 2021 displays `2021A`), and commas after
the last digit placeholder scale by 1000 each (`$#,##0.0,,"mm"` on 1,500,000 displays `$1.5mm`).
Display only — the stored format code is untouched.

## Errors

```scala
XLResult[A]                  // = Either[XLError, A]
err.message                  // human-readable
err.code; err.hint; err.candidates   // 0.20.0: stable SCREAMING_SNAKE code, next step, "did you mean"
result.unsafe                // throws XLException(err) — the one sanctioned unwrap (prelude)
result.getOrElse(fallback)
err.opIndex; err.root        // 0.21.0: Some(1-based index) of the failing edit in an EditFailed(index, op, cause), and the innermost cause (code/hint/candidates are the cause's)
orExit(result)               // 0.21.0: the value, or print exitMessage(err) to stderr and exit 1
exitMessage(err)             // 0.21.0: err.renderDiagnostic — "Error: …\n  code: …" then "  did you mean: …" / "  hint: …" when present; the CLI's exact stderr diagnostic
```
