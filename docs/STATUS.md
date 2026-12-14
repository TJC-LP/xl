# XL Project Status

**Last Updated**: 2026-12-14 (0.29.2)

## Current State

> **For detailed phase completion status and roadmap, see [plan/roadmap.md](plan/roadmap.md)**

### What Works (Production-Ready)

**New in 0.29.2** (2026-12-14)

- `xl --stream view` with many ranges over an `.xlsb` builds the workbook's defined-name dictionaries once per read instead of once per range ([#1194](https://github.com/TJC-LP/xl/pull/1194)). A 50-window map of a 109-sheet workbook went from 28.3 s to 2.9 s. Output is unchanged.

**New in 0.29.1** (2026-12-13)

- `xl view` reads several ranges in one call, sharing one string index with `--stream` ([#1190](https://github.com/TJC-LP/xl/issues/1190)). JSON returns one view or error per range in request order; `--format ndjson` writes a line as each range finishes. Single-range output is unchanged.

**New in 0.29.0** (2026-12-12)

- Read, edit, stream and write [Excel binary workbooks](reference/xlsb.md). Check [conversion fidelity](reference/xlsb-conversion.md) before changing formats. The new `xl-office-crypto` module handles password-encrypted workbooks.
- Stream XLSX and XLSB rows with bounded heap for a fixed workbook structure, row size and input chunk size. Large indexes spill to [temporary disk](reference/performance-guide.md#streaming-read-mode).
- Streamed merges detect affected formula caches across sheets and through uncached formulas (#1069). LET preserves the cycle information needed by lookups (#1180).
- Scala clients should recompile and check the [migration notes](../CHANGELOG.md#upgrading-from-028x) for changes to pattern matches, dependency graphs and financial formulas.

**New in 0.28.1** (2026-11-28) — Excel parity in the evaluator and package-manager-only rasterizer hints; no **Breaking** entries, each fix a marked behaviour change:
- ✅ **`DATEVALUE` and date text** (#953, #956) — `=DATEVALUE("12/31/2028")` is 47118 in Excel's US date forms; date text is its serial in `VALUE`, arithmetic and numeric or date arguments, and in XIRR's and XNPV's dates range
- ✅ **IRR and XIRR solve where Newton fails** (#954) — Newton runs first, so every rate it found is unchanged; otherwise a bracketing search finds the NPV's sign change nearest the guess
- ✅ **Cached add-in formulas** (#962) — an `=_xll.…` formula saved with a value keeps it, its dependents recalculate, and `xl recalc` names those cells in one `ADDIN_CACHE_KEPT` warning
- ✅ **Rasterizer hints** — `xl rasterizers` and the no-rasterizer errors name only `brew`/`apt` installs of librsvg or ImageMagick; cairosvg and resvg stay in the fallback chain when already on PATH

**New in 0.28.0** (2026-11-24) — fixes from the Weaver dogfood of 0.27.0 (#930–#938); merge follows Excel, checked against Excel itself; one **Breaking** entry and several behaviour changes:
- ✅ **Merge is Excel's cut-and-clear** (#935) — the first non-empty cell is cut onto an empty anchor (references follow, the anchor's readers become `#REF!`, line ranges grow or shrink, each formula is rewritten only when it depends on the moved cell, as Excel's dependency tracking decides), absorbed merges grow the area, spills show `#SPILL!` and re-spill on unmerge, arrays and data tables are refused, and `--stream` writes exactly the in-memory file or refuses; golden-tested against 128 scenarios run in Excel for Mac; `clear` refreshes its readers
- ✅ **Range hyperlinks** (#931, #932) — `<hyperlink ref="A1:A5">` is read (`Sheet.rangeHyperlinks`, an indexed `RangeHyperlinks` value) and reported for every covered cell; batch `hyperlink` takes a range or whole column; edits split ranges as Excel does; linear-time writes (80k links 56 s → 5 s)
- ✅ **Gates that catch bad models** (#933, #934) — `audit` reports a cycle that does not converge as a finding (members-only check, no extra recalculation cost); `recalc --json` carries `unconvergedCycles` and a `NOT_CONVERGED` warning; every failed gate writes its `Error:` line to stderr
- ✅ **Fidelity** — a replaced file keeps its exact permission bits (#930); authored formulas spell sheet qualifiers as the tab does, changing only those bytes (#936); `xl --version --json` (#937); skill-doc corrections (#938)

**New in 0.27.0** (2026-11-23) — audit and recalculation on a new cell store, library closure evaluation, case-insensitive sheet names and Excel's clear semantics; several **Breaking** entries (see the CHANGELOG's `Sheet.cells` migration notes):
- ✅ **`xl audit` 3–20× faster on real models** (#891) — data-oriented SCC/sweep, a spreading `ARef` hash, one graph and one parse per operation, a fixpoint-scoped criteria cache (a data-table model 20.8 s → 9.7 s), `audit --skip-data-tables`; relational `*IFS` criteria use a sorted index (#920)
- ✅ **`Sheet.cells` is a `CellStore`** (#891, **Breaking**) — a persistent row-radix trie with struct-of-arrays rows, value equality and row-major iteration; deprecated `keys`/`values` forwarders keep `Map`-style scripts compiling; long-deprecated API and the sheet-level graph/evaluator are removed (**Breaking**)
- ✅ **Library additions** — `SheetEvaluator.evaluateAt` / `evaluateWithClosure` / `evaluateArrayWithClosure` with `FormulaEvaluationError` (#741), `Workbook.adopt` (#526), qualified table-column references `Table1[Col]` (#669), computed references (OFFSET, INDIRECT, INDEX, XLOOKUP, `:`) in range arguments (#723, **Breaking**: `TExpr.RangeLocation.Computed`)
- ✅ **Excel parity** — sheet names in references, `-s` and batch ops resolve ignoring case (#752); `clear` and the library clear keep formatting and merges (Clear Contents) and `--styles` unmerges (Clear Formats) (#886, #890, #894, #897, #909); an edit computes every formula without a value; relational numeric criteria match numbers only (#798); SUMPRODUCT edge ranges (#746, #755)
- ✅ **CLI and I/O** — `view --eval` warns `NOT_CONVERGED` and gates under `--strict` (#917) and follows precedents across sheets; removed last hyperlinks stay removed (#895) and range hyperlinks split at edited cells (#925); atomic writes honour the umask (#868); `IO_READ` names the resolved path (#870); raster export hints (#866, #867)

**New in 0.26.0** (2026-11-12) — criteria and lookups follow desktop Excel, deterministic dynamic cycles, one parse per formula per recalculation, and supply-chain hardening; two **Breaking** entries and two binary changes:
- ✅ **Criteria and lookups as in desktop Excel** (#774, #773, #780, #731, #724, #775, #693) — wildcards match text only, `~` escapes and `"=op"` read as Excel reads them, `<>` criteria count error cells, MATCH/XMATCH/XLOOKUP/VLOOKUP/HLOOKUP share one exact test, rich text is text (`ISTEXT`, UNIQUE, SORT), COUNTBLANK counts empty text and takes a reference only; each is a marked behaviour change
- ✅ **Circular references** — a cycle through a reference computed at run time (INDIRECT, OFFSET, INDEX at ROW(), `x#`) fails with the same `Circular reference through …` error on every run (#828, #829); a running total through `INDEX(…, ROW()-1)` is no longer one (#743, #745)
- ✅ **Recalculation** — each formula is parsed once per pass (#790); whole-column lookups share the pass's used-range memo (#747); numeric-text criteria windows are sized exactly (#842); ROW/COLUMN position arrays are lazy (#735) and reference aggregates skip absent blank borders (#736)
- ✅ **Functions and fixes** — `SLN`, `SYD` (#684), `ISNONTEXT` (#775), two-argument `IF` (#723, **Breaking**: `IfArgs`), array fallbacks in `IFERROR`/`IFNA` (#754), INDEX over a value (#725, #753), ROWS/COLUMNS of an error (#725), `x#` on a non-spilling formula (#803), `#NUM!` for invalid date serials and bounded numeric text (#726), names like `B2_x` after a range's `:` (#841); `TExpr.RangeLocation.Binding` noted late as **Breaking** from 0.24.0
- ✅ **CLI and I/O** — `xl sheets` lists preserved macro, international macro, chart and dialog sheets and `xl lint` reports a `macro-sheet` finding (#788, binary: `LightMetadata.preservedSheets`); `--stream putf` drags over a range (#789); spill-aware `sort` and streamed writes (#738, binary: `WorksheetMetadata.clearContents`); streaming dynamic-array round trips (#749); `eval --with` through OFFSET/INDIRECT readers (#763); `evala --at` validation (#727); international macro sheets in `xl lint` (#791)
- ✅ **Supply chain** (#833–#839) — checksummed dependency lock, dependency age policy and a compatible dependency refresh, actions and pre-commit hooks pinned to verified commits, release jobs without shared caches, verified launcher and release downloads with a `SHA256SUMS` release asset, and agent credentials read only from the environment or a local `.env`

**New in 0.25.0** (2026-10-19) — recalculation speed and memory (#767), shared-string hygiene (#768, #781, #783) and five smaller fixes and additions; three **Breaking** entries:
- ✅ **Faster, leaner recalculation** (#767) — per-pass caches (used ranges, defined-name resolutions, criteria column slices), an equality criteria index for COUNTIF(S), SUMIF(S), AVERAGEIF(S), MINIFS and MAXIFS, and a compact dependency graph with range and segment nodes (92.5M edges to 116k on the 10k-row benchmark book); a synthetic 187,699-formula workbook shaped like a real customer book goes through `writeChecked` in about 7.6 s under a 4 GB heap, where 0.24.1 ran out of memory; results unchanged, pinned by property tests and a non-blocking CI `perf` job
- ✅ **One canonical evaluation order** (#767) — whole-workbook recalculation takes the top-left ready formula next instead of the formula set's hash order; `RecalcResult.errors` and seeded `RAND` draws follow it, and a parallel recalculation returns exactly the sequential result (**Breaking** behaviour)
- ✅ **Unreferenced shared strings removed on write** (#768, **Breaking** behaviour) — text an edit removes no longer rides in `xl/sharedStrings.xml`; `WriterConfig.compactSharedStrings` / `--compact-strings` drop every unreferenced entry (**Breaking** binary: `WriterConfig` gains a field)
- ✅ **One shared-string index rule** (#768, #781, #783) — every reader, the writer's scan and the `shared-string-orphan` lint read a `t="s"` value as desktop Excel does; appending strings never gives a copied cell's out-of-range index a value; formula escaping keeps the positions a copied macro sheet or revision log references
- ✅ **Smaller fixes** — a criterion with no `*` or `?` compares `~` literally (#765); `T()` (#684); `--max-size` works with `lint` and `batch --dry-run`, and a global a verb does not take is a `USAGE` error naming the flag (#766); a workbook with an Excel 4.0 macro sheet, chartsheet or dialog sheet in `<sheets>` reads, and the sheet is kept byte for byte on write (#785)

**New in 0.24.1** (2026-10-14) — one fix, from a review of the `--with` stale-reader search:
- ✅ **`eval --with` through range-slot names** (#761) — a cached formula that reads an overridden cell through a defined name in a function's range argument (`SUMIF(rng,">0")`, `COUNTIF(rng,">5")`, `VLOOKUP(x,tbl,2)`), or through a name that sizes `SUMIF`'s or `AVERAGEIF`'s sum range (`SUMIF(rng,">0",Data!C1)` sums C1:C2), drops its cache under `--with`, as one reading the name as a value already did
- Follow-up filed: #763 (readers through OFFSET or INDIRECT, directly or in a defined name, keep their caches under `--with`)

**New in 0.24.0** (2026-10-12) — Excel parity in the evaluator, from three runs: the Weaver dogfood of 0.23.1 (five CLI findings, seven clusters, #683), wave 31's sweep of the wave-30 follow-ups (#697, then #698–#704), and wave 32 (#705–#722, #756, #757), every evaluator change pinned against LibreOffice; eighteen **Breaking** entries:
- ✅ **Plain cells evaluate as Excel's legacy formula** — implicit intersection in value positions (`=SUM(A1:A10*E1:E10)` in row 5 is A5*E5), array contexts keep dynamic-array semantics, and 74 scalar functions lift over arrays (`=SUMPRODUCT(--ISNUMBER(r))`)
- ✅ **Dynamic-array authoring** (#714) — `putf --array` / batch `"array": true` write Excel 365 anchors with cached spills, `cm`/`xl/metadata.xml` survive every write, writes into a live spill are refused, and `IMPLICIT_INTERSECTION` warns when a plain cell would differ from its array value
- ✅ **`xl eval --at <ref>`** (#715) — evaluates a formula as the plain cell it would be at `<ref>`; `eval`/`evala` analyse only the formula's own precedents and `--with` overrides reach every reader
- ✅ **References as values** — XLOOKUP returns a reference (a whole row or column, #713), the `:` operator joins returned references (`=SUM(A1:INDEX(A:A,COUNTA(A:A)))`), ROW/COLUMN over a range are arrays (#712), dynamic named ranges and LET names work in range arguments (#710), OFFSET sizes like its base
- ✅ **Whole columns count as Excel counts them** (#711, #750) — blank tails past the used range in SUMPRODUCT, COUNTIF(S) and COUNTBLANK; whole-axis arrays (`A:XFD`, `A:A*{1,2,3}`) evaluate exactly through a sparse `ArrayResult` (box + fill) and `Aggregator.combineN`, in milliseconds, never built cell by cell
- ✅ **Lookup and error parity** — one `#N/A` error channel for every lookup, its reason named in the recalc summary (#692); `LOOKUP`/`XMATCH` (#670); Excel's lookup and financial error codes; text in a typed scalar argument is `#VALUE!` (#709); union/intersection operators, array constants and `TRUE()` parse (#669); flat operator chains of any length (#680)
- ✅ **Number formats** — text sections and integer padding (#693), the 11-character General display and scaling commas (#672), extreme stored exponents without throwing (#689, #707), date serials 1–59 (#688)
- ✅ **Renders, diff, deps, `--strict`** — conditional formatting painted in SVG/HTML/PNG (#497), Excel's text spill and row autofit; `diff` compares sheet structure; `deps`/`cell` collapse a range to one node; a failed `--strict` gate writes nothing (#677); raster backends verified before publishing (#690)
- ✅ **Fidelity** — `Sheet1!#REF!` parses and survives writes (#694, #687 heal + `anchorarray-qualifier-corrupt` lint), every `definedName` attribute kept (#696), spill anchors stay anchors through recalculation (#695), defined-name walks stack-safe and linear (#691)

**New in 0.23.1** (2026-09-15) — wave 30: the 0.23.0 dogfood (103 probes over the CLI, the scripting library and the tjc-modeling template lane; every recorded 0.19.x quirk re-tested as fixed) filed seven issues, run as six adversarially reviewed clusters, then six automated review rounds on the PR; three **Breaking:** entries:
- ✅ **Typed `#N/A` on legacy lookups** (#662) — a VLOOKUP, HLOOKUP or MATCH miss is the error value XLOOKUP already returned, so IFNA, ISNA, ISERR, IFERROR, ISERROR, ERROR.TYPE and an IF condition all see it; `=IF(ISNA(VLOOKUP(miss)),0,1)` caches 0; an unguarded miss caches `#N/A`; index below 1 is `#VALUE!`, past the table `#REF!`
- ✅ **Batch `putf` parses before writing** (#663) — every shape, in memory, under `--stream` and `--dry-run`, and the `--stream putf` verb; `BATCH_OP_INVALID` with the verb's caret diagnostic; `xl lint` gains repair-tier `formula-unparseable`, judged from the text (an open delimiter, an unterminated string, a trailing operator) so grammar gaps the parser has not learned (#669, #680) are never findings, with a findings-preserving prefilter
- ✅ **rsvg-convert on stdin** (#664) — no `-` positional; the default PNG chain works on librsvg 2.40 through 2.61
- ✅ **Excel's General text rule** (#665) — `&`, CONCATENATE, text-typed arguments and `TEXT(x,"General")` render 15 significant digits with trailing zeros stripped and a 20-character plain/E switch (`NumFmtFormatter.generalText`, overflow-safe across the whole scale range); `="Total "&B8` is `Total 1070`
- ✅ **`General` and scaling commas in custom formats** (#666) — `General"A"` renders `2021A`; `$#,##0.0,,"mm"` renders `$1.5mm`; display only
- ✅ **CLI polish** (#667) — CSV `import` dates carry the date format; `-o` on a read-only verb names the flag; `describe --full` lists the lifted print names
- ✅ **Skill drift** (#668) — the xl-cli and xl-scripting skills match the 0.23 binary and library
- Follow-ups filed from the reviews: #669–#678, #680, #681

**New in 0.23.0** (2026-09-14) — wave 29: every open issue triaged into twelve shared-logic clusters, then adversarially reviewed (51 findings fixed before release); thirteen **Breaking:** entries:
- ✅ **OOXML fidelity** (#557, #595, #593, #566, #649) — sheet rels planned before emission and table parts keep their source numbers; totals rows survive a write; `Fill.Pattern` with `Option[Color]` so every texture round-trips; TAB/LF/CR in attributes as `&#9;`/`&#10;`/`&#13;` on both writers (the StAX backend is an xl-owned tag writer)
- ✅ **`xl lint` coverage and tiers** (#460, #567) — `empty-inline-str`, `mc-ignorable-undeclared`, `dxf-id-out-of-range`, `unreferenced-part`, `shared-string-orphan`; `repair` findings exit 1, `hygiene` exit 0 unless `--strict`; Excel 4.0 macrosheets scanned
- ✅ **Iterative recalculation** (#537, #482) — Gauss–Seidel within a cycle by default in row-major grid order (Excel's iteration model; `IterationScheme.Jacobi` opt-in), parse-once fixpoints, `AggregateMemo`, stalled-component exit with one verdict string for the summary and `--strict`
- ✅ **Render** (#500, #501, #502) — one `renderedContent` resolver per cell; non-text that does not fit is `####` under every alignment; General alignment and measured overflow
- ✅ **Defined names** (#538, #462) — case-insensitive mutation, scoped `withDefinedName`/`removeDefinedName`, `xl name add|rm -s`, batch `define-name`/`remove-name`, all recalculating their readers; `DefinedName` exported to the prelude
- ✅ **`--no-recalc` structural writes** (#509) — `StructuralCachePolicy`; the CLI keeps only provably unaffected caches and marks `fullCalcOnLoad` (LibreOffice ignores the marker, verified by `LibreOfficeOracleSpec`)
- ✅ **Formula model** (#479) — the bare expression is canonical at every entry (trim, one `=`, trim); `CellValue.formula` is total
- ✅ **Records** (#614) — `@header`, `RowCodec.withHeaders`/`headers`/`headerKey`; duplicate headers refused under the matcher's key
- ✅ **CLI contract** (#618, #516, #517) — `--json` `data` is always an object; `writeToBytes` in memory; `XL_SPILL_DIR` for the streaming writer and the resvg scratch
- ✅ **Grammar generator** (#653 item 4) — `FormulaGrammarSpec` over the grammar Excel writes; `.5` literals, `NOT(`/`NOT (` binding, `YEARFRAC` basis 0, quotes in sheet names fixed

**New in 0.22.0** (2026-09-08) — the 0.21.0 dogfood's follow-through (#646, #647, #648, #650); twelve **Breaking:** entries, each a behaviour fix toward Excel or the contract:
- ✅ **Named cell styles survive every write** (#610) — `cellStyleXfs`, `cellStyles`, `tableStyles`, `colors` and the styles `extLst` ride through the in-memory writer verbatim (`PreservedStyleParts`), every `cellXf` keeps its `xfId`, source cellXfs are registered positionally; `"` written verbatim in element text (#611)
- ✅ **Unbounded `--stream view` streams** (#635) — csv/json/markdown as a `Payload.Streamed`, row by row, inside the `--json` envelope too; the 1M × 41 dogfood dump completes in a 384 MB heap. `xl schema --json` publishes each verb's `stream` (`o1`/`backend`/`refused`) and `refusedWith` (#638); the shared-string table is a value (`ExcelIO.loadSharedStrings`) parsed once per run and shared with `cell` (#640)
- ✅ **Formula semantics per Excel** — a structural delete writes `#REF!` for the deleted reference alone (#629); `COUNT`/`COUNTA`/`COUNTBLANK` error semantics (#630); the seven modern error values (`#SPILL!` … `#GETTING_DATA`) as `CellError` cases plus `ERROR.TYPE` (#630); a single cell in a range slot as `RangeForm.Cell` and `SUMIF`/`AVERAGEIF` sizing `sum_range` to `range` (#631); `OFF_GRID_REF` warning, `--strict`-gated, for references dragged off the grid (#628); AutoFit measures cached values, never formula text (#613)
- ✅ **CLI contract cleanup** — `INVALID_ARGUMENT` (#617) and `NAME_NOT_FOUND` (#626) typed errors; `--help` on stdout, exit 0, as an envelope under `--json` (#620); one `No such file` diagnostic for every verb (#621); `diff` compares caches with a `kind` per changed cell (#607); `filter --limit 0` = no limit and a `{matched, shown, truncated, limit, rows}` document (#639); `stats`/`view` take `B:B`/`3:3` spans and an empty `stats` is a result with `NO_NUMERIC_VALUES` (#641); positional-path hint (#619); `Excel.readSheet` returns `XLResult[Sheet]` and every `SheetNotFound` names its candidates (#615); `rename-sheet` refusal punctuation (#644); `xl-agent` traces record the sandbox exit code (#622)

**New in 0.21.0** (2026-09-08) — agent-first Wave 2a (ADR-017) plus the dogfood fixes it surfaced:
- ✅ **The `Edit` algebra** (#582) — `com.tjclp.xl.ops.Edit`, 49 cases, one vocabulary for every batch op and mutating verb; `Edit.applyAll` (all-or-nothing), `Edit.plan` (semantic dry-run), `Edit.validate`, `Edit.lower`/`Patch.toEdits`, `EditSchema`; a refusing `FormulaSupport.textOnly` and xl-evaluator's `EvalFormulaSupport`; `wb.edit`/`sheet.edit` in the prelude; seven laws as ScalaCheck properties; the CLI's fill/copy/sort/clear/autofit/group kernels moved into `Sheet`
- ✅ **`RowCodec` records** (#590) — `final case class Order(...) derives RowCodec`; `readRows`/`readRowsByHeader`/`columnHeaders`/`columnOf`/`putRows`/`putRowsWithHeader`/`putTable`; typed `RowCodecError`; ADR-008 amended
- ✅ **`CellRecord` + `SheetSource`** (#585) — one cell projection behind every read verb from two strategies (loaded workbook, O(1) streaming); typed `--json` for `search`/`stats`/`cell`/`filter`; `view` without a range shows the used range; `filter --stream`; a property law pins byte-equal payloads from both sources
- ✅ **Scripting completions** (#589) — `Excel.writeChecked` (compute only the uncached formulas, write, return the `RecalcResult`), `readSheet`, `readMetadata`, `modifyR`, `orExit`/`exitMessage` (the CLI's `renderDiagnostic`), `Sheet.collapseRows/Cols` + `expandRows/Cols`
- ✅ **Contract as a CI gate** (#592) — golden runner, generated-docs drift and `ContractSpec` as a job, `scripts/smoke-cli-contract.sh` against the assembly JAR and every native binary; the xl-agent grader reads `--json` envelopes only and locks the skill zip to the binary's release
- ✅ **`_xlfn.` remainder** (#577, #588) — CF/DV/defined-name formulas through `FormulaStorage`; `xlfn-missing` lint; `FunctionFlags.volatile`
- ✅ **Dogfood fixes** — an edit no longer withdraws caches of unparseable formulas it cannot reach (`ReferenceScan`/`DependencyGraph.editCone`, #606); whole-column/row forms (`RangeForm`) survive print, drag and structural edits, error literals parse (`TExpr.ErrorLit`), off-grid drags write `#REF!` (#612); typed `RESOURCE_LIMIT`/`MEMORY_PRESSURE` under `MemoryGuard` instead of a raw `OutOfMemoryError` (#636); `--stream search` stops at `--limit` with `totalExact` and `--total` (#637); typed, located `rename-sheet` refusals (`FORMULA_ERROR`, `SheetRenamer.renameLocated`) and quoted sheet qualifiers in `cell` (#608, #609)
- ✅ **Platform shims** (ADR-016 Wave 25 A1, #542) — `java.security`/`java.awt`/`java.util.zip` each behind one file (`platform.Sha256`, `render.TextMeasure`), byte-identical output; ASCII-only column letters; the native `xl` reports its build version via `BuildInfo`; ADR-016 itself deferred with re-entry triggers

**New in 0.20.0 "Contract"** (2026-09-07) — the agent-first CLI and scripting contract (ADR-017 wave 1) on top of the Excel-parity and calculation-integrity waves:
- ✅ **One CLI contract** — a 0/1/2/3 exit table (ok / findings / usage / failed), errors and `Warning[CODE]:` notices on stderr, one seven-key `--json` envelope for every verb, one sheet rule (`Resolve`) on every path, globals anywhere on the command line, a registry behind all 32 batch ops, and `xl schema`/`batch --schema`/`functions --json` publishing the surface; 86 goldens pin what an agent sees
- ✅ **`describe`, `audit`, `deps`** — orient, find what is broken (cached errors, uncached/unparseable formulas, cycles, unresolved names), trace a number; backed by `QualifiedGraph`/`WorkbookAudit`/`WorkbookSummary`, also in the prelude
- ✅ **Excel-parity wave** (#556, #561, #562, #564, #565, #480) — post-2007 functions stored as `_xlfn.NAME` and LET/LAMBDA parameters as `_xlpm.`, dates render as serials in text positions, DATE normalizes overflow, AND/OR fold ranges, error-literal criteria match error cells, `^` is left-associative
- ✅ **Calculation integrity** (#499, #563, #507, #504, #508, #569–#572) — uncached inputs evaluated before use, stale caches withdrawn after failures, scenario-table skips reported, authored formulas validated
- ✅ **Library** — `Sheet.putAt`/`styleAt`/`mergeAt`/`commentAt`, `Workbook.named`, bounded `ARef` navigation, typed reads see cached formula values (#477), `RecalcOptions`, `rename-sheet` rewrites references (#559), property-only rows emitted once (#558), case-insensitive sheet-name uniqueness
- ✅ **Toolchain** — Scala 3.9.0 LTS, Temurin 25 pinned in `.mill-jvm-version`, Claude Code remote sessions (#554); `calcChain.xml` dropped on dirty writes with a `calc-chain-stale` lint (#555)

**New in 0.19.3 "Namesake"** (2026-08-14) — defined-name resolution indexed:
- ✅ **Defined-name lookup is O(1)** (#535/GH-536) — name resolution was a linear scan of the name table and dynamic-name classification ran it per sheet × name (O(sheets × names²) per recalc); a production 96,384-name model went from >33 min (unfinished) to 8.2s, its `iterate="1"` original converges in 2/300 rounds in 8.4s, a 126,510-name sibling exhausting 400 rounds completes in 27s. Lazy per-metadata `DefinedNameIndex`, first-declared-wins, per-code-point case folding ≡ `equalsIgnoreCase`, property-tested against the scan it replaced. Follow-ups: #537 (iterative-path costs), #538 (mutation-API case sensitivity)

**New in 0.19.2 "Fixpoint"** (2026-08-08) — recalculation & seeding integrity (wave 24) + the perf stack + two lint corruption classes:
- ✅ **Recalculation 7–37× faster** (#521, #523, #524) — linear Kahn core, memoized range-edge expansion, aggregate-fold memoization w/ single-flight, stack-safe Tarjan; 9,900×SUM(5000): 47.9s→1.30s, 200k book: 95s→13.8s; SIGTERM now kills a mid-recalc process in ~2s (#519) and `recalc --parallel N` ships equivalence-gated (#520)
- ✅ **`external-ref-dangling` lint** (#525/#527) — dangling external-workbook ordinals (the cross-workbook sheet-transplant class; a field incident lost 935 formulas to Excel repair while lint read clean); #526 tracks the adoption/remap API
- ✅ **`defined-name-invalid` lint** (#528/#530) — same-scope defined names colliding under Excel's case/width/kana-insensitive comparison (g/ｇ, html/ＨＴＭＬ — legacy fossils Excel removes, sometimes silently), 255-char limit, whitespace/control chars; suffix-less MS externalLinkPath rel types whitelisted (#529)
- ✅ **Opt-in wave-parallel recalculation** (#520) — `Workbook.recalculateParallel(N)` / `xl recalc --parallel N` evaluates independent static waves concurrently, pins one clock generation, and folds results deterministically; dynamic references remain in the sequential evaluate-last bucket and iterative books retain their sequential SCC fixpoint
- ✅ **One pass = the global fixpoint** (#492, #491) — iterative recalculation walks the SCC condensation in dependency-first order instead of splitting into preOrder / one flat Jacobi / postOrder, so no read can fall back to a stale cache and re-recalculating a correct multi-SCC circular book no longer corrupts it. `RecalcResult.cycles` / `.unconverged` / `.certified` report per-component verdicts
- ✅ **Cycles warm-start from numeric caches** (#469) — zero-seeding no longer wipes valid caches of mutually-ISERROR-guarded pairs
- ✅ **Data-table what-if lanes evaluate their precedent cone** (#493, #494) — acyclic grids no longer seed silently FLAT, guarded XIRR corners seed real rates, and a guard resolving to its error arm surfaces as `ErrorGuardFired` instead of banking its text arm
- ✅ **Structural edits refuse to tear a data-table interior** (#495) — was a silent degrade to constants that `data-table-torn` could not see
- ✅ **Cache-safe CLI writes** (#468, #481, #496) — dirty-cone-scoped recalc, `--no-recalc`/`--preserve-caches`, `--strict` exit codes on write verbs, `batch` honoring declared `calcPr`; a failed gate writes nothing (#677)
- ✅ **`####` for overflowing numbers in the raster** (#459) — was a leading-digit clip that rendered a plausible wrong number
- ✅ **115 functions** (#476 — SEARCH, N, HYPERLINK; #511 — IFNA, NA, ISNA, completing the error-guard family); **the error guards now see an error cached inside a formula cell** (#512 — `ISERROR` over a recalculated formula cell answered FALSE); hidden rows/cols in `view` (#474); streaming numFmt parity (#475); VLOOKUP/HLOOKUP date keys (#488)

**New in 0.19.1** (2026-08-04) — field hardening, waves 23 + 23b (#478/#487):
- ✅ **Circular-book data-table seeding** (#453) — the seeder fixpoints cycle members per axis combination under the book's CalcPr instead of pinning them at loaded caches (grids no longer seed silently FLAT); `seedDataTablesReport()` + IterativeCalc overloads
- ✅ **`RecalcResult.converged` / `iterationsUsed`** (#454) — maxIter exhaustion distinguishable from convergence; CLI recalc honors declared `calcPr iterate="1"` (#461)
- ✅ **Reprint integrity** (#455, #484) — structural edits preserve associativity parentheses and serialize Excel's file form; scripting `<f>` leading-`=` canonicalized + `formula-leading-equals` lint (#456)
- ✅ **Evaluator wrong-value classes dead** (#466, #467) — text-operand criteria (`"<>x"`, `">m"`, non-blank `"<>"`) evaluate with Excel semantics; MATCH/XLOOKUP comparator is total (blanks match nothing, DateTime-by-serial, cell-ref lookup values dereference)
- ✅ **Write-integrity guards** (#470, #471, #472, #473) — `copy(sheets=…)` reductions honored under preservation; fresh-write style plane re-registered (numFmt by code, dxfs carried); structural edits refuse past-bounds shifts and rewrite general defined names
- ✅ **Native image opens name-bloated books** (#457) — JAXP limits lifted (62k–110k definedName banker files); lint accepts `xlPathMissing` external links (#458)

**New in 0.19.0** (2026-08-03):
- ✅ **Column/row default styles** (#445) — `<col style=>` / `<row s= customFormat="1">` emit on both writer backends (StyleIndex-remapped like cell styleIds) AND parse back, so read→modify→write keeps source column styles; `Sheet.withColumnStyle`/`withRowStyle` author the sheet-wide-body-font-without-Normal mechanism
- ✅ **Sheet view modes** (#446) — `SheetView.view` (normal/pageBreakPreview/pageLayout) + `zoomScaleNormal`/`zoomScaleSheetLayoutView`/`topLeftCell`, set-or-remove with foreign values riding preservation
- ✅ **Excel-canonical XML forms** (#448) — integral `sz`, 17-sig-digit plain tints (`tint="0"` omitted), bare gray125, derived `outlineLevelRow/Col` summary attrs; **theme-index swap fixed** — SAX path + comments wrote Dark2 as Light2 via `slot.ordinal`; the streaming `--stream style` codec had the same ordinal swap until the #659 review (Dark1/Light1, Dark2/Light2), now on the shared index table
- ✅ **DateTime arithmetic** (#449) — `=end-start` day counts, `=date+30` offsets, and MIN/MAX/COUNT/SUM over date columns evaluate via `dateTimeToExcelSerial` (the writer's conversion); result is a serial Number, booleans stay skipped in aggregates
- ✅ **Data-table lints + `xl recalc --tables`** (#442) — `data-table-torn` (5 tear classes incl. del-flagged records) + `data-table-unseeded` (autoNoTable doctrine), DOM/SAX finding-identical, O(1) streaming; `recalc --tables` seeds after recalculation, default pinned-cache path byte-identical
- ✅ **ca/aca + del1/del2 fidelity** (#435) — plain-formula calc flags on `FormulaKind.Normal(aca, ca)` survive every path (source-breaking: `FormulaKind.Normal()`); input-deleting structural edits keep the record del-flagged with caches intact

**New in 0.18.0** (2026-07-29):
- ✅ **Two-variable Data Table authoring** (#419) — `sheet.dataTable(range, rowInput, colInput)` authors native `<f t="dataTable">` records with autoNoTable-safe cache seeding (design-panel-verified against Excel fixtures); the house sensitivity engine is authorable
- ✅ **AutoFilter + outline grouping CLI** (#432, #421) — `xl autofilter <range>`/`--clear`, `group-rows`/`group-cols`/`ungroup-*` + 5 batch twins (32 ops); authored filters shift under structural edits
- ✅ **Underline enum** (#423, breaking w/ deprecated bridge) — singleAccounting/doubleAccounting round-trip typed; **configurable Normal font** (#425) — `WorkbookMetadata.defaultFont` on both backends
- ✅ **CELL()** (#424, #959, #982) — filename/address/row/col/width/contents/type/format/color/parentheses arms, volatile (109 functions); **name→name chains in range slots** (#411)
- ✅ **Pie per-slice colors** (#418) — `--series-colors` → typed `Series.pointFills` → `<c:dPt>` fills

**New in 0.17.0** (2026-07-29):
- ✅ **numFmt parity everywhere** (#408, #410) — StylePatcher delegates to NumFmt.builtInId (streamed Decimal/Percent/Currency ids 2/9/7 match in-memory); NumFmtFormatter built-in arms render via FormatCodeParser (PercentDecimal shows Excel's 15.60%)
- ✅ **Batch values[] op-level format** (#416) + **usage errors name flags, lint positional file** (#422)
- ✅ **Sheet lifecycle bookkeeping** (#434, #417) — localSheetId remap on remove/insert/reorder; removal-orphan chart/drawing part pruning (shared parts survive)
- ✅ **Comment round-trip fidelity** (#433) — no duplicate author prefix; run colors survive via raw rPr preservation
- ✅ **sheetFormatPr write path** (#426) + **Sheet.named dynamic factory** (#420)

**New in 0.16.0** (2026-07-29):
- ✅ **Array/data-table formula records survive rewrites** (#430) — `<f t="array" ref>` and `<f t="dataTable" ref dt2D dtr r1 r2 del1 del2 ca/>` are modeled per cell (`FormulaKind` on `CellValue.Formula`) and re-emit byte-exactly through dirty sheet regeneration on every writer (DOM, SAX, streaming); two-variable Data Tables no longer bake to static grids on `put`. DataTable caches are pinned (recalc/copy/eval never parse the derived `TABLE(...)` display text); StructuralEditor shifts record payloads, degrades interior-tearing edits to cached constants, and sets `del1`/`del2` when a delete removes an input cell (#435); plain-formula `ca`/`aca` ride on `FormulaKind.Normal` (#435); CLI shows `{=TABLE(A1,A2)}` braces + JSON `formulaKind`, and `putf` rejects top-level `TABLE(` (authoring lands with #419); new `formula-records.xlsx` corpus fixture rides every round-trip/parity law
- ✅ **Structural edits stop poisoning files** (#427/#428/#429) — equals-free `<f>` re-print with caches invalidated then **re-baked by a global recalc before write** (#352 contract); range shifts clamp at row 1,048,576/col XFD (full-axis `A:A`/`1:1` shapes preserved); Excel-authored dataValidations, print areas, tables, and preserved autoFilter shift with the edit via the `SqrefShift` engine
- ✅ **Positional `put` smart detection** (#431) — currency/percent/ISO-date/number/boolean detection at batch parity incl. `--stream` (with style-preserving detected formats); `--no-detect` opt-out; explicit `format:"date"` on unparseable input errors instead of writing text dressed as a date
- ✅ **Bytes-read preservation parity** (#412) — `SourceContent.OnDisk | InMemory`; `write(read(path)) ≡ write(readFromBytes(bytes))` law-tested byte-identically (breaking: `SourceContext.sourcePath: Path` → `content: SourceContent`; `fromFile` unchanged)
- ✅ **`xl lint` extensions** (#413) — chartsheet/dialogsheet order tables, externalLink r:id chain, `[Content_Types]` registration, O(1) SAX mode, and `ref-out-of-bounds` (flags over-max ranges Excel refuses; previously reported clean)
- ✅ **Suite flake removed** (#414) — the wall-clock single-pass race is now structural (100/100 under saturated load)

**New in 0.15.0** (2026-07-17):
- ✅ **numFmt round-trip fidelity** (#404) — `<numFmts>` declarations survive read→write verbatim (built-in-equal codes like `"0.00%"` no longer degrade to `General`); total `NumFmt.formatCode` inverse; whole-code `"General"` renders correctly (incl. `TEXT(n,"General")`)
- ✅ **Range-date serial coercion** (#405) — XIRR/XNPV date ranges and NETWORKDAYS/WORKDAY holidays accept raw serial Numbers; post-round-trip recalc no longer poisons returns blocks
- ✅ **Variadic blank-arg parity** (#395) + **decoder coercion edges** (#396) — direct blank refs ignored by COUNT/COUNTA/AVERAGE (`=AVERAGE(blank,blank)` → `#DIV/0!`); `decodeAsInt`/`decodeAsDate` mirror ScalarCoercion (Empty/Bool/cached-formula arms)
- ✅ **Names + sheet-qualified refs in range-typed slots** (#394) — `=VLOOKUP(x, named_table, 2)`, ad-hoc `=XIRR(S!A1:B1,…)`, sheet-scoped names (`=Model!case`), `.`/`\` in names; new `RangeLocation.Name`/`TExpr.SheetNameRef`; latent cross-sheet wrong-sheet bug fixed for INDEX/MATCH/XLOOKUP/XIRR/NPV
- ✅ **Chart series styling** (#407) — every series emits type-appropriate `<c:spPr>` (bar fills, line strokes, pie per-slice `dPt`) cycling `DefaultTheme.accents`; `Series.fill`, `chart add --series-colors`, `chart` batch op (27 ops), `<c:tx>` always emitted — LibreOffice renders chart output out of the box
- ✅ **`xl lint`** (#397) — raw-zip validation of CT child order + r:id resolution (exit 0/1/2, `--format json`); preserved CT_Workbook children re-emit in schema position; hyperlink `#` normalization (#406)

**New in 0.14.0** (2026-07-16):
- ✅ **Excel error values as first-class results** (#344) — `=1/0` evaluates to `#DIV/0!` (IFERROR/ISERROR-catchable, cached as `t="e"` cells) instead of failing the formula; aggregates/logical folds/comparisons propagate per Excel policy (COUNT-family still skips); op-level `#NUM!`/`#DIV/0!`/`#N/A` codes; `#N/A` dimension padding; `"TRUE"`/`"FALSE"` text coerces in conditions; host failures stay loud — the boundary is law-tested (`RecalcResult.excelErrors` vs `errors`); design record `docs/design/error-propagation.md`
- ✅ **Full calcPr authoring** (#400) — `calcMode`/`fullCalcOnLoad`/`calcId` join the iterate triple; the TJC house `<calcPr>` authors byte-exactly; last tjc-modeling zip patch retired
- ✅ **xl-agent robustness** (#344) — bounded `pause_turn` auto-resume with preserved container id, errored tasks counted in summaries, skill traces never overwritten by the engine fallback

**New in 0.13.0** (2026-07-16):
- ✅ **Defined-name resolution** (#384) — `=IF(case=2,…)`, `=entry_mult*ltm_ebitda` evaluate; sheet-scoped shadowing, name-chains with cycle guard, dependency-graph edges; was 926/1,571 probe rejections on a real LBO
- ✅ **Opt-in iterative recalculation** (#373) — `recalculate(IterativeCalc(maxIter, maxChange))` fixpoints declared cycles (circular debt schedules verify; since #482 a Gauss–Seidel sweep within each cycle in row-major grid order — Excel's iteration model, not verified against Excel's calc chain — with `IterationScheme.Jacobi` as the opt-in previous-round scheme; #537 stops a cycle whose member fails every round at the first replayed round that consumes no randomness, `SccReport.stalled`); calcPr authoring for scratch workbooks
- ✅ **Coercion parity** (#385) + **MROUND** (#386) — serial Numbers in date positions, blanks as 0 in scalar numeric contexts (aggregates still skip); 108 registry functions
- ✅ **Parser parity** (#355, #374) — percent postfix operator with Excel precedence and byte-identical round-trip; leading unary plus preserved through print
- ✅ **Appearance round-trip** (#372, #382, #358) — freeze panes read into the model (incl. scrolled panes), `tabSelected`, `Sheet.tabColor`; CLI: `sheet-view`, `tab-color` (theme syntax), `page-setup`, `header-footer`
- ✅ **Authoring API** (#375, #379, #380, #361, #360) — data-validation dropdowns (typed + preserved), Patch comment/CF cases, `Align.textRotation`, `Column.parse` runtime handles, `Excel.writeRecalculated`
- ✅ **CLI tooling** (#356, #357, #324, #359) — batch `putf` format field, JSON `formula` field, `cf add`/`cf list`, actionable rasterizer diagnostics with native-image awareness

**New in 0.12.7** (2026-07-16):
- ✅ **Property-only rows survive scratch writes** (#381) — rows with only `RowProperties` (no cells) emit `<row>` on the default backend; backend parity pinned by tests
- ✅ **Cached DateTime on formula cells** (#378) — `=TODAY()`/`=EDATE()`/`=EOMONTH()` caches serialize as Excel serials (`t="n"` + `<v>`) on all three writer backends; streaming writer gained cached-Text `t="str"`
- ✅ **Schema-valid comment rich runs** (#383) — `<rFont>` per CT_RPrElt (was styles-shape `<name>`); openpyxl opens XL-authored comments; reader accepts both dialects
- ✅ **Identity-named modified-sheet parts** (#327) — no duplicate-zip-entry failure on Excel-reordered sources; physical writes, sheet rels, and workbook rels derive from one path
- ✅ **Comment-removal package pruning** (#328) — dropping a sheet's last comment prunes CT overrides, sheet rels, and legacyDrawing (resolved-path-aware, openpyxl dialect included)
- ✅ **Default theme part for scratch theme colors** (#387) — `Color.Theme` styles/dxfs ship `xl/theme/theme1.xml` + override + rel; RGB-only workbooks unaffected
- ✅ **Total recalculate() under financial divergence** (#388) — IRR/XIRR/XNPV/NPV + TVM overflow class returns per-cell errors; workbook-evaluator NonFatal backstop guarantees totality

**New in 0.12.6** (2026-07-15):
- ✅ **External-workbook references** (#353) — `[2]Book1!A1` forms parse (dedicated AST node, exact printer round-trip, anchor-aware shifting), contribute no dependency edges, and `recalculate()` pins their Excel-written caches verbatim while dependents compute from them; uncached external cells report a clear per-cell error instead of `UnexpectedChar([`
- ✅ **Batch recalculation + `xl recalc`** (#352) — cell-mutating batches end with one global recalculation (cached `<v>` for `putf` cells, errors surfaced in the summary), plus a latent fix: recalculated caches survive surgical writes of disk-read workbooks
- ✅ **Visible truncation** (#351) — `view`/`search` report `showing N of M rows` when `--limit` clips (markdown trailer, stderr for csv, `truncated`/`totalRows` in json); `--limit 0` = unlimited
- ✅ **DOCTYPE-tolerant core-part reads** (#350) — benign `<!DOCTYPE>` prologs stripped by a conservative scanner (parser stays locked down); parse errors carry line/column
- ✅ **Native-image diagnostics + arm64** (#349, #354) — Xerces message bundles registered (real parse errors on the shipped binary, release smoke test per platform); linux-arm64 native binaries join the release matrix

**New in 0.12.5** (2026-07-13):
- ✅ **Evaluator memoization + workbook-level recalculation** (#346) — recursive uncached-reference evaluation is memoized per pass, and `recalculate()` runs one topological order over the qualified (sheet!cell) graph: the recursive debt-schedule shape drops from hours (exponential in dependency paths) to milliseconds; cross-sheet cycles now report circular/blocked like same-sheet ones; cross-sheet aggregates over uncached formula cells compute correctly regardless of sheet order

**New in 0.12.4** (2026-07-09):
- ✅ **Elementwise error carriage** (#337) — array comparisons/arithmetic carry `#DIV/0!`/`#REF!`/`#VALUE!` per element (Left only on dimension mismatch, property-tested); aggregates fail loudly on carried errors (IFERROR-catchable)
- ✅ **Array-IF branch errors** (#339) — unused-branch failures demote to discarded error elements per CSE
- ✅ **Benchmark truncation diagnostics** (#340, internal) — stop_reason capture, 32K output cap + `--max-tokens`; divergence backlog in #344

**New in 0.12.3** (2026-07-09):
- ✅ **Excel comparison semantics** (#335) — ordered comparisons follow Excel's total order (case-insensitive lexicographic text, `number < text < logical`, dates by serial, empty coercion) in scalar and array paths
- ✅ **Array-aware IF + crash-free logical functions** (#333, #338) — CSE broadcast for IF/IFS, AND/OR aggregate over arrays, NOT spills elementwise; the `MIN(IF(...))` ClassCastException family is gone
- ✅ **Benchmark failure diagnostics** (#334, internal) — per-case errors in reports, partial traces survive mid-run failures

**New in 0.12.0–0.12.2** (2026-06-11):
- ✅ **Typed charts** (0.12.0, #222) — bar/line/pie via `Chart.bar`/`line`/`pie` + `Sheet.addChart` (CLI `chart add`); typed-parse-or-Preserved hybrid read, structural-edit + rename reference tracking (see LIMITATIONS §12)
- ✅ **Embedded pictures** (0.12.0, #221) — `Sheet.addImage`/`pictures`/`removeDrawing`, three anchor forms, 7-format sniffing, sha-deduped media; non-picture drawings preserved (see LIMITATIONS §13)
- ✅ **Conditional formatting** (0.12.1, #136) — `Sheet.conditionalFormat` with cellIs/expression/colorScale/dataBar/top10/text rules + `Dxf` differential formats; joins the generative round-trip law (library API; see LIMITATIONS §10)
- ✅ **LibreOffice interop** (0.12.2) — editing LibreOffice-produced workbooks no longer corrupts them; `[Content_Types]`/SST writer accounting hardened (#320–#323)
- ✅ Codec `put` paths ~2.4x faster (0.12.1, #297)

**New in 0.11.0 "Scripting"** (2026-06-10):
- ✅ **Scripting prelude** `com.tjclp.xl.scripting.{*, given}` — ONE import for scripts: core API + DSL + compile-time literals + formula evaluation + sync `Excel` + streaming `ExcelIO` + smart detection (`String.toFormatted`) + `.unsafe` boundary
- ✅ **Range fill**: `range := value` puts the value in every cell (Excel Ctrl+Enter semantics; previously a silent no-op)
- ✅ **Total ARef navigation**: `down`/`up`/`right`/`left` (default 1) for Either-free loops
- ✅ **`Workbook.upsert(name, f)`** — total update-or-create counterpart of `update`
- ✅ **`Workbook.recalculate(clock)`** — total whole-workbook recalculation returning `RecalcResult` (cached workbook + per-sheet values + per-cell `CellEvalError`s; cycles isolated, acyclic remainder still evaluates)
- ✅ **`FormattedParsers.detect`** — total smart value detection (currency/accounting/percent/ISO date/number/boolean/text), promoted from CLI-internal code
- ✅ **Per-side borders + outlines**: `CellStyle.borderTop/borderBottom/borderLeft/borderRight` and `range.outlined(style[, color])` via the new `Patch.MergeBorder`
- ✅ **Alignment indent**: `CellStyle.indent(n)`
- ✅ **Sheet view settings**: `SheetView(showGridLines, zoomScale)` on `Sheet.viewSettings` (SVG renderer respects gridline suppression)
- ✅ **Print setup extensions**: `PageSetup` gains `headerFooter`, `margins`, `printArea`, `repeatRows` (sheet-scoped `_xlnm` defined names; even/first headers + fitToPage tracked in #266)
- ✅ **xl-scripting skill** (`plugin/skills/xl-scripting/`) — SKILL.md + API reference + runnable recipes, compile-verified on CI
- ✅ **Anti-rot CI**: examples job (`scripts/test-examples.sh`) + skill-verify workflow (`scripts/verify-skill-snippets.sh`)

**Core Features**:
- ✅ Type-safe addressing (Column, Row, ARef with 64-bit packing)
- ✅ Compile-time validated literals: `ref"A1"` and `ref"A1:B10"`
- ✅ Immutable domain model (Cell, Sheet, Workbook)
- ✅ Patch Monoid for declarative updates
- ✅ Complete style system (Font, Fill, Border, Color, NumFmt, Align)
- ✅ StylePatch Monoid for style composition
- ✅ StyleRegistry for per-sheet style management
- ✅ **End-to-end XLSX read/write** (creates real Excel files)
- ✅ **Surgical modification** (read → modify → write preserves unknown parts: charts, images, drawings, comments, and inline worksheet elements — dataValidations, sheetProtection, autoFilter — preserved through edits as of 0.10.0 / C1)
- ✅ **Embedded images** (#221): `Sheet.addImage(image, at | range | anchor)` with natural-size sniffing (png/jpeg/gif/bmp), `Sheet.pictures`, `removeDrawing`; one-cell/two-cell/absolute anchors; shapes ride through as `Drawing.Preserved`; media sha-256 dedup; in-memory read/write only (see LIMITATIONS §13)
- ✅ **Typed charts** (#222): bar (clustered/stacked/percent-stacked, column/horizontal), line, pie — `Chart`/`Series`/`DataRef` model, `Sheet.addChart`/`charts`, CLI `chart add` + `add-image`; typed-parse-or-Preserved hybrid read (out-of-fence charts stay byte-preserved); structural edits + rename track chart references; value caches resolved from stored cells on write (see LIMITATIONS §12)
- ✅ **Structural editing** (0.10.0): insert/delete rows & columns shift cells, merges, row/col properties, freeze panes, and rewrite all affected formulas (cross-sheet) with `#REF!` generation
- ✅ **Named ranges & hyperlinks authoring** (0.10.0): `DefinedName` and `Cell.hyperlink` are now serialized (previously read-only)
- ✅ Hybrid write optimization (11x speedup for unmodified workbooks, 2-5x for partial modifications)
- ✅ Shared Strings Table (SST) deduplication
- ✅ Styles.xml with component deduplication
- ✅ Multi-sheet workbooks
- ✅ All cell types: Text, Number, Bool, Formula, Error, DateTime
- ✅ RichText support (multiple formats within one cell)
- ✅ DateTime serialization (Excel serial number conversion)
- ✅ **Excel Tables** (structured data ranges with headers, AutoFilter, and styling)
- ✅ **True streaming I/O** (constant memory, 100k+ rows)

**Ergonomics & Type Safety**:
- ✅ Given conversions: `sheet.put(ref"A1", "Hello")` (no wrapper needed)
- ✅ Batch put via varargs `Sheet.put(ref -> value, ...)`
- ✅ Formatted literals: `money"$1,234.56"`, `percent"45.5%"`, `date"2025-11-10"`
- ✅ **String interpolation**: `ref"$sheet!$cell"`, `money"$$${amount}"` with runtime validation
- ✅ Compile-time optimization for literal interpolations (zero runtime overhead)
- ✅ **CellCodec[A]** for 9 primitive types (String, Int, Long, Double, BigDecimal, Boolean, LocalDate, LocalDateTime, RichText)
- ✅ Batch `Sheet.put` with auto-inferred formatting (former `putMixed` API)
- ✅ `readTyped[A]` for type-safe cell reading
- ✅ **Optics** module (Lens, Optional, focus DSL)
- ✅ RichText DSL: `"Bold".bold.red + " normal " + "Italic".italic.blue`
- ✅ HTML export: `sheet.toHtml(ref"A1:B10")`
- ✅ **Formula Parsing** (WI-07 complete): TExpr GADT, FormulaParser, FormulaPrinter with round-trip verification and scientific notation
- ✅ **Formula Evaluation** (WI-08 complete): Pure functional evaluator with total error handling, short-circuit semantics, and Excel-compatible behavior
- ✅ **Function Library**: **129 registered functions plus LET** (aggregate, conditional, logical, text, date, financial, lookup, math, statistical, dynamic arrays), extensible type class parser, evaluation API. 0.10.0 added IFS, SWITCH, CHOOSE, LARGE, SMALL, RANK, PERCENTILE, QUARTILE, HLOOKUP, MAXIFS, MINIFS, OFFSET, and the spill functions SEQUENCE/SORT/UNIQUE/FILTER (#76, #120, #122); 0.11.2 added INDIRECT (GH-274), RAND/RANDBETWEEN via the seeded Rng capability (GH-115), and LET lexical bindings (GH-193) (dynamic text-to-reference resolution with deferred-bucket recalculation).
- ✅ **Dependency Graph** (WI-09d complete): Circular reference detection (Tarjan's SCC), topological sort (Kahn's algorithm), safe evaluation with cycle detection
- ✅ **Cross-Sheet Formula References** (TJC-351): Single cell refs (`=Sales!A1`), range refs (`=SUM(Sales!A1:A10)`), arithmetic with cross-sheet refs, workbook-level cycle detection (`QualifiedGraph.of(wb).sccs`)

**Performance** (JMH Benchmarked - WI-15; figures captured on an earlier release, not re-validated for 0.12.x — treat as indicative):
- ✅ **Streaming reads: 35% faster than POI for small files** (0.887ms vs 1.357ms @ 1k rows)
- ✅ **Streaming reads: Competitive with POI for large files** (8.408ms vs 7.773ms @ 10k rows - within 8%)
- ✅ **In-memory reads: 26% faster than POI for small files** (1.225ms vs 1.650ms @ 1k rows)
- ✅ Inline hot paths (SAX parser: 3.8x speedup vs fs2-data-xml)
- ✅ Zero-overhead opaque types
- ✅ Macros compile away (no runtime parsing)
- ⚠️ Writes: POI 49% faster (future optimization work - Phase 3)

**Streaming API**:
- ✅ Excel[F[_]] algebra trait
- ✅ ExcelIO[IO] interpreter
- ✅ `readStream` / `readSheetStream` / `readStreamByIndex` – read rows in bounded batches
- ✅ `writeStream` / `writeStreamsSeq` – write rows with disk-backed staging
- ✅ `writeWorkbookStream` – lower-allocation SAX/StAX write for in-memory workbooks; preserves merges, comments, tables, row/column properties, and freeze panes
- ✅ SAX/StAX write backend – opt-in via `WriterConfig(backend = XmlBackend.SaxStax)`
- ✅ Earlier benchmark on 100k rows used ~10 MB of heap and took ~1.8s to read and ~1.1s to write

**Output Configuration** (P6.7 Complete):
- ✅ WriterConfig with compression and prettyPrint options
- ✅ Compression.Deflated default (5-10x smaller files)
- ✅ WriterConfig.debug for debugging (STORED + prettyPrint)
- ✅ Backward compatible API (writeWith for custom config)
- ✅ 4 compression tests verify behavior

**Infrastructure**:
- ✅ Mill build system
- ✅ Scalafmt 3.10.1 integration
- ✅ GitHub Actions CI pipeline
- ✅ Comprehensive documentation (README.md, CLAUDE.md)

### Test Coverage

**12,430 test cases** (the 0.29.0 release branch, 2026-12-12): 12,429 passed, 0 failed, one platform-specific ACL test skipped. Counts include skipped cases.


| Module | Tests | Covers |
|--------|-------|--------|
| xl-evaluator | 5345 | parser, evaluator, function registry, dependency graph, cross-sheet formulas, recalculation, structural editing, Excel comparison total order, array CSE semantics |
| xl-core | 2090 | addressing laws, Patch/StylePatch monoids, codecs, optics, RichText, interpolation, render (HTML/SVG), styles DSL, charts, drawings, conditional formatting |
| xl-ooxml | 1795 | round-trips (cells, styles, tables, comments, hyperlinks, charts, drawings, conditional formatting), compression, security (XXE, ZIP bomb), preservation |
| xl-cli | 2435 | command parsing, batch ops, view/eval/export, streaming mode, memory guard (GH-636) |
| xl-cats-effect | 484 | XLSX and XLSB row streams, bounded heap, temporary storage |
| xl-office-crypto | 7 | password-protected Office packages, Standard and Agile encryption |
| xl-agent | 153 | benchmark engine, skill abstraction, failure-path diagnostics, release-asset resolution |
| xl (prelude) | 121 | external-consumer probes (`xl/test/src/xlprelude/`) |
| xl-testkit | 0 | placeholder (no sources yet) |


See [reference/testing-guide.md](reference/testing-guide.md) for suite structure and testing patterns.

---

## Current Limitations & Known Issues

### XML Serialization

**Formula System** (WI-07, WI-08, WI-09a/b/c/d - Production Ready):
- ✅ **Parsing** (WI-07): Typed AST (TExpr GADT), FormulaParser, FormulaPrinter, round-trip verification, 57 tests
- ✅ **Evaluation** (WI-08): Pure functional evaluator, total error handling, short-circuit semantics, 58 tests
- ✅ **Function Library** (WI-09a-h + TJC-1055 complete): **129 registered functions plus LET**, extensible type class parser, evaluation API
  - **Aggregate** (12): SUM, COUNT, COUNTA, COUNTBLANK, AVERAGE, MEDIAN, MIN, MAX, STDEV, STDEVP, VAR, VARP
  - **Statistical** (5): LARGE, SMALL, RANK, PERCENTILE, QUARTILE
  - **Conditional** (9): SUMIF, COUNTIF, SUMIFS, COUNTIFS, AVERAGEIF, AVERAGEIFS, MAXIFS, MINIFS, SUMPRODUCT
  - **Logical / Selection** (20): IF, IFS, IFERROR, SWITCH, CHOOSE, AND, OR, NOT, ISNUMBER, ISTEXT, ISBLANK, ISERR, ISERROR, FALSE, TRUE, IFNA, ISNA, ISNONTEXT, NA, ERROR.TYPE
  - **Text** (15): CONCATENATE, LEFT, RIGHT, MID, LEN, UPPER, LOWER, TRIM, FIND, SUBSTITUTE, TEXT, VALUE, SEARCH, T, N
  - **Date** (13): TODAY, NOW, DATE, YEAR, MONTH, DAY, EOMONTH, EDATE, DATEDIF, NETWORKDAYS, WORKDAY, YEARFRAC, DATEVALUE
  - **Math** (17): ABS, ROUND, ROUNDUP, ROUNDDOWN, INT, MOD, POWER, SQRT, LOG, LN, EXP, FLOOR, CEILING, TRUNC, SIGN, PI, MROUND
  - **Financial** (12): NPV, IRR, XNPV, XIRR, PMT, FV, PV, RATE, NPER, RRI, SLN, SYD
  - **Lookup / Reference** (17): VLOOKUP, HLOOKUP, XLOOKUP, INDEX, MATCH, OFFSET, INDIRECT, ROW, COLUMN, ROWS, COLUMNS, ADDRESS, AREAS, CELL, HYPERLINK, LOOKUP, XMATCH
  - **Dynamic Arrays** (7): TRANSPOSE, SEQUENCE, SORT, UNIQUE, FILTER, ANCHORARRAY, SINGLE
  - **Random** (2): RAND, RANDBETWEEN
  - **Special form** (1): LET
  - FunctionSpec registry: macro-collected specs with extensible registry
  - APIs: sheet.evaluateFormula(), sheet.evaluateCell(), sheet.evaluateForRangePerCell(), wb.recalculate()
  - Clock trait for pure date/time functions (deterministic testing)
- ✅ **Dependency Graph** (WI-09d): Circular reference detection + topological sort, 52 tests
  - Tarjan's SCC algorithm: O(V+E) cycle detection with early exit
  - Kahn's algorithm: O(V+E) topological sort for correct evaluation order
  - Precedent/dependent queries: `QualifiedGraph.of(wb)` (cross-sheet, bounded ranges)
  - Safe evaluation: `wb.recalculate()` — cycles isolated per cell (the sheet-level graph and `evaluateWithDependencyCheck` were removed in #891)
  - Performance: Handles 10k formula cells in <10ms
- ⚠️ Merged cells are supported by the in-memory OOXML path and `writeWorkbookStream`. Pure row-stream generation (`writeStream` / `writeStreamsSeq`) has no merge API.
- ✅ Hyperlinks serialized as of 0.10.0 (`Cell.hyperlink` → `<hyperlinks>` + worksheet relationships; populated on read).
- ✅ Column/row properties (width, height, hidden, outlineLevel, collapsed) are fully serialized via DirectSaxEmitter.

### Style System

**Minor Limitations**:
- ✅ Theme colors resolved via `Color.toResolvedArgb(theme)` / `toResolvedHex(theme)` (slot lookup + tint application through `ThemePalette.resolve`)
- ⚠️  StyleRegistry requires explicit initialization per sheet (design choice for purity)

### OOXML Coverage

**Missing Parts** (not critical for MVP):
- ❌ docProps/core.xml, docProps/app.xml (metadata)
- ⚠️ xl/theme/theme1.xml (theme palette) — preserved from source on round-trip, not generated for new workbooks
- ❌ xl/calcChain.xml (formula calculation order)
- ✅ Worksheet relationships (`_rels/sheetN.xml.rels`) — written when a sheet has comments, tables, or hyperlinks
- ⚠️ Print settings, page setup — odd + even/first header/footer, margins, print area, repeat rows (#259, #266), and `fitToPage` tri-state (#284); shipped across 0.11.0–0.12.1
- ✅ Conditional formatting (0.12.1, #136): typed `Sheet.conditionalFormat` rules (cellIs/expression/colorScale/dataBar/top10/text) + `Dxf` differential formats; library API plus `cf add` and render painting (#497) — see LIMITATIONS §10
- ❌ Data validation (preserved through edits, but no authoring API yet)
- ✅ Named ranges (authoring shipped in 0.10.0: `DefinedName` serialization + CLI `name add/rm`; sheet-scoped via `withDefinedName(name, refersTo, scope)` / `-s`, case-insensitive replace and remove — #462, #538)

### Streaming I/O Limitations

**Row-stream write path** (✅ Working):
- ✅ `writeStream` / `writeStreamsSeq` consume bounded batches and stage worksheet bodies on disk
- ✅ Shared strings table by default (GH-223; `SstPolicy.Never` keeps inline strings)
- ✅ Per-cell styles from a declared table: `writeStreamStyled` / `writeStreamStyledWithAutoDetect` (GH-223, GH-675); the unstyled writers emit the default style only
- ⚠️  No row-stream API for workbook metadata such as merged ranges, comments, tables, and freeze panes

**In-memory workbook SAX/StAX write path** (✅ Working):
- ✅ `writeWorkbookStream` writes an already-materialized `Workbook` through the SAX/StAX backend
- ✅ Preserves full workbook metadata handled by the OOXML writer, including merges, comments, tables, row/column properties, and freeze panes
- ⚠️  Not a row-input streaming API; the `Workbook` is already in memory

**Row-stream reads and writes**

Heap use is bounded as rows grow for a fixed workbook structure, row size and chunk size.
Large shared-string tables, formula groups and dynamic-array indexes can spill to disk.
`loadSharedStrings` explicitly materializes the table, and collecting rows retains the result.
Choose an existing private directory with `ExcelIO.withSpillDir` or the CLI's `XL_SPILL_DIR`.
See [streaming memory and disk usage](reference/performance-guide.md#streaming-read-mode).

### Security & Safety

**Implemented**:
- ✅ ZIP bomb detection
- ✅ XXE (XML External Entity) prevention
- ✅ Formula injection guards in in-memory and streaming writes

**Remaining**:
- ❌ XLSM macro preservation policy and tests (macros are never executed)

**Implemented (continued)**:
- ✅ Configurable file size limits via CLI `--max-size <MB>` (default 100MB; `--max-size 0` = unlimited)

### Advanced Features

**Completed** (P6, P7, P8, P31, WI-07/08/09, WI-10, WI-15, WI-17):
- ✅ P6: CellCodec primitives (9 types with auto-formatting)
- ✅ P7: String interpolation Phase 1 (runtime validation for all macros)
- ✅ P8: String interpolation Phase 2 (compile-time optimization)
- ✅ P31: Optics, RichText, HTML export, enhanced ergonomics
- ✅ **Formula System** (WI-07/08/09): Parser, evaluator, 129 registered functions plus LET, dependency graph, cycle detection
- ✅ **Excel Tables** (WI-10): Structured data with headers, AutoFilter, styling
- ✅ **Benchmarks** (WI-15): JMH performance suite (XL vs POI)
- ✅ **SAX Write** (WI-17): Fast SAX/StAX streaming write path
- ✅ **Security Hardening** (WI-30): ZIP bomb detection, XXE prevention, formula injection guards

**Future (and recently shipped)**:
- ❌ P6b: Full case class codec derivation (Magnolia/Shapeless)
- ❌ P9: Advanced macros (path macro, style literal)
- ✅ P10: Drawings — embedded pictures (#221): `Sheet.addImage`/`pictures`/`removeDrawing`, three anchor forms, 7-format classification, sha-deduped media, hybrid byte-preservation of non-picture drawings (shapes as `Drawing.Preserved`); shape *authoring* still future. In-memory only — see LIMITATIONS §13
- ✅ P11: Charts (0.12.0, #222): typed bar/line/pie via `Chart.bar`/`line`/`pie` + `Sheet.addChart` (CLI `chart add`); out-of-fence/Excel-authored charts stay byte-preserved — see LIMITATIONS §12
- ❌ Pivot Tables (remaining part of P12)

---

## Next Steps

> **For detailed roadmap and future plans, see [plan/roadmap.md](plan/roadmap.md)**

### Priority 1: P6.5 - Performance & Quality Polish

**Focus**: Address PR review feedback
- Optimize style indexOf from O(n²) to O(1)
- Extract whitespace check utilities
- Add error path tests
- Full round-trip integration tests

### Priority 2: P6b - Full Codec Derivation

**Focus**: Automatic case class mapping
- Derive RowCodec[A] for case classes
- Header-based column binding
- Type-safe bulk operations

### Priority 3: P9 - Advanced Macros

**Focus**: Additional compile-time validation
- `path` macro for file path validation
- `style` literal for CellStyle DSLs
- Enhanced diagnostics

### Priority 4: P10-P13 - Advanced Features

**Focus**: Drawings, Charts, Tables, Security
- See [plan/roadmap.md](plan/roadmap.md) for detailed breakdown

---

## File Structure

### Completed Modules
```
xl/src/com/tjclp/xl/
└── scripting.scala        ✅ One-import scripting prelude (com.tjclp.xl.scripting)

xl-core/src/com/tjclp/xl/
├── addressing/            ✅ Opaque types (Column, Row, ARef packing), CellRange, SheetName
├── cells/                 ✅ Cell, CellValue, CellError, Comment
├── sheets/                ✅ Sheet, SheetView, PageSetup
├── workbooks/             ✅ Workbook, WorkbookMetadata, DefinedName
├── patch/                 ✅ Patch Monoid (incl. MergeBorder)
├── styles/                ✅ CellStyle, Font, Fill, Border, Color, NumFmt, StylePatch, style DSL
├── codec/                 ✅ CellCodec (9 primitive types), readTyped/readTypedOr/readTypedOpt
├── macros/                ✅ ref"", fx"", money"" … compile-time literals (lives in xl-core; no separate xl-macros module)
├── optics/                ✅ Lens, Optional, focus DSL
├── richtext/              ✅ TextRun, RichText, DSL extensions
├── formatted/             ✅ Formatted literals + FormattedParsers.detect
├── render/                ✅ HTML/SVG renderers (sheet.toHtml / toSvg)
└── dsl/                   ✅ Ergonomic patch operators (:=, ++, outlined)

xl-ooxml/src/com/tjclp/xl/ooxml/
├── ContentTypes.scala     ✅ [Content_Types].xml
├── Relationships.scala    ✅ .rels files
├── Workbook.scala         ✅ xl/workbook.xml
├── worksheet/             ✅ xl/worksheets/sheet#.xml (RichText, merges, hyperlinks, page setup)
├── SharedStrings.scala    ✅ xl/sharedStrings.xml (SST with RichText)
├── Styles.scala           ✅ xl/styles.xml
├── XlsxWriter.scala       ✅ ZIP assembly + surgical modification
└── XlsxReader.scala       ✅ ZIP parsing + security limits

xl-cats-effect/src/com/tjclp/xl/io/
├── Excel.scala            ✅ Algebra trait
├── ExcelIO.scala          ✅ Interpreter with true streaming
└── Sax/StAX + fs2 writers ✅ Event-based streaming read/write
```

### Completed Modules (Additional)
- `xl-evaluator/` ✅ **Complete** (WI-07/08/09 - formula parsing, evaluation, 129 registered functions plus LET, dependency graph, structural editing, recalculation)
- `xl-office-crypto/` ✅ Password-protected packages
- `xl-cli/` ✅ Stateless CLI with XLSX and XLSB support. Use `xl schema` and `xl batch --schema` for the current commands and batch operations.
- `xl-agent/` ✅ **Complete** (AI agent benchmark runner)
- `xl-benchmarks/` ✅ **Complete** (WI-15 - JMH performance benchmarks)

### Not Started (Future Phases)
- `xl-testkit/` (law helpers, golden test framework) — still a placeholder

> Drawings and charts shipped in 0.12.0 as `com.tjclp.xl.drawings` / `com.tjclp.xl.charts` **within `xl-core`**, not as separate modules.

---

## Technical Debt

### Completed ✅
1. ~~StreamingXmlWriter compilation~~ - ✅ fs2-data-xml integration complete
2. ~~DateTime serialization~~ - ✅ Excel serial number conversion implemented
3. ~~Cell → CellStyle linkage~~ - ✅ StyleRegistry provides sheet-level style management
4. ~~Comments~~ - ✅ Full OOXML round-trip (xl/commentsN.xml + VML drawings), rich text support, 12+ tests
5. ~~Merged cells~~ - ✅ `mergedRanges` serialized via `<mergeCells>` (in-memory + `writeWorkbookStream` paths)
6. ~~Column/row properties~~ - ✅ width/height/hidden/outline serialized via DirectSaxEmitter
7. ~~Hyperlinks~~ - ✅ serialized with worksheet relationships (0.10.0)

### Remaining
1. **Theme resolution** - Improve Theme color ARGB approximations (currently functional but not perfect)

---

## Performance Results (Actual)

> ⚠️ **Captured on an earlier release (JDK 25, Apple Silicon); not re-validated for 0.12.x — treat as indicative.** 0.12.1 made codec `put` paths ~2.4x faster (#297), not reflected below.

### JMH Benchmark Results (WI-15) - XL vs Apache POI

**XL vs Apache POI** (Apple Silicon M-series, JDK 25):

#### Streaming Reads (SAX Parser - Production Recommendation)
| Rows | POI | XL | Result |
|------|-----|----|--------|
| **1,000** | 1.357 ± 0.076 ms | **0.887 ± 0.060 ms** | ✨ **XL 35% faster** |
| **10,000** | 7.773 ± 0.590 ms | 8.408 ± 0.153 ms | Competitive (XL within 8%) |

#### In-Memory Reads (For Modification Workflows)
| Rows | POI | XL | Result |
|------|-----|----|--------|
| **1,000** | 1.650 ± 0.055 ms | **1.225 ± 0.086 ms** | ✨ **XL 26% faster** |
| **10,000** | 13.784 ± 0.377 ms | 14.115 ± 1.250 ms | Competitive (XL within 2%) |

#### Writes
| Rows | POI | XL | Result |
|------|-----|----|--------|
| **1,000** | 1.280 ± 0.041 ms | 1.906 ± 0.245 ms | POI 49% faster |
| **10,000** | 10.228 ± 0.417 ms | 15.248 ± 1.315 ms | POI 49% faster |

**Key Findings**:
- ✨ **XL is fastest for small-medium files** (< 5k rows): 35% faster streaming, 26% faster in-memory
- ✅ **XL competitive on large files**: Within 8% of POI on 10k row streaming reads
- 🔧 **Write optimization**: Future work (Phase 3) - POI currently 49% faster
- 💾 **Bounded row batches** keep heap usage independent of row count for a fixed workload shape
- ⚡ **SAX parser**: 3.8x speedup vs previous fs2-data-xml implementation

Use `ExcelIO.readStream()` for large files when the consumer can process each row and discard it.

### Streaming benchmarks

**Performance characteristics** (validated with JMH):
- **Streaming vs in-memory**: Streaming 1.7x faster for large files (8.4ms streaming vs 14.1ms in-memory @ 10k rows)
- **XL vs POI**: XL is fastest for small files (35% faster @ 1k rows), competitive for large files (within 8% @ 10k rows)

### Comparison to Apache POI (True Streaming Read + Write)

| Operation | XL | Apache POI SXSSF | Improvement |
|-----------|-----|------------------|-------------|
| **Write 100k** | 1.1s @ 10MB | ~5s @ 800MB | **4.5x faster, 80x less memory** ✅ |
| **Write 1M** | ~11s @ 10MB | ~50s @ 800MB | **4.5x faster, constant memory** ✅ |
| **Read 100k** | 1.8s @ 10MB | ~8s @ 1GB | **4.4x faster, 100x less memory** ✅ |
| **Read 500k** | ~9s @ 10MB | OOM @ 1GB+ | **Constant memory vs OOM** ✅ |

**Note**: The SXSSF comparison figures above are approximate (POI columns marked `~` are estimates); the JMH tables earlier in this section are the measured numbers. The heap figures apply to these workloads. Disk use grows with the data staged for the write and with spilled indexes.

**Result for Writes**: Exceeded goal of 3-5x throughput, achieved 80x memory improvement with constant memory.

---

## Commands for Next Session

```bash
# Quick start
./mill __.compile
./mill __.test

# Work on streaming
./mill xl-cats-effect.compile
./mill xl-cats-effect.test

# Format code
./mill __.reformat

# Create sample file (once fixed)
./mill xl-ooxml.test.runMain com.tjclp.xl.ooxml.Demo
```

---

## Critical Success Factors

1. **Purity maintained** - Core is 100% pure, zero side effects
2. **Laws verified** - All Monoids tested with property-based tests
3. **Deterministic output** - Same input = same bytes (stable diffs)
4. **Zero overhead** - Opaque types, inline, compile-time macros
5. **Real files** - Creates valid XLSX that Excel/LibreOffice opens
6. **Type safety** - Opaque types prevent mixing units; codecs enforce type correctness
7. **Performance** - ~35% faster than Apache POI on streaming reads (JMH validated), writes currently ~49% slower, 80x less memory
