# XL Roadmap

> **Track Progress**: [GitHub Issues](https://github.com/TJC-LP/xl/issues)

**Last Updated**: 2026-12-12

> **Completed release records**: [archive/plan/v0.10.0-execution.md](../archive/plan/v0.10.0-execution.md) (0.10.0 tracker) and [archive/plan/v0.10.0-triage.md](../archive/plan/v0.10.0-triage.md) (rationale + per-issue verdicts).

---

## TL;DR

**Current Version**: **0.29.2** (faster multi-range `.xlsb` `view`; 0.29.1: multi-range `view`; 0.29.0: XLSB, Office encryption, bounded row streaming and formula compatibility)

XL supports structural editing, formula recalculation, charts, tables, conditional formatting and
a Scala scripting prelude. See [project status](../STATUS.md) for coverage and limitations.

---

## Release Roadmap

The full open backlog (triaged 2026-06-10) is scheduled as **six waves → four releases**, each wave
executed as a parallel multi-agent run via `.claude/workflows/issue-wave.js` (baseline gate →
worktree-isolated TDD clusters → adversarial review → integration). This roadmap is the single
source of truth for scheduling.

### v0.29.0 — Excel binary workbooks and large-file streaming (Released 2026-12-12)

**Workbook formats.** XL reads, edits, streams and writes XLSB and reports features at risk
during conversion. The aggregate now includes `xl-office-crypto` for password-protected files.

**Streaming and formulas.** Large indexes can spill to temporary disk. Streamed merges check
for indirect stale caches (#1069), and LET preserves cycle errors during lookups (#1180).
See the [release notes](../../CHANGELOG.md#0290---2026-12-12) for Scala migration details.

### v0.28.1 — Evaluator parity: DATEVALUE, IRR fallback, cached add-in formulas (Released 2026-11-28)

**Evaluator (#953–#956, #962).** `DATEVALUE`, and date text read as its serial wherever a single
value converts text to a number, including XIRR's and XNPV's dates range. IRR and XIRR fall back to
a bracketing search when Newton fails. A cached `_xll.` add-in formula keeps its saved value so its
dependents recalculate.

**CLI and skills.** Rasterizer install hints name only OS package-manager installs.

### v0.28.0 — Excel's own rules: dogfood fixes, merge as Excel does it (Released 2026-11-24)

**Dogfood fixes (#930–#938).** A Weaver dev dogfood of 0.27.0 found nine problems. All are fixed:
exact file modes, range hyperlinks read and authored, structured non-convergence in `recalc
--json`, gate errors on stderr, unconverged cycles as audit findings, merge parity, canonical sheet
spelling, `--version --json`, and skill docs.

**Merge (#935).** Rebuilt on Excel's cut rule. Golden-tested against an Excel oracle of 128
scenarios (720 cell expectations) run in Excel for Mac, including 69 cut-and-paste controls. Four
oracle values wait on evaluator gaps filed as #940–#942; known gaps are #943.

### v0.27.0 — Audit performance on a new cell store, library closure evaluation (Released 2026-11-23)

**Performance (#891, #920).** `Sheet.cells` became a `CellStore` row-radix trie; the legacy
recalculation paths were purged for one after-edit pass, one graph and one parse per operation; a
fixpoint shares one criteria cache; relational `*IFS` criteria use a sorted index. `xl audit` runs
3–20× faster on real models. **Breaking:** `Sheet.cells`, removed deprecated API, removed
sheet-level graph/evaluator, removed `recalculateDependents`.

**Library and parity.** `SheetEvaluator.evaluateAt` (#741), `Workbook.adopt` (#526), qualified
table-column references (#669), computed references in range arguments (#723, **Breaking**:
`RangeLocation.Computed`), case-insensitive sheet names (#752), Excel's Clear Contents / Clear
Formats (#886, #890, #894, #897, #909), `view --eval` non-convergence warning (#917).

### v0.26.0 — Excel-parity criteria and lookups, supply-chain hardening (Released 2026-11-12)

**Criteria and lookups (#774, #773, #780, #731, #724, #775, #693).** SUMIF(S), COUNTIF(S),
AVERAGEIF(S), MINIFS, MAXIFS and match_mode 2 lookups read wildcards, `~` and `<>` as desktop Excel
does; MATCH, XMATCH, XLOOKUP, VLOOKUP and HLOOKUP share one exact test; rich text is text; COUNTBLANK
counts empty text. Each change is a marked behaviour change, checked against desktop Excel for Mac.

**Evaluation.** Dynamic cycles are caught at the first re-entry and reported the same way on every
run (#828, #829); `INDEX(…, ROW()-1)` running totals are no longer circular (#743, #745); each
formula is parsed once per recalculation (#790); ROW/COLUMN position arrays are lazy (#735) and
reference aggregates skip absent blank borders (#736). Two **Breaking** entries: `IfArgs` for two-argument
`IF` (#723) and `TExpr.RangeLocation.Binding` (#710, #753, noted late from 0.24.0).

**Supply chain (#833–#839).** Dependency lock and age policy, immutable action and hook pins,
release jobs without shared caches, verified downloads and a `SHA256SUMS` release asset.

**Also:** `SLN`, `SYD`, `ISNONTEXT`, `IFERROR`/`IFNA` array fallbacks, preserved sheets in
`xl sheets` and a `macro-sheet` lint finding (#788), `--stream putf` dragging (#789) and
spill-aware writes (#738).

### v0.25.0 — recalculation speed and shared-string hygiene (Released 2026-10-19)

**Recalculation (#767, PRs #776–#779, four stacked parts).** Work counters and synthetic benchmark
books shaped like a real customer book came first (`xl-evaluator/test-perf`, a non-blocking CI
`perf` job); they showed the 10k-row helper-criteria book spending 78 s of 134 s building and
ordering a 92.5M-edge graph, and the 20k-row raw-criteria book 116 s of 118 s in criteria scans.
Per-pass caches, an equality criteria index and a compact graph with range and segment nodes
followed; the 187,699-formula book now goes through `writeChecked` in about 7.6 s under a 4 GB
heap, where 0.24.1 ran out of memory. Evaluation follows one canonical order (**Breaking** behaviour: the order of
`RecalcResult.errors` and seeded `RAND` draws change).

**Shared strings (#768, #781, #783).** A write drops the strings its edit left unreferenced, with
`WriterConfig.compactSharedStrings` / `--compact-strings` for every unreferenced entry; one
Excel-matching rule reads a `t="s"` value in every reader, the writer and the lint; appending
strings and formula escaping keep the positions copied parts reference.

**Also:** `~` in a criterion with no wildcard (#765), `T()` (#684), globals a verb does not take
named in a `USAGE` error (#766), and workbooks with a macro sheet, chartsheet or dialog sheet
(#785).

### v0.24.1 — `eval --with` through range-slot names (Released 2026-10-14)

One fix (#761, PR #762). The `--with` stale-reader search followed a defined name read as a value
(`SUM(rng)`) but not one in a function's range argument (`SUMIF(rng,">0")`, `COUNTIF`, `VLOOKUP`),
so such a reader kept its stale cache. Review of the fix found a sibling: SUMIF and AVERAGEIF size
their sum range to their range through a name, as evaluation and the recalculation graph already did
(#733). Both are fixed. Follow-up: #763 (readers through OFFSET or INDIRECT, directly or in a
defined name).

### v0.24.0 — the Weaver wave, wave 31 and wave 32: Excel parity in the evaluator (Released 2026-10-12)

**The Weaver wave (#683).** Weaver dogfooded 0.23.1 on 2026-09-25 and filed five CLI findings. They ran as seven
worktree-isolated TDD clusters (a design panel per open question, an adversarial reviewer per
cluster with up to two rework rounds; the evaluator and render halves each split into two
serialized clusters):

| Cluster | Finding | Outcome |
|---|---|---|
| eval-core | `view --eval` exit 3 `INTERNAL` on one unevaluable cell | type-sound array arguments, a guarded evaluation boundary ([#681](https://github.com/TJC-LP/xl/issues/681) item 5), per-cell degradation |
| eval-lifting | the same cell's value | Excel array lifting for 74 scalar functions; CSE/dynamic-array anchors evaluate as arrays; Weaver's cell is 5 |
| strict-withhold | `--strict` still writes `-o` ([#677](https://github.com/TJC-LP/xl/issues/677)) | a file is published only by a run that exits 0 (breaking) |
| render-layout | PNG: no overflow into styled empty neighbours, no row autofit | value-based spill in every direction, per-cell fills under spills, row autofit |
| render-cf | PNG skips conditional formats ([#497](https://github.com/TJC-LP/xl/issues/497)) | `CfOverlay` in xl-core, `CfEvaluator` in xl-evaluator, painted by default, `CF_NOT_RENDERED` |
| diff-structure | `diff -g` blind to a row-height change | rows/columns, sheet properties, CF/DV blocks, sheet order, defined names; `--cells-only` |
| deps-collapse | `deps` lists 18,714 precedents for a whole-column SUMIFS | one node per range with counts; `--expand`; `cell` shares it (breaking contract) |

Follow-ups worth filing: grouping filled-down point references into runs at `deps --depth 2`;
case-folding a missing sheet's qualifier in the dependency index; an Excel-authored diff fixture
(column spans, DV, freeze pane, outlines, hidden sheet); per-family row-autofit metrics beyond the
four calibrated Calibri sizes; the O(n²) cost of uncached running sums under a whole-column CF
rule; MATCH/VLOOKUP over uncached formula precedents on the library path.

**Wave 31 (#697, then #698–#704).** The wave-30 follow-ups (#460, #669–#681) ran as six worktree
clusters, each test-first and adversarially reviewed against a LibreOffice 25.8 recalculation: the
formula grammar Excel writes and the parser refused (union and intersection, array constants,
`TRUE()`), flat operator chains of any length, lookup and financial error-code parity,
`LOOKUP`/`XMATCH`, Excel's 11-character General display, raster backends that exit early, a
data-table staleness note in `audit`, and the library `describe`/`lint` gaps. Its reviews filed
#687–#696, landed as separate PRs before the release: the `Sheet!#REF!` writer corruption and its
heal (#687, #694), date serials 1–59 (#688), extreme exponents in number formats (#689), verified
raster output (#690), stack-safe defined-name walks (#691), spill anchors kept through recalculation
(#695) and every `definedName` attribute kept (#696).

**Wave 32 (#705–#722, #756, #757).** Reference semantics and whole-column parity, one PR per issue:

| Issue | PR | Outcome |
|---|---|---|
| [#692](https://github.com/TJC-LP/xl/issues/692) | #705 | one `#N/A` error channel for every lookup; the recalc summary names its error cells with the reason |
| [#693](https://github.com/TJC-LP/xl/issues/693) | #706 | text cells use their format's text section; integer placeholders pad as Excel does |
| [#707](https://github.com/TJC-LP/xl/issues/707) | #708 | exact absolute value in fraction patterns at extreme scales (a spec flake) |
| [#709](https://github.com/TJC-LP/xl/issues/709) | #716 | text in a typed scalar argument is `#VALUE!`, not a host failure |
| [#710](https://github.com/TJC-LP/xl/issues/710) | #717 | dynamic named ranges and LET references resolve in range arguments |
| [#712](https://github.com/TJC-LP/xl/issues/712) | #719 | ROW and COLUMN over a multi-cell reference are arrays |
| [#711](https://github.com/TJC-LP/xl/issues/711) | #718 | array contexts keep the reference IF/CHOOSE select; whole-column blank tails count in SUMPRODUCT, COUNTIF(S), COUNTBLANK (breaking) |
| [#713](https://github.com/TJC-LP/xl/issues/713) | #720 | XLOOKUP returns a reference (typed `ArrayResult`, breaking); the `:` operator between returned references |
| [#715](https://github.com/TJC-LP/xl/issues/715) | #722 | `xl eval --at <ref>`; lookups read uncached formulas in their ranges |
| [#714](https://github.com/TJC-LP/xl/issues/714) | #721 | dynamic-array authoring: `putf --array`, `cm`/metadata preservation, `IMPLICIT_INTERSECTION` |
| [#750](https://github.com/TJC-LP/xl/issues/750) | #756, #757 | sparse `ArrayResult` (box + fill, `runs`/`map`/`toDense`) and `Aggregator.combineN`: whole-axis arrays evaluate exactly without materialising (breaking) |

Follow-ups carried forward: Excel's `#NUM!` for out-of-range dates (#726), the declared-shape cost of
`INDEX(…,0)` in array work (#736), caching a dynamic name's value across range slots (#744).

### v0.23.1 — wave 30: the 0.23.0 dogfood (Released 2026-09-15)

Weaver and finagent dogfooded 0.23.0 on 2026-09-15 (103 probes; every recorded 0.19.x quirk
re-tested as fixed; the circular Crestline build reproduces its 2026-08-06 targets to six decimals
under Gauss–Seidel). Seven issues (#662–#668) ran as six worktree-isolated TDD clusters on
`.claude/workflows/issue-wave.js` with a three-lens design panel on the two semantics issues and an
adversarial reviewer per cluster (LibreOffice oracle); the PR then took six automated review rounds,
which found a flat-chain false positive in the new lint rule, a misplaced caret, an un-gated
`--stream putf` verb, an Int overflow on extreme scales and a legal name (`NOT`) read as an
operator — all fixed before release. Follow-ups: #669 (parser grammar gaps), #670 (lookup error
codes), #671, #672, #673, #674, #675, #676, #677 (`--strict` still writes), #678, #680 (the parser's
depth budget counts flat chains), #681. Open decision carried forward: whether the batch `putf`
gate should narrow to the lint rule's certain classes or gain a per-op `unchecked` escape hatch.

### v0.23.0 — wave 29: the shared-logic triage of the open backlog (Released 2026-09-14)

Every open issue (34 on 2026-09-13) was triaged into classes that share logic — a code path, a
helper or a root cause — rather than a module. Twelve worktree-isolated TDD clusters ran in one
cloud session on `.claude/workflows/issue-wave.js` (the sandbox variant: JVM Mill launcher, issue
texts from disk, two agents at a time on four cores), each adversarially reviewed with revert-and-
rerun refutation and mutation probes; four clusters took one rework round. The exploration pass
found two issues already shipped — [#519](https://github.com/TJC-LP/xl/issues/519) (SIGTERM, PR
#521) and [#465](https://github.com/TJC-LP/xl/issues/465) (0.20.0/0.21.0) — which close without
code.

| Cluster | Issues | Shared logic | Result |
|---------|--------|--------------|--------|
| writer-preserve | [#557](https://github.com/TJC-LP/xl/issues/557), [#595](https://github.com/TJC-LP/xl/issues/595), [#593](https://github.com/TJC-LP/xl/issues/593) | XlsxWriter's regenerate-vs-preserve seam | Sheet rels planned before the worksheet is emitted; table uids preserved or omitted, never fabricated; storage-form-aware clean gates heal bare `_xlfn.` text |
| lint-rules | [#460](https://github.com/TJC-LP/xl/issues/460), [#567](https://github.com/TJC-LP/xl/issues/567) | one CellObs/SheetScan substrate, DOM + SAX parity | `empty-inline-str`, `mc-ignorable-undeclared`, `dxf-id-out-of-range`, `unreferenced-part`, `shared-string-orphan`; the reader tolerates a childless `inlineStr`; #460 item 5 and SST compaction deferred |
| styles-xml | [#566](https://github.com/TJC-LP/xl/issues/566), [#649](https://github.com/TJC-LP/xl/issues/649) | styles/XML serialization fidelity | `Fill.Pattern` with optional colours; attribute character references on both writers (xl-owned StAX tag writer) |
| iterative-recalc | [#537](https://github.com/TJC-LP/xl/issues/537), [#482](https://github.com/TJC-LP/xl/issues/482) | `jacobiFixpoint` and `dynamicCells` | Parse-once, memo on straight segments, stalled-component exit, sheets×names → names; within-SCC Gauss–Seidel by default in row-major grid order (Excel's iteration model; unverified against Excel's calc chain), Jacobi opt-in |
| render-overflow | [#500](https://github.com/TJC-LP/xl/issues/500), [#501](https://github.com/TJC-LP/xl/issues/501), [#502](https://github.com/TJC-LP/xl/issues/502) | RenderUtils decisions keyed off the raw value | One `renderedContent(value, numFmt)` resolver behind the `####` gate, alignment and colspan |
| names-scope-case | [#538](https://github.com/TJC-LP/xl/issues/538), [#462](https://github.com/TJC-LP/xl/issues/462) | the defined-name mutation predicate | `DefinedName.sameName`/`matches`; scoped `withDefinedName`/`removeDefinedName`; `xl name add\|rm -s`; batch `define-name`/`remove-name` |
| no-recalc-fullcalc | [#509](https://github.com/TJC-LP/xl/issues/509) | StructuralEditor cache posture | `StructuralCachePolicy { Invalidate, PreserveUntouched, CarryForward }`; `--no-recalc` structural writes keep the provably unchanged caches (`PreserveUntouched`), withdraw the rest and set `fullCalcOnLoad="1"` (`CarryForward` is library-only: LibreOffice ignores the marker) |
| formula-canonical | [#479](https://github.com/TJC-LP/xl/issues/479) | `CellValue.Formula` construction entries | Bare expression canonical via `canonicalFormulaText`; strict `WorkbookEquivalence` restored; total `CellValue.formula` |
| row-codec-headers | [#614](https://github.com/TJC-LP/xl/issues/614) | RowCodec derivation | `@header` + `RowCodec.withHeaders`/`headers` |
| spill-and-bytes | [#516](https://github.com/TJC-LP/xl/issues/516), [#517](https://github.com/TJC-LP/xl/issues/517) | scratch files in `java.io.tmpdir` | `writeToBytes` in memory; `XL_SPILL_DIR` at the CLI's write interpreter (`--spill-dir` waits for #584; the CLI's only spilling path is currently unreachable from a shell — recorded on #517) |
| grammar-generator | [#653](https://github.com/TJC-LP/xl/issues/653) item 4 | the parser's self-referential generators | `FormulaGrammarSpec` over the grammar Excel writes; four parser/printer defects found and fixed (`.5`, `NOT(`, `YEARFRAC` basis 0, `"` in a quoted sheet name) |
| json-shape | [#618](https://github.com/TJC-LP/xl/issues/618) | the `--json` envelope's `data` | `data` is always an object; `sheets`/`names`/`functions` key their arrays by the noun (breaking) |

**Deferred, each with a design brief from the same exploration pass**: [#497](https://github.com/TJC-LP/xl/issues/497)
(CF in the render path — shipped in the Weaver wave, above), [#634](https://github.com/TJC-LP/xl/issues/634) (streaming as the
default read engine — a pure `Engine.choose` rule once `Hidden` is a streaming capability),
[#526](https://github.com/TJC-LP/xl/issues/526) (`Workbook.adopt(sheet, from, Refuse | BreakLinks)`
with the `[N]` scanner promoted to xl-core; `Merge` later), the ADR-017 Wave 2b stack
[#583](https://github.com/TJC-LP/xl/issues/583)/[#584](https://github.com/TJC-LP/xl/issues/584)/[#586](https://github.com/TJC-LP/xl/issues/586)/[#587](https://github.com/TJC-LP/xl/issues/587)/[#591](https://github.com/TJC-LP/xl/issues/591)
(a dependency chain, not a cluster: #587's evaluator half ∥ #583's codec → #583's CLI wiring →
#587's CLI wiring → {#586, #591} → #584 last), [#505](https://github.com/TJC-LP/xl/issues/505)
(Batik lays text out wider than AWT measures — fixed in 0.26.0 by declaring the measured
SVG text advance; [pixel evidence](../images/issue-505/README.md)),
[#485](https://github.com/TJC-LP/xl/issues/485) (native smoke in CI),
[#540](https://github.com/TJC-LP/xl/issues/540) (EvalPort interop — a maintainer decision),
[#653](https://github.com/TJC-LP/xl/issues/653) items 1–3 (foreign corpus, per-part byte laws,
LibreOffice oracle), #460 item 5 (`_xlnm._FilterDatabase` sync) and #567's on-write SST
compaction.

### v0.20.0 "Contract" — wave 27: Agent-first contract (Released 2026-09-07)

ADR-017 (`docs/design/agent-first-architecture.md`) makes the CLI and the scripting prelude two
projections of one contract; the wave plan with per-cluster briefs, reviews and status is
`docs/plan/agent-first-refactor.md`. Wave 1 lands the safety net and the agent-facing surface:

| Cluster | Result |
|---------|--------|
| harness-golden | In-process `CliHarness`, golden corpus pinning stdout/stderr/exit for every verb shape. |
| errors-exit-codes | `XLError.code`/`hint`/`candidates`, `CliError`, exit table 0 ok / 1 findings / 2 usage / 3 failed, diagnostics on stderr. |
| structural-row-props | [#558](https://github.com/TJC-LP/xl/issues/558) property-only rows emitted once after structural edits. |
| codec-cached | [#477](https://github.com/TJC-LP/xl/issues/477) typed reads see cached formula values; `readTypedStrict`. |
| twins-and-navigation | [#465](https://github.com/TJC-LP/xl/issues/465) `putAt`/`styleAt`/`mergeAt`/`commentAt`/`Workbook.named`, bounded `ARef` navigation, range slicing. |
| envelope-json | Global `--json`: one seven-key envelope for every verb, success or failure; `--format json` unchanged. |
| recalc-options-renamer | [#559](https://github.com/TJC-LP/xl/issues/559) `rename-sheet` rewrites references; `RecalcOptions`, `recalculateAfterEdit`, `FormulaOps`. |
| batch-opspec-scope | [#560](https://github.com/TJC-LP/xl/issues/560) `OpRegistry` behind `batch`, `sheet` on every op, `--stream` refusal by index. |
| describe-audit-deps | `describe`, `audit`, `deps`; `WorkbookSummary`/`WorkbookAudit`/`QualifiedGraph` with `wb.describe`/`wb.audit`. |
| resolve-and-argv | One sheet rule for every verb, batch op and streaming path; global flags anywhere; unknown verbs suggest. |
| docs-from-code | `xl schema`, `batch --schema`, `functions --json`; generated reference files CI-gated against the binary. |

Waves 2–4 (the `Edit` algebra and typed `Written` payloads, `Resolve`-driven batch/streaming
parity, the `CommandSpec` registry that derives docs and help, and the remaining invariant-2
divergences such as the streaming `style` op and `--strict` on raster formats) are issue-ready in
the plan and are filed as GitHub issues at release time.

Gate: full compilation and tests, all-source formatting, example compile/run checks, packaged
skill/doc snippet compilation, and the golden corpus.

### v0.21.0 — wave 28a: Agent-first Wave 2, part a (Released 2026-09-08)

Wave 2 of ADR-017 puts the `Edit` algebra underneath the Wave 1 contract. Part a is the algebra
itself plus the items that do not depend on it, run as six worktree clusters with adversarial
review and landed as a stack of PRs (each PR's base is the one before it):

| # | Cluster | Issue | PR | Result |
|---|---------|-------|----|--------|
| 1 | ci-harness-smoke | [#592](https://github.com/TJC-LP/xl/issues/592) | [#594](https://github.com/TJC-LP/xl/pull/594) | Golden runner, `DocsGenSpec` and `ContractSpec` as a CI job; JAR and native smoke; the xl-agent grader reads `sheets --json`. |
| 2 | xlfn-remainder | [#588](https://github.com/TJC-LP/xl/issues/588), [#577](https://github.com/TJC-LP/xl/issues/577) | [#597](https://github.com/TJC-LP/xl/pull/597) | `_xlfn.` storage form for CF/DV/defined-name formulas; `xlfn-missing` lint; `FunctionFlags.volatile`. |
| 3 | edit-algebra | [#582](https://github.com/TJC-LP/xl/issues/582) | [#598](https://github.com/TJC-LP/xl/pull/598) | `enum Edit` (49 cases), `EditSchema`, refusing `FormulaSupport`, `EvalFormulaSupport`, the seven laws, `wb.edit`/`sheet.edit`; CLI edit semantics moved into `Sheet`. |
| 4 | row-codec | [#590](https://github.com/TJC-LP/xl/issues/590) | [#599](https://github.com/TJC-LP/xl/pull/599) | `derives RowCodec`; `readRows`/`readRowsByHeader`/`putRows`/`putTable`; ADR-008 amended. |
| 5 | cell-record-source | [#585](https://github.com/TJC-LP/xl/issues/585) | [#600](https://github.com/TJC-LP/xl/pull/600) | `CellRecord` + `SheetSource` (in-memory / streaming) behind every read verb; typed `--json` payloads; the source-parity law. |
| 6 | scripting-completions | [#589](https://github.com/TJC-LP/xl/issues/589) | [#601](https://github.com/TJC-LP/xl/pull/601) | `Excel.writeChecked`/`readSheet`/`readMetadata`/`modifyR`, `orExit`, `Sheet.collapseRows/Cols`. |

Released as 0.21.0 together with the fixes the dogfood surfaced on a million-row book and a real
financial model — [#606](https://github.com/TJC-LP/xl/issues/606) (blind readers bounded by their
text; caches outside the edit cone kept), [#608](https://github.com/TJC-LP/xl/issues/608)/[#609](https://github.com/TJC-LP/xl/issues/609)
(typed, located `rename-sheet` refusals; quoted qualifiers in `cell`),
[#612](https://github.com/TJC-LP/xl/issues/612) (whole-column/row `RangeForm`, error literals,
`#REF!` on off-grid drags), [#636](https://github.com/TJC-LP/xl/issues/636)
(`RESOURCE_LIMIT`/`MEMORY_PRESSURE`), [#637](https://github.com/TJC-LP/xl/issues/637) (`search`
stops at `--limit`) — and the ADR-016 Wave 25 A1 platform shims
([#542](https://github.com/TJC-LP/xl/issues/542)).

Part b — [#583](https://github.com/TJC-LP/xl/issues/583) batch on the algebra,
[#584](https://github.com/TJC-LP/xl/issues/584) registry-driven `Main`,
[#586](https://github.com/TJC-LP/xl/issues/586) streaming writes over the algebra,
[#587](https://github.com/TJC-LP/xl/issues/587) `Recalc.afterEdits`,
[#591](https://github.com/TJC-LP/xl/issues/591) `Written` payload — stacks on top of part a. Review
follow-ups filed: [#593](https://github.com/TJC-LP/xl/issues/593) (writer heals bare `_xlfn.` text
on every write), [#595](https://github.com/TJC-LP/xl/issues/595) (table uid determinism),
[#596](https://github.com/TJC-LP/xl/issues/596) (descending sort puts blanks first).

### v0.22.0 — the 0.21.0 dogfood's follow-through (Released 2026-09-08)

Four PRs on top of 0.21.0 — twelve **Breaking:** entries,
each a behaviour fix toward Excel or the contract:

| PR | Issues | Result |
|----|--------|--------|
| [#646](https://github.com/TJC-LP/xl/pull/646) | [#610](https://github.com/TJC-LP/xl/issues/610), [#611](https://github.com/TJC-LP/xl/issues/611) | Named cell styles, the recent-colours palette and the styles `extLst` survive every write; `cellXf`s keep their `xfId`; `"` verbatim in element text. |
| [#648](https://github.com/TJC-LP/xl/pull/648) | [#628](https://github.com/TJC-LP/xl/issues/628)–[#631](https://github.com/TJC-LP/xl/issues/631), [#613](https://github.com/TJC-LP/xl/issues/613) | Per-reference `#REF!` on structural deletes, `COUNT`/`COUNTA` error semantics, the seven modern error values and `ERROR.TYPE`, `RangeForm.Cell` and `SUMIF`/`AVERAGEIF` resize, the `OFF_GRID_REF` warning, AutoFit on cached values. |
| [#647](https://github.com/TJC-LP/xl/pull/647) | [#607](https://github.com/TJC-LP/xl/issues/607), [#615](https://github.com/TJC-LP/xl/issues/615), [#617](https://github.com/TJC-LP/xl/issues/617), [#619](https://github.com/TJC-LP/xl/issues/619)–[#622](https://github.com/TJC-LP/xl/issues/622), [#626](https://github.com/TJC-LP/xl/issues/626), [#639](https://github.com/TJC-LP/xl/issues/639), [#641](https://github.com/TJC-LP/xl/issues/641), [#644](https://github.com/TJC-LP/xl/issues/644) | `INVALID_ARGUMENT`/`NAME_NOT_FOUND`, help on stdout, one missing-file diagnostic, `diff` sees caches, `filter`/`stats` shapes, `Excel.readSheet` as an `XLResult`, `SheetNotFound` candidates everywhere. |
| [#650](https://github.com/TJC-LP/xl/pull/650) | [#635](https://github.com/TJC-LP/xl/issues/635), [#638](https://github.com/TJC-LP/xl/issues/638), [#640](https://github.com/TJC-LP/xl/issues/640) | Unbounded `--stream view` streams in constant memory; every verb's `--stream` capability in `xl schema --json`; the shared-string table parsed once per run and shared with `cell`. |

### v0.20.0 — wave 26: Calculation integrity (Released 2026-09-07, in 0.20.0)

Four stacked changes close the stale/unevaluated-value and hidden-diagnostic family:

| Layer | Issues | Result |
|-------|--------|--------|
| 1 — range evaluation | [#499](https://github.com/TJC-LP/xl/issues/499) | Resolve uncached cash-flow/array inputs; validate values/dates in their original positions. |
| 2 — cache invalidation | [#563](https://github.com/TJC-LP/xl/issues/563), [#507](https://github.com/TJC-LP/xl/issues/507) | Withdraw failed/dependent caches, account for unresolved named readers, and refuse unsafe name rewrites. |
| 3 — scenario tables | [#498](https://github.com/TJC-LP/xl/issues/498), [#506](https://github.com/TJC-LP/xl/issues/506) | Skip dynamic cones explicitly; retain source/cone failures and count unseeded interiors. |
| 4 — strict reporting | [#504](https://github.com/TJC-LP/xl/issues/504), [#508](https://github.com/TJC-LP/xl/issues/508) | Validate authored formulas and affected dependents, preserve workbook diagnostics, and retain in-place rollback on strict failures. |

Non-iterative cell writes use targeted evaluation; declared iterative books retain their existing
fixpoint semantics. Cache finalization is shared with whole-workbook recalculation. Fixed lookup
selectors avoid false calculation cycles through unused table columns/rows.

Gate: full compilation and tests, all-source formatting, example compile/run checks, packaged
skill/doc snippet compilation, native CLI installation, and the original command-line repros.

### v0.11.1 "Totality" — wave 1 (Released 2026-06-10)

All open bugs, one patch release (PR #276). Reviewer-discovered gaps filed as #277–#285.

| Issue | Fix |
|-------|-----|
| [#271](https://github.com/TJC-LP/xl/issues/271) | Leading unary plus (`=+A1`) parses as identity; printer normalizes |
| [#263](https://github.com/TJC-LP/xl/issues/263) | Cell-ref-shaped sheet names quoted via shared `SheetName.needsQuoting` |
| [#262](https://github.com/TJC-LP/xl/issues/262) | Trailing empty format sections preserved (`"0.0;;"` hide-zero idiom) |
| [#264](https://github.com/TJC-LP/xl/issues/264) | Streaming `StylePatcher` totality (malformed attribute hardening) |
| [#266](https://github.com/TJC-LP/xl/issues/266) | Even/first-page headers+footers, `fitToPage` flag |
| [#265](https://github.com/TJC-LP/xl/issues/265) | `DirectSaxEmitter` emits sheet metadata (+ hyperlinks) for fresh sheets |
| [#275](https://github.com/TJC-LP/xl/issues/275) | Evaluating display prefers `recalculate`'s cached values |
| [#48](https://github.com/TJC-LP/xl/issues/48) | `SheetEvaluator` var-free refactor |
| [#17](https://github.com/TJC-LP/xl/issues/17) | SST surgical whitespace: not reproducible; regression spec added |

### v0.11.2 "Laws & Functions" — waves 2 + 3 (Released 2026-06-10)

| Wave | Issues |
|------|--------|
| 2 — test infrastructure (PR #299) | [#240](https://github.com/TJC-LP/xl/issues/240) real-fixture corpus + generative round-trip law + streaming/in-memory parity; [#40](https://github.com/TJC-LP/xl/issues/40) `Sheet.put` benchmark; [#47](https://github.com/TJC-LP/xl/issues/47) renderer edge tests |
| 3 — evaluator breadth + law-found fixes #277/#287-#290 (PR #300) | [#193](https://github.com/TJC-LP/xl/issues/193) LET; [#274](https://github.com/TJC-LP/xl/issues/274) INDIRECT (design-first); [#93](https://github.com/TJC-LP/xl/issues/93) YEARFRAC parity; [#115](https://github.com/TJC-LP/xl/issues/115) RAND/RANDBETWEEN (seeded-RNG capability); [#184](https://github.com/TJC-LP/xl/issues/184) formula numFmt inheritance |

### v0.11.3 "Robustness" — waves 4 + 5 (Released 2026-06-11)

| Wave | Issues |
|------|--------|
| 4 — streaming/OOXML + parity/totality follow-ups #278/#283/#285/#291/#293/#305 (PR #310) | [#223](https://github.com/TJC-LP/xl/issues/223) two-pass streaming SST + style registry; [#242](https://github.com/TJC-LP/xl/issues/242) docProps emission; [#243](https://github.com/TJC-LP/xl/issues/243) 1904 dates + `NumFmt.Fraction` + autofilter authoring |
| 5 — CLI/UX + display/SVG/evaluator follow-ups #279-#282/#296/#298/#301/#302/#306-#308 (PR #311) | [#134](https://github.com/TJC-LP/xl/issues/134) `filter --where` (row predicates); [#137](https://github.com/TJC-LP/xl/issues/137) `diff`; [#159](https://github.com/TJC-LP/xl/issues/159) markdown import; [#156](https://github.com/TJC-LP/xl/issues/156) AWT-metric autofit; [#86](https://github.com/TJC-LP/xl/issues/86) Batik-first rasterization |

### v0.12.0 "Visual" — wave 6 (Released 2026-06-11)

Phased: (a) verbatim chart/drawing preservation proven by the wave-2 fixture corpus; (b) `Drawing`/`Image`/anchor domain model + image authoring ([#221](https://github.com/TJC-LP/xl/issues/221)); (c) typed chart AST (bar/line/pie) + authoring + `xl chart` CLI ([#222](https://github.com/TJC-LP/xl/issues/222)). Re-scoped by its own design panel when reached.

### v0.12.1 "Clean Sweep" — wave 7 (Released 2026-06-11)

Every remaining open issue closed in one wave. **Conditional formatting** ([#136](https://github.com/TJC-LP/xl/issues/136)) is the headline — typed cellIs/expression/colorScale/dataBar/top10/text rules + `dxf` differential formats, `sheet.conditionalFormat` authoring with auto-priority, structural-edit range shifting, unmodeled families preserved byte-faithfully — alongside twelve fidelity/writer fixes: openpyxl comment subdirectory dialect (#292), RichText SST keying (#303), exact surgical SST counts (#304), `[Content_Types]` preservation (#314), identity-keyed source mappings (#315), activeTab (#294), fitToPage tri-state (#284), `Cell.comment` deprecated→`Sheet.comments` (#295). Codec `put` paths 2.4x faster (#297).

### v0.19.3 "Namesake" — defined-name index (Released 2026-08-14)

One-fix patch ([#535](https://github.com/TJC-LP/xl/pull/535), [GH-536](https://github.com/TJC-LP/xl/issues/536)): defined-name resolution was a linear scan of the name table, and dynamic-name classification ran it for every sheet × name — O(sheets × names²) per recalculation. Found live on a bank-authored model with 96,384 defined names that could not finish a recalc (>33 min, killed; 98.5% of JFR samples in the scan); with the per-metadata lazy `DefinedNameIndex` it completes in 8.2s. Case folding is per code point, exactly the `equalsIgnoreCase` relation, property-tested against the scan it replaced. Follow-ups: [#537](https://github.com/TJC-LP/xl/issues/537) (iterative-calculation path costs), [#538](https://github.com/TJC-LP/xl/issues/538) (mutation-API case sensitivity).

### v0.19.2 "Fixpoint" — wave 24 (Released 2026-08-06)

The 0.19.1 blind-regression round. Four new silent-wrong-number bugs, **three of them one root
cause**: evaluation reading a stale or unevaluated cache instead of the value. Six worktree-isolated
TDD clusters, one design panel, and an unusually hard adversarial review — three clusters needed a
second round and `cli-cache-safety` needed four, each round refuting the last with an empirical
counter-example.

| Issue | Fix |
|-------|-----|
| [#492](https://github.com/TJC-LP/xl/issues/492) [#491](https://github.com/TJC-LP/xl/issues/491) | **One pass = the global fixpoint** — SCC condensation walk replaces preOrder / flat-Jacobi / postOrder; per-component budgets and verdicts; `RecalcResult.cycles`/`.unconverged`/`.certified` |
| [#469](https://github.com/TJC-LP/xl/issues/469) | Cycles warm-start from numeric caches, zero as fallback |
| [#493](https://github.com/TJC-LP/xl/issues/493) [#494](https://github.com/TJC-LP/xl/issues/494) | Data-table what-if lanes evaluate their precedent cone; `ErrorGuardFired` / `ConeUnresolved` warnings |
| [#495](https://github.com/TJC-LP/xl/issues/495) | Structural edits refuse to tear a data-table interior (was a silent degrade to constants) |
| [#468](https://github.com/TJC-LP/xl/issues/468) [#481](https://github.com/TJC-LP/xl/issues/481) [#496](https://github.com/TJC-LP/xl/issues/496) | Dirty-cone-scoped recalc, `--no-recalc`, `--strict` on write verbs, `batch` honors `calcPr` |
| [#503](https://github.com/TJC-LP/xl/issues/503) | Structural cache invalidation narrowed to the cells the edit moved or removed — `--no-recalc` preserves 14/14 on an edit below the data (was 0/14) |
| [#459](https://github.com/TJC-LP/xl/issues/459) | `####` for numbers too wide for their column (was a leading-digit clip) |
| [#511](https://github.com/TJC-LP/xl/issues/511) [#512](https://github.com/TJC-LP/xl/issues/512) | IFNA / NA / ISNA complete the error-guard family (115 functions); the guards see an error cached inside a formula cell — `ISERROR` over a recalculated formula answered FALSE |
| [#474](https://github.com/TJC-LP/xl/issues/474) [#475](https://github.com/TJC-LP/xl/issues/475) [#476](https://github.com/TJC-LP/xl/issues/476) [#488](https://github.com/TJC-LP/xl/issues/488) [#486](https://github.com/TJC-LP/xl/issues/486) [#490](https://github.com/TJC-LP/xl/issues/490) | Field asks: hidden lines in `view`, streaming numFmt parity, 112 functions, lookup date plane, lint docs, skill fix |

**Deferred to 0.20.0**, in priority order: [#499](https://github.com/TJC-LP/xl/issues/499) (range-argument
reads never re-derive uncached formula cells and silently shorten arrays — the general form of #494),
[#507](https://github.com/TJC-LP/xl/issues/507) (`staleCaches` under-approximates through unparseable
defined names, DEFAULT path included), [#509](https://github.com/TJC-LP/xl/issues/509) (`fullCalcOnLoad` on --no-recalc structural writes), [#497](https://github.com/TJC-LP/xl/issues/497) (CF evaluation
in the render path), [#498](https://github.com/TJC-LP/xl/issues/498), #500–#502, #504–#506, #508, plus
the standing tail #460 #462 #463 #465 #477 #479 #480 #482 #485.

### v0.19.0 "Canon" — wave 21 epilogue + wave 22 (Released 2026-08-03)

Tracker-zero release (PRs #447 + #451, three worktree-isolated TDD clusters in the sweep): **col/row default styles** ([#445](https://github.com/TJC-LP/xl/issues/445) — `<col style=>`/`<row s=>` emission on both backends + read-back, `Sheet.withColumnStyle`/`withRowStyle`), **sheet view modes** ([#446](https://github.com/TJC-LP/xl/issues/446)), **Excel-canonical XML forms + the `slot.ordinal` theme-index swap fix** ([#448](https://github.com/TJC-LP/xl/issues/448)), **DateTime arithmetic** ([#449](https://github.com/TJC-LP/xl/issues/449) — date−date day counts via the writer's serial conversion at every numeric boundary), **data-table tear/seed lints + `xl recalc --tables`** ([#442](https://github.com/TJC-LP/xl/issues/442)), and **ca/aca + del1/del2 fidelity** ([#435](https://github.com/TJC-LP/xl/issues/435), source-breaking `FormulaKind.Normal(aca, ca)`).

### v0.18.0 "Quill" — wave 21 (Released 2026-07-29)

Burn-down finale (PR #443, five clusters, one design panel, one rework round): **the tracker hits zero** — every issue from the 2026-07-22 25-issue plan of record is closed across three waves/releases in one week. **Two-variable Data Table authoring** ([#419](https://github.com/TJC-LP/xl/issues/419) — `sheet.dataTable` on the 0.16.0 FormulaKind substrate, Excel-fixture-verified record placement, autoNoTable cache seeding), **AutoFilter CLI** ([#432](https://github.com/TJC-LP/xl/issues/432)) + **outline grouping** ([#421](https://github.com/TJC-LP/xl/issues/421)) — 32 batch ops, **Underline enum** ([#423](https://github.com/TJC-LP/xl/issues/423), breaking w/ bridge) + **Normal font** ([#425](https://github.com/TJC-LP/xl/issues/425)), **CELL()** ([#424](https://github.com/TJC-LP/xl/issues/424), 109 functions) + **range-slot name chains** ([#411](https://github.com/TJC-LP/xl/issues/411)), **pie per-slice dPt** ([#418](https://github.com/TJC-LP/xl/issues/418)). Follow-ups: #435, #442.

### v0.17.0 "Parity" — wave 20 (Released 2026-07-29)

Burn-down wave 2 of 3 (PR #440, six worktree-isolated TDD clusters, zero rework rounds, zero merge conflicts): **numFmt parity across every path** ([#408](https://github.com/TJC-LP/xl/issues/408) StylePatcher delegates to `NumFmt.builtInId` — streamed styles match in-memory ids 2/9/7; [#410](https://github.com/TJC-LP/xl/issues/410) NumFmtFormatter built-in arms render via FormatCodeParser, property-tested identical), **batch values[] op-level format** ([#416](https://github.com/TJC-LP/xl/issues/416)), **usage errors name their flags + lint positional file** ([#422](https://github.com/TJC-LP/xl/issues/422)), **localSheetId remap on sheet order mutations** ([#434](https://github.com/TJC-LP/xl/issues/434)), **removal-orphan part pruning** ([#417](https://github.com/TJC-LP/xl/issues/417)), **comment author-prefix dedup + run-color preservation** ([#433](https://github.com/TJC-LP/xl/issues/433)), **`<sheetFormatPr>` write path** ([#426](https://github.com/TJC-LP/xl/issues/426)), and **`Sheet.named`** ([#420](https://github.com/TJC-LP/xl/issues/420)). Remaining: wave 21 "authoring" (#411 #418 #419 #421 #423 #424 #425 #432) → 0.18.0 = tracker zero (+#435 follow-up).

### v0.16.0 "Bedrock" — wave 19 + #437/#438 (Released 2026-07-29)

Burn-down wave 1 of 3 (25-issue tracker → zero; plan of record 2026-07-22). Structural integrity and preservation — the corruption/degradation class from the field-gotcha audit, five worktree-isolated TDD clusters, adversarially reviewed (one rework round on the structural cluster): **structural edits stop poisoning files** ([#427](https://github.com/TJC-LP/xl/issues/427) — equals-free re-print, stale caches invalidated rather than shipped (recalc re-bakes); openpyxl reads single-`=`), **shift clamping at the sheet edge** ([#428](https://github.com/TJC-LP/xl/issues/428) — full-height CF/DV/merges stay ≤ row 1,048,576/col XFD; Excel-refuses-file class closed), **Excel-authored DVs/print areas/tables/autoFilter shift** ([#429](https://github.com/TJC-LP/xl/issues/429) — design-panel-directed `SqrefShift` engine for preserved payloads; widened DV participation), **formula-record preservation** ([#430](https://github.com/TJC-LP/xl/issues/430), design-panel-directed — `FormulaKind` on `CellValue.Formula`: `t="array"` keeps its CSE marker, `t="dataTable"` interiors no longer bake to constants; the wave-21 #419 authoring substrate), **bytes-read preservation parity** ([#412](https://github.com/TJC-LP/xl/issues/412) — `SourceContent.OnDisk|InMemory`, path≡bytes write law), **lint extensions + `ref-out-of-bounds`** ([#413](https://github.com/TJC-LP/xl/issues/413) — flags the #428 class lint used to pass), and the **suite's only parallel-load flake structurally pinned** ([#414](https://github.com/TJC-LP/xl/issues/414)). Post-wave follow-throughs in the same release: structural commands recalculate before writing (PR #437 — fresh-correct `<v>`, the #352 batch contract) and **positional `put` smart detection** ([#431](https://github.com/TJC-LP/xl/issues/431), PR #438 — batch-parity detection incl. `--stream`, `--no-detect` opt-out, explicit-date-format errors). Follow-ups filed: #435 (ca/aca attrs; delete-band data-table degradation fidelity). Next: wave 20 "CLI & fidelity correctness" (#408 #410 #416 #417 #420 #422 #426 #433 #434) → 0.17.0; wave 21 "authoring" (#411 #418 #419 #421 #423 #424 #425 #432) → 0.18.0.

### v0.15.0 "Fidelity" — wave 18 (2026-07-17)

Field-hardening from the first production QA cycle (FinAgent LBO build) — every open issue closed in one wave (four worktree-isolated TDD clusters, adversarially reviewed): the **numFmt round-trip corruption** ([#404](https://github.com/TJC-LP/xl/issues/404) — built-in-equal formatCodes no longer degrade to General; total `NumFmt.formatCode` inverse; generators un-dodged), the deferred **#385 range-date slice** ([#405](https://github.com/TJC-LP/xl/issues/405) — XIRR/XNPV/holiday ranges coerce raw serials; post-round-trip recalc no longer poisons returns blocks), variadic blank-arg parity ([#395](https://github.com/TJC-LP/xl/issues/395)), decoder coercion edges ([#396](https://github.com/TJC-LP/xl/issues/396)), **names + sheet-qualified refs in range-typed slots** ([#394](https://github.com/TJC-LP/xl/issues/394) — `RangeLocation.Name`/`SheetNameRef`, `cellRange`→`rangeLocation` migration, plus a latent wrong-sheet fix for cross-sheet lookup/financial args), hyperlink `#` normalization ([#406](https://github.com/TJC-LP/xl/issues/406)), **per-series chart spPr + `--series-colors` + `chart` batch op** ([#407](https://github.com/TJC-LP/xl/issues/407) — LibreOffice renders chart-add output out of the box), and **`xl lint`** ([#397](https://github.com/TJC-LP/xl/issues/397) — CT child-order + r:id resolution on raw zip parts, with preserved CT_Workbook children now re-emitted in schema position). Follow-ups filed during the wave: #408 (StylePatcher id table).

### v0.14.0 "Candor" — wave 17 + #400 (Released 2026-07-16)

The replication campaign's finale (PRs #401, #402): the **typed-result refactor** ([#344](https://github.com/TJC-LP/xl/issues/344), design-panel-directed) makes Excel error values first-class evaluation results — `=1/0` → `#DIV/0!` as a catchable, cacheable value; aggregate/logical/comparison propagation per Excel per-function policy; op-level `#NUM!` classification; `#N/A` dimension padding; TRUE/FALSE text conditions; host failures stay loud behind a law-tested boundary — plus xl-agent robustness (pause_turn auto-resume, errored-task accounting, trace-overwrite guard) and **full calcPr authoring** ([#400](https://github.com/TJC-LP/xl/issues/400): calcMode/fullCalcOnLoad/calcId — the last tjc-modeling zip patch retired). Campaign complete: every issue in waves W1–W7 closed across 0.12.7 → 0.13.0 → 0.14.0. Open follow-ups: [#394](https://github.com/TJC-LP/xl/issues/394)–[#397](https://github.com/TJC-LP/xl/issues/397).

### v0.13.0 "Fixpoint" — waves 13–16 (Released 2026-07-16)

The replication-campaign feature train, four waves in one minor (PRs #391, #392, #393, #398 — every cluster worktree-isolated, TDD, adversarially reviewed): parser parity (percent postfix [#355](https://github.com/TJC-LP/xl/issues/355), preserved leading unary plus [#374](https://github.com/TJC-LP/xl/issues/374)), appearance read/write parity (freeze-pane read + scrolled panes + tabSelected [#372](https://github.com/TJC-LP/xl/issues/372)/[#382](https://github.com/TJC-LP/xl/issues/382), tabColor model+CLI [#358](https://github.com/TJC-LP/xl/issues/358)), authoring API (data validation [#375](https://github.com/TJC-LP/xl/issues/375), calcPr [#373](https://github.com/TJC-LP/xl/issues/373), Patch comment/CF [#379](https://github.com/TJC-LP/xl/issues/379), textRotation [#380](https://github.com/TJC-LP/xl/issues/380), runtime columns [#361](https://github.com/TJC-LP/xl/issues/361), writeRecalculated [#360](https://github.com/TJC-LP/xl/issues/360)), the evaluator milestone pair (defined names [#384](https://github.com/TJC-LP/xl/issues/384) — 926/1,571 probe rejections on one real LBO — and opt-in Jacobi iterative recalculation completing [#373](https://github.com/TJC-LP/xl/issues/373); coercion parity [#385](https://github.com/TJC-LP/xl/issues/385), MROUND [#386](https://github.com/TJC-LP/xl/issues/386)), and CLI tooling ([#356](https://github.com/TJC-LP/xl/issues/356), [#357](https://github.com/TJC-LP/xl/issues/357), [#324](https://github.com/TJC-LP/xl/issues/324), [#359](https://github.com/TJC-LP/xl/issues/359)). Milestones M1 (house formulas evaluate end-to-end) and M2 (recalculate() verifies a real LBO incl. circular debt schedules) unlocked. Remaining: #344 error-propagation parity → 0.14.0; evaluator follow-ups #394–#396; workbook lint #397.

### v0.12.7 "Integrity" — wave 12 (Released 2026-07-16)

File-integrity bugs from the tjc-modeling byte-exact replication campaign (PR #389, four worktree-isolated TDD clusters, each adversarially reviewed with revert-and-rerun refutation + openpyxl 3.1.5 cross-checks): property-only rows survive scratch writes ([#381](https://github.com/TJC-LP/xl/issues/381)), formula cells keep cached DateTime as Excel serials on all backends ([#378](https://github.com/TJC-LP/xl/issues/378)), schema-valid `<rFont>` comment/SST/inline rich runs + reader acceptance ([#383](https://github.com/TJC-LP/xl/issues/383)), identity-named modified-sheet parts on reordered sources ([#327](https://github.com/TJC-LP/xl/issues/327)), comment-removal CT/rels/legacyDrawing pruning ([#328](https://github.com/TJC-LP/xl/issues/328)), default theme part for scratch theme-color workbooks ([#387](https://github.com/TJC-LP/xl/issues/387)), and per-cell containment of financial-function divergence with a recalculate() totality backstop ([#388](https://github.com/TJC-LP/xl/issues/388)). Remaining campaign backlog: W2 parser unblockers (#374, #355) → W3 read/write parity (#372, #382, #358) → W4 authoring API (#373, #379, #380, #375, #361, #360) → W5 evaluator (#386, #385, #384) → W6 CLI/tooling (#356, #357, #324, #359) composing 0.13.0; then #344 as 0.14.0.

### v0.12.6 "Fieldwork" (Released 2026-07-15)

Field-reported bugs from production agent use on real deal workbooks ([#349](https://github.com/TJC-LP/xl/issues/349)–[#354](https://github.com/TJC-LP/xl/issues/354), PRs #363–#368, each adversarially reviewed): external-workbook reference parsing with Excel-cache pinning ([#353](https://github.com/TJC-LP/xl/issues/353)), batch recalculation + the `xl recalc` command incl. a latent recalc-cache/surgical-write fix ([#352](https://github.com/TJC-LP/xl/issues/352)), visible `view`/`search` truncation ([#351](https://github.com/TJC-LP/xl/issues/351)), DOCTYPE-tolerant core-part reads with line/column diagnostics ([#350](https://github.com/TJC-LP/xl/issues/350)), native-image Xerces message bundles + per-platform release smoke tests ([#349](https://github.com/TJC-LP/xl/issues/349)), and linux-arm64 native binaries ([#354](https://github.com/TJC-LP/xl/issues/354)). Companion skill-docs refresh (#362). Enhancement backlog from the same field triage: #355–#361.

### v0.12.5 "Memo" (Released 2026-07-13)

Evaluator performance and correctness on recursive models ([#346](https://github.com/TJC-LP/xl/issues/346)): pass-local memoization of recursively evaluated uncached formula references (direct refs, aggregate readers, array materialization — each cell computes once per pass instead of once per dependency path), and `Workbook.recalculate()` rebuilt on a workbook-level qualified graph with global Tarjan cycle isolation + one global Kahn order. An LBO-style debt schedule that previously ran for hours (exponential) recalculates in milliseconds; cross-sheet cycles report as circular/blocked; cross-sheet aggregates over uncached formulas are sheet-order-independent.

### v0.12.4 "Carriage" — wave 11 (Released 2026-07-09)

Elementwise error semantics through array operations ([#337](https://github.com/TJC-LP/xl/issues/337) — errors carry per-element with a property-tested Left-only-on-dimension-mismatch invariant; aggregates fail loudly on carried errors instead of silently mis-summing), unused IF/IFS branch errors no longer poison array formulas ([#339](https://github.com/TJC-LP/xl/issues/339)), and loud benchmark failure diagnostics ([#340](https://github.com/TJC-LP/xl/issues/340) — stop_reason capture, 32K default output cap + `--max-tokens`, partial-usage recovery, red glyphs). Live probe: task 13894 xl 3/3 first time. Deliberate divergences tracked in [#344](https://github.com/TJC-LP/xl/issues/344).

### v0.12.3 "Parity" — waves 10–11a (Released 2026-07-09)

Evaluator correctness gaps found by live SpreadsheetBench dogfooding: Excel comparison total order — text/cross-type/date/empty semantics ([#335](https://github.com/TJC-LP/xl/issues/335)), array-aware IF per CSE + elimination of the aggregator crash family ([#333](https://github.com/TJC-LP/xl/issues/333)), AND/OR array aggregation with NOT/IFS broadcast ([#338](https://github.com/TJC-LP/xl/issues/338)), and benchmark failure diagnostics ([#334](https://github.com/TJC-LP/xl/issues/334)). Plus the xl-agent harness refresh (#332): Claude 5 registry, anthropic-java 2.48.0, prompt caching (−52–59%/task), version-agnostic release-asset resolution, Skills API drift fixes. Follow-ups filed: #337 (elementwise error propagation), #339 (IF eager branches, depends on #337), #340 (diagnostics polish).

### v0.12.2 "Interop" — wave 9 (Released 2026-06-11)

The LibreOffice edit-corruption fix and the writer follow-ups it surfaced: editing LO-produced workbooks no longer corrupts them ([#320](https://github.com/TJC-LP/xl/issues/320) — `workbook.xml.rels` regenerates in the same pass as `workbook.xml`, so sheet rIds stay consistent), comment content-type registration follows actual emitted paths (#321), no dangling `[Content_Types]` overrides for dropped writer-owned parts (#322), and new sheets join surgical SST accounting (#323).

### v0.11.0 "Scripting" (Released 2026-06-10)

Make library scripting (scala-cli + `com.tjclp.xl.scripting` prelude) the turbo-charged agent path — goal: the best functional Excel scripting DSL. Tracked in [#252](https://github.com/TJC-LP/xl/issues/252).

| Feature | Status |
|---------|--------|
| `com.tjclp.xl.scripting` prelude (one import; pure base import unchanged) | ✅ Done |
| Opaque-type extension fix for external consumers (toA1/shift/col/row...) + `xlprelude` probes | ✅ Done |
| Total DSL: `range := v` fill (Ctrl+Enter), ARef `down/up/right/left` | ✅ Done |
| `Workbook.upsert`, `readTypedOr`/`readTypedOpt`, `wb.evaluateFormula(formula, onSheet)` | ✅ Done |
| `Workbook.recalculate` — total, per-cell `CellEvalError`s, cycle isolation, cross-sheet fix | ✅ Done |
| `FormattedParsers.detect` promotion (CLI delegates) + prelude `String.toFormatted` | ✅ Done |
| xl-scripting skill (SKILL.md + API.md + 7 recipes) + release packaging & version gate | ✅ Done |
| Anti-rot CI: examples job + skill-verify workflow | ✅ Done |
| Future: typed row/record extraction (RowCodec derivation) | 🔵 Proposed |
| Future: bounds-checked `shift`/navigation variants | 🔵 Proposed |

### v0.10.0 "Trust & Author" (Released)

Build version **0.10.0**. Focus: trust (surgical-edit fidelity) and authoring (write the parts XL previously only read).

| Feature | Status |
|---------|--------|
| Named-range authoring (`DefinedName` serialization + CLI `name add/rm`) | ✅ Done |
| Hyperlink authoring (`Cell.hyperlink` serialization) | ✅ Done |
| Structural editing — insert/delete rows & columns with formula rewriting (cross-sheet, `#REF!` generation) | ✅ Done |
| Formula breadth — registry 88 → **104 functions** (IFS, SWITCH, CHOOSE, LARGE, SMALL, RANK, PERCENTILE, QUARTILE, HLOOKUP, MAXIFS, MINIFS, OFFSET, dynamic arrays SEQUENCE/SORT/UNIQUE/FILTER) | ✅ Done |
| Trust fixes C1–C5 — preserve inline worksheet elements (dataValidations, sheetProtection, autoFilter) through edits | ✅ Done |
| Theme color resolution (`ThemePalette.resolve`, `toResolvedArgb`/`toResolvedHex`) | ✅ Done |
| Configurable file size limits (CLI `--max-size`, `0` = unlimited) | ✅ Done |

### Shipped in prior releases

CLI expansion and evaluator/tooling fixes (v0.6.x):

| Feature | Status |
|---------|--------|
| `csv` import, `comment`, `clear`, `fill`, `sort` commands | ✅ Done |
| Batch `put` smart mode, `--auto-fit` flag | ✅ Done |
| `rasterizers` command + multi-backend rasterization (`--rasterizer <name>`) | ✅ Done |
| Cross-sheet formula fix, eager-recalculation fix | ✅ Done |

### Planned / Future

Authoring and rendering features not yet shipped:

| Feature | Status |
|---------|--------|
| **Scala Native + Scala.js cross-platform** (library artifacts, SN CLI binary, in-house XML/ZIP engines; ADR-016, waves A1–A4 / B1–B8 in [scala-native.md](scala-native.md)) | ⏸️ Deferred 2026-09-08 (A1 shims merged as hygiene; A2 parked on `wave-25-sn-a1-a2`; ADR-016 deferral note lists the re-entry triggers) |
| XLSM macro preservation policy + tests (macros never executed) | Planned |
| Data-validation **authoring** (currently preserved through edits, no write API; conditional-formatting authoring shipped in 0.12.1) | Planned |
| Drawing Layer — Shapes/connectors authoring (images shipped in 0.12.0) | Planned |
| Two-phase streaming (SST + styles in row-stream write path) | Planned |
| Merged Cells in row-stream Write | Backlog |
| Query API | Backlog |
| Pivot Tables | Backlog |

---

## Completed Work

All completed phases are documented in git history. Key milestones:

- **P0-P8**: Foundation, OOXML, streaming, codecs, macros
- **WI-07/08/09**: Formula parser, evaluator (**108 functions**; the 0.10.0 breadth pass took the registry 88→104, then 0.11.2 added INDIRECT/RAND/RANDBETWEEN/LET)
- **TJC-1055** (closes GH-116): Text functions — TRIM, MID, FIND, SUBSTITUTE, VALUE, TEXT
- **WI-10**: Excel table support
- **WI-17**: SAX streaming write (36% faster than POI)
- **WI-19**: Row/column property serialization
- **0.10.0 "Trust & Author"**: named-range & hyperlink authoring, structural editing, theme resolution, function breadth (88 → 104), surgical-edit trust fixes C1–C5

For historical details: `git log --oneline docs/plan/`

---

## Related Documentation

| Doc | Purpose |
|-----|---------|
| [STATUS.md](../STATUS.md) | Current capabilities |
| [LIMITATIONS.md](../LIMITATIONS.md) | Known limitations |
| [QUICK-START.md](../QUICK-START.md) | Get started in 5 minutes |
| [reference/cli.md](../reference/cli.md) | CLI command reference |
| [reference/performance-guide.md](../reference/performance-guide.md) | Optimization guide |

---

## Contributing

1. Check [GitHub Issues](https://github.com/TJC-LP/xl/issues) for open tasks
2. See [CONTRIBUTING.md](../CONTRIBUTING.md) for code guidelines
3. Reference issue number in commits: `fix(ooxml): implement feature (#123)`
