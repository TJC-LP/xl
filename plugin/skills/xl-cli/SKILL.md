---
name: xl-cli
description: "LLM-friendly Excel operations via the `xl` CLI. Read cells, view ranges, search, evaluate formulas, export (CSV/JSON/PNG/PDF), style cells, modify rows/columns. Use when working with .xlsx or .xlsb files or spreadsheet data."
---

# XL CLI - Excel Operations

**Requires xl >= 0.29.2.** Check with `xl --version`. This version includes XLSB support,
the streamed merge checks described below and multi-range `view`.

**Structural batch edits require a newer build.** The pinned 0.29.2 binary supports the standalone
row and column commands only. Check `xl batch --schema` for `insert-rows`, `delete-rows`,
`insert-cols` and `delete-cols` before using them in a batch. If missing, use the standalone
commands or install a build that lists those operations.

The binary documents itself and is the reference: `xl <verb> --help` for a verb's flags,
`xl schema` for every verb, `xl batch --schema` for every batch op and field, `xl functions --json`
for every formula function. This skill is the map; those are the territory.

## Environment

- `xl --version` must print `0.29.2` or later. Not installed, or older: follow
  [reference/INSTALL.md](reference/INSTALL.md) (native binaries for macOS, Linux and Windows, the
  JAR fallback, the rasterizer for image export).
- A deployment that vendors this skill may place a `reference/LOCAL.md` beside this file: where
  the binary and its rasterizer live, where outputs go, house rules layered on top of this skill.
  When that file exists, read it before the first command; it wins over the general advice here.

---

## Mental model (read once)

```
usage: xl [-f FILE] [-s SHEET] [-o OUT | -i] [--json] <verb> …
```

1. **Global flags go anywhere** on the command line, before or after the verb: `-f`/`--file`,
   `-s`/`--sheet`, `-o`/`--output`, `-i`/`--in-place`, `--stream`, `--max-size`, `--backend`,
   `--no-recalc` (`--preserve-caches`), `--strict`, `--compact-strings`, `--json`. `xl view A1:B2 -f f -s Data` is
   `xl -f f -s Data view A1:B2`. The one exception: `--strict` right after `view` is view's own
   `--eval` gate, not the write gate. After `--` every token is data —
   `xl -f a.xlsx search -- --json` searches for the text `--json` (without the `--` the flag is
   hoisted and `search` has no pattern: exit 2). A global the verb does not take is `USAGE` naming
   it (`view does not take --backend`). XLSB `lint` honors `--max-size`, including `0` for
   unlimited reads. XLSX `lint` and `batch --dry-run` accept the flag.
2. **ONE sheet rule**, for every verb, batch op and `--stream` path: a sheet-qualified ref
   (`'Q1 Report'!A1:D9`) names the sheet; otherwise `-s`; otherwise the only sheet of a
   single-sheet book (a `SHEET_AUTOSELECTED` warning under `--json`); otherwise `SHEET_REQUIRED`,
   exit 3, with the sheet names as candidates. `search` (without `-s`), `sheets`, `names`, `diff`,
   `lint`, `describe` and `audit` read the whole book instead (a `-s` given to `describe`, `names`
   or `sheets` must still name a real sheet: `SHEET_NOT_FOUND`, exit 3). Start with
   `xl -f file describe`.
3. **Reads need `-f`; writes need `-o` (a new file) or `-i` (in place).** A write with neither is
   `OUTPUT_REQUIRED`, exit 2, before anything is read. Writes are atomic: the output appears only
   when the command exits 0 — a failure (2/3) or a failed `--strict` gate (1) leaves `-o` unwritten
   and `-i`'s input byte-identical. **The file is never positional**: the first non-flag token
   is the verb, so `xl data.xlsx view A1:B4` takes `data.xlsx` for a verb and fails
   `UNKNOWN_VERB` (exit 2) — a verb's positionals are its own (the range, the ref, the formula,
   `copy`'s source and target, `delete-rows`' row and count).
4. **Always pass `--json` when a program reads the result.** Every verb, success or failure, then
   prints exactly one envelope on stdout — `{ok, exitCode, verb, version, data, warnings, error}`
   — and nothing else there. `ok` is `true` exactly when `error` is `null`. On a failure (exit 2
   or 3) `data` is `null`; on findings and gates (exit 1: `diff` differs, `lint` findings,
   `audit --fail-on-findings`, `--strict`) `ok` is `false` but `data` keeps the report. Either way
   stderr carries one `Error: <message>` line. For `view`, `filter`, `diff` and `lint`, `--json`
   alone selects the verb's JSON payload as `data` (no `--format json` needed; an explicit text
   `--format` rides inside as `data.text`); prose verbs yield `data.text` plus
   `data.saved`/`data.written`. `data` is always an object, never a bare array: a listing verb
   keys its array by the noun — `sheets` → `data.sheets[]`, `names` → `data.names[]`,
   `functions` → `data.functions[]` — and `sheets`' elements are exactly `describe`'s
   `data.sheets[]` (`{name, index, state, dimension}`).
5. **Exit codes** (branch on these and on `error.code`, never on message text):

   | exit | meaning | file written? |
   |---|---|---|
   | `0` | ok | as requested |
   | `1` | completed with findings or a failed gate (`diff` differs, `lint` findings, `audit --fail-on-findings`, `--strict`) — **never a failure** | no |
   | `2` | usage — the command line is wrong (unknown verb, `-o` missing, `-i` with `-o`, unsupported under `--stream`) | no |
   | `3` | failed — the operation could not complete (sheet not found, bad ref, formula error, unreadable file) | no |

6. **`xl <verb> --help` is the documentation** for a verb's arguments and flags; `xl schema`
   lists every verb with what it needs, how it can exit and its batch twin.
7. **`batch` is the primary write surface**: one JSON array of ops, applied in order, atomically,
   with the recalculation once at the end. `xl batch --schema` prints the JSON Schema of the
   document (every op, field, alias, example); `xl batch --dry-run ops.json` validates without a
   workbook. Prefer one `batch` over a chain of single verbs.

```bash
xl -f model.xlsx --json describe                   # what is in this file?
xl -f model.xlsx --json audit --fail-on-findings   # anything already broken? (exit 1 if so)
xl -f model.xlsx -s Data --json view A1:D20 | jq '.data.rows'   # --json alone selects the JSON payload
xl -f model.xlsb --stream --json view 'Data!A1:AN16' "'P&L'!A1:AN16" --skip-empty | jq '.data.views'
xl -f model.xlsx --json sheets | jq -r '.data.sheets[].name'     # list verbs key their array by the noun
xl -f model.xlsx -s Data -o out.xlsx --json batch ops.json | jq -e '.ok' >/dev/null || echo "batch failed"
```

---

## Task → verb

| Task | Verb | Notes |
|------|------|-------|
| Orient in an unknown workbook | `describe` (`--full` for counts) | sheets with state and dimension, defined names, date system; metadata-only, works under `--stream` |
| "This number looks wrong" | `audit` | error values, uncached/unparseable formulas, cycles (notes, not findings, when iterative calculation is on and they converge; an unconverged one is a finding), unresolved names; notes for Excel's inconsistent-formula, omits-adjacent-cells and number-stored-as-text checks; `--fail-on-findings` exits 1 for CI; `--skip-data-tables` drops the slow stale-data-table note (JSON `dataTableCheck`: `"checked"` or `"skipped"`) |
| Where a cell's value comes from / what reads it | `deps <ref>` | `--direction precedents\|dependents\|both`, `--depth n\|all`, `--expand`; a range precedent is ONE node (`Data!A:A  range, 9357 occupied cells (12 formulas)`), `--expand` lists its cells |
| One cell: value, style, comment, direct deps | `cell <ref>` | `Dependencies` lists a range as one entry (`B1:B3`, `Data!A:A`) |
| Read a block | `view <range>` | `--format markdown\|json\|csv\|html\|svg\|png\|jpeg\|webp\|pdf`, `--eval`, `--formulas`, `--limit`, `--show-labels` |
| Sample several sheets | `--stream --json view <range> <range> …` | One shared string index per call. Check each `data.views[]` for `error` even on exit 0. Use `--format ndjson` without `--json` for one line per request. |
| Find text or a number | `search <regex>` | all sheets unless `-s`; `--limit` stops the scan (`total` is then a lower bound, `totalExact: false`); `--total` for the exact count |
| Rows matching a predicate | `filter --where "B > 100 AND D = TRUE"` | `--header` uses row 1 names; `--columns A,C:E` |
| Used range, numeric summary | `bounds`, `stats <range>` | |
| What-if without writing | `eval "=…" --with "A1=5"` (`--at D5`: the value the plain cell at D5 would show), `evala "=…"` (arrays; `--at B2` anchors the displayed result at B2) | no `-f` for constants. Both are reads: `eval --at` and `evala --at` write nothing, and `-o` beside it is `USAGE` (`evala is read-only and does not take -o/--output`) — `putf` writes a plain formula, which Excel evaluates with implicit intersection (see `reference/FORMULAS.md`; use SUMPRODUCT for array math in one cell, with conditions as `--(r>0)` factors rather than IF, or `putf --array`) |
| Write values / formulas | `put`, `putf` — or a `batch` | one formula over a range drags with `$` anchoring; `putf --array A1 "=SORT(B1:B3)"` (batch `"array": true`) stores an Excel 365 dynamic array that spills |
| Style, merge, comments, hyperlinks | `style`, `merge`/`unmerge`, `comment`/`remove-comment` — or `batch` ops (`hyperlink` takes a range or `A:A`) | styles merge unless `--replace`. `merge` is Excel's Merge Cells (0.28.0): it grows over merges it touches, keeps one value (an empty upper-left receives the first non-empty cell, CUT with its readers rewritten as Excel does), refuses arrays/data tables, blocks spills with `#SPILL!`; `unmerge` unmerges every merge the range touches. Under `--stream`, a merge that would move a value or touch an array/spill/linked cell is refused, never written differently |
| Copy, fill, sort or clear a block | `copy <source> <target> [--values-only]`, `fill <source> <target> [--right]`, `sort <range> --by <col>`, `clear <range> [--all\|--styles\|--comments]` — or the batch ops `copy` and `clear` | `copy` shifts relative references like Excel; the target is a cell (expanded to the source's size) or a range, and either side may be sheet-qualified: `{"op":"copy","source":"Data!A1:B2","target":"Summary!A1","valuesOnly":false}`. `clear` follows Excel: plain `clear` (Clear Contents) keeps formatting and merges; `--styles` (Clear Formats) unmerges every merge the range touches and resets each whole merge, values kept; `--all` does both. `fill` and `sort` have no batch twin |
| Rows and columns | `row <n>`, `col <letter>`, `autofit [--columns A:F]`, `group-rows <10:20>`/`group-cols <E:H>` (`--level n`, `--collapsed`), `insert-rows <at-row> [count]`/`delete-rows <at-row> [count]`, `insert-cols <at-col\|C:E> [count]`/`delete-cols <at-col\|C:E> [count]` | `at-row` is one 1-based row and `count` defaults to 1: `delete-rows 7 5` deletes rows 7-11 — there is **no** `7:11` form (only the column verbs take `C:E`). Structural edits rewrite formulas on every sheet with `#REF!` on loss. Batch uses the same four names, e.g. `{"op":"delete-rows","at":7,"count":5}` or `{"op":"insert-cols","at":"C"}`. Give one column letter and a count for a span. These ops require in-memory execution |
| Sheets | `add-sheet`, `remove-sheet`, `rename-sheet`, `move-sheet`, `copy-sheet`, `sheets hide\|show`, `name add\|rm` | `rename-sheet` rewrites every reference to the sheet. `name add\|rm` are workbook-scoped unless `-s` names the scope sheet: `-s Sheet1 name add _xlnm.Print_Area 'Sheet1!$A$1:$D$20'` sets that sheet's print area; names match case-insensitively (`case` replaces `CASE`) |
| Deliverable finish | `sheet-view`, `tab-color`, `page-setup`, `header-footer`, `autofilter`, `freeze`, `cf add`, `chart add`, `add-image` | every one but `add-image` has a batch twin |
| Import data | `import <csv>`, `import-md <table.md\|->` | `--new-sheet`, type detection |
| Refresh cached values | `recalc` (`--tables`, `--parallel n`) | `--strict` exits 1 and writes nothing when a formula cannot be evaluated, an iterative cycle does not converge or `--tables` seeding warns; a formula that evaluates to an error value such as `#DIV/0!` is not a failure |
| Compare, validate before sending | `diff -g other.xlsx`, `lint` | exit 1 = differences / repair findings. `diff` covers cells plus row/column sizes, visibility and outline, sheet properties (defaults, freeze panes, visibility), conditional formats, validations, sheet order and defined names; `--cells-only` compares cells only. `lint --strict` fails on hygiene findings (shared-string orphans, unreferenced parts) too |
| New workbook | `new out.xlsx --sheet Data --sheet Summary` | |
| What can the binary do? | `schema`, `functions`, `rasterizers`, `batch --schema` | no `-f` |

---

## Recipes

### Explore, then act

```bash
xl -f data.xlsx describe --full             # sheets, names, date system, per-sheet counts
xl -f data.xlsx -s Sheet1 view A1:E20       # preview (markdown; add --limit 0 for all rows)
xl -f data.xlsx -s Sheet1 stats B2:B100
xl -f data.xlsx -s Sheet1 deps C5 --depth all
xl -f data.xlsx -s Sheet1 eval "=SUM(A1:A10)" --with "A1=500,A5=0"
xl -f data.xlsx -s Sheet1 eval "=SUM(A1:A10*B1:B10)" --at D5   # what putf D5 would show (A5*B5)
```

### Build a formatted report in one atomic batch

```bash
xl -f template.xlsx -o report.xlsx batch - <<'EOF'
[
  {"op": "put",   "sheet": "Data", "ref": "A1", "value": "Sales Report"},
  {"op": "style", "sheet": "Data", "range": "A1:E1", "bold": true, "bg": "navy", "fg": "white"},
  {"op": "put",   "sheet": "Data", "ref": "A2:E2", "values": ["Date", "Company", "Revenue", "Growth", "Status"]},
  {"op": "put",   "sheet": "Data", "ref": "C3", "value": 1234.5, "format": "currency"},
  {"op": "putf",  "sheet": "Data", "ref": "D3:D10", "value": "=C3/C$3-1", "from": "D3", "format": "percent"},
  {"op": "colwidth", "sheet": "Data", "col": "A", "width": 25},
  {"op": "autofit",  "sheet": "Data", "columns": "B:E"},
  {"op": "freeze",   "sheet": "Data", "ref": "A3"},
  {"op": "add-sheet", "name": "Summary", "after": "Data"},
  {"op": "putf", "sheet": "Summary", "ref": "B2", "value": "=SUM(Data!C3:C10)", "format": "currency"}
]
EOF
```

Batch essentials (the complete, generated field list is one command away: `xl batch --schema`):

- **Native JSON types**: numbers, booleans and `null` are stored as such. Strings are
  smart-detected — `"$1,234.56"` → currency, `"59.4%"` → 0.594 with a percent format,
  `"2025-11-10"` → a date; `"detect": false` keeps a string as text.
- **`format`** on `put`/`putf` is explicit: a name (`general`, `integer`, `decimal`, `currency`,
  `percent`, `date`, `datetime`, `time`, `text`) or any Excel format code (`"0.0x"`,
  `"$#,##0;($#,##0)"`), and it **replaces** the cell's number format. A detected format only
  applies to a General cell. A string that is neither a name nor code-shaped is ignored with a
  `FORMAT_HINT_IGNORED` warning that names it and lists the known names (the cell stays General).
- **`values`** writes a **flat** row-major array over a range — `"ref":"A1:B2","values":[1,2,3,4]`
  fills A1, B1, A2, B2, and the length must equal the cell count. Nested rows
  (`[[2021],[2022]]`) are `BATCH_OP_INVALID`: each element must be a string, number, boolean or
  `null`. `putf` with a single `value` over a range drags it from `from` (Excel `$` anchoring);
  `putf` `values` writes each formula as-is.
- **`sheet`** on any op (except `add-sheet`/`rename-sheet`/`define-name`/`remove-name`) names the
  sheet for its unqualified refs, so a batch can touch several sheets and never needs shell quoting
  for sheet names with spaces. A qualified ref (`"Summary!B2"`) wins over it. A defined name's
  sheet is its `scope` key: `{"op":"define-name","name":"Local","refersTo":"Data!$A$1","scope":"Data"}`.
- **Property names** are accepted in camelCase or kebab-case; `format`/`numFormat`,
  `from`/`anchor`, `target`/`url`, `align`/`halign` and `value`/`formula` (on `putf`) are aliases.
  An unknown property is an `UNKNOWN_PROPERTY` warning, not an error.
- **Validate first**: `xl batch --dry-run ops.json` (no workbook needed). The dry run's parse
  warnings are `Warning[CODE]:` lines on stderr, or the envelope's `warnings[]` under `--json`
  (with `location.opIndex`); `data.ops[].index` is 1-based — the index a `BATCH_OP_FAILED`
  names at apply time.

### Formula dragging and anchors

```bash
xl -f f.xlsx -s S1 -o o.xlsx putf B2:B10 "=A2*1.1"          # B2: =A2*1.1, B3: =A3*1.1, …
xl -f f.xlsx -s S1 -o o.xlsx putf C2:C10 "=SUM(\$A\$1:A2)"   # running total: C3: =SUM($A$1:A3), …
```

| Syntax | Behavior |
|--------|----------|
| `$A$1` | Absolute (never shifts) |
| `$A1`  | Column absolute, row relative |
| `A$1`  | Column relative, row absolute |
| `A1`   | Fully relative (shifts both ways) |

`put` writes text and values (`put A1 "Total Revenue"`); `putf` always parses a formula. Batch
`put`: `put A1:D1 "Q1" "Q2" "Q3" "Q4"` (row-major), `put A1:A10 "TBD"` (fill), `--csv` to split
one comma-separated value across the range, `--no-detect` to keep dates/numbers as text,
`--value "-100"` (or `put A1 -- -5`) for a negative number.

### Cross-sheet references and shell quoting

Cross-sheet references use `!`: `=Data!B5`, `=SUM('Q1 Sales'!A1:A100)`. In bash, single-quote
the formula so `!` is not history-expanded (`putf A1 '=Sheet2!B1'`); when the sheet name itself
needs single quotes, double-quote the argument (`putf B4 "='Income Statement'!G8"`) or move the
edit into a batch heredoc (`<<'EOF'`), where nothing needs escaping.

### Output formats and images

Since 0.29.1 `view` takes several ranges (0.29.0 and older accept only one). Pass one argument
per range in a single `--stream view` call so XL builds the shared-string index once. Keep quoted sheet
names intact, even when they contain commas or `!`.

`view --format json` gives typed cells (`{ref, type, value, formatted}`; formula cells add
`formula`); `csv` with `--show-labels` keeps row numbers visible; `--format html` renders inline
CSS (fonts, fills, number formats) with no rasterizer; `svg` is pure vector, no backend either;
`png`/`jpeg`/`webp`/`pdf` need `--raster-output <path>` and a rasterizer — `xl rasterizers` lists
what is available (the native binary needs one external tool: `apt install librsvg2-bin` for
rsvg-convert — `brew install librsvg` on macOS; the chain tries Batik, cairosvg, rsvg-convert,
then resvg, uses whichever is already installed, and falls through to the next on a failure). Since 0.23.1 the rsvg-convert backend pipes the SVG with no `-` positional, which
librsvg 2.5x (Debian/Ubuntu) rejected as a filename ([#664](https://github.com/TJC-LP/xl/issues/664));
on an older `xl`, or when every backend fails, `--rasterizer imagemagick` renders png/jpeg/webp
(ImageMagick is never tried automatically) and `soffice --headless --convert-to pdf file.xlsx`
is the whole-sheet PDF fallback. Add `--eval` when formula cells should show computed values.
The pictures (`html`, `svg`, `png`, `jpeg`, `webp`, `pdf`) paint conditional formatting as Excel
does — cell-value, formula, text and top/bottom rules, colour scales, 2007 data bars, Stop If True
— from the cached values, or live ones with `--eval` (#497); icon sets, above/below average,
duplicate/unique values and Excel 2010+ data bars are not painted yet and are named in a
`CF_NOT_RENDERED` warning, which never changes the exit code.

```bash
xl -f data.xlsx -s Sheet1 view A1:F20 --format png --raster-output /tmp/sheet.png --show-labels --eval
```

### Large files (100k+ rows)

`--stream` processes rows in bounded batches. Heap use also depends on row width,
workbook metadata, the requested operations and retained results. Large shared-string
tables and formula indexes can spill to disk. Set `XL_SPILL_DIR` to an existing private,
writable directory with enough space for temporary plaintext workbook data.

Use `--stream` for the reads `search`, `stats`, `bounds`, `view`
(markdown/csv/json; `view --limit 0` streams the whole sheet row by row — csv and json from the
first row, markdown after one pass for the column widths — so dump a big sheet with `--format csv`
or `json`), `cell`, `filter`, `describe` (the metadata card), `sheets` (the listing), `names` and
`lint` (the SAX lint, same findings), and for the writes `put`, `putf`, `style` and `batch` — the
last for streamable ops only (`xl batch --schema` marks each op `x-streamable`; `batch --help`
marks the others `[not with --stream]`). Every other write verb accepts the flag but loads the
workbook in memory and only writes through the streaming writer, so it saves no memory. Refused up
front with `UNSUPPORTED_IN_STREAM` (exit 2, before any read): `audit`, `deps`, `diff`, `eval`,
`evala`, `new`, `functions`, `rasterizers`, `schema`, `describe --full`, `sheets --stats`,
`view --eval`, `put --csv`, `--strict` and `--compact-strings` on a streamed write, and a batch op the streaming writer
cannot apply or whose `sheet`/qualified ref names a sheet other than the streamed one (refused by
index before any byte is written; a streamed `style` merges as in memory, and an op that fails to
apply is `BATCH_OP_FAILED` with its index). `view --format html|svg|png|jpeg|webp|pdf` needs the
styles and is not available under `--stream`. `xl schema --json` publishes each verb's answer as
`stream`: `o1`, `backend` or `refused`. Under `--stream`, `--max-size` bounds the shared-string
table even when it spills to disk (default 100 MB, `SECURITY_ERROR` past it, `0` lifts it). Under `--json` the table streams too (csv/markdown as `data.text`, json spliced into
`data`): a failure before the first row is a normal `ok: false` envelope, one after the first byte
leaves the envelope unterminated — branch on the exit code (3) and stderr, never on stdout parsing
alone. Streaming never recalculates. A streamed batch merge that could leave a stale
cached result fails with `BATCH_OP_FAILED`, even when the dependency crosses sheets
or passes through an uncached formula. Drop `--stream` to refresh the result. Use
`--no-recalc` only if you intend to preserve existing caches.

For everything else, load in memory
with `--max-size 0` (lifts the 100 MB security limit) or `--max-size 500`. That lifts the limit,
not the heap: the native binary's heap is capped at 8 GB unless `-Xmx<size>` is passed — put it
before `-f` to be safe (`xl -Xmx64g -f big.xlsx …`; the JAR takes `java -Xmx64g -jar`), and an in-memory load
needs 16–20× its worksheet XML for dense cells (a million rows × 8 numbers, 346 MB of XML, loads
in 6 GB and not in 5), 33–41× for wide text rows, 2–3× the `sharedStrings.xml` bytes for long
text — so stream large files. With `--max-size` lifted, the load is sized before parsing: one
that cannot fit even at the lower estimate (`14 × sheet XML + 2 × SST`) is refused as
`RESOURCE_LIMIT` (exit 3); one that may not fit (upper estimate `30 × sheet + 3 × SST` above the
heap) proceeds under a `MEMORY_PRESSURE` warning; one that then exhausts the heap — loading,
recalculating, evaluating, rendering or serialising — fails as `RESOURCE_LIMIT` with the
`--stream`/`-Xmx` hint, never a raw `OutOfMemoryError`. `--max-size` below 0 is a usage error.

`cell --stream` omits both direct cell hyperlinks and links covering a range. Omit
`--stream` when you need the hyperlink target.

```bash
xl -f huge.xlsx --stream search "pattern" --limit 10
xl -f huge.xlsx -o out.xlsx --stream putf A2 "=B2*1.1"
xl -f huge.xlsx --max-size 0 sheets
xl -Xmx32g -f huge.xlsx --max-size 0 audit          # native image: -Xmx anywhere; before -f to be safe
```

### Cache posture and strict pipelines

Writes recalculate the edit's dependency cone. With `--strict`, formula evaluation failures,
iterative non-convergence, data-table seeding warnings, and off-grid references from a formula drag
cause exit 1 (`RECALC_GATE`). A formula that successfully evaluates to an Excel error value such
as `#DIV/0!` still caches that value and can exit 0. A gate failure leaves existing `-o` and `-i`
files intact and leaves a new output path absent. For evaluation failures, the recalculation
summary names the first few failing cells. To keep the calculated file, run the same command
without `--strict`. `--no-recalc` (`--preserve-caches`) applies the edit and
recalculates nothing — for books whose numbers come from another engine; structural edits then
keep only the caches the edit provably left unchanged, write every formula it could have changed
without a `<v>` (standalone structural commands count both), and mark the workbook `fullCalcOnLoad`: Excel recomputes
the whole book on open; LibreOffice (which ignores the marker by default) computes the uncached
cells; cache-only readers (openpyxl `data_only`, `xl view` without `--eval`) see a blank there,
never a stale number. `recalc` refreshes every cached value (`--tables` also seeds data-table
interiors). The summary names the first error-valued cells with the evaluator's reason
(`Recalculated 3 formulas (1 error value: Data!D1 #N/A — VLOOKUP exact match not found: …)`);
`recalc --json` lists up to ten as `errorCells` (`{ref, error, reason}`) beside
`errorValuedCycles` and `unconvergedCycles` (`{cells, verdict, rounds, maxChange, stalled}`; a
non-empty list also raises one `NOT_CONVERGED` warning; `put`, `putf` and `batch` raise the same
warning when their recalculation leaves a cycle unconverged).

---

## Gotchas

- **`view` and `search` clip at `--limit` (default 50).** The clip is visible — `view` markdown
  appends a `… showing N of M rows` trailer, `view` json carries `truncated`/`totalRows`, and
  csv/html/svg emit a `TRUNCATED` warning; `search` says it in its own payload
  (`count`/`total`/`totalExact`) or its trailer, never as a warning — but a 50-row result is not
  the whole range: pass `--limit 0` for everything. `search` also *stops scanning* at the limit:
  `Found at least 11 matches` / `"total": 11, "totalExact": false` means the rest of the sheet was
  never read; pass `--total` when the count itself is the answer.
- **Use `--show-labels` whenever row numbers matter** in CSV output: hidden rows shift positional
  counting. `view` renders hidden rows and marks them (`--skip-hidden` to omit). Under `--stream`
  this requires multi-range JSON or NDJSON.
- **`putf` for formulas only.** `putf A1 "Total Revenue"` is a parse error; use `put`.
- **A spilling or array formula needs `--array`.** A plain `putf A1 "=SORT(B1:B3)"` is a legacy
  formula: Excel 365 shows `=@SORT(B1:B3)` (one value, no spill), and `=SUM(A1:A10*B1:B10)` in row 5
  is `A5*B5`. `putf --array <cell> <formula>` stores what Excel stores when the formula is typed:
  a dynamic array anchored at the cell, spilling its computed values (one cell, one formula; in
  memory only). A spill into occupied cells, a merge, another array or a table is refused
  (`FORMULA_ERROR`, nothing written; the hint names the remedy). Writing over the anchor clears its
  spill. Writing into a spill cell is refused — overwrite or clear the anchor first. That refusal is
  xl's policy, not Excel's behaviour: Excel accepts the value and shows `#SPILL!` at the anchor,
  which xl cannot keep across a recalculation. A `clear` into a spill leaves its cells, clears the
  rest and warns `SPILL_CELLS_SKIPPED` (that one is Excel's behaviour). An in-memory
  `putf` whose plain value differs from its array value says so with an `IMPLICIT_INTERSECTION`
  warning (both values and the remedy; it never fails the run, `--strict` included).
- **`format` replaces, detection defers.** An explicit `format` on `put`/`putf` overwrites the
  cell's number format; a detected one (`"$1,234"`) leaves an existing non-General format alone.
- **Batch keys are forgiving, unknown keys are warnings.** camelCase and kebab-case both work and
  the aliases above are silent; a typo (`"bolds": true`) is an `UNKNOWN_PROPERTY` warning on
  stderr (or `warnings[]`) and the op still applies — read the warnings.
- **`rename-sheet` rewrites references** in formulas, defined names, conditional-formatting rules
  and charts, on every sheet; inside a batch a rename of the default sheet retargets the ops that
  follow. `move-sheet` changes tab order only.
- **Negative numbers** look like flags: `put A1 --value "-100"` or `put A1 -- -5`. After `--`
  every token is data, so `search -- --json` searches for the text `--json`.
- **`--strict` after `view`** is view's `--eval` gate (exit 1 on evaluation failure, nothing
  rendered; png/jpeg/webp/pdf never gate, they export and warn); everywhere else it is the write
  gate. Without it `--eval` degrades per cell: cells that cannot evaluate (and their dependents)
  show the file's values, one `EVAL_FAILED` warning names them, the rest is live.
- **PNG/PDF on the native binary needs an external rasterizer** — `xl rasterizers` tells you.
  `RASTERIZER_UNAVAILABLE` (exit 3) while a backend shows `available` means that backend failed
  to run: retry with `--rasterizer imagemagick` (png/jpeg/webp) and report the stderr.
- **A file that will not read** fails with `IO_READ` (exit 3) and a message naming the construct.
  Rebuild it with openpyxl, then xl works on the rebuilt file — and report the message upstream.
- **Formula caches**: `xl lint` catches structure Excel would repair (exit 1; its hygiene tier —
  a valid file carrying dead weight, e.g. a shared-string entry no cell references — is listed at
  exit 0 unless `--strict`). A write drops the strings its own edit removed; pass
  `--compact-strings` on a write to drop the ones the source already carried too; `xl audit` catches numbers
  that are wrong or uncached; `xl recalc` fills caches for readers that never recalculate
  (pandas, `openpyxl data_only=True`, previewers).

---

## Reference

Generated from the binary and CI-gated (a stale page fails the build), so these never drift:

- [Verbs](https://github.com/TJC-LP/xl/blob/main/docs/reference/generated/cli-verbs.md) — every verb, what it needs, how it exits, its batch twin (`xl schema`)
- [Batch operations](https://github.com/TJC-LP/xl/blob/main/docs/reference/generated/batch-ops.md) — every op, field, alias and example (`xl batch --schema`)
- [Functions](https://github.com/TJC-LP/xl/blob/main/docs/reference/generated/functions.md) — every formula function with arity and argument slots (`xl functions --json`)
- [Exit codes](https://github.com/TJC-LP/xl/blob/main/docs/reference/generated/exit-codes.md) and [error/warning codes](https://github.com/TJC-LP/xl/blob/main/docs/reference/generated/error-codes.md) (`xl schema --json`)

In this skill:

- [reference/FORMULAS.md](reference/FORMULAS.md) — the function table plus hand-written semantics notes
- [reference/COLORS.md](reference/COLORS.md) — color names
- [reference/OUTPUT-FORMATS.md](reference/OUTPUT-FORMATS.md) — format specs

Full prose reference: [docs/reference/cli.md](https://github.com/TJC-LP/xl/blob/main/docs/reference/cli.md).
