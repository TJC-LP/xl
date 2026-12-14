# XL CLI Reference

The `xl` CLI provides a command-line interface for Excel operations, designed for LLM agents and automation.

**Design Philosophy**:
- **Stateless** — Each command is self-contained
- **Explicit cell refs** — Always use `A1`, `B5:D10` notation
- **Global flags** — `-f` for file, `-s` for sheet, `-o` for output
- **LLM-optimized output** — Markdown tables, token-efficient

---

## Installation

```bash
git clone https://github.com/TJC-LP/xl.git
cd xl
make install
```

This builds a native binary (no JDK required, instant startup) and installs `xl` to `~/.local/bin/`. Ensure it's in your PATH:

```bash
export PATH="$HOME/.local/bin:$PATH"
```

**JAR install** (requires JDK 17+): `make install-jar`

**Uninstall**: `make uninstall`

**Update**: After `git pull`, run `make install` (or `make install-jar`) again.

---


## Excel binary workbooks

The [XLSB format reference](xlsb.md) covers source preservation, streaming and protected workbooks.

The CLI detects XLSB from the workbook part in the ZIP package. A destination ending in `.xlsb` selects binary output. For a password-protected XLSB, set `XL_INPUT_PASSWORD` in the environment of the CLI process. Binary workbook mutations retain the input password by default. Set `XL_OUTPUT_PASSWORD` to protect a new binary workbook or select a different output password. The CLI reads these values from its environment so passwords stay out of command arguments.

```sh
xl -f model.xlsb sheets
xl -f forecast.xlsx -o forecast.xlsb convert
xl -f forecast.xlsb -o forecast.xlsx --json convert --allow-loss
xl -f model.xlsb -s Inputs --stream view A1:D20
xl -f model.xlsb -s Inputs -o edited.xlsb put B2 125
```

For library use, `ExcelIO.read` and `ExcelIO.write` handle unencrypted binary workbooks. The `xl-office-crypto` module provides `OfficeCrypto.readXlsb` and `OfficeCrypto.writeXlsb` with explicit character-array passwords. `OfficeCrypto.decryptedPackage` exposes a scoped plaintext path for streaming.


## Quick Reference

```bash
# Global flags (accepted anywhere on the command line, before or after the verb)
-f, --file <path>     # Input file (required for most commands)
-s, --sheet <name>    # Sheet to operate on (a qualified ref wins; a single-sheet book needs neither)
-o, --output <path>   # Output file for mutations
-i, --in-place        # Edit file in place (same as -o matching -f)
--stream              # Process worksheet rows incrementally (search/stats/bounds/filter/view/cell/describe/sheets/names/lint, writes; `xl schema --json` publishes each verb's `stream`: o1, backend, refused)
--max-size <MB>       # Max uncompressed size for in-memory load (default 100, 0 = unlimited; the heap still bounds what fits — see below)
--backend <name>      # XML backend: scalaxml (default) or saxstax (faster)
--no-recalc           # Write verbs: apply the edit, recalculate nothing (alias --preserve-caches)
--preserve-caches     # Same flag, spelled for the intent
--strict              # Write verbs: exit 1 when the write's recalculation reports problems, and write nothing
--compact-strings     # Write verbs: drop every shared string no cell references (not with --stream)

# Exit codes: 0 ok · 1 findings/gate (diff, lint, --strict; never a failure) · 2 usage · 3 failed — only 0 writes a file
# Results on stdout; errors (Error: <message> + code:/hint: lines) and warnings on stderr

# Read-only operations
xl -f model.xlsx sheets                    # List all sheets
xl -f model.xlsx names                     # List defined names (named ranges)
xl -f model.xlsx -s "P&L" bounds           # Show used range
xl -f model.xlsx -s "P&L" view A1:D20      # View range as markdown
xl -f model.xlsx cell B5                   # Get single cell details (single-sheet books auto-select for every verb)
xl -f model.xlsx search "Revenue"          # Find cells by content (all sheets)
xl -f model.xlsx -s "P&L" stats B1:B100    # Numeric statistics for a range
xl -f model.xlsx -s "P&L" eval "=SUM(B1:B10)"   # Evaluate formula (what-if)
xl -f model.xlsx -s "P&L" eval "=B1:B10*2" --at D5  # ...as the plain cell at D5 would
xl -f model.xlsx -s "P&L" evala "=TRANSPOSE(A1:C2)"  # Evaluate array formula (spill grid)

# Mutations (require -o or -i)
xl -f model.xlsx -s S1 -o output.xlsx put B5 1000000       # Write value
xl -f model.xlsx -s S1 -o output.xlsx putf C5 "=B5*1.1"    # Write formula

# What-if analysis with overrides
xl -f model.xlsx -s S1 eval "=B1*1.1" --with "B1=100"      # Evaluate with temporary values

# No file needed
xl new report.xlsx --sheet Data --sheet Summary   # Create a blank workbook
xl functions                                       # List the supported functions (--json: typed rows)
xl rasterizers                                     # List available PNG/PDF backends
xl schema                                          # Every verb: what it needs, how it exits, its batch twin
xl schema --json                                   # The whole contract as one JSON document (see below)
xl batch --schema                                  # JSON Schema of the batch document (every op, field, alias)
```

> **The binary documents itself.** `xl <verb> --help` is the reference for a verb's own flags;
> `xl schema` lists every verb; `xl schema --json` publishes the contract — exit codes, error and
> warning codes, global flags, verbs, the batch JSON Schema, the function registry and the `--json`
> envelope's schema — and the pages under [`generated/`](generated/cli-verbs.md) are rendered from
> it and CI-gated, so they cannot drift from the code.

> **Global flags go anywhere.** `xl -f x.xlsx --strict recalc` and `xl -f x.xlsx recalc --strict`
> are the same command line; so are `xl -f f -s Data view A1:B2` and `xl view A1:B2 -f f -s Data`.
> The one exception is `view --strict`: after `view` it is view's own `--eval` gate, not the write
> gate. After `--` every token is data and nothing is hoisted: `xl -f a.xlsx search -- --json`
> searches for the text `--json` (without the `--` the flag is hoisted and `search` is left with no
> pattern: exit 2). An unknown verb exits 2 with `code: UNKNOWN_VERB` and a `did you mean:` line;
> any other wrong command line exits 2 with a one-line usage, the parser's error and
> `run \`xl <verb> --help\``.
>
> Each verb takes only the globals that apply to it (`xl --help` lists them per verb). The write
> verbs take all of them; the reads take `-f`, `-s`, `--max-size`, `--stream` and `--json`;
> `functions`, `schema`, `rasterizers` and `new` take only `--json`. `lint` and the standalone
> `batch --dry-run` accept `--max-size` and ignore it, so a `--max-size 0` prefix never breaks
> them. Any other global a verb does not take exits 2 with `code: USAGE` and names the flag:
> `xl --backend saxstax -f f.xlsx view A1` says `view does not take --backend`, and the hint says
> why. Without `-f`, `batch --dry-run` and `batch --schema` take only `--max-size`, `--stream` and
> `--json` (`batch --dry-run does not take --no-recalc`); with `-f` the line is a batch on that file
> and takes every global. When the line has a second mistake, the parser's error for that one is
> reported instead.

> **The file is always `-f <path>`, never positional.** The first non-flag token on the command
> line is the verb, so `xl data.xlsx view A1:B4` takes `data.xlsx` for a verb and fails
> `UNKNOWN_VERB` (exit 2). A verb's positional arguments are its own — the range, the ref, the
> formula, `copy`'s source and target, `delete-rows`' row and count.

> **`--max-size` lifts the security limit, not the heap.** `--max-size 0` ("unlimited") only stops
> the reader refusing large uncompressed content; what fits is bounded by the process heap. The
> native binary is built with an 8 GB ceiling (`-R:MaxHeapSize=8g`), raised by passing `-Xmx<size>`
> on the command line — the native runtime consumes it anywhere; put it before `-f` to be safe
> (`xl -Xmx64g -f big.xlsx --max-size 0 audit`; the JAR takes the JVM's own `java -Xmx64g -jar
> xl.jar …`). `--max-size` below 0 is a usage error (exit 2), not "unlimited". An in-memory load
> needs many times its uncompressed XML.
> Measured with the reader on 1,000,000-row books (smallest heap that loads): dense numeric cells
> need 16–18× their worksheet XML (324 MB of sheet XML loads in 5 GB, not in 4.9), and short-text
> cells needed 16× when last measured, before the cell store;
> the wide text rows of the 0.21.0 dogfood book needed 33–41× (1.09 GB of sheet XML, 36–45 GB of
> heap); long text costs only 2–3× the bytes of `sharedStrings.xml` (380 MB of mostly strings loads
> in 1.75 GB). Large files belong to `--stream`. When `--max-size` is lifted, the load is sized from
> the zip's central directory before anything is parsed, in two bands: a *lower* estimate of
> `14 × worksheet XML + 2 × shared-string XML` already above the heap is hopeless and is refused
> (`code: RESOURCE_LIMIT`, exit 3, the file in `error.location`); an *upper* estimate of
> `30 × worksheet + 3 × strings` above the heap proceeds under a `Warning[MEMORY_PRESSURE]`
> carrying both figures and the hint; below both the load is silent (`diff` sizes its two books
> together). A load that does exhaust the heap is reported the same way — `code: RESOURCE_LIMIT`,
> exit 3, with the `--stream`/`-Xmx` hint — never a raw `java.lang.OutOfMemoryError` with exit 1
> and, under `--json`, no envelope. The catch covers every stage that builds a large structure:
> the load, the recalculation after an edit and `recalc` itself, `view --eval`'s evaluation, the
> html/svg/raster renders and the serialisation. Two residuals: an `OutOfMemoryError` raised first
> on another thread (a `recalc --parallel` fiber) can still end the process the old way, and a
> non-heap `OutOfMemoryError` (Metaspace, "unable to create native thread") is reported with the
> heap wording.

> **Temporary storage.** `XL_SPILL_DIR` selects the CLI scratch directory. An unset or blank
> value uses `java.io.tmpdir`. Choose an existing private, writable directory on a disk-backed
> volume. Temporary files can contain plaintext workbook data. A forced process exit can leave
> files behind.
>
> Under `--stream`, large string tables, active formula groups and dynamic-array indexes can
> use disk even for a small range. A single command reuses its XLSX string lookup across sheet
> scans and rendering passes, then releases it. A new process rebuilds it. `--max-size`
> continues to apply to guarded parts, including the shared-string table.
>
> Streaming CSV imports into new workbooks stage worksheet bodies before ZIP assembly.
> The resvg rasterizer also uses this directory. To select a directory from Scala, use
> `ExcelIO.instance[IO].withSpillDir(path)`. The library never reads the CLI environment.

> **ONE sheet rule**, for every verb, batch op and `--stream` path: a sheet-qualified ref
> (`'Q1 Report'!A1:D9`) names the sheet; otherwise `-s`/`--sheet` (for a batch op, its `sheet` key
> comes first); otherwise the only sheet of a single-sheet book (under `--json` a
> `SHEET_AUTOSELECTED` warning says so); otherwise `SHEET_REQUIRED`, exit 3, with the sheet names as
> candidates. `search` (without `-s`), `sheets`, `names`, `diff`, `lint`, `describe` and `audit` read
> the whole book instead (a `-s` given to `describe`, `names` or `sheets` is still validated: a name
> that is not a sheet is `SHEET_NOT_FOUND`, exit 3). Streaming reads on a multi-sheet book without a
> sheet are `SHEET_REQUIRED` too (they no longer default to the first sheet), and qualified refs
> work under `--stream` writes. Every sheet name the CLI takes — `-s`, a qualified ref, a sheet
> verb's argument (`remove-sheet data`, `move-sheet --after data`), and in batch JSON an op's
> `sheet` and `scope` keys and a ref's qualifier — matches a sheet as Excel matches a reference:
> the exact spelling first, else the one sheet equal to it ignoring case, so `-s data` is the sheet
> `Data` (#752). A spelling that matches two sheets differing only by case and is neither of them
> is `INVALID_REFERENCE`.

> **Streamed writes and dynamic arrays.** A `--stream` `put`, `putf` or batch content write
> refuses cells inside a live dynamic spill (`FORMULA_ERROR`; a batch reports `BATCH_OP_FAILED`
> with the operation index). Overwriting the anchor releases its old spill: cached children are
> cleared as they pass through the writer, with styles kept. Batch operations follow document
> order, so overwriting an anchor first allows a later write into its former spill. Style-only
> writes are allowed on both anchors and spill cells and preserve formula and cell metadata.
> `sort` refuses any intersection between its data rows and a multi-cell dynamic spill, including
> its anchor; an excluded header row does not count. Clear or overwrite the anchor first, or
> sort outside its spill. Streamed edits still do not recalculate formulas.

### Cache posture on writes (`--no-recalc` / `--preserve-caches`)

Every write verb that changes cell content ends with a recalculation scoped to the edit's **dirty
dependency cone** — the changed cells plus their transitive dependents (cross-sheet included) plus
the always-dirty `INDIRECT`/`OFFSET` cells. A formula the parser rejects (an omitted argument, an
unsupported function, a name whose definition it cannot read) has no graph edges, so its TEXT
decides: it joins the cone only when a cell or range it spells — resolved through sheet qualifiers,
3-D spans and defined names — contains a dirty cell; a text the scanner cannot bound (a structured
or external reference, an unknown name, `INDIRECT` inside it) is dirty on every edit. Inside the
cone such a formula is evaluated, fails, and is left uncached and reported; outside it, the cache
the file already carried stays untouched (#606). Formula writes are evaluated against the completed
edit; an authored cycle or host failure is reported and left uncached with its affected dependents.
Unaffected caches keep the values supplied by their original calculator.

`--no-recalc` (alias `--preserve-caches`) skips the post-edit recalculation. The edit still lands;
newly written formulas can carry caches produced by the verb's authoring step. Use it when an external calculator owns the numbers. Honored by `put`,
`putf`, `fill`, `copy`, `clear`, `merge`, `batch`, `insert-rows`, `insert-cols`, `delete-rows`, `delete-cols`;
`recalc` rejects it as a contradiction.

How completely caches survive depends on the verb:

- **Non-structural** (`put`, `putf`, `fill`, `copy`, `batch`): explicitly written cells take their
  new content; existing formula caches elsewhere are preserved, including dependents.
- **Structural** (`insert-rows`, `insert-cols`, `delete-rows`, `delete-cols`): a structural edit
  moves cells, rewrites formula text and rewrites defined names. xl keeps a pre-edit cache only
  where the edit **provably** could not have changed it — the formula's text, record kind and
  address are unchanged and it lies outside the edit's dirty cone — and writes every other formula
  **without a `<v>`**: a formula whose text the edit rewrote or whose cell it moved (`=ROW()`
  keeps its text and changes its answer), every reader of a moved or removed cell (through a point
  reference, a range the band cuts, or a defined name the edit shrinks or degrades to `#REF!`)
  and everything downstream of those across sheets, every dynamic reference (`INDIRECT`,
  `OFFSET`) and its dependents, and every formula the static graph cannot resolve — a defined name
  whose definition the parser rejects (a multi-area union), an alias of one, an unparseable
  formula — with its dependents (name resolution respects sheet-local shadowing). Then it writes
  **`<calcPr fullCalcOnLoad="1"/>`** into `workbook.xml`, overlaying the book's existing
  `<calcPr>` (a declared `iterate` triple, `calcMode`, `calcId` and unmodeled attributes survive).
  The marker is set on every `--no-recalc` structural write, including an edit beside the data.

  What each reader then shows:

  - **Excel** honors `fullCalcOnLoad` and recomputes the whole book on open, so it displays fresh
    numbers everywhere — including any cache the graph could not fault.
  - **LibreOffice** does **not** honor the marker at its shipped default (Tools ▸ Options ▸ Calc ▸
    Formula ▸ *Recalculation on File Load* is "Never recalculate" for Excel 2007+ files): it
    displays whatever `<v>` a cell carries and computes only the cells without one. This is why
    the dirty cone is withdrawn rather than carried: a blank LibreOffice fills in, a stale number
    it would display. (Verified with `soffice --headless --convert-to csv`: a carried `SUM` cache
    over a deleted row was shown as the pre-edit total, with or without the marker.)
  - **Cache-only readers** (`openpyxl` with `data_only=True`, pandas, `xl view` without `--eval`)
    see a blank where the edit reached and the source file's numbers elsewhere — never a stale
    number.

  The summary counts both sides:

  ```
  Recalculation skipped (--no-recalc): 4 cached value(s) preserved, 7 withdrawn (the edit could
  have changed them; written without <v>); workbook marked for full recalculation on load
  (fullCalcOnLoad)
  ```

  An unsupported reference rewrite that could change a defined name's meaning is refused before
  the edit; top-level unions remain supported for rewriting even though the evaluator cannot
  compute them.

  Two things worth knowing. `fullCalcOnLoad` recomputes ordinary formulas; under
  `calcMode="autoNoTable"` Excel still leaves **data-table** interiors as they are (their caches
  ride through under every posture, so nothing is lost there). And the marker is sticky: Excel
  clears it on its own save, but a later `xl recalc` recomputes the values and leaves the
  attribute in place. `describe --full` shows whether a book carries it. **If you need every
  formula freshly computed after a structural edit, do not pass `--no-recalc`.** The library's
  `StructuralCachePolicy.CarryForward` (keep every pre-edit cache) is not offered by the CLI: it
  is honest only for a caller who knows the reader is Excel.

```bash
xl -f external-model.xlsx -s Data -o out.xlsx --no-recalc put B5 1000
xl -f external-model.xlsx -s Data -o out.xlsx --preserve-caches batch ops.json
```

### Strict exit codes (`--strict`)

By default a write reports formula-evaluation errors, iterative non-convergence and data-table seed
warnings in its summary and still exits 0. `--strict` promotes those to **exit 1** while printing
the same summary and writing nothing — for CI and scripted pipelines. Excel error *values*
(`#DIV/0!`, `#N/A`) are data conditions, not failures, and never gate.

```bash
xl -f model.xlsx -o out.xlsx --strict recalc    # exit 1, and no out.xlsx, if any formula failed to evaluate
```

`recalc --parallel N` evaluates statically independent formula waves on up to `N` workers, then
folds results in the same deterministic order as ordinary `recalc`. It is an opt-in throughput
lever, not an `N`-times-speed promise: narrow dependency chains remain sequential, and range-heavy
books can be limited by allocation and memory bandwidth. If the workbook declares iterative
calculation (`<calcPr iterate="1"/>`), xl keeps the sequential fixpoint path and reports that
`--parallel` was ignored in the command summary.

A strict failure writes nothing (#677): with `-o` the staged file is discarded — the target is not
created, and a file already at that path (the input itself when `-o` names `-f`) is left
byte-identical — and with `-i` the input is left byte-identical. The summary says
`NOT saved (--strict failure): nothing written to <out>` (`-o`) or
`NOT saved (--strict failure): <file> left untouched` (`-i`, or `-o` naming `-f`) instead of
`Saved:`, and under `--json` `data.saved` is `null` and `data.written` `false`. Every write follows
one rule — a file is published only by a run that exits 0 — so branch on the exit code or
`data.written`: a file left at the `-o` path by an earlier run is not replaced, so its existence
proves nothing. To keep the output for inspection, run the same command without `--strict`: the
flag decides only the verdict, so the advisory run writes the identical workbook, exits 0 and
prints the same summary. `--strict` is refused together with `--stream` on the O(1) streaming
writes (`put`, `putf`, `style`, `batch`: they never recalculate, so the gate could never fire); the
verbs whose `--stream` run loads the book on a backend (`recalc`, `fill`, `copy`, `name`, the
structural verbs) accept it, gate and withhold like any other write. Verbs that perform no
recalculation, such as presentation-only verbs, have no calculation outcome to gate. `put`, `putf`,
`fill`, and `copy` include authored formulas and affected dependents in their reported outcomes. Structural and batch writes recalculate the whole book but report a failure only
for a cell inside the cache-write cone or one the written file leaves uncached; a formula outside
the cone whose cache was kept is never reported as "left uncached" (#606). Use `--strict` without
`--no-recalc` when the command must validate calculation results.

For `recalc --tables`, unsupported dynamic source cones produce a named skip warning; failed
source/axis/member evaluations report unseeded counts and retain unresolved-precedent diagnostics.
These warnings also fail `--strict`.

---

## Commands

### Operation Categories

| Category | Commands | Purpose |
|----------|----------|---------|
| **Info** (no `-f`) | `functions`, `rasterizers`, `schema`, `new` | Capability listing, the contract itself, blank workbook |
| **Navigate** | `sheets`, `bounds`, `names` | Find your way around |
| **Explore** | `view`, `cell`, `search`, `stats` | Read data incrementally |
| **Analyze** | `eval`, `evala` | What-if formula evaluation (scalar + array) |
| **Inspect** | `describe`, `audit`, `deps` | Orient in one call, find every reason a number is wrong, trace one cell's precedents/dependents |
| **Mutate cells** | `put`, `putf`, `style`, `fill`, `clear`, `copy`, `sort`, `merge`, `unmerge`, `comment`, `remove-comment`, `batch`, `import` | Make changes (require `-o` or `-i`) |
| **Rows/columns** | `row`, `col`, `autofit`, `insert-rows`, `delete-rows`, `insert-cols`, `delete-cols` | Sizing, visibility, structural editing |
| **Sheets & view** | `add-sheet`, `remove-sheet`, `rename-sheet`, `move-sheet`, `copy-sheet`, `sheets hide/show`, `freeze`, `unfreeze`, `name` | Workbook structure |
| **Appearance & print** | `sheet-view`, `tab-color`, `page-setup`, `header-footer` | Deliverable finish: gridlines, zoom, tab colors, print setup, footers |
| **Conditional formatting** | `cf add`, `cf list` | Highlight rules, color scales, data bars, top-N, text matches |

The categories are a hand-written orientation; the complete, CI-gated verb list is the generated
[`generated/cli-verbs.md`](generated/cli-verbs.md).

Argument shapes that are easy to guess wrong (the file is always `-f`; these are the verb's own
positionals):

| Verb | Shape | Batch twin |
|------|-------|------------|
| `insert-rows` / `delete-rows` | `<at-row> [count]` — a 1-based row and a count (default 1): `delete-rows 7 5` deletes rows 7-11. There is **no** `7:11` form | — |
| `insert-cols` / `delete-cols` | `<at-col> [count]` — a letter and a count; the column verbs also take an inclusive `C:E`, which overrides the count | — |
| `group-rows` / `group-cols` | `<10:20>` / `<E:H>` `[--level n] [--collapsed]` (`ungroup-rows`/`ungroup-cols` take the span alone) | `group-rows`, `group-cols` |
| `copy` | `<source> <target> [--values-only]` — relative references shift like Excel; the target is a cell (expanded to the source's size) or a range | `copy` (`source`, `target`, `valuesOnly`; each side may be sheet-qualified) |
| `fill` | `<source> <target> [--right]` — Excel Ctrl+D / Ctrl+R | — |
| `sort` | `<range> --by <col> [--then-by <col>] [--desc] [--numeric] [--header]` | — |
| `clear` | `<range> [--all \| --styles \| --comments]` — contents by default | `clear` |

### Command Summary

The verb table is generated from the binary and CI-gated: **[`generated/cli-verbs.md`](generated/cli-verbs.md)**
lists every verb in `xl --help` order with what it needs (`-f`, one sheet, `-o`/`-i`, `--stream`),
the exit codes it can end with, its batch twin and the release it is documented from — the same
rows `xl schema` prints and `xl schema --json` publishes under `verbs`. Each verb's own arguments
and flags are in `xl <verb> --help` and in the details below. Companion pages, all generated:
[`generated/exit-codes.md`](generated/exit-codes.md), [`generated/error-codes.md`](generated/error-codes.md)
(every `code:` value with its exit code, plus the warning codes),
[`generated/batch-ops.md`](generated/batch-ops.md) (every batch op, field, alias and example) and
[`generated/functions.md`](generated/functions.md) (every formula function with its arity, argument
slots and flags). Regenerate them with
`XL_UPDATE_DOCS=1 ./mill xl-cli.test.testOnly com.tjclp.xl.cli.contract.DocsGenSpec`; a stale page
fails `DocsGenSpec`, the same discipline as the golden corpus.

---

## Command Details

### `xl sheets [list|hide|show]`

Sheet operations. With no subcommand, defaults to `list`.

Preserved macro, international macro, chart and dialog sheets appear in a separate read-only
section with kind, name and state, including in `--stats` and `--stream` listings. They cannot be
selected with `-s`. JSON adds `data.preservedSheets` when any exist: each entry has `name`, `kind`
(`macro`, `international-macro`, `chart`, `dialog`), `state` (`visible`, `hidden`, `veryHidden`) and
`sourceIndex` (1-based position among all source tabs). The `sheets` array and its indices continue
to count worksheets only. Scripts can inspect `Excel.readMetadata(...).preservedSheets`.

**Subcommands**:
| Subcommand | Arguments | Description |
|------------|-----------|-------------|
| `list` | `[--stats]` | List all sheets (`--stats` adds cell/formula counts; slower) |
| `hide` | `<sheet-name> [--very]` | Hide a sheet (`--very` = very hidden, VBA-only; requires `-o`) |
| `show` | `<sheet-name>` | Show a hidden sheet (requires `-o`) |

**Output** (`list --stats`):
```markdown
| # | Name        | Range    | Cells | Formulas |
|---|-------------|----------|-------|----------|
| 1 | Assumptions | A1:F50   | 234   | 12       |
| 2 | Revenue     | A1:M100  | 892   | 156      |
| 3 | P&L         | A1:N120  | 978   | 76       |
```

**JSON** (`--json`): `data` = `{sheets: [{name, index, state, dimension}]}` — the same elements
`describe --json` carries as `data.sheets` (`index` 1-based in workbook order, `state` one of
`visible`/`hidden`/`veryHidden`, `dimension` the used range or `null` for an empty sheet);
`--stats` adds `cells` and `formulas` to each element. `--stream sheets` emits the same object
(`--stats` is refused under it).

---

### `xl names` / `xl name add|rm`

List and manage defined names (named ranges).

```bash
xl -f model.xlsx names                                       # List all defined names
xl -f model.xlsx -o out.xlsx name add Tax 'Sheet1!$A$1'      # Add or replace (workbook-scoped)
xl -f model.xlsx -o out.xlsx name rm Tax                     # Remove
xl -f model.xlsx -o out.xlsx -s Sheet1 name add Local 'Sheet1!$B$2'   # Sheet-scoped (localSheetId)
xl -f model.xlsx -o out.xlsx -s Sheet1 name rm Local                  # Remove the sheet-scoped one
```

`-s` is the name's **scope**, not a sheet for refs: without it `name add|rm` author and remove
workbook-scoped names (a single-sheet book is not auto-selected); with it they author and remove
the name scoped to that sheet — `localSheetId` in `workbook.xml`, following the sheet across
reorders. Excel's per-sheet print chrome is authored this way (the same result as the scripting
`PageSetup(printArea = …, repeatRows = …)`):

```bash
xl -f in.xlsx -o out.xlsx -s Sheet1 name add _xlnm.Print_Area 'Sheet1!$A$1:$D$20'
xl -f in.xlsx -o out.xlsx -s Sheet1 name add _xlnm.Print_Titles 'Sheet1!$1:$2'
```

A sheet's `_xlnm.Print_Area` / `_xlnm.Print_Titles` read from a file live in its page setup (the
fields the scripting `PageSetup` sets; `names` still lists them from `workbook.xml`): `name add -s`
replaces them and `name rm -s` clears them, so `-s Sheet1 name rm _xlnm.Print_Area` is the inverse
of the `name add` above on its own output. `-s` and the batch twins' `scope` key match the sheet
as every sheet key does: the exact spelling first, else ignoring case (#752).

`name add|rm` are writes like `putf`: a changed binding recalculates the formulas that read the
name (through aliases, named ranges, local shadows and cross-sheet references) and the summary
carries the same `Recalculated N formula(s)` line the batch twins print, so the file never caches
a value its own name table contradicts; a reader `name rm` leaves unevaluable (`#NAME?`) is left
uncached and reported (`RECALC_ERRORS`; exit 1 under `--strict`). `--no-recalc` keeps every cache
and says so. Their batch twins are `define-name` / `remove-name`.

Names are case-insensitive identifiers, as in Excel: `name add case …` replaces an existing `CASE`
(every same-scope spelling, so a table that held case-colliding duplicates holds one afterwards),
`name rm total` removes `Total`, and `NAME_NOT_FOUND`'s candidates are the names in that scope.
`names` shows a sheet-scoped name's sheet in parentheses (`"scope"` in `--json`).

`names` reads `workbook.xml` alone, so it takes `--stream` (the same read, any file size; since
0.22.0). `name add|rm` load the workbook and write through the streaming writer under the flag.

**JSON** (`--json`): `data` = `{names: [{name, refersTo, scope, hidden}]}` — every name, hidden
ones included (the text listing omits those), `scope` the sheet name of a sheet-scoped name and
`null` for a workbook-scoped one; the same elements `describe --json` carries as `definedNames`;
`{names: []}` when the book has none.

---

### `xl bounds [--scan]`

Show the used range (bounding box of non-empty cells) for the sheet selected with `-s`. Instant by default (reads the worksheet's dimension element); `--scan` forces a full streaming scan for accurate bounds.

**Output**:
```
Sheet: Revenue
Used range: A1:M100
Rows: 1-100 (100 total)
Columns: A-M (13 total)
Non-empty: 892 cells
```

---

### `xl view [range]`

View a rectangular range, or omit it to view the sheet's used range. A single view defaults
to markdown. Use `--offset` and `--limit` to page through rows and `--max-cols` to cap columns.

**Reading several ranges in one call** ([#1190](https://github.com/TJC-LP/xl/issues/1190))

Pass each range as a separate argument. For large XLSX and XLSB workbooks, `--stream` builds
one shared-string index and reuses it while reading each window in turn. Large indexes spill
to disk. Use Excel quoting for sheet names with spaces, commas or `!`, and double embedded
apostrophes. Hidden and very-hidden worksheets are addressable by name.

The streaming reader checks row and column headers through each clipped window before
emitting its cells. It can report hidden lines without retaining the window's rows. A
whole-column or whole-row span may also need a scan to establish the used range.

```bash
xl -f book.xlsb --stream --json view "'P&L'!A1:AN16" "'NY, CT'!A1:AN16" 'Summary!A1:AN16' \
  --skip-empty --limit 16 --max-cols 40
xl -f book.xlsx --stream view "'O''Brien!'!B2:D9" 'Summary!A1' --format ndjson
```

- Two or more arguments default to JSON, with results in `views` (or `data.views` with
  `--json`). Each success has the usual single-view fields, including `sheet` and `range`.
  Order and duplicates are preserved. Unqualified ranges use `-s` or the only worksheet.
- `--limit`, `--offset`, `--max-cols`, `--skip-empty`, `--skip-hidden` and `--header-row` apply
  independently to each range. Clipping happens before empty or hidden lines are omitted.
- Without `--stream`, `--eval` puts evaluation warnings in the affected entry's `warnings`.
  With `--eval --strict`, an evaluation failure becomes that entry's `RECALC_GATE` error.
- Check each entry for `error.code` and `error.message`. An unknown worksheet, a chart sheet
  or a malformed reference gives an error for that argument. The other ranges still run
  and the command exits 0 even if every request fails. If a worksheet fails mid-read, discard
  any rows in that entry. An unreadable workbook or shared index fails the command.
- `--format ndjson` accepts one or more ranges and writes one result per line without an
  envelope. Omit `--json` in this mode. If the process is interrupted, keep the complete
  newline-terminated lines. Other output formats are available only for single views.

**Arguments**:
| Arg | Type | Required | Default | Description |
|-----|------|----------|---------|-------------|
| `range` | string | No | used range | Cell range (e.g., "A1:D20"), or a whole-column/whole-row span (`B:B`, `A:C`, `3:3`; bare or sheet-qualified, 0.22.0) clamped to the sheet's used range on the open axis — `view B:B` renders column B over the used rows, `totalRows` counting those rows, never the 1,048,576-row axis; absent, the sheet's used range. From the loaded workbook that is the bounding box of every stored cell, styled-but-empty ones included (the `<dimension>` the library's writer records); `--stream` trusts the worksheet's `<dimension>` as written — a stale one, or openpyxl's merged-extent one, can differ from the stored-cell box — and when the file has no readable `<dimension>`, or it names a single cell (Excel's `A1` on an empty sheet), uses the bounding box of the non-empty cells. An empty sheet renders `(empty sheet)`, `""` for csv, `{"sheet", "range": null, "rows": []}` for json from both sources |
| `--format` | string | No | markdown, or json with `--json` or several ranges | markdown, json, ndjson, csv, html, svg, png, jpeg, webp, pdf |
| `--formulas` | flag | No | false | Show formulas instead of values |
| `--eval` | flag | No | false | Evaluate formulas (compute live values), cell by cell: a formula that cannot evaluate keeps the file's value and is reported as one `EVAL_FAILED` warning (see [errors, warnings and exit codes](#errors-warnings-and-exit-codes)) |
| `--strict` | flag | No | false | Fail on formula evaluation errors (with `--eval`): for markdown, json, csv, html and svg any failure is the `RECALC_GATE` gate, exit 1, nothing rendered. Raster formats (png, jpeg, webp, pdf) never gate: they still export and print the one `EVAL_FAILED` warning, exit 0 |
| `--limit` | int | No | 50 | Max rows to display (0 = no limit; below 0 is a usage error). `--limit 0` streams: the rows are written as the source produces them — for csv and json from the first row, for markdown (and csv with `--skip-empty`) after one pass over the window for the column widths — so a whole-sheet dump runs in constant memory under `--stream` (since 0.22.0, [#635](https://github.com/TJC-LP/xl/issues/635)); under `--json` the table streams too (csv and markdown as `data.text`, escaped line by line; json spliced into `data`). A failure before the first row is the ordinary failure envelope; one after bytes went out leaves the envelope unterminated, the exit code and stderr carrying it. When output is clipped, a truncation marker is reported: markdown appends a "… showing X of Y rows" trailer; json adds `truncated`/`totalRows` fields (under `--stream` too, since 0.21.0); csv/svg note on stderr; html notes on stderr and appends an HTML comment; raster formats append the notice to the `Exported:` line |
| `--offset` | int | No | 0 | Rows to skip from the top of the range before `--limit` applies; the trailer then reads "… showing rows X–Y of N". An offset past the last row is a usage error |
| `--max-cols` | int | No | 0 | Max columns to display, from the left (0 = all); json adds `totalCols` when clipped, the other formats report "… showing X of Y columns" like the row notice |
| `--skip-empty` | flag | No | false | Skip empty cells (JSON) or empty rows/columns (tabular) |
| `--skip-hidden` | flag | No | false | Omit hidden rows/columns. **Default renders them** — a range you named never silently loses cells (GH-474) |
| `--show-labels` | flag | No | false | Include column letters and row numbers |
| `--header-row` | int | No | — | Use values from this row as keys in JSON output (1-based; `0` or less is a usage error) |
| `--raster-output` | path | For raster | — | Output file (required for png/jpeg/webp/pdf) |
| `--dpi` | int | No | 144 | Resolution for raster output |
| `--quality` | int | No | 90 | JPEG quality 1-100 |
| `--rasterizer` | string | No | batik | PNG/JPEG export uses Apache Batik by default (pure JVM, no external tools). Force another backend: cairosvg, rsvg-convert, resvg, imagemagick (explicit opt-in since 0.11.3). Native binaries need an external backend — see [`xl rasterizers`](#xl-rasterizers) |
| `--gridlines` | flag | No | false | Show cell gridlines in SVG output |
| `--print-scale` | flag | No | false | Apply print scaling (for PDF-like output) |

**Output**:
```markdown
|   | A           | B       | C          | D       |
|---|-------------|---------|------------|---------|
| 1 | Revenue     |         | $1,000,000 |         |
| 2 | COGS        |         | $400,000   |         |
| 4 | Gross Profit|         | =C1-C2     |         |
```

**Hidden rows and columns** (GH-474): a range you addressed explicitly renders in full — hidden
lines included — and every data format carries a marker:

| Format | Marker |
|--------|--------|
| markdown | trailing `note: range includes hidden row(s) … and column(s) …` line |
| csv | the same note on **stderr** (stdout stays machine-parseable) |
| json | top-level `"hiddenRows": [5]` / `"hiddenCols": ["C"]` fields (emitted only when the range holds hidden lines) |

`--skip-hidden` restores the visible-only view, and the same marker then names what was dropped
(`note: omitted hidden …`). `html`/`svg`/`png`/`jpeg`/`webp`/`pdf` are pictures of the sheet: they
mirror Excel's display and always omit hidden lines. Multi-range JSON and NDJSON read hidden
lines in each window even under `--stream`. Ordinary single-range streaming keeps its previous
behavior. It renders every addressed line, reports `--skip-hidden` as ignored, and leaves hidden
lines unknown. Drop `--stream` for a single JSON view that reports hidden lines. The `hidden`
field of `cell --json` and `search --json` is `true`/`false` from the loaded workbook and
`null` under `--stream`.

**One projection, two sources** (since 0.21.0): `view`, `cell`, `search`, `stats` and `filter`
render the same `CellRecord`s whether the cells come from the loaded workbook or from the
streaming reader, so `--stream` changes what a verb *can* answer, never how it prints: streaming
`view --format json` is the same `{sheet, range, rows}` document as in memory (it used to be a bare
array of strings), streaming `search` reports the same total, `totalExact` and trailer as the
in-memory one (both stop scanning at `--limit`; `--total` for the exact count), and `filter`
streams. What each source can answer is the `capabilities` table of `xl schema --json`
(`values`, `styles`, `formulas`, `comments` from both, and `merges`, `hyperlinks`, `graph`,
`eval`, `render` from the loaded workbook only). Streaming support for hidden lines depends
on the view mode as described above. A query needing more than `--stream` has is
refused before the file is opened: `UNSUPPORTED_IN_STREAM`, exit 2, with the in-memory
alternative as the hint. A field that belongs to a missing capability is reported unknown rather
than guessed: `hidden`, `dependencies` and `dependents` are `null` (text: `(not available in
streaming mode)`) under `--stream`; `mergedInto` and `hyperlink` read `null` there whether the cell
has none or the reader cannot tell. Everything else — values, kinds, formatted text, formulas with
their caches, comments, styles — is byte-identical from either source (a property test writes
generated books — with openpyxl's package-absolute worksheet Targets and Excel's `<dimension
ref="A1"/>` on empty sheets among them — and compares every read verb through both).

The one window the two sources derive differently is the default one of `view` without a range
and of `filter`. The loaded workbook addresses its stored-cell box: every cell it holds,
styled-but-empty ones included, which is the `<dimension>` the library's own writer records.
`--stream` trusts the worksheet's `<dimension>` as written, so a stale dimension, or openpyxl's
merged-extent one, can differ from the stored-cell box; when a file has no readable `<dimension>`,
or it names a single cell (Excel writes `A1` on an empty sheet), the streaming used range is the
bounding box of the non-empty cells, so an empty sheet prints `(empty sheet)` from both sources.
`bounds` and `sheets` report the `<dimension>` as the file declares it, a scan of the non-empty
cells when it has none (`bounds --scan` and `sheets --stats` always the non-empty box,
`Sheet.usedRange`); `view` and `filter` address the stored-cell box.

Why the default: `xl search` finds a value in a hidden row and `xl cell C5` reads it, so a `view`
that silently elided the same cell read as file corruption.

**Text overflow and row heights in the pictures** (`html`, `svg` and the raster formats lay a
sheet out as Excel does): text wider than its cell spills into neighbouring cells that hold no
value. A neighbour's fill, border, font or number format does not stop it; any value does (an
empty string or a formula returning `""` included), as does a merged cell and the edge of the
rendered range. Left- and General-aligned text spills right, right-aligned text left, centred text
both ways while staying centred on its own cell; wrapped text wraps, a merged cell's text is
clipped at the edges of its merge (still aligned within it), and a number, date, logical or error
that does not fit shows `####` instead. Every cell under spilled text keeps its own fill
and borders. A hidden column draws at zero width, and its text is neither shown nor spilled. A row
with no explicit height takes the height its content needs (Excel's autofit: Calibri 11pt → 15pt,
18pt → 23.25pt, 24pt → 31.5pt; wrapped text its line count), never less than the sheet's default
row height, and a row with an explicit height (`xl row --height`, `rowheight`) keeps it exactly.

For near-clipped, fitting, unwrapped right-aligned strings, SVG declares the measured advance
using `textLength` with `lengthAdjust="spacingAndGlyphs"` (#505). This keeps both ends of tight
numbers such as `1234567.9` at column width 9.0 in Batik. The adjustment applies only when the
remaining space is less than the cell padding plus two pixels. Roomy cells retain natural glyph
advances. Overflowing text, wrapped text and rich-text runs keep their existing layout paths.
Backends must support these SVG text attributes to honor the tight-cell adjustment.
See the [historical raster evidence and current reproduction instructions](../images/issue-505/README.md).

**Conditional formatting** ([#497](https://github.com/TJC-LP/xl/issues/497)): the pictures
(`html`, `svg` and the raster formats built from the SVG) paint the sheet's conditional formatting
as Excel shows it, with no flag. Painted: cell-value rules (all eight operators), formula
(expression) rules, text rules (contains, does not contain, begins with, ends with — the
case-insensitive `SEARCH` formula Excel stores), top/bottom N and N%, 2- and 3-point colour
scales, Excel 2007 data bars (a gradient bar, 10%–90% of the cell), and Excel's blanks, errors and
dates-occurring rules. Rules compose as in Excel: lower priority wins each conflicting property
(fill, each font attribute, each border side, number format), non-conflicting properties from every
true rule combine, and a true rule with *Stop If True* stops every rule below it for that cell,
scales and bars included. Formula rules are evaluated relative to the top-left cell of the rule's
range; top/bottom, scale and bar statistics cover the rule's whole range, not just the rendered
window. The rules see the values the picture draws — cached values, or live ones under `--eval`.
Under `--eval` every formula the window's rules read is evaluated with the window: a top/bottom,
scale or bar rule's whole range, and the same-sheet cells a formula rule reads at each window
cell, including precedents reached through defined names and aliases (with sheet scope respected).
References to other sheets use those sheets' cached values. So a cell's paint never depends on
the window asked for, and a formula among its local precedents that
cannot evaluate is part of the one `EVAL_FAILED` warning (and of the `--strict` gate for html and
svg). Without `--eval`, a formula with no cached value (as openpyxl writes them) is computed:
top/bottom, scale and bar statistics follow a chain filled down or across whatever its length,
but a formula rule (which evaluates each cell on its own) and a chain read from its far end stop
at the evaluator's 100-level recursion guard: a rule that reaches deeper is named in
`CF_NOT_RENDERED`. Run `xl recalc` first to cache every value, or view with `--eval`.
A rule xl does not paint yet (icon sets, above/below average, duplicate/unique values, Excel 2010+
data bars, formatting outside xl's model) or whose formula does not parse is named in a
`CF_NOT_RENDERED` warning and the picture is drawn without it; so is a top/bottom, scale or bar
rule over a cell xl cannot compute, which is never painted from the other cells' statistics. A
cell-value, formula or text rule that cannot be evaluated for some cells (a precedent on a missing
sheet, say) is still painted on the cells where it evaluates; its warning says `partly rendered`
and names the first cell it failed at (`not rendered` when it failed for every cell). The warning
is informational: it never changes the exit code, `--strict` included. Conditional formatting
never moves cells: which neighbours text may spill into and the autofit row heights come from the
cells' own values and styles — but, as in Excel, a rule's font or number format changes what a
cell displays, so it can widen or narrow the cell's own spill and turn a number that no longer
fits into `####`.

---

### `xl rasterizers`

List SVG-to-raster backends with live availability on this machine (no `-f` needed). PNG/JPEG/WebP/PDF export probes backends in this order: `batik` → `cairosvg` → `rsvg-convert` → `resvg`; `imagemagick` is never probed automatically (fragile SVG delegate) and must be forced with `--rasterizer imagemagick`.

**Platform matrix**:

| Distribution | Rasterization |
|--------------|---------------|
| JAR (`java -jar`, `make install-jar`) | Works out of the box — Batik is bundled (pure JVM, needs AWT) |
| Native binary (GitHub releases, `make install`) | Batik cannot work (no AWT under native-image, by design) — one external tool is required |

**External tool installs** (any one backend is enough; cairosvg and resvg are used when already on `PATH`):

```bash
apt install librsvg2-bin      # rsvg-convert (Debian/Ubuntu); brew install librsvg (macOS)
apt install imagemagick       # then pass --rasterizer imagemagick; brew install imagemagick (macOS)
```

When no backend is available, raster exports fail with an error naming the probed chain and pointing back at `xl rasterizers`. `--format svg` always works (pure vector, no backend needed). A backend forced with `--rasterizer` that cannot write the format (`--rasterizer rsvg-convert --format jpeg`), or that runs and fails, is `RASTERIZER_UNAVAILABLE` (exit 3) too; a failure's message carries the backend's exit code and the last 4 KiB of its stderr (`rsvg-convert conversion failed (exit 1): …`), so retry with another backend and report that message.

- **Success is the output file, not the exit code.** The image is written beside the output path and published only when it exists and is non-empty. A backend that exits 0 without writing fails (`… (exit 0): wrote no output`) and the default chain moves on to the next backend. A failed export leaves an existing file at the path untouched.
- **An existing output is overwritten in place**, so it keeps its owner, group, permissions, ACLs, hard links and symlink; a new one is moved into place. An overwrite that fails partway (a full disk) writes the previous contents back; if even that fails, the error names the file that still holds them. A symlink output stays a symlink, its target created if it does not exist yet. A writable output in a read-only directory is still overwritten (its staging file goes to `XL_SPILL_DIR`, else the temp directory).
- **Timeouts.** A conversion still running after 5 minutes is stopped (`… did not finish within 300 s and was stopped`, `RASTERIZER_UNAVAILABLE`), and the default chain stops there rather than spending as long on each remaining backend (force another with `--rasterizer`). An availability probe still running after 30 seconds counts the backend as unavailable.
- **Unwritable outputs are `IO_WRITE` before any backend runs**: a missing or read-only directory for a new output, a directory, a FIFO or a device such as `/dev/stdout` (write to a file, then `cat` it). The default chain stops there rather than trying other backends.

---

### `xl functions [--json]`

List every formula function the evaluator supports (no `-f` needed). Text mode prints the names in
columns with the count; `--json` yields `data.functions`, typed rows — `{name, minArgs, maxArgs,
args, returnsDate, returnsTime, dynamicDeps, volatile, specialForm}`, `maxArgs` `null` for a
variadic function — for every registry function plus `LET`, the parser-level special form
(`specialForm: true`).
`dynamicDeps` and `volatile` are the evaluator's recalculation flags: the cells a call reads are
decided at evaluation time (INDIRECT, OFFSET); the value can change between two recalculations with
no input changing (TODAY, NOW, RAND, RANDBETWEEN — what `xl audit` lists under `volatile`). The
generated page [`generated/functions.md`](generated/functions.md) is rendered from exactly these
rows.

```bash
xl functions                                  # names in columns, "Supported Excel Functions (N total)"
xl --json functions | jq '.data.functions[] | select(.dynamicDeps) | .name'   # INDIRECT, OFFSET
xl --json functions | jq '.data.functions[] | select(.volatile) | .name'      # NOW, RAND, RANDBETWEEN, TODAY
```

---

### `xl schema [--json]`

The CLI contract from the binary itself (no `-f` needed). Text mode prints the verb table: every
verb in `xl --help` order with `NEEDS` (`-f` an input workbook; `-s` ONE sheet; `-o|-i` an output;
`--stream` accepted), `EXIT` (the exit codes the verb can end with), `BATCH TWIN` (the batch op
that makes the same edit), `SINCE` (the release the verb is documented from) and a one-line
summary, preceded by the global flags and the exit-code table.

`--json` publishes the whole contract as one document — the envelope's `data`:

| key | contents |
|---|---|
| `version` | the `xl` version |
| `exitCodes` | `[{code, meaning}]` — the four exit codes |
| `errorCodes` | `[{code, exit}]` — every `code:` value an error can carry (CLI codes, then domain codes) with the exit code it implies |
| `warningCodes` | `["READER_WARNING", "TRUNCATED", ...]` |
| `globals` | `[{name, short, takesValue, doc}]` — the global flags (`--file`/`-f`, ...) |
| `verbs` | `[{path, summary, needs: {file, sheet, output, streaming}, exit, batchTwin, since}]` — `path` is the subcommand path (`["sheets", "hide"]`), joined by a space it is the envelope's `verb` |
| `batchOps` | the batch document's JSON Schema — what `xl batch --schema` prints alone |
| `functions` | the rows `xl functions --json` yields as `data.functions` |
| `envelope` | the JSON Schema of the `--json` envelope itself |

```bash
xl schema                                     # the verb table
xl --json schema | jq -r '.data.verbs[] | select(.needs.output) | .path | join(" ")'   # every write verb
xl --json schema | jq '.data.errorCodes[] | select(.exit == 1)'                          # the gates and findings
```

The pages under [`generated/`](generated/cli-verbs.md) are rendered from this document by
`DocsGenSpec` and compared with the checked-in files on every test run.

---

### `xl cell <ref>`

Get complete information about a single cell.

**Arguments**:
| Arg | Type | Required | Description |
|-----|------|----------|-------------|
| `ref` | string | Yes | Cell reference (e.g., "A1", "B5") |

**Output** (formula cell):
```
Cell: C4
Type: Formula
Formula: =C1-C2
Cached Value: 600000
Formatted: $600,000
```

**Output** (value cell):
```
Cell: A1
Type: Text
Value: Revenue
```

`Dependencies` lists what the formula reads as declared — each cell it names, and each range as ONE
entry spelled as `deps` spells it (`B1:B3`, `Data!A:A`), what `deps --depth 1 --direction
precedents` lists without its counts — and `Dependents` the formulas that read the cell, by name or
through a range that contains it (an empty cell inside a summed range still names the sum). A range
with no occupied cell, even one over a sheet the workbook does not have, is still listed: it
explains a zero (since 0.24.0; from 0.20.0 a range was listed as its occupied cells, which `deps
--expand` still prints, and before 0.20.0 `SUM(A:A)` listed 1,048,576 entries). Same-sheet refs are
unqualified; cross-sheet ones carry the sheet quoted as a formula would spell it (`'On-Premise'!G9`,
`Sheet2!A1`), the same rendering `deps` and `search` use, so the text pastes into `putf`/`eval`;
both lists are ordered by sheet, then row, then column (a cell before a range at the same corner).
For more than one hop, use `deps`. Under `--stream` the graph is not built and both lines
say so:
`Dependencies: (not available in streaming mode)` / `Dependents: (not available in streaming mode)`
(before 0.21.0 streaming listed the formula's reference tokens — `B1, B1:B3, B3` for
`=SUM(B1:B3)` — which was neither the precedent set nor exact; drop `--stream` for the graph).

`--json`: `{ref, sheet, kind, value, formatted, formula, hidden, mergedInto, style, comment,
hyperlink, dependencies, dependents}` — the typed cell record plus what the sheet attaches to it;
`dependencies` is an array of strings, each a cell or a range (`["Data!A:A", "A1"]`); `style` is
`{font, fill, numFmt, align, border}` or `null` (`--no-style`). Under `--stream`
`dependencies`, `dependents` and `hidden` are `null` (unknown), and `mergedInto`/`hyperlink` are
`null` whether absent or unknown. The comment text is the same from both sources (the author-prefix
run XL's writer adds is stripped on both paths).

---

### `xl describe [--full]`

Orient in a workbook with one call. Without `--full` it reads metadata only — instant for any file
size and identical under `--stream` — listing every sheet with its visibility state and dimension,
every defined name (hidden ones flagged) and the date system. `--full` loads the book and adds the
per-sheet counts an agent needs before reading a cell, plus the calcPr settings. A workbook verb:
`-s` does not narrow the card, but it is validated — a name that is not a sheet is
`SHEET_NOT_FOUND`, exit 3.

```bash
xl -f model.xlsx describe
xl -f model.xlsx --stream describe                    # same card, including the defined names
xl -f model.xlsx describe --full
xl -f model.xlsx --json describe --full | jq '.data.sheets[] | {name, formulas, uncachedFormulas}'
```

**Output**:
```
Sheets (3):
  1  Sheet1  A1:A3
       cells 3, formulas 1, merged 1, comments 1, freeze B2
  2  Sheet2  A1:B1
       cells 2, formulas 2
  3  Hidden  A1:A1  hidden
       cells 1, formulas 0, hidden rows 1
Defined names (2):
  Total   Sheet1!$A$3
  Secret  Sheet1!$A$1  (hidden)
Date system: 1900
Calculation: default
```
(The indented count lines and `Calculation:` appear only with `--full`; only the facets a sheet has
are printed — merges, comments, hyperlinks, freeze, tab color, autofilter, tables, charts, pictures,
cf, dv, hidden rows/cols.)

**JSON** (`--json`): `data` = `{sheets: [{name, index, state, dimension}], definedNames: [{name,
refersTo, scope, hidden}], date1904}`; `--full` adds to each sheet `cells, formulas,
uncachedFormulas, mergedRanges, comments, hyperlinks, freeze, tabColor, autoFilter, tables, charts,
pictures, conditionalFormats, dataValidations, hiddenRows, hiddenCols` and the top-level `calcPr`
(`{iterativeCalculation, maxIterations, maxChange, calcMode, fullCalcOnLoad, calcId}` or `null`).
`--stream describe --full` is refused (`UNSUPPORTED_IN_STREAM`, exit 2): the counts need the book.

---

### `xl audit [--fail-on-findings] [--skip-data-tables]`

Every reason a number can be wrong, bucketed in one pass over the loaded workbook.

**Findings** (they make the book dirty): `Error values` — a cached Excel error on a formula or a
bare error cell; `Uncached formulas` — no cached value (`xl recalc` fills them); `Unparseable
formulas` — this evaluator cannot parse them, one line per cell: the formula (quoted to 80
characters, as `xl lint` quotes it) and the parser's reason; `Cycles` —
circular references (one line per strongly connected component; a note, not a finding, when the
workbook's calcPr enables iterative calculation and the cycle converges — `iterativeCycles` in
the JSON report, so `cycles` holds only findings); `Unconverged cycles` (#934) — with iterative
calculation on, a cycle that exhausts its rounds or stalls under the book's own settings, found by
running the iterative recalculation `recalc` runs (only when the book iterates and has a cycle)
and worded as `recalc` words it: `Unconverged cycles (n): iterative calculation <verdict>`, then
one line per cycle (`unconvergedCycles` in the JSON report, `[{cells, verdict, rounds, maxChange,
stalled}]`, with `unconvergedVerdict`); `Unresolved names` — formulas
reading a defined name the graph cannot resolve (undefined, unparseable, a cycle of names, or a
chain more than 100 names deep, #691). **Notes** (reported, never findings): `Volatile`
(TODAY/NOW/RAND/RANDBETWEEN cells, directly or through defined names), `Dynamic` (INDIRECT/OFFSET
readers), `External references`
(other-workbook refs, whose caches are pinned), `Stale data tables` (#678: a data table whose
interior caches disagree with its corner formula re-evaluated at each cell's input pair — the
evaluation `xl recalc --tables` seeds with — on up to 8 sampled interior cells per table, named in
the note; what an edit leaves behind on a book Excel never recomputes tables in; `dataTableStale`
in the JSON report, each entry with its `sampled` cells and `stale` cached/recomputed pairs; the
re-evaluation can cost many recalculations on a large circular model, and `--skip-data-tables`
leaves the note out — `dataTableCheck` is `"skipped"` instead of `"checked"` and text mode prints
`Stale data tables: not checked`; being a note, it never changes `clean` or `findings`),
`Calculation` (the file's calcPr, when it has one), and three of Excel's background
error-checking rules (#865; the green-triangle warnings, each line a cell and what the rule saw):
`Formula inconsistent with other formulas in the region` — the formulas on both sides of the cell
in its row (else its column) are the same formula in R1C1 terms (function names compared ignoring case) and the cell's is not
(`differs from C5 and E5`), so a run's first or last cell and a total under a column are never noted;
`Formula omits adjacent cells` — a one-column (one-row) range the formula names on its own sheet
(unqualified, or qualified with that sheet's name) lies in the formula's column (row) and the cell just past one end holds a number constant (`range B3:B5 omits B2`; a formula there,
such as the subtotal above the next block, does not count, nor does a cell the formula reads
through another reference, as in `=B2-SUM(B3:B5)`; a numeric header such as a year counts, as in
Excel); `Number stored as text` — a text cell that reads as a plain decimal number (`"00123"`,
`"-1,234.50"`, `"1E3"`; currency, percent and dates are not read as numbers here).
The cells an array formula or a data table fills hold results, not typed values, and are never
noted. The book's `<ignoredErrors>` (cells the author told Excel to ignore) are not read yet, so such a cell is
still noted, and the Unlocked-formula rule is not checked (xl does not model cell protection).
JSON keys `inconsistentFormulas`, `formulasOmittingCells`, `numbersAsText`, each `[{ref, message}]`.

A fourth note, `sumproductTails`, flags a `SUMPRODUCT` with a whole-column (or whole-row) argument whose blank
rows are not counted the way Excel counts them: either the call reads no blank tail (a random draw, a whole
column used as a varying value such as `ROW(A:A)`, a bounded range beside it, whole columns mixed with whole
rows, whole columns that start at different rows, a defined name standing for a whole column), so its sum stops at
the last row with data; or the tail is counted and its one blank row's product is an error (`B:B/C:C` is
`#DIV/0!`). Each entry names the reason; a bounded range avoids both. A name used inside an expression is not
analysed. JSON key `sumproductTails`, `[{ref, message}]`.

**Stale array cells** (#949, a note): a legacy (CSE) array formula is saved as an anchor holding
the formula and constants holding its other cells. `audit` evaluates each anchor once from the
book's saved values and notes every other cell whose value differs from its element, or is blank
(`cached 40, the array at B2 computes 60 — run xl recalc`); an anchor whose cone reads a volatile
function, or that sits in a cycle, is not checked. `recalc` rewrites those cells. A write rewrites
them only when it changes the array's inputs, and a cell the write itself wrote keeps its value.
JSON key `staleArrayMembers`, `[{ref, message}]`.

Text mode prints the headline, then one section per non-empty bucket, findings before notes, every
list in workbook order (sheet, row, column). `-s <sheet>` restricts the cell buckets to one sheet (a
cycle stays when any member is on it). Exit 0 regardless of findings; `--fail-on-findings` exits 1
with code `AUDIT_FINDINGS` on a dirty book and keeps the report (text mode prints it on stdout and
its `Error:` block on stderr, #933; `--json` keeps it as `data`), so a CI lane can gate on it. Not available under
`--stream`.

```bash
xl -f model.xlsx audit
xl -f model.xlsx -s Summary audit
xl -f model.xlsx --json audit --fail-on-findings | jq '.data.errorCells, .data.cycles'
xl -f model.xlsx audit --fail-on-findings --skip-data-tables   # fast gate on a data-table model
```

**Output**:
```
Audit: 6 findings
Error values (1):
  Calc!A1  #DIV/0!
Uncached formulas (2):
  Calc!B1
  Notes!A1
Unparseable formulas (1):
  Calc!H1  UNSUPPORTED(1): Unknown function 'UNSUPPORTED' at position 0
Cycles (1):
  Calc!E1, Calc!F1
Unresolved names (1):
  Calc!I1
Volatile (1):
  Calc!C1
Dynamic (1):
  Calc!D1
External references (1):
  Calc!G1
Calculation: iterative (100 iterations, max change 0.001)
```
A clean book prints `Audit: clean`.

**JSON** (`--json`): `data` = `{clean, findings, errorCells: [{ref, error}], uncachedFormulas: [ref],
unparseable: [{ref, message}], volatile: [ref], dynamic: [ref], cycles: [[ref]], externalRefs: [ref],
unresolvedReaders: [ref], calcPr, inconsistentFormulas: [{ref, message}], formulasOmittingCells:
[{ref, message}], numbersAsText: [{ref, message}], sumproductTails: [{ref, message}], staleArrayMembers: [{ref, message}]}` — refs as `Sheet!A1` (quoted when the name needs it).

---

### `xl deps <ref> [--direction precedents|dependents|both] [--depth n|all] [--expand]`

Trace one cell hop by hop. **Precedents** are what the formula reads, the way Excel's Trace
Precedents draws it: each cell it names, and each range as ONE node whatever its size, carrying
how many of its cells hold a value (`occupied`) and how many of those are formulas. A range is
spelled as Excel displays it, anchors dropped: `Data!A:A`, `Data!3:5`, `Data!1:1048576` for the
whole sheet, `Data!B2:B9` otherwise; a one-cell range slot (`COUNTIF(C1,…)`) is a cell node; a
SUMIF/AVERAGEIF sum range shows at the size Excel reads it and a defined name as its resolved range.
A range with no occupied cell — even one over a sheet the workbook does not have — is listed with
`0 occupied cells`: it explains a zero. **Dependents** are the formulas that read the cell, by name
or through a range that contains it. Layer k holds the nodes exactly k hops away: a range node at
depth k stands for all its occupied cells, the formulas among them continue the walk at k+1 (counted
in the range, not listed) and its constants are leaves. A cell an earlier layer listed or covered is
never listed again; a range reached later is still listed once; in one layer a cell and a range
containing it are both listed. `--expand` lists each range's occupied cells one by one instead (the
listing before 0.24.0, which also counted a style-only blank as occupied); it affects precedents
only and is accepted, without effect, with
`--direction dependents`. `--depth` defaults to `1`; `all` (or `0`) follows the whole cone (a cycle
ends the walk once every member is seen). The ref follows the sheet rule: a qualified ref names the
sheet, else `-s`, else the only sheet of a single-sheet book (`SHEET_REQUIRED` otherwise); a range
is refused. Not available under `--stream`.

```bash
xl -f model.xlsx deps Summary!B4                                   # both directions, one hop
xl -f model.xlsx -s Data deps B4 --direction precedents --depth 3
xl -f model.xlsx deps Summary!B4 --direction precedents --expand   # each range's cells, one by one
xl -f model.xlsx --json deps Summary!B4 --direction dependents --depth all | jq '.data.dependents[].ref'
```

**Output**:
```
Cell: Sheet2!A1
Formula: =Sheet1!A1*2
Value: 10
Precedents (depth 1): 1
  1  Sheet1!A1  5
Dependents (depth 1): 1
  1  Sheet2!B1  =A1+1 -> 11
```

**Output** (ranges, `--direction precedents --depth 2`):
```
Cell: Summary!B1
Formula: =SUMIFS(Data!B:B,Data!A:A,A1)+SUM(Data!C2:C4)+Data!B2
Value: 170
Precedents (depth 2): 6
  1  Data!A:A  range, 4 occupied cells
  1  Data!B:B  range, 4 occupied cells
  1  Data!B2  10
  1  Data!C2:C4  range, 3 occupied cells (3 formulas)
  1  Summary!A1  "North"
  2  Data!E1  2
```
Each node line is `<depth>  <ref>  <value>` for a constant, `<depth>  <ref>  <formula> -> <cached
value>` for a formula (`(uncached)` when it has none) and `<depth>  <range>  range, <n> occupied
cell(s)[ (<m> formula(s))]` for a range (plain digits; the formula count is omitted when it is 0;
text values are always quoted, so the forms cannot be confused). The header counts the nodes
listed; an empty side prints `(none)`. Within a layer nodes are ordered by sheet, top row, left
column, a cell before a range at the same corner.

**JSON** (`--json`): `data` = `{ref, formula, value, direction, depth, expand, precedents,
dependents}` — `depth` is the number or `"all"`, `expand` the flag; each side is an array of nodes
or `null` when the direction was not requested. A cell node is `{ref, kind: "cell", depth, formula,
value}` (`formula` `null` for a constant, `value` a formula's cached value); a range node is `{ref,
kind: "range", depth, formula: null, value: null, occupied, formulas}`, its counts describing the
whole range (cells an earlier layer listed included). Dependents are always cell nodes. Before
0.24.0 nodes had no `kind`, there was no `expand`, and a range was listed cell by cell (what
`--expand` prints).

---

### `xl search <pattern>`

Find cells containing text matching pattern. Searches all sheets by default (no `-s` needed).
Matches are listed in row-major order per sheet; the text matched is the cell's raw lexeme (a
number with every digit, `TRUE`/`FALSE`, an error token, an uncached formula's expression), not
its formatted display.

**Arguments**:
| Arg | Type | Required | Default | Description |
|-----|------|----------|---------|-------------|
| `pattern` | string | Yes | — | Search pattern (supports regex) |
| `--sheets` | string | No | all | Comma-separated list of sheets to search |
| `--limit` | int | No | 50 | Max results (0 = no limit). The scan stops one match past the limit (since 0.21.0, #637): a clipped hit list reads "Found at least Y matches" with a "… showing first X matches; more exist" trailer, and the rest of the sheet is never read — a bounded read on a million-row sheet, in memory and under `--stream` alike. A hit list that fits is exact ("Found Y matches") |
| `--total` | flag | No | off | Scan every cell for the exact total: "Found Y matches" and a "… showing X of Y matches" trailer when clipped (what `--limit 0` also gives, listing everything) |

`--json`: `{pattern, sheets, count, total, totalExact, matches: [{ref, sheet, kind, value,
formatted, formula, hidden, mergedInto}]}` — `count` the matches listed, `total` the matches the
scan counted, `totalExact` whether the scan read every cell (`true` with `--total`, `--limit 0` or
a hit list that fit; `false` when it stopped at `--limit`, and `total` is then a lower bound —
`limit + 1`, since one more match was seen), each match the typed cell record (`value` an exact
JSON lexeme, `formula` an object or `null`, `hidden` a boolean or `null` under `--stream`).
Matches are the occupied cells in row-major order; a cell that carries a style but no value is not
occupied (it matches nothing, from either source).

**Output** (`-s Data`, two hits, the scan ran to the end):
```markdown
Found 2 matches in Data:

| Ref      | Value          |
|----------|----------------|
| Data!A1  | Revenue        |
| Data!A10 | Revenue Growth |
```

Clipped (`search Revenue --limit 2` with more hits below): the scan stopped one match past the
limit, so the count is a lower bound and the trailer names `--total`:
```markdown
Found at least 3 matches in Data:

| Ref      | Value          |
|----------|----------------|
| Data!A1  | Revenue        |
| Data!A10 | Revenue Growth |

… showing first 2 matches; more exist (use --limit to raise; --limit 0 = no limit; --total for the exact count)
```
Without `-s` the header counts sheets (`in 2 sheets`) and the `Ref` column carries each hit's
sheet. No `TRUNCATED` warning accompanies a clipped `search`: the clip is in the payload
(`count`/`total`/`totalExact`) or the trailer.

---

### `xl query "<question>" (--dir <folder>... | -f <workbook>)`

Finds the ONE cell that answers a question across workbooks, like Ctrl+F that also knows where to
look and what to return. Two steps: a locator picks candidate workbooks from the `--dir` folders
(depth 3; by file-name and sheet-name words, no cells read), then each workbook is searched cell by
cell. A row label and a column header that match the question cross at the answer; a label with its
value to the right (`MOIC | 1.67`) answers on its own. Rules only, no model call.

```bash
xl query "Q3 EBITDA for Acme" --dir models/
xl query "Acme revenue FY2025 in P&L" --dir models/   # "in <sheet>": only sheets of that name
xl query "Dunmore MOIC" -f models/dunmore_lbo_model.xlsx
xl query "Everline Q3 revenue" --dir models/ --json
```

```
'P&L'!E42 = 47.1    acme_pnl_fy2025.xlsx
formula: =SUM(E35:E38)
row: EBITDA (B42)   column: Q3 / Fiscal Year 2025 (E4)   sheet unit: $ in millions   score 0.90
also at: Summary!E18
reads: 'P&L'!E35:E38
```

- **The question**: label words (synonyms such as `sales` = `revenue`, `operating income` = `EBIT`,
  `var` = `variance` are understood; footnote marks, unit parentheticals, indents and a possessive
  `'s` are ignored), at most one period (`FY2025`, `2025E`, `Q3 2025`, `3Q25`, `Q3 FY25`, `March
  2025`, `Mar-25`, `LTM`, plus `actual`/`budget`/`forecast`), and the company or model as a word of
  a file name (`Acme`, `LBO`; `for <X>` names it explicitly). A trailing `in <Sheet>` (or `in
  <Sheet> for <X>`, `in <Sheet> of <X>` when a file name holds `X`) filters to that sheet when one
  of the located workbooks has it; otherwise its words count as ordinary text (`revenue in Q3 2025
  for Acme`). A column with no scenario counts as actuals: `budget` or `forecast` needs a column
  that says so (or the workbook's name), and a variance column (`Q3 2026 / Var`) takes only the
  scenarios its header row or workbook names. Question words (`which`, `how much`, `did`, `show me`)
  are dropped. Every word must be matched by a label of the cell (its row label, column header,
  section heading, parent row, sheet or file name), except that one or two weak words (`balance`,
  `amount`, `value`, `total`, `ending`, `year`, `quarter`, `month`, `fiscal`, `period`, …) or free
  words (`by`, `on`, `with` and a few more; not `per`, which names a ratio, and not with a word only
  the sheet or file name covers; `by` and `across` only when the word after them is in a label of
  the cell itself, so `revenue by store` with `store` only in the file name, or `revenue by month`
  against a year column, is `not_found`) may go unmatched when no cell matches every word and the cell's
  labels hold no word the question did not ask (each costs ×0.8; the cell lists them in
  `unmatched`). Numbers are words that only an equal number meets (`9x` = `9.0x`, never `10.0x`);
  comparison and aggregation words (`vs`, `change`, `highest`) are never dropped, so `which segment
  had the highest revenue` is `not_found`. Synonyms also map `end`, `closing` to `ending`, `opening`
  to `beginning`, `ex`, `excl` to `excluding` and `last year`, `PY` to one token.
- **Layouts** it reads: a *section heading* (the leftmost text of a row with no number, above the
  row label and at or left of its column, at most 60 rows up, outline marks such as `II.` ignored;
  not in the first two rows; its block ends at the first blank row after its first row) covers words
  the row label leaves open (`Ending` under `First Lien Debt`), at ×0.95, less when the heading
  holds words not asked (`First Lien Debt, Net of Cash` loses to `First Lien Debt` for `first lien
  debt ending`); a word a heading or parent row names only to exclude it (after `net of`,
  `excluding`/`ex`, `before`, `without`) covers a question word only when the question holds the
  excluding word too (`ending cash` is not `Senior Debt, Net of Cash` / `Ending`), and a row such a
  heading excludes (`Less: Cash`) is no near match; a heading that names `LTM` or `YTD` gives that span to its rows, so an LTM question
  reads only that block and a plain one skips it. A row of only `%`, `margin`, `growth`, `YoY` reads
  the data row just above as its *parent* (`% Margin` under `Gross Profit`). A label repeated under
  different headings is one label per heading, not a data column. Month columns are read by their
  spacing: a quarter-end month repeated right after its three months is that quarter's *subtotal*
  (it answers `Q3 2026`, not `Sep 2026`), quarter-end months three apart are *quarterly* columns
  (they answer both), a further repeat right after the four quarter subtotals of its twelve months
  is the year's total; calendar quarters only, only when no header names a quarter, only when every
  quarter-end month of the row that follows its two months is repeated (twelve months then `Dec-25`
  again is two Decembers, not a quarter), and only when the repeated column carries no scenario,
  span or word its month lacks (`Mar-25 / Budget` after `Mar-25 / Actual`, or a `Mar-25 Budget`
  cell, stays March). A year header merged over
  months does not make them year columns: `FY2025` reads the column whose own label is the year.
  Year headers shown by a number format count (`FY2018B` on the number 2018, `FY'19E` on a date;
  suffix `F` is a forecast). Cells of a data table (`TABLE()`) are never answers. Not read: two
  heading levels, headings that carry numbers, group labels in a column left of the row label,
  fiscal quarters.
- **Links**: an answer whose formula is only a reference to another sheet (`=Summary!D5`, also
  `=+Summary!$D$5`) is reported at the cell the chain of links reads from (at most 8 links, the
  same value required): its sheet, cell, value, formula and precedents, with `matchedAt` naming
  the link whose labels matched and the links in `alsoAt`. With `in <Sheet>`, `-s` or `--range`
  the link itself is the answer and `source` names that cell. A link to its own sheet (`Ending =
  Beginning`) stays the answer.
- **Statuses** (`data.status`): `ok` (`answer` is the cell), `ambiguous` (`reason` `period` when the
  question leaves the year open and several periods match, `close_scores` when different cells match
  about equally, `unsearched` when the best cell came from a capped set of workbooks; `candidates`
  lists up to 5, the best cell of each workbook first, never a guess), `not_found` (`reason`
  `no_workbook`, `no_label`, or `unsearched` when no searched workbook matches but some were left
  out). All three exit 0. `unsearchedWorkbooks` counts workbooks that matched but were left out by
  `--max-workbooks` (with a `TRUNCATED` warning); while it is above zero the status is never `ok`.
  Without a company named, workbooks whose names hold a term or the scenario word (`budget`, `plan`)
  are searched first, the word the question used before its synonym.
- **The cell object**: `file`, `sheet`, `cell`, `ref`, `value`, `formatted`, `kind`, `formula`,
  `rowLabel`, `columnLabel` (`text`, `cell`, `period`, `parents`), `period`, `unit` (the unit the
  cell's own row label or column header states, e.g. `Revenue ($mm)`, else the first text cell right
  of the value when it is a unit such as `x` in a column headed `Unit` or nothing; for a key-value
  row only the cell next to the value), `sheetUnit` (the note of a title row, e.g. `$ in millions`,
  or a cell that is nothing but the note in a row with no period label; never a column header; only
  when the cell has no unit of its own), `score`, `unmatched` (weak words no label matched),
  `matchedAt` and `source` (see Links), `hidden`,
  `alsoAt` (other cells holding the same fact, e.g. a summary link folded into its origin; text mode
  names five and counts the rest) and `precedents` (what the formula reads, one step back: each cell
  with its value and formula, each range as one entry; `null` for a streamed workbook). A percent (a
  `%` in the row label or the column header, or a percent format) or a date takes no unit from its
  labels and no `sheetUnit`.
- **Options**: `-s <sheet>` (only that sheet), `--range A1:H60` (answer and labels inside it),
  `--header-row N` (only row N may hold column headers), `--return value,formula,labels,precedents`
  (prune the cell object; `period`, `unit` and `sheetUnit` belong to `labels`), `--candidates N`
  (list N, beside an answer too), `--max-workbooks N` (default 12), `--max-size`, `--json`. Not
  `--stream`: a workbook whose worksheet XML exceeds 8 MB is streamed automatically (no merges,
  hidden lines, precedents or link following); each sheet is searched in its first 5,000 rows and
  as many columns as fit in 1,500,000 cells, never fewer than 200 (`TRUNCATED` names a clipped
  sheet, which never gives a single answer).
- **Exit codes**: 0 for every result; 2 for a wrong command line (no `--dir` or `-f`, both, a bad
  option); 3 when the `-f` workbook cannot be read. A workbook under `--dir` that cannot be read is
  skipped with a `READER_WARNING`; with `-f`, a company named in the question that matches neither
  the file name nor a sheet name is answered with a `READER_WARNING`.
- **Not covered**: finding an exact text or a number across workbooks (`xl search` does that in one
  file) and reading a range (`xl view`) are not part of `query`.

The library behind the verb is `com.tjclp.xl.cli.query.CellQuery` (internal to `xl-cli`):
`CellQuery.run` locates and searches; `CellQuery.search` takes the workbooks directly, the seam a
document index plugs into in place of the folder locator.

---

### `xl eval <formula> [--at <ref>] [--with overrides]`

Evaluate a formula without modifying the file (what-if analysis). `-f` is optional for constant formulas (`xl eval "=PI()*2"`).

Without `--at` the formula has no cell of its own, so it evaluates as it would typed into a new Excel 365 cell: as a dynamic-array formula, showing its top-left value (`evala` shows the whole array). The same text in a plain cell, as `putf` writes it, is a legacy formula that Excel evaluates with implicit intersection, so its value can differ: `eval "=SUM(A1:A10*B1:B10)"` is the array sum, while the cell `putf D5 "=SUM(A1:A10*B1:B10)"` is `A5*B5` (see [plain cells and implicit intersection](#plain-cells-and-implicit-intersection)).

`--at <ref>` answers the second question without writing the file: the formula evaluates as the plain cell at `<ref>` would. With A1:A10 and B1:B10 holding 1..10, `eval "=SUM(A1:A10*B1:B10)"` is 385, `--at D5` is 25 (`A5*B5`) and `--at D20` is `#VALUE!` (row 20 crosses neither range). The ref follows the one sheet rule: a qualified ref (`--at Data!D5`) names the sheet the formula evaluates on, else `-s`, else the only sheet of a single-sheet book, else `SHEET_REQUIRED` (exit 3). It must be one cell, written without `$` anchors: a range, a malformed ref or `$D$5` is `INVALID_REFERENCE` (exit 3). It needs no `-f` for a formula that reads no cell (`xl eval "=ROW()" --at D5` is 5), and, like `eval` itself, is refused under `--stream`. `evala --at` is different: it only anchors where the displayed spill starts, though its ref follows the same sheet rule and is refused the same way when it is not one cell.

**Cycles.** A formula that reads `<ref>`'s value would make the plain cell a circular reference, so `eval --at` fails with `FORMULA_ERROR` (exit 3) rather than answering with the cell's current content.
- A read the formula or its precedents on that sheet make is named with its path, as a cycle among the precedents is: `eval "=SUM(A1:A10)" --at A5` is `A5 → A5`, and `--at D5` when C1 holds `=D5*2` and the formula reads C1 is `Circular reference detected: D5 → C1 → D5`. A path longer than ten cells keeps its ends and counts the cells between (`D5 → C1 → C2 → … (37 more) … → C40 → D5`).
- A reference qualified with the placement's own sheet is a read of that sheet: `eval "=Data!D5" --at Data!D5` is circular (sheet names compare case-insensitively).
- Inspecting an address is not a read: `ROW(D5)`, `ROWS(D5:D6)` and `CELL("row",D5)` evaluate at D5.
- The check that names the path follows only the formulas on the placement's sheet, and only the formula's own precedents: a cycle elsewhere on the sheet does not stop it.
- It counts every cell of a range read as a value, even where the plain cell reads only one of them by implicit intersection: when B10 holds `=D5`, `eval "=B:B+1" --at D5` reports `D5 → B10 → D5`, though the plain cell at D5 reads only B5. That over-report is deliberate, as a dependency graph tracks the range rather than the one cell it yields: a false cycle is safer than an answer computed from a stale value.
- A read the check cannot see is caught when the evaluation makes it: a reference computed at run time (`INDIRECT("D5")`, `OFFSET(A1,4,0)` at A5, a defined name naming `<ref>`) or another sheet's formula that reads `<ref>`, cached or not (#729: the placement counts as changed, so every formula on another sheet that reads it, directly or through other formulas, is evaluated rather than read as its cache), fails as `Circular reference detected: the formula reads its own placement D5 at run time (…)`.

**Known gap.** One read still goes unseen:
- XLOOKUP reads its return cell as stored, so an uncached formula there that reaches `<ref>` only at run time (`=INDIRECT("D5")`) is returned as its record, not reported ([#742](https://github.com/TJC-LP/xl/issues/742)).

**With `--with`.** The overrides apply with or without `--at`, in `eval` and `evala` alike, to the sheet the formula evaluates on: the `--at` sheet, else `-s`. So `-s Data eval … --at Other!D5 --with B1=5` sets Other!B1, and an override qualified with another sheet's name is `INVALID_REFERENCE`.
- On the `--at` cell itself an override is `USAGE` (exit 2): the formula is that cell, so `--at D5 --with D5=3` would set a cell nothing could read.
- A sheet qualifier matches the evaluated sheet's name in any case (`--with data!D5=1` overrides Data!D5).
- Every formula in the book that reads an overridden cell, directly, through a defined name or through other formulas on any sheet, drops its cached value, so every read sees the overrides. So does every formula whose references are computed at run time (OFFSET, INDIRECT, or a defined name that reaches one), whatever cell it reads, as recalculation treats it: `INDIRECT("B1")`, and a formula on another sheet that reads back into this one, cached or not (`Other!A1` holding `=Data!B1*2`). This costs one parse of the sheet's formulas, and of each other sheet's formulas that qualify a reference with a sheet holding an overridden or stale cell, or mention a defined name; without `--with`, `eval --at` touches only the formula's own precedents.

**Output.** The text output adds an `At:` line, and the JSON payload's `at` carries the cell as evaluated (`"Data!D5"`; `null` without `--at`).

**Arguments**:
| Arg | Type | Required | Description |
|-----|------|----------|-------------|
| `formula` | string | Yes | Formula to evaluate |
| `--at` | string | No | Evaluate as the plain cell at this ref (implicit intersection included; nothing is written). Without it the formula evaluates as an array, showing its top-left value |
| `--with`, `-w` | string | No | Temporary cell overrides (e.g., "B1=100,B2=200"; repeatable) on the sheet the formula evaluates on: the `--at` sheet, else `-s` |

**Examples**:
```bash
xl -f model.xlsx -s Sheet1 eval "=SUM(B1:B10)"
xl -f model.xlsx -s Sheet1 eval "=B1*1.1" --with "B1=100"
xl -f model.xlsx -s Sheet1 eval "=SUM(A1:A10*B1:B10)" --at D5   # what putf D5 would show
xl -f model.xlsx eval "=A1:A10*2" --at Data!E3 --with "A3=7"     # qualified ref names the sheet
```

---

### `xl evala <formula> [--at <ref>]`

Evaluate an **array formula** and display the result grid, optionally anchored at a cell (read-only: nothing is written). Requires `-f` (array formulas need sheet context).

**Arguments**:
| Arg | Type | Required | Description |
|-----|------|----------|-------------|
| `formula` | string | Yes | Array formula to evaluate |
| `--at` | string | No | Cell the displayed spill is anchored at (nothing is written). A qualified ref (`Other!C2`) names the sheet the formula evaluates on, else `-s`, else the only sheet; a range, a malformed ref (`ZZZZ9`) or an anchored one (`$C$2`; write `C2`) is `INVALID_REFERENCE` (exit 3). Without it the spill is anchored at Z1000 |
| `--with`, `-w` | string | No | Temporary cell overrides (repeatable) |

**Examples**:
```bash
xl -f data.xlsx -s Sheet1 evala "=TRANSPOSE(A1:C2)"          # Display result grid
xl -f data.xlsx -s Sheet1 evala "=SEQUENCE(5)" --at E1       # Display the spill anchored at E1
xl -f data.xlsx -s Sheet1 evala "=A1:B2*10"                  # Array arithmetic with broadcasting
xl -f data.xlsx -s Sheet1 evala "=ABS(C2:C4+D2:D4)"          # Scalar functions lift element-wise
```

Scalar functions lift over arrays as in Excel 365 (`=ABS(C2:C4)` is `{3;4;1}`,
`=SUMPRODUCT(--ISNUMBER(B2:B4))` counts), the same in `view --eval`, `eval`, `recalc` and `batch`
wherever the formula is an array context: SUMPRODUCT's arguments, FILTER's include, array (CSE and
dynamic-array) records, named formulas, conditional-format formulas, and `eval`/`evala` without a
cell.

#### Plain cells and implicit intersection

A plain formula cell — what `putf` and batch `putf` write — does not spill. Excel 365 opens it as a
legacy formula, and xl computes it the same way:
- **Value positions.** A multi-cell reference in a value position is implicitly intersected with
  the formula's row (a column) or column (a row), and is `#VALUE!` where it is not crossed. Value
  positions are operands, `&`, scalar arguments, criteria, the IF condition and the CHOOSE index.
  In row 3, `=ABS(C2:C4)` reads C3 (Excel shows `=ABS(@C2:C4)`), `=C2:C4*2` is `C3*2` and
  `=IF(C2:C4>0,"y","n")` tests C3.
- **Aggregates.** An aggregate's argument keeps a reference whole but evaluates an expression as a
  value. `=SUM(A1:A10)` sums the range, while `=SUM(A1:A10*B1:B10)` in row 5 is `A5*B5`.
  `SUM(IF(A1:A10>2,A1:A10,0))` sums the whole range when A5 > 2, because IF and CHOOSE return
  references, as OFFSET, INDIRECT and INDEX do; a name or a LET name bound to a reference keeps it
  too (`=LET(r,nmRef,SUM(r))` is `=SUM(nmRef)`), and `@` intersects any of them as the plain cell
  does.
- **Array math.** For array math in one cell, write SUMPRODUCT: `=SUMPRODUCT(A1:A10*B1:B10)`, with
  conditions as factors (`=SUMPRODUCT((A1:A10>2)*A1:A10)`) rather than IF, which Excel evaluates
  as legacy inside a plain SUMPRODUCT. Or store the formula as Excel 365 stores a typed one —
  `putf --array` (below): `putf --array C5 "=SUM(A1:A10*B1:B10)"` is the array sum in any row, and
  `putf --array A1 "=SORT(B1:B3)"` spills.
- **The `IMPLICIT_INTERSECTION` warning** (GH-714). An in-memory `putf` or batch `putf` whose plain
  cell evaluates differently from the same formula as an array formula says so — the cell, both
  values and the remedy: `Sheet1!C5: =SUM(A1:A10*B1:B10) is 25 as a plain cell (implicit
  intersection) but 385 as an array formula; use SUMPRODUCT, putf --array (batch "array": true), or
  an explicit @`. A formula that cannot spill as a plain cell (`=A1:A10*2`, `=SORT(B1:B3)`) names the
  array's shape. One warning per command lists the first ten cells, located at the first; it is
  informational and never gates (`--strict` exits 0 on it). Only a formula with an array source in
  a value position is evaluated twice — a multi-cell reference or name used as an operand or scalar
  argument, an array constant, an array function (SORT, SEQUENCE, INDEX…) — so a range a function
  takes whole (`=SUM($A$1:A1)`, `COUNTIF`, `VLOOKUP`'s table, `SUMPRODUCT`) costs nothing to check;
  at most the first 1000 such cells of a command are checked, and a warning from a longer drag says
  `(first 1000 of N cells checked)`; a sample that finds no divergence says so with the
  informational `INTERSECTION_SAMPLED` note, so silence is never a sampled "all clear". A failure
  to compute the check (an exhausted heap included) means no advisory: the write and its exit code
  stand. Streaming writes and `--dry-run` do not evaluate and stay
  silent; `put`, `fill` and `copy` do not check.
- **The `DYNAMIC_ARRAY_DOWNGRADED` warning** (GH-714). When the workbook's cell-metadata part
  (`xl/metadata.xml`, or wherever its relationship points) is not readable XML, xl cannot extend it
  without risking the indices other cells use: a `putf --array` (or batch `"array": true`) still
  writes, but the new anchor is saved without its `cm` marker, so Excel opens it as a legacy
  `{=…}` array, and the warning says so. The part is kept as it was. A relationship that names a
  part missing from the package is not a downgrade: xl writes the part at that target.

The rules, the lifted functions and the known divergences are in `docs/LIMITATIONS.md` ("Plain
cells are legacy formulas").

---

### `xl stats <range>`

Calculate statistics (count, sum, min, max, average, ...) for numeric values in a range. Supports `--stream` for large files. Whole-column (`AM:AM`, `B:D`) and whole-row (`3:3`) spans are accepted, bare or sheet-qualified, and folded in one pass (0.22.0).

```bash
xl -f data.xlsx -s Sheet1 stats B2:B10000
xl -f data.xlsx -s Sheet1 stats B:B                 # the whole column
xl -f huge.xlsx --stream stats A1:E100000
```

`--json`: `{sheet, range, count, sum, min, max, mean}` with every number an exact lexeme (never
rounded through a `Double`); the text form keeps its two-decimal rendering. A range holding no
numbers is a result, not a failure (0.22.0): `count: 0, sum: 0.00, min: n/a, max: n/a, mean: n/a`
(`null` for the three in JSON), exit 0, with a `NO_NUMERIC_VALUES` warning on stderr — or in the
envelope's `warnings[]` — naming the range.

---

### `xl filter --where <predicate> [options]`

Show rows of the used range matching a predicate. Read-only (no `-o`); phase 1 of GH-134 — predicate filtering only, no SQL-style SELECT/GROUP BY.

**Arguments**:
| Arg | Type | Required | Default | Description |
|-----|------|----------|---------|-------------|
| `--where` | string | Yes | — | Filter predicate (grammar below) |
| `--columns` | string | No | all used | Output columns, e.g. `A,C:E`. A column outside the used range is blank (`null` in JSON); a repeated column is a `USAGE` error |
| `--limit` | int | No | 50 | Max matching rows to display; `0` = no limit, as for `view` and `search` (0.22.0; earlier `0` showed none) |
| `--format` | string | No | markdown | `markdown`, `csv`, or `json` |
| `--header` | flag | No | false | First used row holds column names (excluded from matching) |

**Predicate grammar** (keywords case-insensitive; `NOT` > `AND` > `OR`, parens allowed):

| Form | Example |
|------|---------|
| Comparison (`=` `!=` `<>` `>` `>=` `<` `<=`) | `B > 100`, `A = 'Widget'`, `C = TRUE` |
| Wildcard match (`%` only) | `A LIKE 'Widget%'` |
| Inclusive range | `B BETWEEN 10 AND 100` |
| Set membership | `A IN ('x', 'y', 'z')` |
| Blank test | `A IS EMPTY`, `A IS NOT EMPTY` |

**Semantics**:
- Column refs are letters (`A`, `B`) or, with `--header`, header names from the first used row (case-insensitive; header names win over letters on collision)
- Numbers compare numerically, strings case-insensitively, booleans against `TRUE`/`FALSE`
- Type mismatch (e.g. text cell vs number literal) means the row doesn't match — never an error
- Formula cells compare by their cached value; `IS EMPTY` is true for missing cells, empty cells, and blank text

```bash
xl -f sales.xlsx -s Q1 filter --where "Revenue > 10000 AND Region = 'EMEA'" --header
xl -f data.xlsx -s Sheet1 filter --where "A LIKE 'Widget%'" --columns A,C:E --format csv
xl -f data.xlsx -s Sheet1 filter --where "B BETWEEN 10 AND 99" --format json
```

**Output**: matching rows keep their original row numbers, present whatever `--columns` selects. Markdown adds a `Row` column and a footer — `N row(s) matched.`, or `Matched N row(s); showing first M (--limit).` when clipped; CSV starts with a `row,<labels>` header line and, when clipped, raises a `TRUNCATED` warning on stderr (`warnings[]` under `--json`) so stdout stays parseable; JSON (0.22.0) is one document, `{"matched": N, "shown": M, "truncated": bool, "limit": n|null, "rows": [{"row": n, "cells": {<label>: <typed value>}}]}` — `limit` is `null` under `--limit 0` — where labels are header names with `--header`, letters otherwise (two selected columns under one header name share the key, which keeps the first's position and the last's value). Before 0.22.0 the JSON form was the bare `rows` array.

**Streaming**: `--stream` scans the used range incrementally, keeping only the matching rows
(since 0.21.0). The rows and cells are those the in-memory run renders over the same window; the
window is each source's own used range, which can differ for a file another producer wrote — see
**One projection, two sources** above. No date literals in predicates yet.

---

### `xl put <ref|range> <value...>`

Write value(s) to a cell or range.

**Modes**:
| Mode | Example | Behavior |
|------|---------|----------|
| Single | `put A1 100` | Write 100 to A1 |
| Fill | `put A1:A10 "TBD"` | Fill range with the same value |
| Batch | `put A1:C1 "X" "Y" "Z"` | One value per cell (row-major) |
| CSV split | `put A1:C1 "X,Y,Z" --csv` | Split one comma-separated value across the range |

**Type Inference**:
- Numbers and formatted numbers: `1000`, `$1,234.56`, `50%`
- ISO dates: `2024-01-15`
- Booleans: `true`, `false`
- Text: Everything else

Use `--no-detect` to preserve all positional values as text, including numbers and ISO date-like
strings.

**Column width** (#869): like typing into Excel, a number or date written with a non-General
format (`$1,234,567.89`, `45.5%`, `2024-01-15`) that is wider than its column widens that column to
fit, so the saved book does not open showing `#####`. A width set on purpose (`col --width`,
`autofit`, batch `colwidth`) and a hidden column are left alone, as are text (which spills into the
next cell instead) and General numbers, and a column is never narrowed. A width an earlier `put`
wrote is not set on purpose, so a wider value in a later command widens it again. `putf` and
`batch` `put`/`putf` do the same, measuring a formula by the value it computes. `--stream` writes
do not widen; run `autofit` on the result.

**Negative numbers**: use the `--value` flag (a leading `-` is parsed as a flag), or put the value
after `--`, which makes every following token data:
```bash
xl -f input.xlsx -s S1 -o output.xlsx put A1 --value "-500"
xl -f input.xlsx -s S1 -o output.xlsx put A1 -- -500
```

**Example**:
```bash
xl -f input.xlsx -s S1 -o output.xlsx put B5 1000000
```

---

### `xl putf <ref|range> <formula...>`

Write formula(s) to a cell or range with Excel-style dragging.

**Modes**:
| Mode | Example | Behavior |
|------|---------|----------|
| Single | `putf C1 "=A1+B1"` | One formula, one cell |
| Drag | `putf B2:B10 "=A2*1.1"` | Single formula + range: references shift per cell (`$` anchors pin) |
| Batch | `putf D1:D3 "=A1+B1" "=A2*B2" "=A3-B3"` | One formula per cell, applied as-is (no dragging) |
| Dynamic array | `putf --array A1 "=SORT(B1:B3)"` | One cell: an Excel 365 dynamic array anchored at the cell, spilling (GH-714) |

**Anchor modes** (`$` controls shifting when dragging): `$A$1` absolute, `$A1` column-absolute, `A$1` row-absolute, `A1` fully relative.

**Edge and whole-axis rules** (since 0.21.0, [#612](https://github.com/TJC-LP/xl/issues/612)): a whole-column reference (`$A:$A`, `E:E`) drags only along columns and a whole-row reference (`1:1`) only along rows, exactly as Excel; a reference the drag would carry off the grid — before row 1 / column A or past row 1048576 / column XFD — is written as `#REF!` (per reference: `=A1+B3` copied up one row is `=#REF!+B2`, `SUM(A1:A2)` becomes `SUM(#REF!)`), never a clamped or non-existent address.

**Examples**:
```bash
xl -f input.xlsx -s S1 -o output.xlsx putf C5 "=B5*1.1"
xl -f input.xlsx -s S1 -o output.xlsx putf C2:C10 "=SUM(\$B\$2:B2)"   # Running total
```

(The batch JSON `putf` op additionally accepts a `"from"` field to drag from an explicit source cell.)

**Dynamic arrays (`--array`, GH-714)**: a plain `putf` cell is a legacy formula — Excel 365 opens
`=SORT(B1:B3)` as `=@SORT(B1:B3)` (one value) and intersects `=SUM(A1:A10*B1:B10)` with the cell's
row. `--array` stores the formula as Excel 365 stores one typed into the cell: a dynamic-array
anchor (`<f t="array" ref="…">` plus the `cm` cell attribute and its `xl/metadata.xml` block) that
spills. The formula is evaluated as an array at `<ref>`: the anchor's `ref` is the spill extent,
cached at the array's top-left value, and the other cells of the extent hold the spilled values (a
scalar result is a 1×1 record). Dependents of the spill cells refresh in the same command;
`--no-recalc` suppresses that refresh but still evaluates the formula, which defines the extent.
`cell` and `view --formulas` show it without braces (`=SORT(B1:B3)`, as Excel 365 does) and JSON
carries `"formulaKind": "dynamicArray"`.

```bash
xl -f in.xlsx -s S1 -o out.xlsx putf --array A1 "=SORT(B1:B3)"           # Put dynamic array =SORT(B1:B3) at A1 (spills A1:A3)
xl -f in.xlsx -s S1 -o out.xlsx putf --array C5 "=SUM(A1:A10*B1:B10)"    # 1x1: the array sum, any row
echo '[{"op":"putf","ref":"A1","value":"=SORT(B1:B3)","array":true}]' | xl -f in.xlsx -o out.xlsx batch -
```

- **One cell, one formula**: `--array` over a range or with several formulas is `USAGE`; batch
  `"array": true` with `from`, `values` or a range `ref` is `BATCH_OP_INVALID` (`--dry-run` too).
- **A blocked spill is refused**, as `FORMULA_ERROR` naming the blockers, and nothing is written —
  Excel would show `#SPILL!`: a cell of the extent other than the anchor holding a value or formula
  (an empty string counts; a style-only cell does not), a merge, another array formula's range, a
  table, or the grid edge.
- **Re-authoring** a dynamic anchor clears its previous spill first, so a shrinking spill leaves no
  stale cells. A plain `put`, `putf`, `copy`, `fill` or contents `clear` over the anchor (batch
  included) clears its spill too, as Excel does. A write into a spill cell whose anchor stays is
  refused as `FORMULA_ERROR`, nothing written: Excel would keep the value and show `#SPILL!` at
  the anchor. The hint says to overwrite or clear the anchor first; in a batch, an earlier op's
  spill counts. A contents `clear` into such a spill is not refused: Excel keeps a spill's cells
  while its anchor stays, so xl leaves them as they were, clears the rest of the range and warns
  `SPILL_CELLS_SKIPPED`, naming the anchor and the ranges kept (`--styles` and `--comments` apply
  to spill cells as to any other). `sort` and
  `--stream` writes do not apply this rule yet. A spill of more than 1,048,576 cells (one full
  column, as many as SEQUENCE allows) is refused before anything is written. A later recalculation
  re-evaluates the anchor without re-spilling: the spill cells and the extent keep their authored
  values until Excel recalculates (#737). Excel does so on open for a book xl created (no
  `calcId`); a book Excel saved keeps its `calcPr`, so Excel may trust those values until F9.
- **A circular spill is not spilled**: a formula that reads its own anchor or a cell its spill
  would fill (`putf --array A1 "=A1:A3"`, or `=Sheet1!A1:A3` on Sheet1, in any case) is a
  circular reference in Excel, which shows 0 rather than spilling. xl writes it as an uncached 1×1
  record and says why (`uncached: it could not be evaluated (… circular reference …)`). Only
  static reads are checked: an `INDIRECT`/`OFFSET` that resolves into the spill is not seen.
- **Structural edits and fills**: deleting the row or column of an anchor removes its spill, as
  in Excel (the spill cells outside the deleted band are emptied, styles kept). A `fill` that
  copies a dynamic anchor whose last spill runs along the fill direction warns
  `FILLED_SPILLS_OVERLAP`: each copy is its own anchor one cell from the next, so in Excel their
  spills overlap and all but the last show `#SPILL!`; xl writes each copy's top-left value (#737).
- **In-memory only**: `--stream --array` is `UNSUPPORTED_IN_STREAM`, and a streamed batch op with
  `"array": true` is refused by index before anything is written (`x-streamRefusedFields` in
  `xl batch --schema`). A streamed `put`/`putf` over an existing anchor writes a plain cell and
  drops its `cm`, but leaves its spill cells as constants.
- Dynamic-array anchors read from Excel files keep their `cm` through every in-memory write; the
  metadata part is reused, extended (never renumbered, so images-in-cells metadata stays valid) or
  generated.

**Formula records (GH-430)**: legacy CSE array formulas (`{=...}`) and Data Table cells read from a file
survive all rewrites — `view --formulas` and `cell` render them braced (`{=SUM(A1:A3*10)}`,
`{=TABLE(A1,A2)}`) and JSON output carries an additive `"formulaKind": "array" | "dynamicArray" | "dataTable"`
field (dynamic arrays: GH-714 above).
An array record evaluates as an array (`recalc`, `view --eval`) and its anchor caches the array's
top-left element, Excel's anchor value; the record's other cells keep their cached constants.
`putf` rejects a top-level `TABLE(` expression: `TABLE(...)` is a data-table record's derived display
text, not a real function (Excel would show `#NAME?`); data-table *authoring* is tracked in GH-419.
Writing any value or formula onto a record cell replaces the record; `copy` of a data-table cell
pastes its cached constant (Excel's paste behavior). `copy`, `fill` and `sort` move a single-cell
array formula as one, re-anchored at its target: `{=SUM($A$1:$A$3*10)}` copied to D5, or filled down
B1:B5, is `{=...}` in every cell and computes the array value, as Excel pastes and fills it. A
multi-cell array anchor pastes a plain shifted formula, which evaluates as a legacy formula
(implicit intersection) and so can compute a different value from the anchor; the record's other
cells paste their cached constants.

---

### `xl style <range> [options]`

Apply styling to cells.

Styles **merge** with existing formatting by default; `--replace` overwrites.

**Arguments**:
| Arg | Type | Description |
|-----|------|-------------|
| `range` | string | Cell/range reference |
| `--bold` | flag | Bold text |
| `--italic` | flag | Italic text |
| `--underline` | flag | Underlined text |
| `--font-size` | double | Font size in points |
| `--font-name` | string | Font family (e.g., "Arial") |
| `--bg` | string | Background color (name, #hex, or rgb(r,g,b)) |
| `--fg` | string | Text color |
| `--align` | string | Horizontal alignment: left, center, right |
| `--valign` | string | Vertical alignment: top, middle, bottom |
| `--wrap` | flag | Enable text wrapping |
| `--format` | string | Number format: general, number, currency, percent, date, text |
| `--border` | string | Border style for all sides: none, thin, medium, thick |
| `--border-top` / `--border-right` / `--border-bottom` / `--border-left` | string | Per-side border style |
| `--border-color` | string | Border color (applies to all specified borders) |
| `--replace` | flag | Replace entire style instead of merging |

**Example**:
```bash
xl -f input.xlsx -s S1 -o output.xlsx style A1:D1 --bold --bg yellow --align center
```

A whole column (`C:C`, `C:E`) or a whole row (`5:5`, `5:9`) sets that column's or row's default
style, as Excel does when you format one, instead of writing a styled cell into every position:
cells already in it are restyled, and an empty cell whose look comes from a styled row crossing the
column (or a styled column crossing a newly styled row) is written so it keeps that look. Under
`--stream` a whole-column or whole-row range is refused.

```bash
xl -f input.xlsx -s S1 -o output.xlsx style C:C --format currency
```

---

### `xl row <n> [options]`

Set row properties (height, hide/show).

**Arguments**:
| Arg | Type | Required | Default | Description |
|-----|------|----------|---------|-------------|
| `n` | int | Yes | — | Row number (1-based) |
| `--height` | double | No | — | Row height in points |
| `--hide` | flag | No | false | Hide the row |
| `--show` | flag | No | false | Show (unhide) the row |

**Examples**:
```bash
xl -f input.xlsx -o output.xlsx row 5 --height 30
xl -f input.xlsx -o output.xlsx row 10 --hide
xl -f input.xlsx -o output.xlsx row 10 --show
```

---

### `xl col <letter> [options]`

Set column properties (width, hide/show, auto-fit).

**Arguments**:
| Arg | Type | Required | Default | Description |
|-----|------|----------|---------|-------------|
| `letter` | string | Yes | — | Column letter or range (e.g., "A", "AA", "A:F") |
| `--width` | double | No | — | Column width in character units (~8.43 default) |
| `--auto-fit` | flag | No | false | Auto-fit width based on cell content |
| `--hide` | flag | No | false | Hide the column |
| `--show` | flag | No | false | Show (unhide) the column |

**Behavior**:
- `--auto-fit` calculates optimal width based on longest cell content in the column
- Adds 2 characters of padding to the calculated width
- Minimum width is 8.43 (Excel default)
- If both `--width` and `--auto-fit` are specified, `--auto-fit` takes precedence

**Examples**:
```bash
# Set explicit width
xl -f input.xlsx -o output.xlsx col B --width 20

# Auto-fit column width based on content
xl -f input.xlsx -o output.xlsx col A --auto-fit

# Hide/show columns
xl -f input.xlsx -o output.xlsx col C --hide
xl -f input.xlsx -o output.xlsx col C --show
```

---

### `xl clear <range>`

Clear cell contents, styles, or comments from a range.

**Arguments**:
| Arg | Type | Required | Default | Description |
|-----|------|----------|---------|-------------|
| `range` | string | Yes | — | Cell or range reference (e.g., "A1", "A1:D10") |
| `--all` | flag | No | false | Clear contents, styles, and comments |
| `--styles` | flag | No | false | Clear styles only (reset to default) |
| `--comments` | flag | No | false | Clear comments only |

**Behavior**:
- **Default** (no flags): Clears cell contents only, like Excel's Clear Contents: values,
  formulas and hyperlinks go, while number formats, fonts, fills, borders and merges stay (GH-886)
- **`--all`**: Clears everything (contents, styles, comments), removes the cells, and unmerges
  any merged region that overlaps the range
- **`--styles`**: Clears formatting but keeps contents and comments; like Excel's Clear Formats,
  it also unmerges any merged region that overlaps the range and resets that whole region's
  formatting (GH-894)
- **`--comments`**: Clears comments but keeps contents and styles
- Flags can be combined: `--styles --comments` clears both
- Only `--all` and `--styles` unmerge; use `unmerge` to unmerge without clearing
- Dynamic arrays (GH-714): clearing an anchor clears its whole spill; the cells of a spill whose
  anchor lies outside the range keep their values, as in Excel, while the rest of the range is
  cleared, with a `SPILL_CELLS_SKIPPED` warning naming the anchor and the ranges kept

**Examples**:
```bash
# Clear contents (default)
xl -f input.xlsx -o output.xlsx clear A1:D10

# Clear everything
xl -f input.xlsx -o output.xlsx clear A1:D10 --all

# Clear styles only (keep data)
xl -f input.xlsx -o output.xlsx clear A1:D10 --styles

# Clear comments only
xl -f input.xlsx -o output.xlsx clear B5 --comments

# Clear styles and comments, keep contents
xl -f input.xlsx -o output.xlsx clear A1:D10 --styles --comments
```

---

### `xl fill <source> <target> [--right]`

Fill cells with source value/formula (Excel Ctrl+D/Ctrl+R equivalent).

**Arguments**:
| Arg | Type | Required | Default | Description |
|-----|------|----------|---------|-------------|
| `source` | string | Yes | — | Source cell or range (e.g., "A1", "A1:C1") |
| `target` | string | Yes | — | Target range to fill (e.g., "A1:A10", "A1:C10") |
| `--right` | flag | No | false | Fill rightward instead of downward |

**Behavior**:
- **Fill Down** (default): Source row(s) are repeated down through target range
  - Columns must match between source and target
  - Example: `fill A1 A1:A10` copies A1 to A2:A10
  - Example: `fill A1:C1 A1:C10` copies row 1 to rows 2-10
- **Fill Right** (`--right`): Source column(s) are repeated right through target range
  - Rows must match between source and target
  - Example: `fill A1 A1:E1 --right` copies A1 to B1:E1
  - Example: `fill A1:A5 A1:E5 --right` copies column A to columns B-E
- Formulas are shifted using Excel anchor rules (`$` anchors are preserved)

**Examples**:
```bash
# Fill value down a column (Ctrl+D equivalent)
xl -f input.xlsx -o output.xlsx fill A1 A1:A100

# Fill multiple columns down together
xl -f input.xlsx -o output.xlsx fill A1:E1 A1:E100

# Fill value right across a row (Ctrl+R equivalent)
xl -f input.xlsx -o output.xlsx fill A1 A1:J1 --right

# Fill multiple rows right together
xl -f input.xlsx -o output.xlsx fill A1:A5 A1:J5 --right

# Formula shifting example: =A1*2 in B1 fills to =A2*2, =A3*2, etc.
xl -f input.xlsx -o output.xlsx fill B1 B1:B10
```

---

### `xl autofit [--columns A:F]`

Auto-fit column widths based on content (defaults to all used columns). A column is fitted to what
it displays: a formula cell counts by its value (an uncached formula in the fitted columns is
evaluated first, so an `autofit` after a `putf` in the same batch sizes to the value, never to the
formula text — #613).

```bash
xl -f input.xlsx -s S1 -o output.xlsx autofit
xl -f input.xlsx -s S1 -o output.xlsx autofit --columns A:F
```

---

### `xl copy <source> <target> [--values-only]`

Copy a range to another location with Excel-style formula adjustment (`$` anchors preserved). `--values-only` copies values without adjusting formulas. The target is a single cell (expanded to the source's size) or a range; either side may be sheet-qualified.

```bash
xl -f input.xlsx -s S1 -o output.xlsx copy A1:C10 E1
xl -f input.xlsx -s S1 -o output.xlsx copy A1:C10 E1 --values-only
xl -f input.xlsx -o output.xlsx copy "Data!A1:C10" "Summary!A1"       # across sheets
```

Batch twin: `{"op": "copy", "source": "A1:C10", "target": "E1", "valuesOnly": false}` (`values-only` is an accepted spelling).

---

### `xl sort <range> --by <col> [options]`

Sort rows in a range by one or more columns.

**Arguments**:
| Arg | Type | Required | Description |
|-----|------|----------|-------------|
| `range` | string | Yes | Range to sort |
| `--by`, `-b` | string | Yes | Primary sort column |
| `--then-by` | string | No | Secondary sort column(s) (repeatable) |
| `--desc` | flag | No | Sort descending (default: ascending) |
| `--numeric` | flag | No | Force numeric comparison ("10" > "9") |
| `--header` | flag | No | First row is header (exclude from sort) |

**Behavior**: empty cells sort last; formulas sort by cached value; rows move together.

```bash
xl -f f.xlsx -s S1 -o o.xlsx sort A1:D100 --by B --desc --numeric
xl -f f.xlsx -s S1 -o o.xlsx sort A1:D100 --by B --then-by C --header
```

---

### `xl merge <range>` / `xl unmerge <range>`

Merge or unmerge cells in a range.

```bash
xl -f input.xlsx -s S1 -o output.xlsx merge A1:D1
xl -f input.xlsx -s S1 -o output.xlsx unmerge A1:D1
```

---

### `xl comment <ref> <text> [--author name]` / `xl remove-comment <ref>`

Add or remove a cell comment.

```bash
xl -f input.xlsx -s S1 -o output.xlsx comment A1 "Verify this figure" --author "Analyst"
xl -f input.xlsx -s S1 -o output.xlsx remove-comment A1
```

---

### `xl freeze <ref>` / `xl unfreeze`

Freeze panes at a cell reference (rows above and columns to the left are locked), or remove them.

```bash
xl -f input.xlsx -s S1 -o output.xlsx freeze B2    # Freeze row 1 + column A
xl -f input.xlsx -s S1 -o output.xlsx unfreeze
```

---

### Appearance & print setup: `sheet-view`, `tab-color`, `page-setup`, `header-footer`

The "deliverable finish" commands (GH-358). Each merges into the sheet's current settings:
unspecified options are preserved. All require `-o` (or `-i`).

```bash
# Gridlines off + 85% zoom
xl -f in.xlsx -s Model -o out.xlsx sheet-view --gridlines off --zoom 85

# Tab colors: named, #hex, rgb(r,g,b), or theme:<slot>[:<tint>]
xl -f in.xlsx -s Model -o out.xlsx tab-color "#1F4E79"
xl -f in.xlsx -s Model -o out.xlsx tab-color theme:accent2:0.25
xl -f in.xlsb -s Model -o out.xlsb tab-color theme:followedhyperlink
xl -f in.xlsx -s Model -o out.xlsx tab-color --clear     # clears a modeled color only

# Landscape, fit to one page wide and tall
xl -f in.xlsx -s Model -o out.xlsx page-setup --orientation landscape \
   --fit-to-width 1 --fit-to-height 1

# Confidential footer (&L/&C/&R sections; &P page, &N total, &D date, &F file, &A sheet)
xl -f in.xlsx -s Model -o out.xlsx header-footer \
   --odd-footer "&LProprietary & Confidential&RPage &P of &N"
```

**Options**:

| Command | Options |
|---------|---------|
| `sheet-view` | `--gridlines on\|off`, `--zoom <10-400>`, `--tab-selected on\|off` |
| `tab-color` | `<color>` or `--clear` |
| `page-setup` | `--orientation portrait\|landscape`, `--scale <10-400>`, `--fit-to-width <n>`, `--fit-to-height <n>`, `--fit-to-page on\|off` |
| `header-footer` | `--odd-header/--odd-footer`, `--even-header/--even-footer`, `--first-header/--first-footer`, `--different-odd-even`, `--different-first` |

**Notes**:
- Validation is up-front with clean errors (zoom/scale 10-400, orientation values, fit counts >= 1).
- `tab-color --clear` removes the *modeled* color; a tab color already present in the source file's
  XML is preserved on write (preserve-if-None semantics) and cannot be stripped by the CLI.
- `page-setup --fit-to-page` is tri-state: omitted derives the sheetPr `fitToPage` flag from
  `--fit-to-width`/`--fit-to-height` and preserves whatever the source carries; `on` forces the
  flag; `off` actively strips a preserved flag.
- Even-page text sets `different-odd-even` automatically, first-page text sets `different-first`
  (Excel ignores the text while the corresponding flag is off).
- Each command has a batch-op twin (`sheet-view`, `tab-color`, `page-setup`, `header-footer`) —
  the full deliverable finish is one batch file:

```bash
cat > finish.json <<'EOF'
[
  {"op": "sheet-view", "gridlines": false, "zoom": 85},
  {"op": "tab-color", "color": "#1F4E79"},
  {"op": "page-setup", "orientation": "landscape", "fitToWidth": 1, "fitToHeight": 1},
  {"op": "header-footer", "oddFooter": "&LProprietary & Confidential&RPage &P of &N"}
]
EOF
xl -f in.xlsx -s Model -o out.xlsx batch finish.json
```

---

### `xl cf add --range <range> --rule <dsl>` / `xl cf list`

Author conditional formatting (GH-324). `cf add` appends one rule to a range (requires `-o`);
`cf list` shows the sheet's rules (read-only). Priorities are auto-assigned in add order
(lower priority wins in Excel) — the CLI never hand-stamps them. `view --format html|svg|png|…`
paints the rules ([conditional formatting](#xl-view-range), #497).

**Rule DSL** (`--rule`):

| Family | Syntax | Example |
|--------|--------|---------|
| Cell value | `cellIs:<op>:<value>` | `cellIs:greaterThan:100` (ops: `lessThan`/`lt`, `lessThanOrEqual`/`lte`, `equal`/`eq`, `notEqual`/`ne`, `greaterThanOrEqual`/`gte`, `greaterThan`/`gt`) |
| Range | `between:<lo>:<hi>`, `notBetween:<lo>:<hi>` | `between:10:100` |
| Formula | `expression:<formula>` | `expression:MOD(ROW(),2)=0` (formula may contain `:`) |
| Color scale | `colorScale:<c1>:<c2>[:<c3>]` | `colorScale:red:white:green` (3-point mid at 50th percentile) |
| Data bar | `dataBar:<color>` | `dataBar:#638EC6` |
| Top/bottom N | `top10:<n>[:percent]`, `bottom10:<n>[:percent]` | `top10:5:percent` |
| Text match | `text:<op>:<s>` | `text:contains:overdue` (ops: `contains`, `notContains`, `beginsWith`, `endsWith`; `<s>` may contain `:`) |

**Format flags** (highlight rules — `cellIs`, `between`, `notBetween`, `expression`, `top10`,
`bottom10`, `text` — require at least one; `colorScale`/`dataBar` carry inline colors and reject
them): `--bold`, `--italic`, `--underline`, `--strike`, `--bg <color>`, `--fg <color>`.
Flag colors accept the full color syntax including `theme:accent1[:tint]`; color tokens *inside*
`colorScale:`/`dataBar:` rule strings accept named/`#hex`/`rgb(r,g,b)` only (the `:` separator
conflicts with theme syntax).

```bash
# Red highlight for values over 100
xl -f f.xlsx -s S1 -o o.xlsx cf add --range A1:A10 \
   --rule 'cellIs:greaterThan:100' --bold --bg '#FFC7CE' --fg '#9C0006'

# 3-point color scale, then inspect
xl -f f.xlsx -s S1 -o o.xlsx cf add --range B2:B20 --rule 'colorScale:red:white:green'
xl -f o.xlsx -s S1 cf list
```

**Batch op** `cf` mirrors the command:

```json
{"op": "cf", "range": "A1:A10", "rule": "cellIs:greaterThan:100", "bold": true, "bg": "#FFC7CE"}
```

---

### `xl chart add --type <t> --data <range> --at <ref> [options]`

Add a typed chart built from sheet data ranges. Supported types: `column`, `bar` (horizontal),
`line`, `pie`.

```bash
# Column chart: one series per data column, categories down column A
xl -f in.xlsx -s Data -o out.xlsx chart add --type column \
   --data B2:D10 --categories A2:A10 --series-names "Q1,Q2,Q3" \
   --title "Revenue" --at F2:K15

# Stacked horizontal bars, no legend, single-cell placement (default ~5.6x2.8cm size)
xl -f in.xlsx -s Data -o out.xlsx chart add --type bar --grouping stacked \
   --data B2:D10 --legend none --at F2

# Pie over one series
xl -f in.xlsx -s Data -o out.xlsx chart add --type pie \
   --data B2:B6 --categories A2:A6 --at E2:J12
```

| Flag | Description |
|------|-------------|
| `--type, -t` | `column`, `bar`, `line`, `pie` (required) |
| `--grouping` | `clustered` (default), `stacked`, `percent-stacked` — column/bar only |
| `--data` | Values range; qualified refs (`Data!B2:D10`) accepted (required) |
| `--categories` | Categories vector (one row or one column) |
| `--series-names` | Comma-separated literal names, applied positionally |
| `--series-colors` | Comma-separated colors (`#307FE2,#005670`), applied positionally; unset series cycle the theme accents. Pie: colors map per **slice** (`c:dPt`), slices past the list continue the accent cycle |
| `--title` | Chart title |
| `--legend` | `right` (default), `left`, `top`, `bottom`, `top-right`, `none` |
| `--at` | Placement: a range (chart stretches over it) or a single cell (required) |

**Series split** (deterministic): orientation follows the categories vector — column categories
(`A2:A10`) make one series per data **column**, row categories (`B1:D1`) one per data **row**,
absent categories default to per-column. A dimension mismatch between categories and data is an
error, never a guess. Pie charts require exactly one series.

---

### `xl add-image <image-file> --at <ref> [--size WxH]`

Embed an image. PNG/JPEG/GIF/BMP get natural-size sniffing for a single-cell `--at`; TIFF/EMF/WMF
need an explicit `--size`. A range `--at` stretches the image over the range.

```bash
xl -f in.xlsx -s S1 -o out.xlsx add-image logo.png --at B2               # natural size
xl -f in.xlsx -s S1 -o out.xlsx add-image logo.png --at B2 --size 320x240
xl -f in.xlsx -s S1 -o out.xlsx add-image banner.jpeg --at A1:F4         # stretch over range
```

---

### `xl import <csv-file> [start-ref] [options]`

Import CSV data with automatic type detection (numbers, booleans, ISO dates).

**Arguments**:
| Arg | Type | Required | Default | Description |
|-----|------|----------|---------|-------------|
| `csv-file` | string | Yes | — | CSV file path |
| `start-ref` | string | No | A1 | Cell where import starts |
| `--delimiter` | char | No | `,` | Field separator |
| `--encoding` | string | No | UTF-8 | Input encoding |
| `--skip-header` | flag | No | false | Skip first row (do not import) |
| `--new-sheet` | string | No | — | Create new sheet for imported data |
| `--no-type-inference` | flag | No | false | Treat all values as text |

```bash
xl -f f.xlsx -s S1 -o o.xlsx import data.csv A1 --delimiter ";" --skip-header
xl -f f.xlsx -o o.xlsx import data.csv --new-sheet "Imported"
```

**Limitations**: entire CSV is loaded into memory (recommended <50k rows); dates must be ISO 8601 (`YYYY-MM-DD`).

**Type inference is per column**: `import` samples the first 10 data rows and types a column Number, Boolean or Date when 80% of its non-blank samples parse as one (plain numbers, `true`/`false`, ISO dates — no currency or percent), else Text; a value that fails its column's type stays text (`true` in a numeric column is the text `true`). `--stream` changes only the writer, never the model. `import-md` and batch `put` instead detect each value on its own, currency and percent included, so the same data can type differently through `import` and `import-md`.

---

### `xl import-md <md-file|-> [--start ref] [options]`

Import a GFM (GitHub Flavored Markdown) pipe table with smart type detection. Use `-` to read from stdin — handy for LLM agents that generate tables inline.

**Arguments**:
| Arg | Type | Required | Default | Description |
|-----|------|----------|---------|-------------|
| `md-file` | string | Yes | — | Markdown file path, or `-` for stdin |
| `--start` | string | No | A1 | Top-left cell for the imported table |
| `--skip-header` | flag | No | false | Skip the table's header row (do not import) |
| `--new-sheet` | string | No | — | Create new sheet for imported data |
| `--no-type-inference` | flag | No | false | Treat all values as text |

```bash
xl -f f.xlsx -s S1 -o o.xlsx import-md table.md --start B2
xl -f f.xlsx -o o.xlsx import-md table.md --new-sheet "Data"
printf '| A | B |\n|---|---|\n| 1 | 2 |\n' | xl -f f.xlsx -s S1 -o o.xlsx import-md -
```

**Table format** (GFM): header row, delimiter row (`|---|---|`), body rows. The first table found in the input is imported (preamble prose is skipped); the table ends at the first blank line. Outer pipes are optional, `\|` inside a cell is a literal pipe, and cell whitespace is trimmed. Body rows are padded/truncated to the delimiter row's column count.

**Type detection** (per cell, same smart detection as batch `put`): currency `$1,234.56` → Number + Currency format, percent `45.5%` → `0.455` + Percent format, ISO dates `2025-01-15` → date-formatted cell, plain numbers and `true`/`false` → typed values, everything else → text. Opt out with `--no-type-inference`.

**Alignment**: GFM markers map to cell horizontal alignment — `:---` left, `:---:` center, `---:` right (no marker leaves alignment unset).

**Limitations**: input is read as UTF-8 and parsed in memory; one table per import (first wins).

---

### Sheet management: `add-sheet`, `remove-sheet`, `rename-sheet`, `move-sheet`, `copy-sheet`

```bash
xl -f f.xlsx -o o.xlsx add-sheet Summary --after Sheet1      # or --before <name>
xl -f f.xlsx -o o.xlsx remove-sheet Scratch
xl -f f.xlsx -o o.xlsx rename-sheet "Old Name" "New Name"
xl -f f.xlsx -o o.xlsx move-sheet Summary --to 0             # or --after/--before <name>
xl -f f.xlsx -o o.xlsx copy-sheet Template "Q2 Report"
```

`rename-sheet` rewrites every reference to the old name (formulas on every sheet, defined names,
conditional formats, data validations). A dependent that mentions the sheet but cannot be parsed
refuses the whole rename before anything is written: `FORMULA_ERROR` (exit 3) with `location`
naming the cell (`sheet` and `ref`) — or the sheet alone for a conditional format or data
validation — the parser's own diagnostic in the message and a hint to fix or replace that formula
first. A sheet argument matches as `-s` does, ignoring case (`remove-sheet scratch` removes
`Scratch`, #752). An unknown sheet on any of these verbs is `SHEET_NOT_FOUND`, a name Excel would
reject `INVALID_SHEET_NAME`, and a `move-sheet` without `--to`/`--after`/`--before` is `USAGE`
(exit 2).

---

### Structural editing: `insert-rows`, `delete-rows`, `insert-cols`, `delete-cols`

Insert or delete rows/columns with full formula-reference rewriting: references at or past the cut shift, straddling ranges shrink, and references to deleted cells become `#REF!`. Cross-sheet references to the edited sheet are rewritten too.

**Arguments**: position (`<at-row>` 1-based, or `<at-col>` letter) and optional `<count>` (default 1). Column commands also accept an inclusive range (`C:E`), which overrides the count.

```bash
xl -f f.xlsx -s S1 -o o.xlsx insert-rows 5 2     # Insert 2 rows at row 5
xl -f f.xlsx -s S1 -o o.xlsx delete-rows 5       # Delete row 5
xl -f f.xlsx -s S1 -o o.xlsx insert-cols B 3     # Insert 3 columns at B
xl -f f.xlsx -s S1 -o o.xlsx delete-cols C:E     # Delete columns C through E
```

Example formula rewriting: deleting row 2 turns `=A1+A3` into `=A1+A2`; `=SUM(A1:A4)` shrinks to `=SUM(A1:A3)`; a direct reference to a deleted cell becomes `#REF!`.

---

### `xl batch <file|->`

Apply multiple operations atomically from JSON input.

**Arguments**:
| Arg | Type | Required | Description |
|-----|------|----------|-------------|
| `file` | string | No (default `-`) | JSON file path or `-` for stdin |
| `--dry-run` | flag | No | Validate JSON and show a summary without writing (works without `-f`/`-o`); a `putf` formula the parser rejects fails here too (`BATCH_OP_INVALID`, exit 2, the verb's caret diagnostic) |
| `--schema` | flag | No | Print the document's JSON Schema (draft 2020-12) and exit — every op, field, alias and example; works without `-f`/`-o` |

**The document**: a JSON array of operations, applied in order, atomically — nothing is written
unless every op applies:

```json
[
  {"op": "put", "ref": "A1", "value": "Hello"},
  {"op": "putf", "ref": "B1", "value": "=A1*2"},
  {"op": "style", "range": "A1:B1", "bold": true},
  {"op": "merge", "range": "A1:D1"},
  {"op": "colwidth", "col": "A", "width": 15.5},
  {"op": "rowheight", "row": 1, "height": 30},
  {"op": "comment", "ref": "A1", "text": "Revenue figure", "author": "Analyst"},
  {"op": "autofit", "columns": "A:D"},
  {"op": "add-sheet", "name": "Summary", "after": "Sheet1"},
  {"op": "put", "sheet": "Summary", "ref": "A1", "value": "Total"}
]
```

**Supported operations**: the op table is generated from the registry that also parses the
document — **[`generated/batch-ops.md`](generated/batch-ops.md)** lists every op with its
fields, types, required flags, aliases, example, streamability and CLI twin, and
`xl batch --schema` prints the same as a JSON Schema. An unknown `op` is `BATCH_OP_UNKNOWN`
(exit 2) with a `did you mean`; an op that fails to apply is `BATCH_OP_FAILED` with
`location.opIndex` (1-based) and the op's `sheet` — or, when the cause names a cell (a
`rename-sheet` that cannot rewrite `Summary!I23`), that cell's `sheet` and `ref` — plus the cause's
own `hint`.

**Rules every op follows**:

- **The `sheet` key.** Every op except `add-sheet`/`rename-sheet`/`define-name`/`remove-name`
  accepts `"sheet"`: the sheet for its unqualified refs (a name's `scope` is its own key, the
  verb's `-s`). THE sheet rule applies per op — a sheet-qualified ref
  (`"Summary!A1"`) wins, then the op's `sheet`, then `-s`/`--sheet`, then the only sheet of a
  single-sheet book, else `SHEET_REQUIRED`. A `rename-sheet` of the batch's default sheet
  retargets the ops that follow it.
- **Property names** are accepted in camelCase or kebab-case (`fitToWidth` / `fit-to-width`),
  and a few properties have aliases honoured silently: `format` ↔ `numFormat`, `from` ↔ `anchor`,
  `target` ↔ `url`, `align` ↔ `halign`, `value` ↔ `formula` (on `putf`). An unknown property is an
  `UNKNOWN_PROPERTY` warning (stderr in text mode, `warnings[]` under `--json`), never an error.
- **`format` on `put`/`putf` is explicit** and REPLACES the cell's number format, whatever it was
  ([#560](https://github.com/TJC-LP/xl/issues/560)). A format *detected* from a string value
  (currency, percent, ISO date) is only a hint: it applies when the cell's format is General and
  leaves an existing format alone.
- **`rename-sheet` rewrites references**: every formula, defined name, conditional-formatting
  rule and chart series that named the old sheet now names the new one, on every sheet.
- **Defined-name edits recalculate their readers**: `define-name` and `remove-name` refresh
  affected formula caches, including aliases, named ranges, local scope and cross-sheet
  dependents. Unrelated caches are preserved; `--no-recalc` keeps the pre-edit caches. A reader
  that cannot be evaluated after the name change is reported and left uncached. The verbs
  `name add` / `name rm` write through the same tail. A `scope` names the sheet exactly as
  spelled, like `-s` and every op's `sheet` key.
- **Under `--stream`** the streamable ops (see the table) are applied with identical semantics —
  `style` merges, `format` replaces, a `put` with both `value` and `values` is refused — and an
  op's `sheet` or a qualified ref may name the streamed worksheet; any other op, or one whose
  resolved sheet differs from the streamed worksheet, is refused **by index before any byte is
  written** (`UNSUPPORTED_IN_STREAM`, exit 2), and one that fails to apply is `BATCH_OP_FAILED`
  with its 1-based index, as in memory. Streaming never recalculates.
- **Streamed merges** fail with `BATCH_OP_FAILED` (exit 3) if clearing a value could leave
  a stale formula cache. The check follows references across sheets, through uncached formulas
  and through formulas written by the batch. Large dependency indexes use temporary disk.
  Drop `--stream` to refresh the affected caches. Use `--no-recalc` only to keep the saved
  results even when they may be stale.

**Native JSON Types** (recommended):

```json
// Numbers are stored as numeric values (not text)
{"op": "put", "ref": "A1", "value": 99.0}

// Booleans
{"op": "put", "ref": "A2", "value": true}

// With explicit format
{"op": "put", "ref": "A3", "value": 99.0, "format": "currency"}
{"op": "put", "ref": "A4", "value": 0.594, "format": "percent"}
```

**Format Options**:

| Format Name | Description | Example Output |
|-------------|-------------|----------------|
| `general` | Default format | `1234.5` |
| `integer` | Whole numbers | `1235` |
| `decimal` | Two decimal places | `1234.50` |
| `currency` | Currency with symbol | `$1,234.50` |
| `percent` | Percentage | `59%` |
| `percent_decimal` | Percentage with decimals | `59.4%` |
| `date` | Date format | `11/10/25` |
| `datetime` | Date and time | `11/10/25 14:30` |
| `time` | Time only | `14:30:00` |
| `text` | Text format | `1234.5` |
| *custom* | Any Excel format code | See below |

**Custom Format Codes**:

```json
// MOIC/Multiple format (3.5x)
{"op": "put", "ref": "A1", "value": 3.5, "format": "0.0x"}

// Accounting format with negatives in parentheses
{"op": "put", "ref": "A2", "value": -1234, "format": "$#,##0;($#,##0)"}

// Basis points
{"op": "put", "ref": "A3", "value": 50, "format": "0 \"bps\""}

// Custom date format
{"op": "put", "ref": "A4", "value": "2025-11-10", "format": "yyyy-mm-dd"}

// Quoted-literal / semicolon-only codes are codes too (the 1/0 toggle-flag idiom)
{"op": "put", "ref": "A5", "value": 1, "format": "\"Yes \";;\"No \""}
```

**Unrecognized format strings** (GH-475): a string that is neither a known name nor Excel
format-code-shaped is a typo far more often than a code.
- On the put/putf `format` hint it is **ignored, with a `FORMAT_HINT_IGNORED` warning** (stderr in
  text mode, `warnings[]` under `--json`) naming the string and listing the known names
  (`format: "curency"` → warning, cell stays General).
- On the `style` op's `numFormat` it is still **applied as a custom code** (Excel, not xl, is the
  authority on codes) but warns the same way.

The `--stream` batch path applies exactly the same table, including custom codes — it used to know
only six names and dropped everything else in silence.

**Smart String Detection** (enabled by default):

Strings are automatically detected and formatted:

```json
// Currency detected from $ prefix
{"op": "put", "ref": "A1", "value": "$99.00"}  // → Number(99.0), Currency

// Percent detected from % suffix
{"op": "put", "ref": "A2", "value": "59.4%"}   // → Number(0.594), Percent

// ISO date detected
{"op": "put", "ref": "A3", "value": "2025-11-10"}  // → DateTime, Date format

// Plain text (no detection pattern)
{"op": "put", "ref": "A4", "value": "Hello"}       // → Text
```

**Disable Detection**: Set `"detect": false` to treat strings as plain text:

```json
{"op": "put", "ref": "A1", "value": "$99.00", "detect": false}  // → Text "$99.00"
{"op": "put", "ref": "A2", "value": "59.4%", "detect": false}   // → Text "59.4%"
```

**Formula Dragging** (putf with range):

```json
// Single formula dragged across range (uses Excel $ anchoring)
{"op": "putf", "ref": "B2:B10", "value": "=SUM($A$1:A2)", "from": "B2"}

// Explicit formulas for each cell (no dragging)
{"op": "putf", "ref": "B2:B4", "values": ["=A2*2", "=A3*2", "=A4*2"]}
```

**Formula Number Formats** (`putf` with `format`, parity with `put`):

The `format` field accepts the same named formats and custom codes as `put` and
applies the number format to the formula cell(s) — no second `style` pass needed.
Works with all three variants (single, dragging, explicit `values`):

```json
{"op": "putf", "ref": "C1", "value": "=A1*2", "format": "#,##0.0"}
{"op": "putf", "ref": "B2:B10", "value": "=A2/A$1", "from": "B2", "format": "percent"}
{"op": "putf", "ref": "D1:D2", "values": ["=SUM(A:A)", "=SUM(B:B)"], "format": "currency"}
```

**Style Options**:

| Option | Type | Description |
|--------|------|-------------|
| `bold` | boolean | Bold text |
| `italic` | boolean | Italic text |
| `underline` | boolean | Underlined text |
| `bg` | string | Background color (hex: `#FF0000`) |
| `fg` | string | Font color (hex: `#0000FF`) |
| `fontSize` | number | Font size in points |
| `fontName` | string | Font family name |
| `align` | string | Horizontal alignment: `left`, `center`, `right`, `justify` |
| `valign` | string | Vertical alignment: `top`, `middle`, `bottom` |
| `wrap` | boolean | Enable text wrapping |
| `numFormat` | string | Number format (see Format Options above) |
| `border` | string | All borders: `none`, `thin`, `medium`, `thick` |
| `borderTop` | string | Top border style |
| `borderRight` | string | Right border style |
| `borderBottom` | string | Bottom border style |
| `borderLeft` | string | Left border style |
| `borderColor` | string | Border color (hex) |
| `replace` | boolean | Replace style instead of merge (default: false) |

**Note**: `align` is the canonical horizontal-alignment key (`halign` is accepted as its alias);
`numFormat` and `format` are aliases on `style` too. Unknown properties are ignored with an
`UNKNOWN_PROPERTY` warning. The complete, generated field list is
[`generated/batch-ops.md`](generated/batch-ops.md#style).

**Examples**:

```bash
# From file
xl -f input.xlsx -o output.xlsx batch operations.json

# From stdin (pipe)
echo '[{"op": "put", "ref": "A1", "value": 100, "format": "currency"}]' | \
  xl -f input.xlsx -s Sheet1 -o output.xlsx batch -

# Complex workflow
cat <<'EOF' | xl -f input.xlsx -s Sheet1 -o output.xlsx batch -
[
  {"op": "put", "ref": "A1", "value": "Revenue", "format": "text"},
  {"op": "put", "ref": "B1", "value": 1000000, "format": "currency"},
  {"op": "style", "range": "A1:B1", "bold": true, "bg": "#FFFF00"},
  {"op": "merge", "range": "A1:B1"},
  {"op": "colwidth", "col": "A", "width": 20}
]
EOF
```

#### Common Gotchas

| Scenario | Behavior | Workaround |
|----------|----------|------------|
| Leading zeros: `"00123"` | Smart detection converts to number `123` | Use `"detect": false` to preserve as text |
| Mixed patterns: `"50 (50%)"` | First pattern wins (treated as text) | Use explicit `"format"` field |
| `values` array length mismatch | Error raised if array length ≠ range cell count | Ensure exact match |
| Percent as decimal | `"59.4%"` stored as `0.594` | Excel displays correctly with percent format |
| Invalid custom formats | Accepted but may render incorrectly in Excel | Test format codes in Excel first |
| `--stream` mode | Supports formula dragging but not formula evaluation | Use non-streaming for `--eval` |

---

### `xl diff -g <file2> [--format markdown|json] [--formulas-only] [--cells-only]`

Compare two workbooks and report differences. The first file comes from the global `-f`, the second from `-g/--file2`. Optional global `-s/--sheet` restricts the comparison to one sheet.

**Arguments**:
| Arg | Type | Required | Default | Description |
|-----|------|----------|---------|-------------|
| `-g, --file2` | path | Yes | — | Second file to compare against |
| `--format` | string | No | markdown | `markdown` (human) or `json` (stable schema) |
| `--formulas-only` | flag | No | false | Compare formula cells by text alone, ignoring cached values (the rule before 0.22.0) |
| `--cells-only` | flag | No | false | Compare cells, merges, comments and hyperlinks only: skip rows, columns, sheet properties, conditional formats, data validations, sheet order and defined names (the scope before sheet structure was compared) |

**Exit codes**: `0` identical, `1` differences found, `3` error (unreadable file, sheet filter
matching neither workbook, ...) — the error goes to stderr with a `code:` line (see
[Errors, warnings and exit codes](#errors-warnings-and-exit-codes)). Identical means every
compared category is empty: a structure-only difference (a row height, a hidden column, a moved
freeze pane, a retargeted name) is a difference and exits `1`; `--cells-only` restores exit `0`
for it.

**What is compared** (per sheet, refs in A1, row-major order):
- **Changed cells** — value, formula text, cached formula value and resolved style (`styleChanged` boolean), each change tagged with its `kind`: `value` (a constant changed), `formula` (the text or record kind changed, or a constant became a formula), `cache` (same formula, a cached value that differs or is present on one side only — what a recalculation, a `--no-recalc` edit or a cache-stripping writer produces; 0.22.0) or `style` (only the formatting). `--formulas-only` ignores caches. Styles compare resolved formatting (style id lookup), so equal formatting under different ids is not a difference. Markdown renders a cache change as `B4: =SUM(B1:B3) cached 42.5 -> 43.5 [cache]` (`(none)` for a missing cache).
- **Added / removed cells** — a cell with Empty value, default style, and no hyperlink counts as absent.
- **Sheets added / removed** (by name).
- **Merged ranges, comments, hyperlinks** — separate added/removed/changed deltas per sheet.
- **Rows and columns** — effective `height` (rows) or `width` (columns), `hidden`, `outlineLevel`
  and `collapsed`, plus the row/column default style as a `styleChanged` flag (resolved, like
  cells). Consecutive indices with the same changes collapse into one run, written in Excel's
  whole-row/column notation that `xl view` accepts: `5:5`, `5:200`, `C:C`, `K:XFD`.
  - Sizes compare at 2 decimals (15, 15.0 and 15.004 are equal; 15.01 is not) in the unit the
    file stores and `xl row --height` / `xl col --width` set: points for rows, the stored
    `<col width>` for columns.
  - The effective size is the explicit size, else the sheet default, else Excel's stock size:
    15 pt rows and 9.140625-wide columns (the 64-pixel column Excel's UI shows as 8.43). A size is
    compared only where one side states it, so a sheet-default change is reported once, as a sheet
    property, never as a line per row; a row that states 15 against a sheet whose default became
    20 is reported, because it really renders at a different height.
  - `outlineLevel` absent equals `0`; a style id resolving to the default style equals no style.
  - Columns compare per column: one `<col min="11" max="16384">` span and 16,374 single `<col>`
    elements are the same thing.
- **Sheet properties** (sheets in both books) — `defaultRowHeight` and `defaultColumnWidth`
  (effective: an absent default equals the stock one, so a book and its Excel resave agree),
  `freezePanes` (the anchor only; the scroll position is not compared) and `visibility`
  (`visible`, `hidden`, `veryHidden`).
- **Conditional formats and data validations** — added / removed / changed, keyed by sqref (ranges
  sorted, so token order does not matter). A changed threshold, dropdown list or rule is a change;
  Excel's sheet-wide renumbering of rule priorities, dxf ids and `xr:uid` revision GUIDs is not.
  Relative rule precedence is compared across all blocks, including preserved rules: swapping
  priorities between overlapping ranges is a change. Tied priorities retain document order.
- **Sheet order** — the relative order of the sheets both books have (`A, B, C -> B, A, C`); a sheet
  inserted or removed mid-book is already `sheetsAdded` / `sheetsRemoved`, not a reorder.
- **Defined names** — added / removed / changed (formula text or the hidden flag), keyed by scope
  and case-insensitive name; a sheet-scoped name follows its sheet by name across a reorder, and an
  orphaned `localSheetId` is labelled `[localSheetId N]`.

`-s` computes rows, columns, sheet properties, conditional formats and data validations for that
sheet only, skips the sheet order, and compares only names scoped to that sheet (never
workbook-scoped ones). `--formulas-only` changes only the formula-cache rule; structure is still
compared.

**Not compared** (UI state that changes on every open and save, or outside a model review):
view state (zoom, gridlines, selection, scroll position, view mode, active sheet), tab colour,
print setup (page setup, print area and titles, margins, header/footer), tables, autofilter (its
range tracks the data; the rows a filter hides already show as `hidden` rows), drawings and
charts, calculation settings (`calcPr`), `date1904`, theme, workbook default font, document
properties, Excel's built-in `_xlnm.*` names and defined-name comments.

Markdown adds, after the cell blocks, `Rows (n):` / `Columns (n):` lines such as
`5:5: height 15 -> 30`, `7:9: hidden false -> true, outlineLevel 0 -> 1` and `12:12: [style]`,
a `Sheet properties (n):` block (`freezePanes (none) -> B2`), the conditional-format and
validation deltas, and — at the top — `Sheet order:` and `Names added|removed|changed (n):`. The
Summary line gains `; N structure change(s)` only when there are any, so a report with no
structural change reads exactly as before:

```
Comparing old.xlsx vs new.xlsx

## Data

Rows (1):
  1:1: height 15 -> 30

Columns (1):
  A:A: width 9.14 -> 20

Summary: 0 changed, 0 added, 0 removed cell(s) across 1 sheet(s); 2 structure change(s)
```

```bash
xl -f old.xlsx diff -g new.xlsx                      # Markdown report
xl -f old.xlsx -s Sheet1 diff -g new.xlsx            # One sheet only
xl -f old.xlsx diff -g new.xlsx --format json        # Machine-readable
xl -f old.xlsx diff -g new.xlsx --formulas-only      # Ignore cached values
xl -f old.xlsx diff -g new.xlsx --cells-only         # Cells only: skip sheet structure
xl -f model.xlsx diff -g recalc.xlsx --format json | jq '[.sheets[].changed[] | select(.kind == "cache")]'
xl -f old.xlsx diff -g new.xlsx --format json | jq '.sheets[].rows'   # Row runs
xl -f old.xlsx diff -g new.xlsx && echo "unchanged"  # Exit-code driven
xl -f old.xlsx diff -g recalc.xlsx --cells-only && echo "recalc changed no cell"
```

**JSON schema** (stable; every key is always present — empty arrays, `sheetOrder` `null`, also
under `--cells-only`; `sheets` lists only sheets with differences):

```json
{
  "identical": false,
  "sheetsAdded": [], "sheetsRemoved": [],
  "sheetOrder": {"before": ["Inputs", "Model"], "after": ["Model", "Inputs"]},
  "namesAdded":   [{"name": "Rate", "scope": null, "formula": "Model!$B$1", "hidden": false}],
  "namesRemoved": [],
  "namesChanged": [{"name": "LocalRate", "scope": "Model",
                    "before": {"formula": "Model!$C$1", "hidden": false},
                    "after":  {"formula": "Model!$C$2", "hidden": false}}],
  "sheets": [{
    "name": "Sheet1",
    "added":   [{"ref": "D5", "value": "New", "formula": null}],
    "removed": [{"ref": "E5", "value": "Old", "formula": null}],
    "changed": [{"ref": "A5",
                 "before": {"value": "Revenue", "formula": null},
                 "after":  {"value": "Total Revenue", "formula": null},
                 "styleChanged": false,
                 "kind": "value"},
                {"ref": "B4",
                 "before": {"value": "42.5", "formula": "=SUM(B1:B3)"},
                 "after":  {"value": "43.5", "formula": "=SUM(B1:B3)"},
                 "styleChanged": false,
                 "kind": "cache"}],
    "mergesAdded": [], "mergesRemoved": [],
    "commentsAdded": [], "commentsRemoved": [], "commentsChanged": [],
    "hyperlinksAdded": [], "hyperlinksRemoved": [], "hyperlinksChanged": [],
    "rows": [{"ref": "5:5",
              "changes": [{"property": "height", "before": 15, "after": 30}],
              "styleChanged": false}],
    "columns": [{"ref": "K:XFD",
                 "changes": [{"property": "hidden", "before": false, "after": true}],
                 "styleChanged": false}],
    "properties": [{"property": "freezePanes", "before": null, "after": "B2"},
                   {"property": "visibility", "before": "visible", "after": "hidden"}],
    "conditionalFormatsAdded": ["H2:H5 J2:J5"], "conditionalFormatsRemoved": [],
    "conditionalFormatsChanged": [],
    "dataValidationsAdded": [], "dataValidationsRemoved": [], "dataValidationsChanged": ["B2:B9"]
  }]
}
```

`sheetOrder`, `namesAdded`, `namesRemoved` and `namesChanged` sit before `sheets`; the nine
per-sheet structure keys follow `hyperlinksChanged`; the fields that existed before are unchanged.
Property values are typed: `height`, `width`, `defaultRowHeight` and `defaultColumnWidth` are
numbers (2 decimals), `hidden` and `collapsed` booleans, `outlineLevel` an integer,
`freezePanes` an anchor string or `null`, `visibility` a string. Property names inside `rows` /
`columns` appear in the order `height`/`width`, `hidden`, `outlineLevel`, `collapsed`; sheet
properties in the order `defaultRowHeight`, `defaultColumnWidth`, `freezePanes`, `visibility`.

**Limitations**: both workbooks load in memory (`--max-size` applies to each); no range-level
filter yet. Structure is index-aligned, like cells: an inserted row reports every later row that
carries its own properties. A renamed sheet is removed plus added (its scoped names follow it). The
stock column width assumes Excel's Calibri 11 Normal font; in a book without `defaultColWidth`
whose base font differs (Mac Excel's Calibri 12), a column that gains or loses an explicit
default-width `<col>` can show a width line. LibreOffice writes a height on every row, so an LO
resave compared with an Excel original lists every row whose height it restated differently.
Conditional formats and data validations report added / removed / changed per sqref, not what
changed inside a block; `x14` extension formats are not compared. The same conditional format or
validation held typed on one side and preserved verbatim on the other reports as changed: an
Excel-saved validation carrying `xr:uid` (which xl keeps verbatim) against the same validation
written by openpyxl or LibreOffice, for example. A conditional format preserved at block level
keeps its `dxfId`, so a renumbered dxfs table flags it; an sqref that does not parse compares as
raw text, token order included.

---

### `xl lint [<file>] [--format text|json] [--strict]`

Validate the raw package structure against the Excel-repair classes — the defects Excel
repairs loudly (repair dialog, content stripped) but every lenient reader, xl's own
`read` included, accepts silently. Lint inspects the **raw zip parts**, never the parsed
model, so nothing gets normalized before it's checked.

```bash
xl lint deliverable.xlsx                         # Positional file form
xl -f deliverable.xlsx lint                      # Flag form (equivalent)
xl -f deliverable.xlsx lint --format json        # Stable schema for pipelines
xl -f deliverable.xlsx lint && echo "safe to send"      # exit 0 = no repair findings
xl -f deliverable.xlsx lint --strict && echo "spotless" # exit 0 = no finding of any tier
xl -f huge.xlsx --stream lint                    # SAX-scan the sheet parts: O(1) in the row count
```

`--stream lint` (since 0.22.0) runs the streaming lint: the worksheet and table parts are
SAX-scanned instead of parsed, so a million-row book lints in constant memory; the findings are
identical (pinned by the lint parity suite).

**Severity**: every finding carries a tier, `repair`, `hygiene` or `info` (`--format json`:
`.findings[].severity`; text tags non-repair lines and counts the tiers in the header).
`repair` is the class the lint exists for — Excel repairs or refuses the file, or a reader misreads
a value — and fails the gate. `hygiene` is a valid file that opens intact everywhere but carries
dead weight, stale metadata or a privacy hazard: `unreferenced-part`, the orphan half of
`shared-string-orphan`, and `autofilter-name-mismatch`. Hygiene findings are reported (with a
`LINT_HYGIENE` warning) but exit `0` unless `--strict` (the global flag, accepted before or after
the verb) promotes them to the gate. `info` reports macro-sheet presence, including visibility and
associated open-time names; it is also listed without failing unless `--strict` is set.

**What it flags** (the complete `LintCategory` roster — a test pins this list against
`LintCategory.slug`, so it cannot drift):
- **`macro-sheet`** — an Excel 4.0 macro or international macro sheet, including its name and
  visibility state. An `Auto_Open` or `_xlnm.Auto_Open` defined name scoped to or directly
  referencing that sheet is flagged in its message (case-insensitive; quoted qualifiers supported).
  Severity `info`: presence is reported even without an entry point; this is not a malware verdict
  or a proof that no other execution path exists. Indirect name chains and computed references are
  not resolved. Ordinary lint exits 0 on info alone; `--strict` exits 1. This reporting rule is
  independent of structural validation of macro sheet parts.
- **`binary-structure`** identifies a malformed BIFF12 part or cell table, including an invalid sheet envelope or an XF reference outside the source style table.
- **`worksheet-index`** identifies a binary index entry whose row, column segment or byte offset disagrees with the corresponding worksheet cell.

- **`child-order`** — child elements of `xl/workbook.xml` (CT_Workbook) or a worksheet
  (CT_Worksheet) out of ECMA-376 schema sequence (e.g. `<externalReferences>` after
  `<extLst>`)
- **`unresolved-rel-id`** — an `r:id` (sheet, externalReference, pivotCache, drawing,
  legacyDrawing, hyperlink, tablePart, …) with no entry in the paired `.rels`
- **`wrong-rel-type`** — the `r:id` resolves, but to a relationship of the wrong type
- **`missing-part`** — the relationship target part is absent from the package
- **`missing-content-type`** — a present-and-referenced part has neither an `<Override>` nor a
  matching extension `<Default>` in `[Content_Types].xml`
- **`ref-out-of-bounds`** — a `ref`/`sqref`/`dimension` token past row 1048576 or column XFD
- **`data-table-torn`** — a `<f t="dataTable">` record whose grid no longer holds together
  (missing record cell, inconsistent inputs, interior no longer matching the record)
- **`data-table-unseeded`** — an uncached data-table interior in a `calcMode="autoNoTable"`
  book: Excel does not recompute data tables on open, so the grid opens BLANK
- **`formula-leading-equals`** — `<f>` text stored with the display form's leading `=`
  (non-spec; strict readers like openpyxl misread it — re-writing the file with xl heals it)
- **`formula-unparseable`** — a cell `<f>` whose text the formula parser is certain no Excel
  dialect accepts: the text itself ends early (an open `(`, `{` or `[` as in `SUM(A1:A2`, an
  unterminated string or quoted sheet name, a trailing operator as in `A1+` or `A1:`), a `]` or
  `}` closes a `(` (`(A1]`), or it exceeds Excel's 8192-character limit —
  Excel shows the repair prompt on open and drops the formula. Nesting is not judged: the
  parser's 128-level depth budget counts every chained operator segment, so a flat 130-term
  `B2+B3+…` chain Excel opens intact fails it while a 100-deep nest passes (it bounds the parser,
  not Excel's 64-level rule; the parser side is #680). One finding per part
  with the first five cells, the total count, and the first cell's text (first 80 characters)
  with the parser's reason. The rule is deliberately narrower than "the evaluator cannot parse
  it": an unknown function name (an add-in's `BDP(…)`) or an argument count the registry's arity
  model refuses opens intact (`#NAME?` / `#VALUE!` at worst), so those stay `xl audit`'s to list
  under "Unparseable formulas" — as do an extra closer (`SUM(A1:A2))`) and a wrong closer after a
  complete expression (`SUM(A1:A2]`), which the parser reports as an unexpected character even
  though Excel repairs both, and the grammar the parser does not implement yet (structured and
  3-D references, LAMBDA calls — valid Excel, never a repair); a complete text the parser cannot
  finish is not a repair either: truncation is judged from the text, never from the diagnostic
  class alone. (Unions, intersections, array constants, `TRUE()` and a bare `NOT` name parse
  since GH-669.)
  Shared-formula dependents (empty `<f>`) and data-table records are never judged. xl's own
  writers cannot produce the class: `putf` (in memory and under `--stream`) and every batch
  `putf` shape (`value`, `values`, `from`) parse the formula before writing, `--dry-run` included
  (`BATCH_OP_INVALID`, exit 2, with the verb's caret diagnostic)
- **`external-ref-dangling`** — a formula or defined name references external workbook `[N]`
  with no N-th `<externalReference>` entry in workbook.xml (the cross-workbook sheet-transplant
  class: ordinals index the SOURCE book's table) — Excel repairs the file by removing every
  such formula plus calcChain
- **`defined-name-invalid`** — a defined name Excel refuses: two same-scope names colliding
  under Excel's case/width/kana-insensitive comparison (`g` vs `ｇ`, `html` vs `ＨＴＭＬ`,
  `ぁ` vs `あ` — legacy fossil corpora carry these), a name past the 255-character limit, or
  whitespace / control characters — Excel repairs the file by removing the named range,
  sometimes without even logging it
- **`calc-chain-stale`** — an `xl/calcChain.xml` entry names a cell that holds no formula, or a
  sheet id `workbook.xml` does not declare — Excel repairs the file on open. The part is optional:
  drop it together with its `[Content_Types].xml` Override and `workbook.xml.rels` Relationship
  (Excel rebuilds it on save), or rebuild it. Both xl writers, in-memory and `--stream`, drop
  the source chain on every write that rewrites a worksheet, so xl output never carries one
- **`xlfn-missing`** — a post-2007 function stored bare (`IFS(`, `XLOOKUP(`, `MAXIFS(`, … where
  Excel stores `_xlfn.IFS(`), a `LET`/`LAMBDA` whose parameters lack `_xlpm.` (openpyxl's
  `_xlfn.LET(x,1,x+1)`, which Excel reports as unreadable content on open), or an implicit
  intersection stored as a bare `@` where Excel writes `_xlfn.SINGLE(...)` or a spill reference
  stored as a bare `x#` where Excel writes `_xlfn.ANCHORARRAY(x)` (reported as the tokens `@` and
  `#`; Excel repairs such a formula away on open rather than showing `#NAME?`), in a cell `<f>`, a
  conditional-formatting `<formula>`, a data-validation `<formula1>`/`<formula2>` or a
  `<definedName>`: not a repair class but a silent `#NAME?` on the first recalculation, which no
  cached value reveals (the openpyxl class of producer). The rule is the writer's own —
  `FormulaStorage.bareFutureCalls` runs the same scanner as the storage mapping, so the lint flags
  exactly the text xl's writer would still prefix. One finding per part with the bare names (a
  half-prefixed `LET` is listed as `LET`), the first five sites and the total count.
  xl's own writers emit the prefix for every slot they regenerate, and the writer's clean-compare
  gates treat bare text as dirty (the same `bareFutureCalls` rule), so any in-memory write that
  regenerates the worksheet heals its cells, CF blocks and DV container, and any in-memory write
  at all heals `<definedName>` bodies (`workbook.xml` is regenerated on every non-clean write) —
  a `put` on the sheet is enough, no rule, validation or name needs re-authoring. Not healed: a
  slot inside an unmodeled rule or validation (an `iconSet`/`timePeriod` rule, an entry with
  foreign attributes — re-emitted verbatim as captured), an x14 `<xm:f>`, an untouched worksheet
  (copied verbatim), and every slot a `--stream` write does not patch. See
  [LIMITATIONS.md](../LIMITATIONS.md)
- **`empty-inline-str`** — a `t="inlineStr"` / `t="str"` cell with neither an `<is>` nor a
  `<v>` (openpyxl's serialization of `value=""`): off-spec, so strict readers reject the sheet —
  xl's own in-memory reader did too before #460; it now reads the cell as blank (the style index
  survives), and any write that regenerates the sheet emits the blank without a `t`. Not the
  class: a formula cell without a cached `<v>`, and an `<is/>` that is present but empty (the
  empty string to every reader, like `<is><t></t></is>`). One finding per part (first five cells
  + total)
- **`mc-ignorable-undeclared`** — an `mc:Ignorable` list naming a prefix declared on neither the
  element nor an ancestor (checked on `xl/workbook.xml`, every sheet-class and table part, and
  `xl/styles.xml`): the ElementTree re-serialization class — the declarations are re-prefixed away
  while the Ignorable list keeps the old names, and Excel opens the part blank. Also a root element
  binding the main namespace to a generated `ns0`-style prefix, the signature of the same
  round-trip: on its own a compatibility smell at severity `hygiene`, not a repair — Excel and
  LibreOffice open a namespace-correct prefixed root with every cell intact (verified against
  both) — but no
  mainstream producer writes it and prefix-naive tooling (regexes, XPath on the default-namespace
  spelling) misreads it. An UNBOUND element prefix is a well-formedness error and exits `3` with
  the parser's message instead
- **`dxf-id-out-of-range`** — a `dxfId`-family attribute (`<cfRule dxfId>`, `<sortCondition
  dxfId>`, table `dataDxfId` / `headerRowDxfId` / `totalsRowDxfId` and the border variants)
  indexing past the `<dxfs>` table of `xl/styles.xml`, counted by its actual `<dxf>` children —
  never the `count` attribute — so a writer that carried conditional formatting across a fresh
  write without its differential formats is caught; Excel repairs the file and the formatting is
  lost. Sheet-class and table parts only (`<tableStyleElement>` and pivot styling are not scanned)
- **`unreferenced-part`** — a zip entry no relationship reaches from `_rels/.rels` through the
  chain of `.rels` parts (drawings → charts → media included): dead weight a producer left behind,
  or a forgotten Relationship. `.rels` parts, `[Content_Types].xml` and Excel's own `[trash]/`
  leftovers are never findings; a `.rels` inside the chain that is not well-formed is one finding
  on that rels instead of a flood. Not a repair class — Excel ignores such parts, but their bytes
  travel with every copy of the file. Severity `hygiene`
- **`shared-string-orphan`** — an `xl/sharedStrings.xml` entry no `t="s"` cell references (ONE
  finding with the orphan count and the first five INDICES — never the text, so scrubbed content
  cannot resurface in a lint log), or a `t="s"` value that names no entry — an index past the
  table, a negative index, or a value that is not an index such as `3.0` (the reader shows `#REF!`
  for an index past the table and `#VALUE!` otherwise; Excel repairs — severity `repair`, or
  `hygiene` when every such value is empty, which Excel opens as a blank cell). A value names an
  entry by the rule the readers use: optional whitespace, an optional `+` or `-`, ASCII digits,
  optional whitespace, never negative (`-0` is entry 0). The orphan half is severity `hygiene`: a privacy signal, not
  a repair class — a counterparty name scrubbed from every cell still rides in the package. An
  entry with no text is never reported (it carries nothing; it is what an xl write leaves where an
  untouched sheet must keep its positions, see the carve-out below). Under `--stream`
  the table is SAX-counted and the references are a bit set of its size: O(1) in the row count,
  O(uniqueCount) bits in the table. Cells on Excel 4.0 macro sheets (`xl/macrosheets/`, rel type
  `xlMacrosheet` or `xlIntlMacrosheet`) count as references like any worksheet's
- **`autofilter-name-mismatch`** — a sheet's hidden `_xlnm._FilterDatabase` name (scoped by
  `localSheetId` to the sheet's position in `<sheets>`) names a different range, another sheet or
  `#REF!` instead of the sheet's own `<autoFilter ref>`: the stale name a range edit leaves
  behind. Severity `hygiene` — Excel opens such a file with the filter intact and re-saves the
  stale name verbatim, LibreOffice re-derives the name from the autoFilter (both verified on
  probes of plain and actively filtered sheets), so it misleads only tools that locate the
  filtered range by the name. A missing name (Excel itself re-saves the book without one) and a
  name left behind on a sheet with no autoFilter (Excel's own output after a filter is cleared)
  are not findings. xl's structural edits (`insert-rows`, `delete-cols`, …) move the name with the
  filter, and `autofilter <range>` (verb or batch op) rewrites an existing name to the new range as
  Excel does; `autofilter --clear` leaves the name, which is Excel's own behaviour and not a finding
- **`dv-formula-rejected`** — a data-validation `<formula1>`/`<formula2>` (or x14's `<xm:f>`
  inside one) that uses a reference operator or an array constant: a union
  (`($A$1:$A$3,$B$1:$B$3)`), an intersection (`$A$1:$A$9 $A$3:$B$5`), a `:` with an operand that is
  not a cell reference (`$A$1:INDEX($A$1:$A$9,COUNT($A$1:$A$9))`, `INDEX(…):INDEX(…)`,
  `$A$1:$A$5:$A$9`), or `{…}`, anywhere in the formula, function arguments included (#1175).
  Excel refuses these in validation criteria and removes the validation on open with the repair
  prompt; severity `repair` (verified in Excel for Mac for the `ref:INDEX(…)` and union forms on
  open). A plain area, a defined name, OFFSET, INDIRECT and an inline list (`"a:b,c d"`) pass. The
  fix is a defined name: put the dynamic range in the name and point the validation at it. ONE
  finding per part (constructs, first-5 site sample, total count). A formula the parser refuses is
  not a finding here
- **`anchorarray-qualifier-corrupt`** — `_xlfn.ANCHORARRAY(<qualifier>!)` (a spill of a bare
  sheet qualifier: `_xlfn.ANCHORARRAY(Support!)REF!`, `_xlfn.SINGLE(_xlfn.ANCHORARRAY(Sheet1!))REF!`)
  in a cell `<f>`, a CF `<formula>`, a DV `<formula1>`/`<formula2>` or a `<definedName>`: xl
  0.23.0–0.23.1 rewrote Excel's `Sheet!#REF!` (a deleted target — `_xlnm._FilterDatabase`, a print
  area, a user name) into that text on every in-memory write (#687). `ANCHORARRAY` takes a
  reference and a bare qualifier is none, so the text is not a formula Excel can parse; severity
  `repair`, inferred from Excel's handling of unparseable formula text (removed on open with the
  repair prompt) and not verified in Excel itself — LibreOffice keeps it as an unparsed formula and
  shows `#VALUE!` (verified). ONE finding per part (qualifiers, first-5 site sample, total count).
  Since #687 the reader heals the text to `Sheet!#REF!`, so any in-memory edit (`xl -f f.xlsx -s
  <sheet> -o f.xlsx put …`, a batch, a `recalc` that refreshes a cache on the sheet) restores
  Excel's spelling in `xl/workbook.xml` and in each worksheet it edits. Three writes keep the
  corruption, and the finding names them: a worksheet the write does not edit (copied verbatim), a
  write that changes nothing (the clean-book verbatim copy — e.g. `recalc` with every cache already
  current) and any `--stream` write (untouched parts are copied verbatim, and the transformed sheet's
  other cells pass through as read)

**Exit codes**: `0` no repair findings (info findings are listed; hygiene findings also raise a
`LINT_HYGIENE` warning counting them) · `1` repair findings reported — or, under `--strict`, any finding at all ·
`3` error (unreadable file, malformed core part) · `2` usage (no file, or a file given both ways)
— errors go to stderr with a `code:` line (see
[Errors, warnings and exit codes](#errors-warnings-and-exit-codes)). In `--format json`, `clean`
stays "no findings at all"; the exit code is the gate.

`xl lint` is read-only — it never repairs or rewrites the file. xl's own fresh writes always
lint clean, and xl's own edits never introduce a repair finding; use it as a pre-send self-check
in agent pipelines that splice or post-process workbooks.

**Shared strings on an edit (#768).** A write drops the `xl/sharedStrings.xml` entries its edit
left unreferenced — a replaced, cleared or deleted cell's text, a removed sheet's strings — so the
removed text is in no part of the output. An entry past every position an untouched sheet
references is dropped and the regenerated sheets are renumbered; one before such a position
becomes an empty `<si>` so the untouched sheet rides byte-for-byte (the lint does not report
empty entries). Entries the source already carried unreferenced stay unless every sheet is
regenerated anyway. `--compact-strings` (library: `WriterConfig.compactSharedStrings`) drops every
unreferenced entry, old ones included, with no empty entries: the untouched sheets that reference
a later position are rewritten (their values do not change), and a clean book is copied verbatim
when it has nothing to drop. One carve-out: `--stream` writes copy the table untouched, so a
streamed `put` that replaces text leaves the old entry for `shared-string-orphan` to report (a
hygiene finding, exit `0`); `--compact-strings` is refused with `--stream`. `--strict` makes the
finding fail the gate; `--format json` exposes `.findings[].category` and
`.findings[].severity` for a finer filter.

---

## Output Format

### Cell Reference Convention

Always include explicit references in output:

```markdown
# Good - References visible
|   | A        | B       |
|---|----------|---------|
| 1 | Revenue  | $1M     |
| 2 | COGS     | $400K   |
```

### Errors, warnings and exit codes

Results go to **stdout**; diagnostics go to **stderr**. On any failure stdout is empty, so a
pipeline that captures stdout never has to parse an error out of a result. An error is rendered
as today's `Error: <message>` line followed by indented, machine-stable fields:

```
Error: <message>                  human text, unchanged from earlier releases
  code: <CODE>                    stable SCREAMING_SNAKE code (see below)
  did you mean: <a>, <b>          only when there are close candidates (sheet names, ...)
  hint: <text>                    only when the error has an obvious next step
```

Example:
```
$ xl -f book.xlsx -s Dat view A1:B2
Error: Sheet not found: Dat. Available: Data, Summary
  code: SHEET_NOT_FOUND
  did you mean: Data
  hint: list sheets with `xl -f <file> sheets`
```

Warnings are `Warning[<CODE>]: <message>` lines on stderr and never change the exit code — for
instance `Warning[READER_WARNING]: MissingStylesXml` when the input has no `xl/styles.xml`.

`code` is either the domain error's code (the SCREAMING_SNAKE of the `XLError` case: `SHEET_NOT_FOUND`,
`NAME_NOT_FOUND`, `INVALID_ARGUMENT`, `INVALID_CELL_REF`, `FORMULA_ERROR`, `SECURITY_ERROR`,
`SHEET_REQUIRED`, `IO_ERROR`, ...) or one of the
CLI-only codes: `USAGE`, `UNKNOWN_VERB`, `OUTPUT_REQUIRED`, `UNSUPPORTED_IN_STREAM`,
`BATCH_JSON_INVALID`, `BATCH_OP_UNKNOWN`, `BATCH_OP_INVALID`, `BATCH_OP_FAILED`,
`RASTERIZER_UNAVAILABLE`, `IO_READ`, `IO_WRITE`, `RESOURCE_LIMIT`, `RECALC_GATE`,
`DIFFERENCES_FOUND`, `LINT_FINDINGS`, `AUDIT_FINDINGS`, `INTERNAL`. The complete vocabulary, each code with the exit it implies, is the
generated [`generated/error-codes.md`](generated/error-codes.md) (also `xl schema --json` →
`errorCodes`/`warningCodes`). The exit code follows from the code alone:

| exit | meaning | examples | file written? |
|---|---|---|---|
| `0` | ok | | as requested |
| `1` | completed with findings or a failed gate — **never a failure** | `diff` differs, `lint` findings, `--strict` gate | no (a `--strict` gate: `-o` not written, an existing file and `-i`'s input left byte-identical) |
| `2` | usage — the command line is wrong | unknown verb, a verb's own flag before the verb, `-o` missing, `-i` with `-o`, a global the verb cannot take (`-o` on a read-only verb or on `new`, whose output is its positional; `-s` on `names`, `sheets`, `lint`, `new` or an info verb — the error names the flag, unless another mistake rides along, which is reported first), `--limit` below 0, `--stream` with a verb or flag that refuses it (`UNSUPPORTED_IN_STREAM`; `xl schema --json` publishes each verb's `stream`) | no |
| `3` | failed — the operation could not complete | sheet not found, invalid ref, formula parse error, value-count mismatch, unreadable or corrupt file, security limit, a workbook that does not fit in memory (`RESOURCE_LIMIT`) | no |

Two rows worth spelling out:

- `view --eval` evaluates **cell by cell**: the window's formulas and their precedents, on the
  window's sheet and on every other sheet, evaluate in dependency order, so the window shows what
  `xl recalc` would write in those cells even when the file's caches are stale (after
  `--no-recalc`). A formula that cannot evaluate (a circular reference inside that closure,
  a missing sheet, an unsupported function) no longer sinks the render; when it lies on another
  sheet the warning names it there. Every other formula shows
  its live value; the failing cell and the formulas that depend on it — which are not evaluated,
  so no stale cache is mixed in — show exactly what the file holds (the cached value, or the
  formula text / JSON `value: null` when uncached). One stderr warning names them, located at the
  first failing cell, and the exit is `0`:
  `Warning[EVAL_FAILED]: Formula evaluation failed: Sheet1!F2: Formula error in 'Missing!A1+1':
  …; 1 dependent formula not evaluated (G2); those cells show the file's values` (the first three
  failures, `… and N more`, then the blocked dependents). With `--strict`, the markdown, csv,
  json, html and svg renders turn an evaluation failure into a **gate** rather than a failure
  exit: exit `1` with `code: RECALC_GATE` on stderr and nothing rendered on stdout — the same
  code the write verbs' `--strict` uses. The gate's message ends `; without --strict those cells
  show the file's values` and its hint reads `drop --strict to render the other cells live and
  see the failure as a warning`. The raster formats (png, jpeg, webp, pdf) never gate: under
  `--strict` they still export and print the one `EVAL_FAILED` warning, exit `0`. In a book whose
  `<calcPr>` iterates, a window that depends on a cycle with no cached values shows what an
  iterative recalculation computes; when that cycle does not converge the cells show the last
  round's values under one `NOT_CONVERGED` warning in `recalc`'s words
  (`Warning[NOT_CONVERGED]: Iterative calculation exhausted 100 round(s) without converging (last
  values kept): Sheet1!A1, Sheet1!B1: exhausted 100 round(s), max |Δ| = 2`), and `--strict` gates
  on it (`RECALC_GATE`, exit `1`) as `recalc --strict` does. A cycle whose members all hold
  cached values shows those values; when they do not converge (a book saved mid-divergence) the
  window warns the same way, as `audit` flags it. A cycle wholly on another sheet that blocks a
  window cell is named in the `EVAL_FAILED` warning with the blocked cell. When a cell the window
  depends on is an `INDIRECT` or `OFFSET`, whose targets are not known ahead, every unconverged
  cycle of the book is named; one the window does not reach names nothing. A cycle or a
  failing formula elsewhere on the sheet, outside the window's closure, affects neither — with an
  `INDIRECT` or `OFFSET` on the sheet every formula is evaluated (their targets are dynamic), but
  only failures in the window's closure are reported. For the pictures (html, svg and the raster
  formats) the closure also covers what the window's conditional formatting reads — a
  top/bottom, scale or bar rule's whole range, the cells a formula rule reads — since the paint
  shows those values too. An internal evaluator
  defect in one cell (a throwable the evaluator should never raise) is contained the same way, as
  `Evaluation threw <class>: … at <cell> — an internal evaluator defect, not an Excel error value;
  please report it with the formula`, never an `INTERNAL` exit.
- A missing or unreadable input file is `code: IO_READ`, exit `3`, on every verb — `sheets`,
  `names`, `view`, `cell`, `diff`, `lint` alike. A file that does not exist is the one message
  `No such file: <path>` with the hint `check the path; the previous write may have failed`
  (0.22.0); any other read failure keeps the reader's own message, its prefix once. When the
  path was relative, the message ends `(resolved to <absolute path> from working directory <dir>)`
  (#870); `location.file` stays the path as given.
- A workbook path passed positionally (`xl view input.xlsx A1:B4`) is a `USAGE` error whose hint
  says `did you mean -f input.xlsx? …` (0.22.0): the file is never positional.
- An unknown defined name (`name rm Nope`) is `NAME_NOT_FOUND` with the nearest names as
  `did you mean` candidates, like `SHEET_NOT_FOUND` for sheets (0.22.0).

The same table is printed by `xl --help`. Help is a result (0.22.0): `xl --help` and
`xl <verb> --help` print to **stdout**, exit 0 — `xl put --help | head` works — and under `--json`
yield the `ok: true` envelope with the text as `data.usage`. (Before 0.22.0 help went to stderr.) (Earlier releases exited `1` for usage and failures too,
`2` for `diff`/`lint` runtime errors, and printed errors on stdout.)

### Output contract (`--json`)

**Pass the global `--json` whenever a program reads the result.** It goes anywhere on the command
line like every global flag, and every verb — success or failure — then prints exactly one JSON envelope on stdout,
with the same seven keys every time:

```json
{ "ok": true, "exitCode": 0, "verb": "view", "version": "0.20.0",
  "data": { "sheet": "Data", "range": "A1:C3", "rows": [ ... ] },
  "warnings": [ { "code": "TRUNCATED", "message": "… showing 50 of 120 rows (use --limit to raise; --limit 0 = no limit)" } ],
  "error": null }

{ "ok": false, "exitCode": 3, "verb": "put", "version": "0.20.0",
  "data": null, "warnings": [],
  "error": { "code": "SHEET_NOT_FOUND", "message": "Sheet not found: Sales. Available: Data, Summary",
             "hint": "list sheets with `xl -f <file> sheets`", "candidates": [], "location": null } }
```

| key | meaning |
|---|---|
| `ok` | `true` exactly when `error` is `null` |
| `exitCode` | the process exit code, from the table above (`0`/`1`/`2`/`3`) |
| `verb` | the subcommand path, e.g. `"view"`, `"sheets hide"`, `"cf add"` (best-effort for a usage error raised before dispatch) |
| `version` | the `xl` version that produced the envelope |
| `data` | the verb's payload (below) — always a JSON object; `null` on a failure |
| `warnings` | `[{code, message}]` — the same notices text mode prints as `Warning[CODE]:` lines (`TRUNCATED`, `HIDDEN_OMITTED`, `EVAL_FAILED` for `--eval` without `--strict` or with it on a raster format, `NOT_CONVERGED` for an `--eval` window over a cycle that did not converge, `FLAG_IGNORED` for `--skip-hidden` under `--stream`, `CF_NOT_RENDERED` for a conditional-format rule a picture could not paint, `READER_WARNING`); `location` when known |
| `error` | `null`, or `{code, message, hint, candidates, location}` — the fields of the stderr block; absent ones are `null` / `[]` |

**What `data` holds.** `data` is always a JSON object (`null` on a failure). A listing verb keys
its array by the noun — `sheets` → `{sheets: [...]}`, `names` → `{names: [...]}`, `functions` →
`{functions: [...]}` — so `.data.sheets[0].name` reads the same after `describe` and after
`sheets`, and `.data[0]` is never right (0.20.0–0.22.0 printed bare arrays for these three verbs;
see the CHANGELOG). `--json` selects a verb's JSON payload where it has one and wraps the text
otherwise:

- `--format json` prints the bare payload without `--json`. A single `view` returns
  `{sheet, range, rows}` and [several ranges](#xl-view-range) return `{views: [...]}`. With `--json` and no
  explicit `--format`, that same payload is `data`: `xl --json view A1:C3` yields `data` equal to
  what `view --format json` prints bare (`--format json --json` spells the same thing out). An
  explicit text `--format` (markdown, csv, html, …) under `--json` rides inside as `data.text`.
- Typed verbs build `data` directly: `sheets` → `{sheets: [{name, index, state, dimension}]}`
  (`--stats` adds `cells`, `formulas` to each element; the elements are `describe`'s
  `data.sheets`); `names` → `{names: [{name, refersTo, scope, hidden}]}`; `bounds` →
  `{sheet, range, dimension}`; `eval` → `{formula, at, result: {type, value, formatted},
  overrides}` (`at` is the `--at` cell as evaluated, `null` without it);
  `evala` → `{formula, spillRange, result, overrides}` with `result` in the `view` JSON shape;
  `functions` → `{functions: [{name, minArgs, maxArgs, args, returnsDate, returnsTime,
  dynamicDeps, volatile, specialForm}]}`; `rasterizers` → `{backends: [{name, status, note}],
  anyAvailable}`;
  `batch --dry-run` → `{ops: [{index, op, summary}]}` (`index` is the op's 1-based position,
  the index a `BATCH_OP_FAILED` reports; parse warnings ride in the envelope's `warnings[]`); `batch --schema` → the batch document's JSON
  Schema; `schema` → `{version, exitCodes, errorCodes, warningCodes, globals, verbs,
  capabilities, batchOps, functions, envelope}` (see
  [`xl schema`](#xl-schema---json)); `describe` → `{sheets, definedNames, date1904}` (`--full`
  adds per-sheet counts and `calcPr`); `audit` → `{clean, findings, errorCells,
  uncachedFormulas, unparseable, volatile, dynamic, cycles, externalRefs, unresolvedReaders,
  calcPr, inconsistentFormulas, formulasOmittingCells, numbersAsText, sumproductTails, staleArrayMembers}`; `deps` → `{ref, formula, value, direction, depth, expand, precedents, dependents}`.
- The record-based reads are typed too (since 0.21.0): `cell` → the cell record with `style`,
  `comment`, `hyperlink`, `dependencies`, `dependents`; `search` → `{pattern, sheets, count,
  total, totalExact, matches}`; `stats` → `{sheet, range, count, sum, min, max, mean}` — every
  number an exact lexeme.
- Every other verb (`view` in a text format, and all writes) yields
  `{"text": <what text mode prints>, "saved": <path or null>, "written": <bool>}`. `saved` is the
  user-visible output path once the write was committed; it is `null` (and `written` is `false`)
  when nothing was — a read, or a run whose `--strict` gate withheld the staged file (`-o` or `-i`).

**Findings and gates are `ok: false` with the report kept.** `diff` with differences, `lint` with
findings, `audit --fail-on-findings` on a dirty book and a `--strict` write that fails its gate exit
`1` and carry `error.code` `DIFFERENCES_FOUND` / `LINT_FINDINGS` / `AUDIT_FINDINGS` /
`RECALC_GATE` — and `data` still holds the report (the diff, the findings, the audit buckets, the
recalculation summary), so nothing text mode showed is lost.

**Channels.** With `--json` the envelope is the only thing on stdout. When a run fails (exit `2`
or `3`) or completes with findings or a failed gate (exit `1`), stderr also carries the single
line `Error: <message>` so a human tailing a log still sees it; the `code:` and `hint:` lines live
in the envelope instead, and a finding's report stays in `data`. In text mode the report of a
finding or gate is on stdout and its `Error:` block (with `code:` and any `hint:`) on stderr, as
for a failure (#933). A wrong command line (unknown verb, a
verb-owned flag before the verb, `-i` with `-o`) also produces the envelope — exit `2`,
`code: USAGE` — when `--json` is among the arguments.

```bash
xl -f book.xlsx -s Data --json view A1:C3 | jq '.data.rows'   # --json alone selects the JSON payload
xl -f book.xlsx -s Data -o out.xlsx --json put A1 42 | jq -e '.ok' >/dev/null || echo "put failed"
xl -f book.xlsx --json sheets | jq -r '.data.sheets[].name'   # data is an object; the array is keyed by the noun
```

The envelope's JSON Schema is `xl-cli/resources/schema/envelope.schema.json` — shipped in the
binary and published as `xl schema --json` → `envelope` — and the golden corpus
(`xl-cli/test/resources/golden/*-json.golden`) pins one envelope per shape.

---

## See Also

- [Quick Start Guide](../QUICK-START.md) — Library usage
- [Scripting Guide](scripting.md) — When a task outgrows the CLI (loops, typed extraction, multi-file pipelines)
- [Performance Guide](performance-guide.md) — Streaming for large files
- [GitHub Issues](https://github.com/TJC-LP/xl/issues) — Feature requests and bug reports
