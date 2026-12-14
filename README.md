# XL — Pure Functional Excel Library for Scala 3

[![CI](https://github.com/TJC-LP/xl/workflows/CI/badge.svg)](https://github.com/TJC-LP/xl/actions)
[![Maven Central](https://img.shields.io/maven-central/v/com.tjclp/xl_3.svg)](https://central.sonatype.com/artifact/com.tjclp/xl_3)
[![License: Apache 2.0](https://img.shields.io/badge/License-Apache%202.0-blue.svg)](https://opensource.org/licenses/Apache-2.0)

**The best Excel library for Scala.** Type-safe, purely functional, blazing fast.

```scala 3 raw
//> using scala 3.9.0
//> using dep com.tjclp::xl:0.29.2

import com.tjclp.xl.{*, given}

@main def demo(): Unit =
  // Create a financial report
  val report = Sheet("Q1 Report")
    .put(
      "A1" -> "Revenue",     "B1" -> money"$$1,250,000",
      "A2" -> "Expenses",    "B2" -> money"$$875,000",
      "A3" -> "Net Income",  "B3" -> fx"=B1-B2",
      "A4" -> "Margin",      "B4" -> fx"=B3/$$B$$1"
    )
    .style(
      "A1:A4" -> CellStyle.default.bold,
      "B4"    -> CellStyle.default.percent
    )

  // writeChecked computes the formulas' values on the way out — a plain write ships them blank
  Excel.writeChecked(Workbook(report), "/tmp/q1-report.xlsx")
  println(s"Created /tmp/q1-report.xlsx with ${report.cellCount} cells")
```

XL also reads, edits, streams and writes Excel binary workbooks (`.xlsb`). The conversion API reports workbook features it cannot carry across formats. [XLSB support](docs/reference/xlsb.md) · [Conversion and fidelity](docs/reference/xlsb-conversion.md)

## Table of Contents

- [Why XL?](#why-xl)
- [Quick Start](#quick-start)
- [Key Features](#key-features)
- [CLI](#cli)
- [Claude Code Plugin](#claude-code-plugin)
- [Documentation](#documentation)
- [Development](#development)
- [Contributing](#contributing)

## Why XL?

- **Type-safe**: Compile-time validated cell references (`ref"A1"`) catch errors before runtime
- **Pure functional**: Immutable data structures, no side effects, deterministic output
- **[Streaming](#streaming-large-files)** reads and writes large worksheets in bounded batches of rows.
- **Diffable output**: Canonical XML ordering produces byte-identical files for version control
- **Modern Scala 3**: Opaque types, inline macros, Cats Effect integration

## Quick Start

### Installation

The aggregate `xl` includes the other five modules, including `xl-office-crypto` and its
Apache POI dependency. Use individual modules if you want to leave out Office encryption.

```scala 3 ignore
// build.mill — single dependency for everything
def ivyDeps = Agg(ivy"com.tjclp::xl:0.29.2")

// Or choose individual modules:
// ivy"com.tjclp::xl-core:0.29.2"        — Pure domain model only
// ivy"com.tjclp::xl-ooxml:0.29.2"       — Add OOXML read/write
// ivy"com.tjclp::xl-cats-effect:0.29.2" — Add IO streaming
// ivy"com.tjclp::xl-evaluator:0.29.2"   — Add formula evaluation
// ivy"com.tjclp::xl-office-crypto:0.29.2" — Open password-encrypted workbooks
```

### Basic Usage

```scala 3 ignore
import com.tjclp.xl.{*, given}

// Read
val workbook = Excel.read("data.xlsx")

// Modify — string literals are validated at compile time
val updated = workbook.update("Sheet1", sheet =>
  sheet
    .put("A1" -> "Updated!", "B1" -> 42)
    .style("A1:B1" -> CellStyle.default.bold)
)

// Write
Excel.write(updated, "output.xlsx")
```

## Key Features

### Compile-Time Validated References

```scala 3 ignore
val cell: ARef = ref"A1"              // Single cell
val range: CellRange = ref"A1:B10"    // Range
val qualified = ref"Sheet1!A1:C100"   // With sheet name

// Runtime interpolation (returns Either)
val col = "A"; val row = "1"
val dynamic = ref"$col$row"           // Either[XLError, RefType]
```

### Formatted Literals

```scala 3 ignore
val price = money"$$1,234.56"         // Currency format
val growth = percent"12.5%"           // Percent format
val date = date"2025-11-24"           // ISO date format
```

> **Note**: Use `$$` to escape `$` in string interpolators (Scala syntax requirement).

### Rich Text

```scala 3 ignore
val text = "Error: ".bold.red + "Fix this!".underline
sheet.put("A1" -> text)  // Multiple formats in one cell
```

### Formula System

Type-safe evaluation and dependency analysis.

```scala 3 ignore
// Add formulas to cells
val sheet = Sheet("Model")
  .put(
    "A1" -> 100,
    "A2" -> 200,
    "A3" -> fx"=SUM(A1:A2)",      // Formula literal
    "A4" -> fx"=A3 * 1.1"
  )

// Evaluate all formulas in dependency order (total: a cycle is reported per cell, not thrown)
val result = Workbook(sheet).recalculate()
result.evaluated(sheet.name) // Map[ARef, CellValue] of computed values
result.errors                // Vector[CellEvalError] — cycle members read "Circular reference"
```

**Functions**: SUM, AVERAGE, MIN, MAX, COUNT, IF, AND, OR, VLOOKUP, XLOOKUP, SUMIF, COUNTIF, NPV, IRR, TODAY, DATE, and [more](docs/STATUS.md).

### Streaming (Large Files)

**Row streaming uses bounded heap as the row count grows** for
a fixed workbook structure, row size and input chunk size. Large shared-string tables,
formula groups and dynamic-array indexes spill to temporary files. A million distinct
customer IDs can still take much more disk space than a few repeating names.

- XLSX and XLSB readers resolve shared strings by their original positions. Calling
  `loadSharedStrings` explicitly loads the entire table into memory.
- Writers deduplicate plain strings by default. `SstPolicy.Never` writes them inline.
  Writers also stage the uncompressed worksheet bodies on disk before assembling the ZIP.
- Leave room in memory for each row, styles, sheet and name catalogs, and any results your
  code retains. Row streams represent cell data. Use the workbook APIs for features such as
  drawings and conditional formatting.

Choose an existing private directory with `excel.withSpillDir(dir)` if the default temporary
volume is small or backed by RAM. [Streaming memory and disk usage](docs/reference/performance-guide.md#streaming-read-mode)

This example writes a million distinct IDs and counts the rows on readback. The count keeps
one running total. Calling `.compile.toList` would retain every row.

```scala 3 ignore
import java.nio.file.Path
import cats.effect.IO
import fs2.Stream
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.io.{ExcelIO, RowData}
import com.tjclp.xl.ooxml.{SstPolicy, WriterConfig}

val excel = ExcelIO.instance[IO]
val inlineText = WriterConfig(sstPolicy = SstPolicy.Never)

def writeAndCount(path: Path): IO[Long] =
  Stream.range(1, 1_000_001)
    .map(i => RowData(i, Map(0 -> CellValue.Text(s"customer-$i"))))
    .through(excel.writeStream(path, "Data", config = inlineText))
    .compile.drain
    .flatMap(_ => excel.readStream(path).compile.count)
```

## CLI

Install the `xl` command-line tool for LLM-friendly Excel operations:

```bash
make install   # Installs to ~/.local/bin/xl
```

Stateless by design — each command is self-contained:

| Command | Description |
|---------|-------------|
| `xl -f data.xlsx sheets` | List all sheets with cell counts |
| `xl -f data.xlsx view A1:D20` | View range as markdown table |
| `xl -f data.xlsx cell A1` | Get cell details + dependencies |
| `xl -f data.xlsx eval "=SUM(A1:A10)"` | Evaluate formula |
| `xl -f data.xlsx search "pattern"` | Regex search across cells |
| `xl -f in.xlsx -o out.xlsx put B5 1000` | Write value to cell |

See [docs/reference/cli.md](docs/reference/cli.md) for full command reference.

## Claude Code Plugin

Install the xl plugin in [Claude Code](https://claude.ai/code) for AI-assisted Excel operations:

```
/plugin marketplace add TJC-LP/xl
/plugin install xl@xl-marketplace
```

The plugin ships **two skills**:

- **xl-cli** — CLI operations: quick reads, single edits, search, visual exports (PNG/PDF/HTML)
- **xl-scripting** — type-safe Scala scripts against the library (via scala-cli): bulk transformations, multi-file pipelines, typed extraction, formula models with recalculation, streaming 100k+ row files

Rule of thumb: one-shot operations → CLI; anything with loops, intermediate computation, or many dependent edits → scripting (see the [scripting guide](docs/reference/scripting.md)).

- "Read the data from sales.xlsx and show me the first 10 rows"
- "Add a SUM formula to cell B10 that totals B2:B9"
- "Apply a 5% price increase to column C in every workbook in this folder"
- "Build a 3-year projection model, recalculate it, and flag any formula errors"

## Documentation

| Doc | Purpose |
|-----|---------|
| **[docs/INDEX.md](docs/INDEX.md)** | Documentation navigation hub |
| [docs/QUICK-START.md](docs/QUICK-START.md) | Get started in 5 minutes |
| [docs/reference/scripting.md](docs/reference/scripting.md) | Scripting guide — scala-cli + one-import prelude |
| [docs/STATUS.md](docs/STATUS.md) | Current capabilities |
| [examples/](examples/) | Runnable scala-cli examples |
| [CLAUDE.md](CLAUDE.md) | Complete API reference |

```bash
# Run examples with scala-cli
./mill __.publishLocal
scala-cli run examples/quick_start.sc
scala-cli run examples/financial_model.sc
```

## Development

```bash
./mill __.compile          # Compile all
./mill __.test             # Run tests
./mill __.reformat         # Format code
```

## Contributing

1. Fork and create feature branch
2. Ensure `./mill __.test` passes
3. Ensure `./mill __.checkFormat` passes
4. Submit PR with clear description

See [docs/CONTRIBUTING.md](docs/CONTRIBUTING.md) for details.

## License

Apache License 2.0 - see [LICENSE](LICENSE)

---

**XL** is maintained by [TJC-LP](https://github.com/TJC-LP). Built with Scala 3.9 LTS, Mill, Cats Effect, and fs2.
