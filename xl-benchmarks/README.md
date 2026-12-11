# XL Benchmarks

JMH-based performance benchmarking suite for the XL Excel library.

## Overview

This module provides comprehensive benchmarks to:
- Measure read and write performance across workbook sizes and string distributions
- Enable performance regression detection in CI
- Establish baseline metrics for optimization work
- Compare XL vs Apache POI on equivalent operations

## Running Benchmarks

### All Benchmarks
```bash
./mill xl-benchmarks.runJmh
```

### List Available Benchmarks
```bash
./mill xl-benchmarks.listJmhBenchmarks
```

### Run Specific Benchmark Suite
```bash
./mill xl-benchmarks.runJmh ".*StreamingBenchmark.*"  # XLSX and XLSB row streams
./mill xl-benchmarks.runJmh ".*ReadWrite.*"    # Read/Write operations
./mill xl-benchmarks.runJmh ".*Patch.*"        # Patch operations
./mill xl-benchmarks.runJmh ".*Style.*"        # Style operations
./mill xl-benchmarks.runJmh ".*Poi.*"          # XL vs POI comparison
./mill xl-benchmarks.runJmh ".*SaxWriter.*"    # SaxStax vs ScalaXml backend comparison
```

### Run Single Benchmark
```bash
./mill xl-benchmarks.runJmh "singleCellUpdate"
```

### JMH Options
```bash
# List all JMH options
./mill xl-benchmarks.runJmh -h

# Custom warmup/measurement
./mill xl-benchmarks.runJmh -wi 5 -i 10 ".*ReadWrite.*"

# Enable GC profiler (memory allocation tracking)
./mill xl-benchmarks.runJmh -prof gc ".*ReadWrite.*"
```

## Benchmark Suites

### StreamingBenchmark

Measure complete ExcelIO operations on 100,000 rows of eight cells. Each trial creates a
temporary input file and checks the full and range cell counts before timing starts.

| Method | Work included |
| --- | --- |
| `readRows` | Open the workbook and count every occupied cell |
| `readTail` | Read B:C for the final 10% of rows, including the scan to reach them |
| `writeRows` | Generate rows in chunks of 256, write the worksheet body and assemble the ZIP |

The `numeric` case writes eight numbers. The `mixed` case writes six numbers, a boolean and
one of 64 labels. The `unique` case changes the label on every row. Both formats use the
default writer settings. Both formats use bounded caches and temporary files for large
shared-string tables. A low-heap run of the unique-label case exercises the spill path.

```bash
./mill xl-benchmarks.runJmh -p format=xlsx,xlsb -p data=unique -p rows=1000000 \
  -jvmArgs "-Xms64m -Xmx64m" -wi 1 -i 1 -f 1 ".*StreamingBenchmark.*"
```

To compare revisions, use the same JDK, heap, temporary volume and parameters. Run each
revision separately with other builds stopped. JMH reports milliseconds per workbook.
The GC profiler also reports allocation per operation.

```bash
./mill xl-benchmarks.runJmh -p format=xlsx,xlsb -p data=mixed -p rows=100000 \
  -jvmArgs "-Xms512m -Xmx512m" -prof gc ".*StreamingBenchmark.*"
```

### 1. ReadWriteBenchmark
Tests read/write throughput for varying row counts (1k, 10k, 100k).

**Benchmarks**:
- `writeWorkbook` - Write workbook to disk
- `readWorkbook` - Read workbook from disk
- `roundTrip` - Full write + read cycle

**Parameters**: `rows` = 1000, 10000, 100000

### 2. PatchBenchmark
Microbenchmarks for Patch operations and Monoid composition.

**Benchmarks**:
- `singleCellUpdate` - Single cell update overhead
- `rowUpdate` - Update 1000 cells in a row
- `columnUpdate` - Update 10000 cells in a column
- `patchComposition` - Patch combining (Monoid operations)

### 3. StyleBenchmark
Tests style system performance (deduplication, canonicalKey, application).

**Benchmarks**:
- `canonicalKeyComputation` - CellStyle.canonicalKey timing
- `registerUniqueStyle` - Register new style (deduplication miss)
- `registerDuplicateStyle` - Register existing style (deduplication hit)
- `registerManyUniqueStyles` - 1000 unique styles
- `registerManyDuplicateStyles` - 1000 duplicate styles (perfect deduplication)
- `styleIndexLookup` - StyleRegistry.indexOf performance
- `applyStyleToRange` - Apply style to 2600 cells (A1:Z100)

### 4. PoiComparisonBenchmark
XL vs Apache POI comparison on equivalent operations.

**Benchmarks**:
- `xlWriteSaxStax` - XL write with SaxStax backend (default)
- `xlWriteScalaXml` - XL write with ScalaXml backend (for comparison)
- `poiWrite` - POI write performance
- `xlRead` - XL read performance
- `poiRead` - POI read performance

**Parameters**: `rows` = 1000, 10000, 100000

### 5. SheetPutBenchmark
Compares `Sheet.put` overloads at 1000 cells with mixed value types (GH-40): is the runtime
`CellWriter[CellWritable]` pattern match a real cost?

**Benchmarks**:
- `chainedSinglePuts` - `sheet.put(ref, value)` folded per cell (runtime dispatch + style inference)
- `batchVarargsPut` - `sheet.put(updates*)` batch varargs (tuple seq built in setup)
- `preConstructedCellPuts` - `sheet.put(cell)` with pre-built Cells (no dispatch)
- `patchBatchPut` - `Patch.Batch` of `Patch.Put` via `applyPatch` (the DSL path)
- `writerDispatchOnly` - isolates the pattern match + codec write, no sheet machinery

### 6. SaxWriterBenchmark
Compares XL write backends: SaxStax vs ScalaXml.

**Benchmarks**:
- `writeSaxStax` - Write using SaxStax backend (default since v0.5.0)
- `writeScalaXml` - Write using ScalaXml backend
- `toXmlOnly` - Isolation: Elem tree construction only
- `serializeOnly` - Isolation: XML serialization only

**Parameters**: `rows` = 1000, 10000, 100000

### 7. RecalcBenchmark
Whole-workbook recalculation of the synthetic freight-loads book (#767), one recalculation per
invocation (`SingleShotTime`). The generator lives in the evaluator's `perf` module
(`xl-evaluator/test-perf`, `LoadsBook`), which also holds the per-PR counter gates.

**Benchmarks**:
- `recalculate` - `recalculate(RecalcOptions(iterative = Off))` through the internal measured seam

**Parameters**: `rows` = 5000, 10000, 20000; `crit` = `raw` (no helper columns, raw-column
criteria) or `helper` (three helper formula columns per row, criteria on them); `counters` = `off`
(the public path, disabled counters) or `on` (counted and timed). The `on`/`off` ratio is the cost
of the instrumentation.

Today's engine needs about 13 GB of heap for `rows=5000 crit=helper` and minutes per invocation at
10k+ rows, so pick a subset and a heap:

```bash
./mill xl-benchmarks.runJmh RecalcBenchmark -p rows=2000 -p crit=raw -jvmArgsAppend -Xmx4g
```

The weekly `perf-trend.yml` workflow runs a subset and uploads the JSON results.

Instrumentation cost, measured on 0.24.1 at `rows=1000` (6 iterations, `ActiveProcessorCount=2`,
shared M4 Max): `raw` 3516 ± 119 ms off, 3454 ± 147 ms on; `helper` 9866 ± 403 ms off,
9908 ± 450 ms on. The difference (-1.8%, +0.4%) is inside the run-to-run error.

## Interpreting Results

JMH outputs results in the following format:

```
Benchmark                                 (rows)  Mode  Cnt   Score    Error  Units
ReadWriteBenchmark.writeWorkbook            1000  avgt    5  45.123 ±  2.456  ms/op
ReadWriteBenchmark.writeWorkbook           10000  avgt    5 123.456 ±  8.901  ms/op
```

- **Score**: Average time per operation (lower is better)
- **Error**: 99.9% confidence interval
- **Units**: Typically ms/op (milliseconds per operation), μs/op (microseconds), or ns/op (nanoseconds)

### Actual Performance Results

Benchmarked on Apple Silicon (M-series), JDK 25:

#### Streaming Reads (SAX Parser - Production Recommendation)
| Rows | POI | XL | Result |
|------|-----|----|--------|
| **1,000** | 1.27 ms | **0.78 ms** | ✨ **XL 39% faster** |
| **10,000** | **7.67 ms** | 7.88 ms | Competitive (POI 3% faster) |
| **100,000** | **72.68 ms** | 87.10 ms | POI 17% faster |

#### In-Memory Reads (For Modification Workflows)
| Rows | POI | XL | Result |
|------|-----|----|--------|
| **1,000** | 1.57 ms | **1.19 ms** | ✨ **XL 24% faster** |
| **10,000** | 14.56 ms | **13.06 ms** | ✨ **XL 10% faster** |
| **100,000** | **165.21 ms** | 191.14 ms | POI 14% faster |

#### Writes (Updated 2025-12 with SaxStax backend)
| Rows | POI | XL SaxStax | XL ScalaXml | Result |
|------|-----|------------|-------------|--------|
| **1,000** | 1.29 ms | **1.25 ms** | 1.92 ms | ✨ **XL 2% faster** (tied) |
| **10,000** | 10.84 ms | **6.89 ms** | 13.94 ms | ✨ **XL 36% faster** |
| **100,000** | 113.35 ms | **69.66 ms** | 182.09 ms | ✨ **XL 39% faster** |

SaxStax is the default backend since v0.5.0. ScalaXml results shown for comparison.

**Validated Methodology**:
- **Fair comparison**: Both libraries read identical shared file
- **Verifiable data**: Arithmetic series (A{i} = i) enables sum validation
- **No JIT artifacts**: Benchmarks return computed sum (500,500 for 1k rows, 50,005,000 for 10k rows)
- **Write cost isolated**: Files pre-created in @Setup, not measured in read benchmarks

**Key Findings**:
- ✨ **XL is fastest for reads** (< 5k rows): 35% faster streaming, 26% faster in-memory
- ✨ **XL is fastest for writes** (all sizes): 36-39% faster than POI with SaxStax backend
- ✅ **XL competitive on large files**: Within 8% of POI on 10k row streaming reads
- 💾 **Row buffering** stays bounded. [Total memory](../README.md#streaming-large-files) also depends on row width, input chunks, workbook metadata and retained results.
- ⚡ **SAX parser**: 3.8x speedup vs previous fs2-data-xml implementation

Use `ExcelIO.readStream()` to process rows incrementally and `ExcelIO.read()` for random access and modification.

## CI Integration

*(To be added in WI-16)*

Benchmarks will run on PRs targeting main branch with:
- Baseline comparison against main branch
- Regression detection (fail if >10% slowdown)
- Performance trend tracking

## Development

### Adding New Benchmarks

1. Create new benchmark class in `xl-benchmarks/src/com/tjclp/xl/benchmarks/`
2. Extend with JMH annotations (`@Benchmark`, `@State`, `@Param`)
3. Suppress WartRemover warnings: `@SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.Null"))`
4. Use `scala.compiletime.uninitialized` for JMH fields
5. Run `./mill xl-benchmarks.listJmhBenchmarks` to verify detection

### Example Benchmark

```scala
package com.tjclp.xl.benchmarks

import org.openjdk.jmh.annotations.*
import java.util.concurrent.TimeUnit
import scala.compiletime.uninitialized

@State(Scope.Benchmark)
@BenchmarkMode(Array(Mode.AverageTime))
@OutputTimeUnit(TimeUnit.MILLISECONDS)
@Warmup(iterations = 3, time = 1, timeUnit = TimeUnit.SECONDS)
@Measurement(iterations = 5, time = 2, timeUnit = TimeUnit.SECONDS)
@Fork(value = 1)
@SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.Null"))
class MyBenchmark {

  var data: MyData = uninitialized

  @Setup(Level.Trial)
  def setup(): Unit = {
    data = generateTestData()
  }

  @Benchmark
  def myOperation(): Result = {
    performOperation(data)
  }
}
```

## Notes

- Benchmarks use fixed seeds (`Random(42)`) for reproducibility
- WartRemover warnings are acceptable for benchmark code (performance-critical)
- JMH handles statistical analysis (warm-up, measurement iterations, forking)
- Use `uninitialized` for JMH-managed fields (Scala 3 requirement)

## References

- [JMH Documentation](https://github.com/openjdk/jmh)
- [Mill JMH Module](https://mill-build.org/mill/contrib/jmh.html)
- [XL Performance Guide](../docs/reference/performance-guide.md)
