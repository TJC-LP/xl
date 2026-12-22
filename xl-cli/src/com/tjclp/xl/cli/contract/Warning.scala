package com.tjclp.xl.cli.contract

/**
 * A non-fatal condition a run wants the caller to know about. Rendered on stderr as
 * `Warning[<CODE>]: <message>` (see [[Diagnostics.renderWarning]]); the `--json` envelope lists
 * them under `warnings`.
 */
final case class Warning(code: String, message: String, location: Option[Location] = None)
    derives CanEqual

/** The warning vocabulary (ADR-017 §2.3). */
object WarningCode:
  /**
   * An `XlsxReader.Warning` raised while reading the input (missing styles part, malformed
   * drawing).
   */
  val READER_WARNING: String = "READER_WARNING"
  val TRUNCATED: String = "TRUNCATED"
  val HIDDEN_OMITTED: String = "HIDDEN_OMITTED"
  val UNKNOWN_PROPERTY: String = "UNKNOWN_PROPERTY"
  val FORMAT_HINT_IGNORED: String = "FORMAT_HINT_IGNORED"
  val STREAM_BACKEND_ONLY: String = "STREAM_BACKEND_ONLY"
  val RECALC_ERRORS: String = "RECALC_ERRORS"
  val SHEET_AUTOSELECTED: String = "SHEET_AUTOSELECTED"
  val FLAG_IGNORED: String = "FLAG_IGNORED"

  /**
   * `view --eval` could not evaluate some formulas of the window's closure (without `--strict`, or
   * with it on a raster format, which never gates): the failing cells and the formulas blocked
   * behind them show the file's values, the rest is live. For a picture (html, svg, raster) the
   * closure includes what the window's conditional formatting reads.
   */
  val EVAL_FAILED: String = "EVAL_FAILED"

  /**
   * #917: `view --eval` showed a window that depends on a cycle whose iterative calculation did not
   * converge (it ran out of rounds, or stalled on a failing member): those cells show the last
   * round's values, as `recalc` would write them. #933: `recalc` raises it too when it writes such
   * values (`data.unconvergedCycles` lists the cycles). #950: so does every other verb that
   * recalculates (put, putf, batch, …), and `view --eval` over cycles whose saved values do not
   * converge. `--strict` makes it `RECALC_GATE` on every path.
   */
  val NOT_CONVERGED: String = "NOT_CONVERGED"

  /**
   * GH-636: an in-memory load under a lifted `--max-size` whose estimated footprint may exceed the
   * heap — the upper-bound estimate does, the lower-bound one does not. The load proceeds; if it
   * exhausts the heap it fails typed (`RESOURCE_LIMIT`) with the same `--stream`/`-Xmx` hint.
   */
  val MEMORY_PRESSURE: String = "MEMORY_PRESSURE"

  /**
   * GH-641: `stats` over a range holding no numbers. The run succeeds with zero-count statistics —
   * an empty result is a result, as for `search` and `filter` — and this names the likely mistake
   * (a text column) out of band.
   */
  val NO_NUMERIC_VALUES: String = "NO_NUMERIC_VALUES"

  /**
   * GH-628: a `putf` drag, batch `putf … from`, `fill` or `copy` wrote `#REF!` for a reference the
   * shift carried off the grid (before row 1 or column A, past XFD1048576). Excel writes the
   * `#REF!` silently; for an agent it is almost always a mistake, so every such cell is listed —
   * and `--strict` fails on it.
   */
  val OFF_GRID_REF: String = "OFF_GRID_REF"

  /**
   * PR #659 review: `lint` found hygiene-tier findings only (shared-string orphans, unreferenced
   * parts) — the file opens intact, the exit is 0, and `--strict` would have made it 1.
   */
  val LINT_HYGIENE: String = "LINT_HYGIENE"

  /**
   * GH-497: an html/svg/raster `view` could not paint a conditional-format rule that applies to the
   * window — a kind xl does not evaluate yet (icon sets, above/below average, duplicate/unique
   * values, Excel 2010+ data bars), a rule formula that failed, or an evaluation that failed
   * outright — and the picture is drawn without that rule (`not rendered`); or a formula rule
   * failed at some cells only, and is painted wherever it evaluated (`partly rendered`).
   * Informational: never gates, `--strict` included.
   */
  val CF_NOT_RENDERED: String = "CF_NOT_RENDERED"

  /**
   * GH-714: an in-memory `putf` or batch `putf` left a plain formula whose value as a plain cell —
   * Excel's legacy implicit intersection — differs from its value as an array formula
   * (`=SUM(A1:A10*B1:B10)` in row 5 is `A5*B5`; `=A1:A10*2` cannot spill). Names the cells, both
   * values and the remedy: SUMPRODUCT, `putf --array`, or an explicit `@`. Informational: never
   * gates, `--strict` included.
   */
  val IMPLICIT_INTERSECTION: String = "IMPLICIT_INTERSECTION"

  /**
   * GH-714: a write regenerated sheets holding dynamic arrays, but the workbook's cell-metadata
   * part (`xl/metadata.xml`, or wherever its relationship points) is not readable XML, so xl cannot
   * extend it: those records were written without their `cm` marker and Excel opens them as legacy
   * CSE arrays (`{=...}`). The part is kept as it was. Informational: never gates.
   */
  val DYNAMIC_ARRAY_DOWNGRADED: String = "DYNAMIC_ARRAY_DOWNGRADED"

  /**
   * GH-714: a contents clear (`clear`, batch `clear`) reached into a live dynamic array's spill
   * without its anchor. Excel keeps a spill's cells while its anchor stays, so those cells were
   * left as they were and the rest of the range was cleared; the warning names each anchor and the
   * ranges kept. Clearing the anchor removes the whole spill. Informational: never gates.
   */
  val SPILL_CELLS_SKIPPED: String = "SPILL_CELLS_SKIPPED"

  /**
   * GH-714: a `fill` copied a dynamic-array anchor whose last spill runs more than one cell along
   * the fill direction. Each filled cell is its own anchor, one cell from the next, so their spills
   * overlap: Excel shows `#SPILL!` in every copy but the last when it recalculates. xl writes each
   * copy with its own top-left value and does not re-spill (#737). Informational.
   */
  val FILLED_SPILLS_OVERLAP: String = "FILLED_SPILLS_OVERLAP"

  /**
   * GH-714 (#739): the `IMPLICIT_INTERSECTION` check stopped at its budget and found no divergence
   * among the cells it evaluated. The note says how many it checked of how many candidates, so an
   * empty sample is not read as "all clear": the rest were not checked. Informational.
   */
  val INTERSECTION_SAMPLED: String = "INTERSECTION_SAMPLED"

  /**
   * #962: `recalc` kept formulas that call an add-in function (the `_xll.` namespace) at the values
   * the file was saved with, as Excel does when the add-in is not loaded, and recalculated the
   * cells that read them from those values. Names the cells. Informational: never gates.
   */
  val ADDIN_CACHE_KEPT: String = "ADDIN_CACHE_KEPT"

  /**
   * #952: an edit that changed nothing, so a caller reading `--json` need not parse the summary: a
   * `merge` of a single cell or of an area already merged, an `unmerge` of a range with no merged
   * cells. The file is still written. Informational: never gates.
   */
  val NO_CHANGE: String = "NO_CHANGE"
  val TEMPLATE_STYLES_ONLY: String = "TEMPLATE_STYLES_ONLY"

  val all: Vector[String] = Vector(
    READER_WARNING,
    TRUNCATED,
    HIDDEN_OMITTED,
    UNKNOWN_PROPERTY,
    FORMAT_HINT_IGNORED,
    STREAM_BACKEND_ONLY,
    RECALC_ERRORS,
    SHEET_AUTOSELECTED,
    FLAG_IGNORED,
    EVAL_FAILED,
    NOT_CONVERGED,
    MEMORY_PRESSURE,
    NO_NUMERIC_VALUES,
    OFF_GRID_REF,
    LINT_HYGIENE,
    CF_NOT_RENDERED,
    IMPLICIT_INTERSECTION,
    DYNAMIC_ARRAY_DOWNGRADED,
    SPILL_CELLS_SKIPPED,
    FILLED_SPILLS_OVERLAP,
    INTERSECTION_SAMPLED,
    ADDIN_CACHE_KEPT,
    NO_CHANGE,
    TEMPLATE_STYLES_ONLY
  )
