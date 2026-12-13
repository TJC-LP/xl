# Output Format Reference

Detailed specifications for `view --format` options.

## Format Summary

| Format | Output | Requires |
|--------|--------|----------|
| markdown | Text table (single-view default) | One view |
| json | Structured JSON (default with several ranges or `--json`) | - |
| ndjson | One JSON object per range, in argument order | One or more ranges, omit `--json` |
| csv | CSV text | - |
| html | HTML table | - |
| svg | SVG vector | - |
| png | PNG image | `--raster-output` (auto fallback chain) |
| jpeg | JPEG image | `--raster-output` (auto fallback chain) |
| webp | WebP image | `--raster-output`, ImageMagick |
| pdf | PDF document | `--raster-output` (auto fallback chain) |

## JSON Schema

With multiple ranges, `view` returns `{"views": [...]}` or `data.views` under `--json`.
Each entry is a single view as shown below or carries an `error` with a `code` and `message`.
Check each entry for an error before using its rows. Range errors leave the command exit code
at 0. `--format ndjson` writes those same entries as separate lines as each range finishes.

```json
{
  "sheet": "Sheet1",
  "range": "A1:C2",
  "rows": [
    {
      "row": 1,
      "cells": [
        {"ref": "A1", "type": "text", "value": "Header", "formatted": "Header"},
        {"ref": "B1", "type": "number", "value": 100, "formatted": "100"},
        {"ref": "C1", "type": "formula", "formula": "=B1*2", "value": 200, "formatted": "200"}
      ]
    }
  ]
}
```

**Cell types**: `text`, `number`, `formula`, `bool`, `error`, `datetime`, `empty`

## Raster Options

| Option | Description | Default |
|--------|-------------|---------|
| `--raster-output <path>` | Output file (required) | - |
| `--dpi <n>` | Resolution | 144 |
| `--quality <n>` | JPEG quality 1-100 | 90 |
| `--show-labels` | Add row/column headers | false |
| `--rasterizer <name>` | Force specific rasterizer | auto |

## CSV Options

| Option | Description |
|--------|-------------|
| `--show-labels` | Add column letters as header, row numbers as first column |
| `--formulas` | Show formulas instead of computed values |

## Examples

```bash
# JSON for programmatic parsing
xl -f data.xlsx view A1:D10 --format json

# CSV with labels
xl -f data.xlsx view A1:D10 --format csv --show-labels

# High-quality PNG for visual analysis
xl -f data.xlsx view A1:E20 --format png --raster-output chart.png --show-labels --dpi 300

# JPEG with compression
xl -f data.xlsx view A1:E20 --format jpeg --raster-output chart.jpg --quality 85
```

## Rasterizer Fallback Chain

The CLI automatically tries these four rasterizers in order until one succeeds; a backend that is
available but fails the conversion falls through to the next:

1. **Batik** (built-in) - Works in JVM mode, not in native image
2. **cairosvg** - Python, used when already installed
3. **rsvg-convert** - Fast C/Rust binary (`apt install librsvg2-bin`, `brew install librsvg`); since 0.23.1 the SVG is
   piped on stdin with no `-` positional, which librsvg 2.40-2.54 reject as a file named `-` (#664)
4. **resvg** - Best quality Rust, used when already installed

ImageMagick is never tried automatically (its SVG delegate configuration is fragile); opt in with
`--rasterizer imagemagick` — the only backend for webp, and the fallback for png/jpeg when the
chain fails.

**Format Support**:
- PNG: All rasterizers
- JPEG: Batik, ImageMagick
- PDF: Batik, cairosvg, rsvg-convert
- WebP: ImageMagick only

**Force Specific Rasterizer**:
```bash
xl -f data.xlsx view A1:E10 --format png --raster-output out.png --rasterizer cairosvg
```

**Installation** (OS package manager only; cairosvg and resvg are used when already installed):
```bash
# rsvg-convert (recommended for native image)
brew install librsvg          # macOS
sudo apt install librsvg2-bin # Ubuntu/Debian

# ImageMagick
brew install imagemagick      # macOS
sudo apt install imagemagick  # Ubuntu/Debian
```
