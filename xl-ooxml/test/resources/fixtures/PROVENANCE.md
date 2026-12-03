# Fixture corpus provenance (GH-240)

Real-file test inputs produced by **foreign writers** (openpyxl, LibreOffice, Microsoft
Excel), so reader tests against them cannot be self-fulfilling round-trips of XL's own
XML dialect.

**All content is synthetic/invented for testing. No confidential data.**

## Regeneration

```bash
python3 scripts/generate-fixtures.py            # everything (needs soffice for -lo files)
python3 scripts/generate-fixtures.py --skip-lo  # openpyxl fixtures only
```

- Generated on macOS with **Python 3.14.3**, **openpyxl 3.1.5**, **LibreOffice 25.8.2.2**.
- openpyxl fixtures are **byte-stable** across regeneration: cell dates are fixed
  literals, docProps timestamps and zip entry timestamps are pinned by the script
  (including the `dcterms:modified` stamp openpyxl rewrites at save time).
- `*-lo.xlsx` files are **not byte-stable** across regeneration (LibreOffice embeds
  generation metadata in docProps); the committed files are canonical. Only regenerate
  them deliberately.
- Budget: total corpus must stay **< 1 MB** (script enforces; currently ~60 KB).

## Files

| File | Producer | Contents |
|------|----------|----------|
| `small-values.xlsx` | openpyxl | Sheet `Values`: strings (ASCII, accented latin, CJK, astral-plane emoji, leading/trailing spaces, internal double spaces — **inline-string dialect**, `xml:space="preserve"`), numbers (int, negative, decimal, 13-digit, `1.23e-10` lowercase exponent, `9.99e15`), booleans, date serials (45366, 45366.6046875), digit string `"0123"` |
| `styled.xlsx` | openpyxl | Sheet `Styled`: Arial 14 bold red on yellow fill, italic + thin box border, `$#,##0.00` and `0.00%` numFmts, `yyyy-mm-dd` date format, wrap + center + indent 2, thick bottom border, merge `A4:C4`; every cell carries `s=1..8` |
| `formulas.xlsx` | openpyxl | Sheets `Data` (numbers) + `Calc`: `SUM(Data!A1:A5)`, cross-sheet `Data!A1*2`, leading-plus `+Data!A2`, absolute `$A$1+A2`, mixed `SUM($A$1:A4)`; cached values are **empty** (`<f>…</f><v />`) |
| `autofilter.xlsx` | openpyxl | Sheet `Filtered`: 3×6 table with `autoFilter ref="A1:C6"` |
| `chart-bar.xlsx` | openpyxl | Sheet `ChartData`: quarter/units table + BarChart anchored at D2 → `xl/charts/chart1.xml`, `xl/drawings/drawing1.xml` (+rels). NOTE: openpyxl binds `xmlns:r` on the `<drawing>` element itself, not the worksheet root |
| `chart-stacked.xlsx` | openpyxl | Sheet `StackData`: quarter/North/South table + stacked col BarChart (2 series, names from header row, title `Synthetic Stacked Units`) with EXPLICIT `overlap=100` (openpyxl does not set it; xl's reader requires it for stacked groupings) anchored at E2 → `xl/charts/chart1.xml` |
| `chart-scatter.xlsx` | openpyxl | Sheet `ScatterData`: X/Y table + ScatterChart (title `Synthetic Scatter`) anchored at D2 — outside the GH-222 typed fence, pins whole-anchor `Drawing.Preserved` byte round-trip |
| `image.xlsx` | openpyxl | Sheet `HasImage`: 73-byte hand-assembled 3×3 PNG (base64 literal in the script, no Pillow) anchored at B2 → `xl/media/image1.png`, `xl/drawings/drawing1.xml` |
| `comments-hyperlinks.xlsx` | openpyxl | Sheet `Notes`: comment on A1 (author `Fixture Bot`) — stored in openpyxl's `xl/comments/comment1.xml` subdirectory dialect + VML; external hyperlink `https://example.com/xl-fixtures` on B1; internal `#Notes!A1` link on B2 |
| `image-shape.xlsx` | derived (zip surgery on image.xlsx) | Same as image.xlsx plus a rel-free `<sp>` shape in a `twoCellAnchor editAs="oneCell"` appended to the SAME `wsDr` — mixed typed-Picture + Preserved-fragment coverage for the GH-221 drawing layer. Derivation: replace `</oneCellAnchor></wsDr>` in `xl/drawings/drawing1.xml` with the shape anchor, zip timestamps pinned to 1980-01-01 |
| `doctype-hostile.xlsx` | derived (zip surgery on small-values-lo.xlsx) | "Hostile but Excel-valid" field-workbook class (GH-350): DOCTYPE prologs on `xl/workbook.xml` (SYSTEM form), `xl/worksheets/sheet1.xml` + `xl/sharedStrings.xml` (internal subsets whose comments contain `'` and `]` — scanner traps), and `xl/styles.xml` (SYSTEM form **behind a UTF-8 BOM**); 3000 extra VARIED `cellXfs` (varied so the part stays under the 100:1 zip-bomb ratio guard); an `xl/externalLinks/externalLink1.xml` part (+rels, content-type override, `<externalReferences>` in workbook.xml). Cell values identical to small-values-lo.xlsx. Derivation: deterministic text splices on the named parts, zip timestamps pinned to 2024-01-15 09:30 |
| `condformat.xlsx` | openpyxl | Sheet `CondFmt` (GH-136): 7 `<conditionalFormatting>` blocks (8 cfRules) — cellIs `>100` + expression `stopIfTrue` (TWO rules on `B2:B9`), 3-point colorScale `C2:C9`, plain dataBar `D2:D9`, containsText `"todo"` with the canonical `SEARCH` formula `E2:E9`, top10 rank 3 `F2:F9`, **iconSet 3Arrows** `G2:G9` (outside the typed fence — pins `CfRule.Preserved`), between on **multi-range sqref** `H2:H5 J2:J5`; `<dxfs count="3">` in the **openpyxl dxf dialect** (`patternFill patternType="solid"` with fgColor+bgColor; `<b val="1"/>`) |
| `condformat-lo.xlsx` | LibreOffice (from condformat.xlsx) | Same rules re-encoded: dxfs flip to the **Excel-native dialect** (`<patternFill><bgColor/></patternFill>`, `<b val="1"/>` → `<b/>` minimized); every cfRule gains default-noise attrs (`aboveAverage="0" equalAverage="0" bottom="0" percent="0" rank="0" text=""`), colorScale min/max cfvos gain `val="0"`, dataBar gains `minLength/maxLength` + a child `extLst` x14 GUID pairing — all OUTSIDE xl's typed whitelists, so the file pins the rule-level `CfRule.Preserved` verbatim ride-through at scale |
| `small-values-lo.xlsx` | LibreOffice (from small-values.xlsx) | **SST dialect** (everything `xml:space="preserve"`), explicit `t="n"`/`s=` on every cell, booleans rewritten as cached `TRUE()`/`FALSE()` formulas, `1.23E-010` three-digit exponent, adds `docProps/custom.xml` |
| `styled-lo.xlsx` | LibreOffice (from styled.xlsx) | LibreOffice re-encoding of all styles (own styles.xml layout) |
| `formulas-lo.xlsx` | LibreOffice (from formulas.xlsx) | Same formulas with **computed cached values** (`<f aca="false">…</f><v>150</v>`) |
| `reference-operators-lo.xlsx` | LibreOffice 25.8 (from an openpyxl source written to a temp dir by `gen_reference_operators`, not committed) | GH-669: union `,` (LibreOffice re-spells it `(A1~A2)`), intersection ` `, `INDEX` area_num, `AREAS`, array constants, `TRUE()`/`FALSE()` calls and a repeated-sheet range (`Sheet1!B1:Sheet1!B5`, written back as `Sheet1!B1:B5`), each with LibreOffice's **computed cached value** — the oracle `ReferenceOperatorsSpec` recalculates against |
| `formula-records.xlsx` | derived (deterministic zip assembly) | GH-430 formula-record corpus, sheet `Records`: 2-D data table (`<f t="dataTable" ref="F2:G3" dt2D="1" dtr="0" r1="A1" r2="A2"/>` on every interior cell, one carrying a cached `#NUM!` with `ca="1"` and `t="e"`), 1-D column table (`H2:H4`, `dtr="0"`, `r1="G1"`), 1-D row table (`B6:D6`, `dtr="1"`, `r1="A6"`), multi-cell CSE array group (anchor `<f t="array" ref="C8:C9">A8:A9*10</f>` at C8; member C9 is a cached `<v>`-only constant — per-cell faithfulness), and a single-cell array record at E10. Derivation: `scripts` are not needed — six hand-authored parts (content types, rels, workbook, styles, sheet) zipped with timestamps pinned to 2026-07-22 09:30 (see FormulaRecordPreservationSpec for the byte laws it pins) |
| `datatable-excel.xlsx` | Microsoft Excel 16.x (macOS), AppleScript `data table` command (GH-419 design panel); generator script xl419-p1-make-dt.applescript in ~/Downloads | Sheet `Sheet1`, all three native data-table shapes in Excel's own record dialect (corner-only records, `ca` as Excel left it): 3×3 2-D table (`<f t="dataTable" ref="F2:H4" dt2D="1" dtr="1" r1="A1" r2="A2" ca="1"/>` on F2 only; corner formula `E1=A1*A2`, row axis F1:H1, column axis E2:E4, cached interiors 1000..9000), 1-D column table (`ref="F10:F12" dt2D="0" dtr="0" r1="A2"`, source formula `F9=A2*100`, axis E10:E12), 1-D row table (`ref="B21:D21" dt2D="0" dtr="1" r1="A1"`, source formula `A21=A1+1`, axis B20:D20) |
| `datatable-excel-edge.xlsx` | Microsoft Excel 16.x (macOS), AppleScript `data table` command (GH-419 design panel); generator script xl419-p1-make-dt.applescript in ~/Downloads | Sheet `Sheet1`, data-table edge geometry: 2×2 2-D table `L2:M3` with an EMPTY corner cell (K1 absent — Excel caches all-zero interiors), 1×1 2-D table with a BARE single-cell record ref (`<f t="dataTable" ref="Q2" dt2D="1" dtr="1" r1="A1" r2="A2"/>` — pins the writer's bare-ref rendering), two-result-column 1-D column table `T2:U4` (source formulas `T1=A2*100`, `U1=A2+7`, shared axis S2:S4). Sheet2 empty (tab-selected) |
| `named-styles-excel.xlsx` | derived (Microsoft Excel 16.x styles part, stripped by deterministic text surgery) | GH-610/GH-611 named-style corpus. `xl/styles.xml` is an Excel-authored financial model's styles part reduced to **8 named styles** — `Normal` plus `Percent 3 4`, `Heading 1 2`, `Bad 2`, `Input 2`, `Calculation 2`, `Comma 2`, `Smart Forecast` — keeping only the 8 fonts, 6 fills, 3 borders and 1 custom `numFmt` (195) they reference (tables renumbered densely, every `<xf>`/`<cellStyle xr:uid>` otherwise verbatim), 10 `cellXfs` whose `xfId`s are `0 1 2 3 4 5 6 7 0 6` (xfs 6 and 8 differ ONLY in `xfId`: "Comma 2" applied vs the same formatting typed by hand), and the root element, `<dxfs count="0"/>`, `<tableStyles>`, `<colors><mruColors>` (9 colours) and the x14 slicer / x15 timeline `<extLst>` byte-verbatim from the model. Sheet `Styles`: A1..A10 use cellXfs 0..9 in order; SST holds `He said "hi"` (literal quotes, as Excel writes them); B1 is `="say "&"hi"` with cached `say hi`; `workbook.xml` defines `Tags` = `{"detail",#N/A,FALSE,"mfg"}`. Zip timestamps pinned to 2026-09-08 09:30 |
| `malformed-workbook.xlsx` | derived (zip surgery on small-values.xlsx) | **Intentionally NOT well-formed** (GH-349) — excluded from `TestFixtures.all`, corpus laws must not parse it. `xl/workbook.xml` closing tag replaced (`</workbook>` → `</workbook-truncated>`), so Xerces raises the XMLMessages-backed diagnostic `The end-tag for element type "workbook" must end with a '>' delimiter.` Pins that parse failures surface the real Xerces message (JVM: `WorkbookMetadataReaderSpec`; native binary: the GH-349 smoke step in `.github/workflows/release.yml`, where a missing bundle registration degrades it to `Could not load any resource bundle`). Zip timestamps pinned to 1980-01-01 |

## Consumers

- `xl-ooxml/test/.../FixtureCorpusSpec.scala` — dialect parsing + value spot-checks + write→read stability
- `xl-ooxml/test/.../FixturePreservationSpec.scala` — chart/drawing/media preservation ground truth (GH-221/GH-222)
- `xl-ooxml/test/.../CfPreservationSpec.scala` — conditional-formatting typed/Preserved split, authored+preserved coexistence, dxf append-only laws (GH-136, condformat*.xlsx)
- `xl-cats-effect/test/.../StreamingParitySpec.scala` — streaming vs in-memory reader parity law
  (xl-cats-effect test resources include this directory via `xl-cats-effect/package.mill`)
- `xl-ooxml/test/.../WorkbookMetadataReaderSpec.scala` + `.github/workflows/release.yml`
  ("Smoke test native binary" step) — malformed-workbook.xlsx only (GH-349 readable-diagnostic guard)
- `xl-ooxml/test/.../DataTableAuthoringSpec.scala` — datatable-excel*.xlsx byte laws: authored
  records equal Excel's own bytes; clean rewrite copies the worksheet parts verbatim (GH-419)
- `xl-ooxml/test/.../NamedStylesPreservationSpec.scala` + `TextQuoteEscapingSpec.scala` —
  named-styles-excel.xlsx: named-style tables, `xfId`s, palette and extLst survive a regenerating
  write on both backends (GH-610); `"` rides verbatim in shared strings, formulas and defined names
  (GH-611)
- `xl-evaluator/test/.../DataTableSeederSpec.scala` — datatable-excel*.xlsx as the seeding oracle:
  strip caches, re-seed, compare against Excel's computed interiors (GH-419; xl-evaluator test
  resources include this directory via `xl-evaluator/package.mill`)

## Binary workbook

`poi-sample.xlsb` is an unmodified copy of Apache POI's three-sheet test workbook.
Sheet1 contains text, compact numbers and a cached total of 4995. The middle sheet, `rich test`, reuses
shared strings. Sheet3 is empty. Apache POI, copyright 2003–2026 The Apache
Software Foundation, Apache License 2.0. [Upstream fixture](https://github.com/apache/poi/blob/cfb713df29a3f57a2f132780ec4b173e86436d47/test-data/spreadsheet/sample.xlsb).

`poi-beta2.xlsb` is Apache POI's unmodified Excel 2007 Beta 2 workbook with three tabs. Its sole cell describes the originating Excel version. Apache POI, copyright 2003–2026 The Apache Software Foundation, Apache License 2.0. [Upstream fixture](https://github.com/apache/poi/blob/cfb713df29a3f57a2f132780ec4b173e86436d47/test-data/spreadsheet/Simple.xlsb).

`compact-cells.xlsb` was generated for XL using SheetJS 0.18.5 with `bookType: "xlsb"` and `bookSST: true`. The Grid worksheet contains two synthetic rows with shared strings, numbers, booleans and a leading empty position in row 2. The producer encodes contiguous values using the four-byte short cell header with an implicit column. [Producer implementation](https://github.com/SheetJS/sheetjs/blob/master/bits/68_wsbin.js).

`protected-chart-tab.xlsx` is a synthetic openpyxl workbook with a protected chart tab between two worksheets, an active chart tab, defined names scoped to the chart and final worksheet, and workbook/worksheet editing protection. The chart displays two invented quarterly values. The two physical localSheetId values were set in workbook.xml; ZIP entry timestamps are fixed.

`poi-51519.xlsb` is the independent Japanese workbook from Apache POI's bug 51519 corpus. Its binary SST contains whole-string readings, segmented ruby, and phonetic settings without reading text. SHA-256 is `53ebff181db309ae9b602780591836515678db7590aeb59942f9c3348fe61192`. [Upstream fixture](https://github.com/apache/poi/blob/cfb713df29a3f57a2f132780ec4b173e86436d47/test-data/spreadsheet/51519.xlsb)

`poi-testVarious-styles.bin` is the unchanged `xl/styles.bin` member of Apache POI’s `testVarious.xlsb`. XF 1 on the original sheet’s B4 selects the file’s explicit localized accounting format 44. The fixture contains the stylesheet alone. [Original workbook](https://github.com/apache/poi/blob/cfb713df29a3f57a2f132780ec4b173e86436d47/test-data/spreadsheet/testVarious.xlsb)

`calamine-short-cell-styles.bin` is the unchanged `xl/styles.bin` member of calamine’s public short-cell test workbook. It defines a Chinese time format at ID 56 even though both XFs use format zero. [Source workbook](https://github.com/tafia/calamine/blob/b256767cf7528313f386b1f468fdc9090941529f/tests/short_cell_records.xlsb)
