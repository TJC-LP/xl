# XLSB and XML workbook conversion

Reading a source-backed workbook and writing it to the other workbook format invokes strict conversion. The output suffix selects XLSB, XLSX, or macro-enabled XLSM.

```scala
import com.tjclp.xl.scripting.{*, given}

val model = Excel.read("financial.xlsb")
Excel.write(model, "financial.xlsx")
```

The converter stages current edits using the source format’s preservation writer, then builds the destination from that revision. It transfers compatible DrawingML charts and drawings, referenced images, themes, document properties and VBA assets from the staged package. This preserves chart presentation markup that XL can display only in part. Workbook and worksheet VBA code names follow the converted tabs. External workbook relationships remain external and are never fetched.

The explicit `writeXlsb` entry point writes binary workbooks and refers XML sources to the converter.

Strict conversions fail before replacing the destination when they encounter a documented loss, such as a VBA project headed to XLSX, an unmodeled sheet or source part, or an untranslatable formula record. XLSM and XLSB can carry VBA projects. An input dependency must still be available and match its fingerprint for a source-backed conversion.

Use the report API when an omission is acceptable.

```scala
import cats.effect.IO
import java.nio.file.Path
import com.tjclp.xl.io.WorkbookConversion

val converted = WorkbookConversion.convert[IO](
  Path.of("financial.xlsb"), Path.of("review.xlsx"),
  WorkbookConversion.Policy.AllowLoss
)
```

Each reported loss includes its source part or cell and the affected feature. The report also lists compatible source assets copied to the destination. Where an expression cannot be represented, the explicit lossy path can retain its stored value. Some invalid workbook structures cannot be converted.

An XLSB-to-XLSB file conversion verifies the workbook directory and ZIP entry checksums, then publishes the original bytes without loading the cells. Conversion across formats also carries worksheet custom properties and their binary values, manual page breaks, classic sort conditions and Office 2010 data validation. Extended validation retains its formula ranges, prompt settings and revision identifiers. A locale-specific binary sort method that does not identify the collation is reported as a loss.

XL reads up to 1,026 page breaks per axis from XLSB. Binary output supports 1,023 per axis. If a page-break collection or worksheet custom property cannot be converted, `--allow-loss` reports the affected item and preserves the other readable settings. [Excel worksheet limits](https://support.microsoft.com/en-us/excel/excel-specifications-and-limits) · [BIFF12 row-break header](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xlsb/df559790-8be2-4187-95c7-ce4641bfc36a) · [BIFF12 column-break header](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xlsb/78da24c7-9011-42bf-b60a-f435b237ea2b)

## Rich text

Rich text in cells, shared strings and notes uses the workbook’s indexed font table. Conversion retains run boundaries and native formatting, including theme colors and tints, underline styles, superscript and subscript, font family, charset and scheme. Source-backed cell and note edits and streamed rows use the same font indexing rules.

Strict conversion identifies an unsupported run property and its cell or note location. AllowLoss records that property in the conversion report and retains its supported siblings.

Excel 2013 sometimes stores a final formatting marker immediately after a string’s last character. XL reads it as an empty styled run and preserves it on source-backed binary saves. SpreadsheetML can store an empty styled run. Conversion to a conforming XLSB reports its location because native format runs must start on a character.

## Phonetic guides

A cell's `RichText.phonetics` holds its pronunciation, base-text ranges and phonetic display settings. Offsets count UTF-16 code units. `RichText.toPlainText` returns the visible cell text. For example, `RichText.plain("日本").withPhonetics(PhoneticText.ruby(0, 2, "ニホン"))` attaches a reading across both base characters.

BIFF12 permits a reading for the whole string without individual ranges. XL writes that as a whole-string `rPh` range in SpreadsheetML. Strings with phonetic settings and no reading retain their `phoneticPr`. A reading without local settings inherits its worksheet default when the workbook is loaded. The one-pass row stream returns each string’s declared settings as it encounters the cell data. When native runs have different display settings, strict conversion identifies the affected cell. AllowLoss retains its readings and ranges and selects a single style for the XML string. A native read and save preserves the separate run settings. Strict conversion also identifies reading text preceding the first mapped segment when XML has no base range for it. When converting to XLSB, AllowLoss reports empty XML ruby segments and keeps the segments that contain reading characters.

## Worksheet zoom

`SheetView` keeps the active zoom and the zoom remembered for Normal, Page Break Preview, and Page Layout views. Some Excel 2013 exports contain an out-of-range value in an inactive zoom cache. XL reads the active view and preserves that cache on native saves until its setting is edited. Cross-format conversion reports the affected view and its source percentage.

## Worksheet filters

Worksheet AutoFilters retain their range and selected values, custom comparisons, date groups, top-ten and dynamic conditions, colors and icons. An Office 2010 alternate-content column exposes its modern condition and its older Excel fallback as `FilterCriteria.Alternate`. Strict conversion reports unrecognized criteria with their column IDs. An explicit lossy conversion can retain the other columns, and a native source-backed edit preserves untouched column records.

## Built-in number formats

Cell and named-style XFs retain the source built-in number-format ID, including locale-sensitive accounting slots. An explicitly declared built-in code keeps its reserved slot even if an ordinary custom format has the same code. An XML override at a reserved ID that BIFF12 cannot declare is identified during strict conversion. AllowLoss assigns that code a legal custom slot. BIFF12 permits localized declarations at IDs 5–8, 23–26, 41–44 and 63–66. [Microsoft BIFF12 number-format record](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xlsb/32f76a5f-828c-4ebb-ace8-e1f11c2101d1)

Some producers also place localized declarations at reserved IDs outside the BIFF12 ranges in the original XLSB. When converting these files to XML, AllowLoss records the source ID and carries the precise code in a legal custom slot. That resulting XML can be converted back to XLSB without a second format-ID loss.

## Hyperlink theme colors

Cell formatting can refer to the workbook’s hyperlink and followed-hyperlink colors through `ThemeSlot.Hyperlink` and `ThemeSlot.FollowedHyperlink`. Both formats retain the slot and tint, so changing the workbook theme changes the rendered color.

## Superscript and subscript

`Font.withScript(FontScript.Superscript)` raises text and `FontScript.Subscript` lowers it. Use `FontScript.Baseline` to restore ordinary text. Cell fonts and rich-text runs retain these settings in both formats.

## Strikethrough

`Font.withStrike()` applies a line through text and `Font.withStrike(false)` clears it. Cell fonts and rich-text runs retain this setting in both file formats. A conditional format can override it for display.

## Diagonal borders

`Border.withDiagonal` sets a shared line style and color for the rising, falling or crossed lines of a cell. For example, `Border.none.withDiagonal(DiagonalBorder.both(BorderSide(BorderStyle.Thin, Color.Rgb(0xff287799))))` applies a blue cross. `withoutDiagonal` clears that line and its direction flags. Both workbook formats retain their four edge borders independently. HTML and SVG render active lines, including on blank styled cells and merged cells.

## Workbook compatibility version

Converting an Excel workbook preserves its saved compatibility version and its minimum version for warnings. Both fields use unsigned 32-bit values. A future record with a different producer at the same record number is reported as an unknown extension. [Microsoft workbook compatibility schema](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/294f537a-8085-415a-82ad-979e2912c316)

## Slicers

A tabular PivotTable slicer keeps its source field, ordered cache items, selected items, connected PivotTables, caption, layout and drawing anchor through XLSB/XLSX conversion. The converter follows the workbook and sheet relationships and remaps physical tab IDs when the destination renumbers sheets. Missing pivot bindings or unrecognized slicer data are reported before a strict write. Explicit lossy conversion drops orphaned slicer controls with their drawing anchors. A ListObject slicer retains the table and column it filters, its sort options, its drawing, and the table's filter predicates. Source and destination table IDs may differ. An unresolved or ambiguous binding is reported on conversion.

## Workbook palettes

Cell fonts, fills and borders can reference entries in the workbook’s 64-color palette. The style API resolves those references to `Color.Rgb` in both formats. A workbook with a partial palette uses Excel’s standard colors for the remaining slots. A cell style copied to another workbook keeps its visible color. An edit to a source workbook retains the indexed references on its existing style records.

## Worksheet calculation and display settings

Conversion carries the worksheet’s full-calculation-on-load flag, its classic ignored-error rules and their cell ranges, and the workbook’s embedded display range. Checked XLSB row and column edits move the ignored-error ranges with the cells. A package thumbnail retains its original image bytes and relationship.

Some clipboard workbooks include a descent measurement on each row and omit the sheet default required by the XLSB known-fonts record. When the measured rows agree, an explicit lossy conversion keeps those rows and reports the value used for the missing default.
