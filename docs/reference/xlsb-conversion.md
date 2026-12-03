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

## Rich text

Rich text in cells, shared strings and notes uses the workbook’s indexed font table. Conversion retains run boundaries and native formatting, including theme colors and tints, underline styles, superscript and subscript, font family, charset and scheme. Source-backed cell and note edits and streamed rows use the same font indexing rules.

Strict conversion identifies an unsupported run property and its cell or note location. AllowLoss records that property in the conversion report and retains its supported siblings.

Worksheet AutoFilters retain their range and selected values, custom comparisons, date groups, top-ten and dynamic conditions, colors and icons. An Office 2010 alternate-content column exposes its modern condition and its older Excel fallback as `FilterCriteria.Alternate`. Strict conversion reports unrecognized criteria with their column IDs. An explicit lossy conversion can retain the other columns, and a native source-backed edit preserves untouched column records.
