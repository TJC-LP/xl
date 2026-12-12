# Excel binary workbooks

XL reads the BIFF12 parts in an Excel binary workbook into the same `Workbook`, `Sheet` and `CellValue` types used for XLSX. The package’s declared workbook part identifies the input format. A file destination ending in `.xlsb` selects binary output.

## Open, inspect and edit

```scala
import com.tjclp.xl.scripting.{*, given}

val source = Excel.read("forecast.xlsb")
val inputs = orExit(source("Assumptions"))
val updated = source.put(inputs.put(ref"B2", CellValue.Number(BigDecimal("0.22"))))
Excel.write(updated, "forecast-edited.xlsb")
```

An ordinary binary read retains formula expressions, their stored results and the original package. A no-op save reproduces the unencrypted source archive byte-for-byte. Edited saves verify the source fingerprint before publishing to the destination. Unknown formula tokens and workbook objects can have a source-backed representation. Operations that need to reinterpret unsupported content can return a typed error. For a low-level XML preview, `OoxmlWorksheet.fromDomain` emits the stored result of an opaque formula. `fromDomainChecked` returns an error when the expression cannot be represented.

For a values snapshot, `Excel.readXlsbValues(path)` returns an `XLResult[Workbook]`. Formulas become their stored results, formatted dates remain serial numbers, and the result can be exported as a fresh XLSX. Use this API when those are the desired conversion semantics.

Source-backed saves can add and rebind workbook and sheet-scoped defined names. Removing a name or its owning sheet updates the BIFF12 name ordinals in surviving formulas. Copying a worksheet creates names scoped to the copy and allocates unique names for its tables.

For frozen panes, XL writes both native freeze flags. Desktop Excel opened a B2 freeze with one frozen row and one frozen column when the BrtPane flag byte was `0x03`. With `0x02`, Excel reported an unfrozen window. This differs from the flag combination described in MS-XLSB §2.4.723. [BrtPane specification](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xlsb/78b6ad6c-9099-4d60-ae79-9c4350284ec6)

## Formula caches and recalculation

Every native XLSB formula record carries a stored result. XL rounds computed numeric results to the nearest Excel binary64 number when saving, including results such as `1/3`. A numeric literal that cannot round-trip through binary64 produces a write error. When a model formula has `cachedValue = None`, XL writes a provisional empty string and sets `GrbitFmla.fAlwaysCalc` to request recalculation. A reader opened before Excel recalculates therefore sees `Some(CellValue.Text(""))` and the formula’s recalculation flag. A values-only read returns the stored empty string.

A formula such as `IF(FALSE,1,"")` can also have a genuine empty-string result, including when the source workbook requests recalculation. XL preserves that stored value. The flag tells a consumer to recalculate. A genuine empty result and a provisional result can have identical native bytes.

## Streaming

```scala
import java.nio.file.Paths
import cats.effect.IO
import com.tjclp.xl.io.ExcelIO

val excel = ExcelIO.instance[IO]
val path = Paths.get("forecast.xlsb")
val rows = excel.readSheetStream(path, "Assumptions")
```

The binary row API streams sparse rows and retains their source style IDs. The default path indexes shared strings in temporary files. A supplied shared-string table can be reused across repeated range reads. `ExcelIO.withSpillDir` selects the scratch location. Metadata and dimension reads can stop before worksheet cell data. The binary streaming writer stages worksheet bodies and publishes the completed ZIP atomically.

## Protected workbooks

The `xl-office-crypto` module provides `OfficeCrypto.readXlsb`, `writeXlsb`, `decryptedPackage` and `encryptPackage`. The first two use the complete workbook model. `decryptedPackage` gives streaming callers a temporary plaintext path scoped to a Cats Effect `Resource`. Agile AES-256 is the default output format, with Standard AES-128 available explicitly. New encryption uses fresh cryptographic material on each write.

For the CLI, supply `XL_INPUT_PASSWORD` through the process environment. When editing an encrypted input, the CLI protects the output with the same password. `XL_OUTPUT_PASSWORD` selects a different output password or protects a new binary workbook.

Worksheet permissions, workbook structure locks and cell visibility use the shared protection model in both binary and XML workbooks. [Editing protection](editing-protection.md)

## Verify output

`xl -f forecast.xlsb lint` checks package relationships, content types, BIFF12 sheet structure, coordinates, shared-string and style references, binary index positions and what-if table geometry. A repair finding includes the affected part and location. The native release smoke test exercises editing, formula caches, bounded reading and encryption against a public test fixture.

```sh
bash scripts/verify-xlsb-native.sh out/xl-cli/nativeImage.dest/native-executable
```

The original values-import experiment and its corpus are documented in the [spike notes](../design/xlsb-spike.md). The binary layout is specified by Microsoft. [MS-XLSB](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xlsb/acc8aa92-1f02-4167-99f5-84f9f676b95a)

## Sparklines

A worksheet exposes its sparkline groups through `sheet.sparklineGroups`. Each sparkline has a destination cell and an optional source range or defined name. Its group holds the shared colors, point markers, vertical scales, date-axis range and line weight. The XML and binary workbook APIs use the same model.

```scala
import com.tjclp.xl.{*, given}

val trend = Sparkline(ref"D4", Some("Data!A2:A6"))
val group = SparklineGroup(Vector(trend), options = Set(SparklineOption.High))
val updated = sheet.withSparklineGroups(Vector(group))
```

Source-backed writes keep unrelated worksheet extensions and the original markup of unchanged groups. Editing a group with unmodeled vendor fields returns a diagnostic. A structural edit tracks destination cells and local range sources, including anchored references.

## Threaded comments

Source-backed conversion carries the workbook’s person list and each worksheet’s threaded conversations. The original XML preserves authors, timestamps, mentions, reply IDs, resolved states and extension fields. Checked row and column edits move the anchored conversation in both workbook formats. Removing a parent comment’s cell also removes its replies. [Microsoft threaded-comment schema](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/42f9b03d-9662-4204-9783-dbeb324a691c)
