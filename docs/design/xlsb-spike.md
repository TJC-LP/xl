# XLSB values import spike

XL can import ordinary binary worksheets into its existing `Workbook` and `CellStore` with no new runtime dependency. The entry point is explicit because the result is a snapshot of stored cell values. A cached formula result can be stale.

```scala
import com.tjclp.xl.scripting.{*, given}

val snapshot = orExit(Excel.readXlsbValues("model.xlsb"))
Excel.write(snapshot, "values.xlsx")
```

For effectful callers, `ExcelIO.instance[IO].readXlsbValues(path, config)` returns `IO[XLResult[Workbook]]`. It uses the same `ReaderConfig` limits as the XLSX reader.

## What the prototype preserves

- Worksheet names, order, visibility, sparse coordinates, and the workbook date system.
- Blank, numeric (IEEE double and compact RK), Boolean, error, and text cells. Inline strings, shared strings, and rich text yield plain text.
- Stored numeric, string, Boolean, and error formula results. Dates, times, currencies, and percentages keep their underlying numeric values.

The input must be an unencrypted ZIP workbook containing ordinary worksheets. Other sheet types cause an import error naming the sheet. Formula expressions, styling, charts, macros, and other workbook objects are outside the import. The result has no source package attached. Writing it creates a fresh XLSX file.

## How it works

The importer follows OPC relationships from the package root to the workbook, shared strings and each worksheet. It reads one binary part into memory at a time and builds an in-memory workbook. A bounds-checked BIFF12 record fold handles variable-length headers and skips extension blocks. The payload decoder uses the same typed cell model as the XLSX reader. [MS-XLSB record framing](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xlsb/7bf1de78-9cda-4002-8411-086f79cd4b60) and [record enumeration](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xlsb/30e2eaae-0b1e-4e8e-a465-e1ce5575868d).

## Compatibility observed

The local run opened 21 of 24 byte-distinct files drawn from Apache POI, LibreOffice, Apache Tika and one synthetic model. Three files exposed boundaries of the prototype.

| File | Outcome |
| --- | --- |
| `protected_passtika.xlsb` | Password-encrypted package |
| `Simple.xlsb` | Excel 2007 Beta 2 uses an older sheet declaration layout |
| `tdf108017_calcProtection.xlsb` | Contains the chart sheet `ProtectedChart` |

A separate comparison with pyxlsb 1.0.10 matched every populated cell by sheet and coordinate in eight of those workbooks (246 values). The committed integration fixture includes an empty sheet, repeated shared strings and a formula with a cached total of 4995. [Apache POI sample](https://github.com/apache/poi/blob/cfb713df29a3f57a2f132780ec4b173e86436d47/test-data/spreadsheet/sample.xlsb).

Run the reproducible tests from the repository root.

```sh
./mill xl-ooxml.test.testOnly '*XlsbPartsSpec' + xl-cats-effect.test.testOnly '*XlsbImportSpec'
```

For a display-oriented reader, the next useful increment is decoding cell formats from the binary styles part so callers can distinguish date serials, percentages and general numbers. Editing an XLSB in place would additionally require formula-token handling and a binary writer with part preservation.
