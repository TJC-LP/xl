# XLSB integration fixtures

`poi-bug66682.xlsb` is the unmodified Apache POI regression workbook for bug 66682, from commit `cfb713df29a3f57a2f132780ec4b173e86436d47`. It contains XLOOKUP, dynamic-array metadata and a user function with a zero-length binary name declaration. Copyright 2003–2026 The Apache Software Foundation, distributed under the Apache License 2.0. [Original workbook](https://github.com/apache/poi/blob/cfb713df29a3f57a2f132780ec4b173e86436d47/test-data/spreadsheet/bug66682.xlsb) · [License](https://github.com/apache/poi/blob/cfb713df29a3f57a2f132780ec4b173e86436d47/legal/LICENSE)

SHA-256 `490f0430a6bd44bdf697c7a41a898bce632ce2b775797c3b8c1517764c0900b3`

`pandas-chartsheet.xlsb` is the unmodified pandas Excel I/O fixture. Its worksheet contains ordinary and shared BIFF12 formulas combining SIN and EXP, and the package includes a chart sheet. Distributed under the pandas BSD 3-Clause license. [Original workbook](https://github.com/pandas-dev/pandas/blob/fcbccefa710e19e0b948f571a524e03d7a553927/pandas/tests/io/data/excel/chartsheet.xlsb) · [License](https://github.com/pandas-dev/pandas/blob/fcbccefa710e19e0b948f571a524e03d7a553927/LICENSE)

SHA-256 `ea6e3ffc29de51c54bf03347b2c2299138f430e1895e1e2ab05b1fb7bc252e5c`

`calamine-formula-error-values.xlsb` is the unmodified tafia/calamine regression fixture for cached formula errors. It includes an independently authored SINGLE future-function placeholder. [Original workbook](https://github.com/tafia/calamine/blob/b256767cf7528313f386b1f468fdc9090941529f/tests/formula_error_values.xlsb) · [License](calamine-LICENSE.txt)

SHA-256 `f1a5f7813e153f4723e37fa1ff20b21f4486c996bf6c3da89f215100a53efa0f`

`exceldatareader-issue486.xlsb` is the unmodified ExcelDataReader/ExcelDataReader regression fixture for cached formula errors. It includes an independently authored SINGLE future-function placeholder. [Original workbook](https://github.com/ExcelDataReader/ExcelDataReader/blob/f66cb156dd483723127e3b701366c895c8d3951c/src/TestData/Issue486.xlsb) · [License](exceldatareader-LICENSE.txt)

SHA-256 `6638c25a474a6274ab7836a19ad00cd6bd742da9f63e73cbe5f19a82a1a9f21d`

`calamine-local-name-mismatch.xlsb` is the unmodified Calamine fixture for a ZIP local header with a different name from the central directory. The test treats the embedded VBA project as opaque bytes. [Original workbook](https://github.com/tafia/calamine/blob/b256767cf7528313f386b1f468fdc9090941529f/tests/zip_local_header_mismatch_vba.xlsb) · [License](calamine-LICENSE.txt)

SHA-256 `8ded1fa7d5b503a93f4c992743966f0c5a281fc3fccc77b27023298b3963dc60`

### SheetJS sparse shared formulas

`sheetjs-sparse-shared.xlsb` is the unmodified Excel 2013 conversion of Apache POI’s `ex45046-21984.xls`. Its shared formula has master G5 inside the bounding range F5:N6. The library reads the formula records and does not run the embedded VBA. The original and its Excel derivative use the Apache License 2.0. SHA-256 `b4ee24b4731508568adbf04c4d6fa4ec3a57c7e91e704a08d7ba87ac42e0b886`. [Pinned source](https://github.com/warpech/test_files/blob/ca82570ee1d5bb23aa3cf48ff47f6b8f70d5a2d2/2013/apachepoi_ex45046-21984.xls.xlsb)

## Threaded conversations

The LibreOffice threaded-comment workbook contains a two-message conversation at A2 and a workbook-level person record. It is covered by the MPL 2.0 license accompanying the LibreOffice fixtures in xl-ooxml/test/resources/fixtures/xlsb-interoperability/COPYING.MPL. [Upstream fixture](https://github.com/LibreOffice/core/blob/31e2c176d08559cb9a16c2d23055699e8eaf7a6f/sc/qa/unit/data/xlsx/threadedComment.xlsx)

### SheetJS DDE market data

`sheetjs-market-data.xlsb` is the original Excel 2013 XLSB derivative of Apache POI’s `49219.xls`. It carries two DDE suppliers with 604 named items and 1,399 worksheet references to their stored market quotes. The source and its Excel derivative use the Apache License 2.0. SHA-256 `472ce08a5cc58ad5cf364c4d8b341edee8b43134b25a6e468eeeee30a885214c`. [Pinned source](https://github.com/warpech/test_files/blob/ca82570ee1d5bb23aa3cf48ff47f6b8f70d5a2d2/2013/apachepoi_49219.xls.xlsb)

### Excel XML mappings

`sheetjs-xml-mapped-tables.xlsb` is the unmodified Excel 2013 binary derivative of Apache POI’s `CustomXMLMappings-complex-type.xlsx`. It contains two mapped ListObjects and a separate single-cell XPath binding at Foglio2!H3. The original and derivative use the Apache License 2.0. SHA-256 `ed624b6f2ad80a65e6343dcc80c8389e7f367f9d915ab57e143ecf3bf719af60`. [Pinned source](https://github.com/warpech/test_files/blob/ca82570ee1d5bb23aa3cf48ff47f6b8f70d5a2d2/2013/apachepoi_CustomXMLMappings-complex-type.xlsx.xlsb)

### Excel defined names calling user functions

`sheetjs-defined-udf.xlsb` is the unmodified Excel 2013 XLSB derivative of Apache POI’s `30070.xls`. Its worksheet-scoped `sales_1` name calls the `Commission` macro procedure with a sheet-qualified cell reference. The source and derivative use the Apache License 2.0. SHA-256 `5df3fd554b2cb978687137116791462f9bd57cf9408cc0c8a72e1ecc17035824`. [Pinned source](https://github.com/warpech/test_files/blob/ca82570ee1d5bb23aa3cf48ff47f6b8f70d5a2d2/2013/apachepoi_30070.xls.xlsb)
