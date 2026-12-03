# LibreOffice interoperability fixtures

These unmodified test workbooks come from the LibreOffice spreadsheet QA suite. The upstream LibreOffice project distributes its contributions under the Mozilla Public License 2.0. The license accompanies the fixtures in COPYING.MPL.

- [shared_formula.xlsb](https://github.com/LibreOffice/core/blob/4bc2212a048cde9fc17728eaad4d8637468c1586/sc/qa/unit/data/xlsb/shared_formula.xlsb) contains 30 cells that share a formula.
- [tdf94627.xlsb](https://github.com/LibreOffice/core/blob/36c711b6c51ebf0499670453488b59279afa9011/sc/qa/unit/data/xlsb/tdf94627.xlsb) contains a defined name used in a worksheet formula and records the calculation engine features present at save time.

- [tdf151505.xlsb](https://github.com/LibreOffice/core/blob/e73fc4335bf2/sc/qa/unit/data/xlsb/tdf151505.xlsb) contains a worksheet filter on A1:B5 with values 1, 3 and 4 selected in the first column.

- [groupwithcalcfields.xlsx](https://github.com/LibreOffice/core/blob/8c8e52feebcc2f48c2212351e783015021281b78/sc/qa/unit/data/xlsx/pivot-table/groupwithcalcfields.xlsx) pairs manually grouped cache fields with a calculated measure.

- [tdf122473_PivotTableLabelRotation.xlsx](https://github.com/LibreOffice/core/blob/766e4da2bbce7a6bc2ae4c9ddb5889cdee73be6f/sc/qa/unit/data/xlsx/pivot-table/tdf122473_PivotTableLabelRotation.xlsx) uses two pivot-only differential formats for rotated headings.

- [PivotTableCellFormatsTest_12_WholeLabelColumnSelected.xlsx](https://github.com/LibreOffice/core/blob/97449d4906f6a23a691a2bd472949a50000c6715/sc/qa/unit/data/xlsx/pivot-table/PivotTableCellFormatsTest_12_WholeLabelColumnSelected.xlsx) colors a selected label column with a pivot-only differential fill.

## Calamine

The unmodified Calamine workbook includes two external workbooks and an add-in supplier preceding both. It uses workbook compatibility version 2. Calamine's MIT license accompanies it in CALAMINE-LICENSE-MIT.md. [Upstream fixture](https://github.com/tafia/calamine/blob/b256767cf7528313f386b1f468fdc9090941529f/tests/formula_external_sheets_addin.xlsb)
