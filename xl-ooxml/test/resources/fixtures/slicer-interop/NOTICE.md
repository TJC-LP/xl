# Tabular slicer fixtures

Revenue.xlsx and Revenue.xlsb were generated independently with the headless Aspose.Cells for Java writer from the same synthetic workbook. The Revenue sheet contains six rows, a RegionalSales PivotTable, and a RegionSelector slicer. The control has two columns and the caption “Revenue regions”. Three of four cache items are selected. The fixtures use local data.

Sales.xlsx and Sales.xlsb were generated with the same headless writer. The Sales sheet contains the ActualSales ListObject and a two-column CountrySelector. The table filters its Country column to CA. The generator left an empty future-record block unclosed immediately before the binary table end. Sales.xlsb adds its missing two-byte BrtFRTEnd. All original cell, table filter, slicer, drawing and relationship records are intact.
