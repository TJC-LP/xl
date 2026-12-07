# Pivot tables, caches and data connections

`WorkbookDataSourceIO.inspect` reads pivot tables, cache fields and external connection settings from XLSX, XLSM and XLSB packages. It follows the workbook and worksheet relationships, identifies shared caches by their workbook IDs, and reports the cache source, output range, and saved record count when present. The call reads local metadata. It does not open an external data source or read the cached data rows.

```scala
import cats.effect.IO
import java.nio.file.Path
import com.tjclp.xl.io.WorkbookDataSourceIO
import com.tjclp.xl.workbooks.DataSourceCatalog.Edit

val catalog = WorkbookDataSourceIO.inspect[IO](Path.of("monthly.xlsb"))
val saved = WorkbookDataSourceIO.edit[IO](
  Path.of("monthly.xlsb"), Path.of("monthly-updated.xlsb"),
  Vector(Edit.CacheRefreshOnOpen(42, true), Edit.ConnectionRefreshOnOpen(7, true))
)
```

`Edit.PivotFieldList` controls access to the pivot's field list. Read the sheet name and pivot name from the catalog to identify the intended table. Repeated requests for the same setting use the last value. A no-op produces a byte-identical archive. Unknown IDs, format mismatches, and package signatures on modified workbooks return errors before destination replacement. In XLSB, these edits replace the relevant flag bytes and preserve cache records, table fields and external-command metadata.

Cross-format conversion carries classic pivot views and their cache definitions, shared dictionaries, cached rows, calculated fields and worksheet or external sources. Views that shared a cache continue to use the same workbook cache ID. Excel 16 pivot layout defaults retain their individual subtotal and blank-row settings.

Database and web connections carry provider settings and prompt, literal and cell-bound parameters. Text imports carry their delimiters, column types and supported code pages. A query table stays attached to its worksheet or ListObject, together with the fields used during refresh. Conversion reads this information from the package without refreshing any data source.

The standard conversion policy reports an unsupported extension or provider before replacing the destination. With `WorkbookConversion.Policy.AllowLoss`, the report identifies each omitted feature or dependent object by part name.

A checked row or column edit can move a query-backed ListObject and its saved sort ranges. The table keeps its query and connection relationships. Inserting a column inside the table allocates a user field. Deleting a uniquely named provider field records that name in the query’s deleted-field list. A missing or ambiguous binding yields an error before the destination is replaced.
