package com.tjclp.xl.workbooks

import com.tjclp.xl.addressing.{CellRange, SheetName}

/**
 * Workbook pivot and data connection metadata. Inspecting this catalog requires no data refresh.
 */
final case class DataSourceCatalog(
  pivotTables: Vector[DataSourceCatalog.PivotTable],
  pivotCaches: Vector[DataSourceCatalog.PivotCache],
  connections: Vector[DataSourceCatalog.Connection]
) derives CanEqual

object DataSourceCatalog:
  final case class PivotTable(
    name: String,
    sheet: SheetName,
    cacheId: Long,
    output: CellRange,
    fieldListEnabled: Boolean,
    part: String
  ) derives CanEqual
  final case class Source(
    kind: String,
    sheet: Option[String] = None,
    range: Option[CellRange] = None,
    name: Option[String] = None,
    connectionId: Option[Long] = None
  ) derives CanEqual
  final case class PivotCache(
    id: Long,
    source: Source,
    fields: Vector[String],
    recordCount: Option[Long],
    refreshOnOpen: Boolean,
    refreshEnabled: Boolean,
    part: String,
    recordsPart: Option[String]
  ) derives CanEqual
  final case class Connection(
    id: Long,
    name: String,
    connectionType: Long,
    refreshOnOpen: Boolean,
    background: Boolean,
    intervalMinutes: Int,
    part: String
  ) derives CanEqual

  enum Edit derives CanEqual:
    case CacheRefreshOnOpen(id: Long, enabled: Boolean)
    case ConnectionRefreshOnOpen(id: Long, enabled: Boolean)
    case PivotFieldList(sheet: SheetName, name: String, enabled: Boolean)
