package com.tjclp.xl.io.streaming

import fs2.Stream

import com.tjclp.xl.addressing.{CellRange, SheetName}
import com.tjclp.xl.io.RowData
import com.tjclp.xl.ooxml.metadata.LightMetadata
import com.tjclp.xl.ooxml.style.WorkbookStyles

/**
 * Repeated worksheet reads inside one workbook resource. The ZIP, styles, shared strings and
 * dynamic-array metadata live for the whole resource. Each pull opens only the selected worksheet
 * and owns its own formula groups. Consume the streams sequentially inside the resource scope.
 */
private[xl] final case class WorkbookRows[F[_]](
  directory: LightMetadata,
  styles: WorkbookStyles,
  dimension: SheetName => F[Option[CellRange]],
  rows: (SheetName, Option[CellRange]) => Stream[F, RowData],
  hiddenLines: (SheetName, CellRange) => F[(Set[Int], Set[Int])]
)
