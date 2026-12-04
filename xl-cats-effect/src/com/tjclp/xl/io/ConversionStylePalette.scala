package com.tjclp.xl.io

import java.nio.file.Path
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{Relationships, XmlUtil}
import com.tjclp.xl.ooxml.xlsb.PivotDxfTable

/** Map the original DXF slots used by source-backed objects into the destination style table. */
private[io] final class ConversionStylePalette(
  source: XlsbImport.Package,
  out: ConversionPackage,
  main: String,
  destMain: String,
  sourceBook: Relationships,
  sourceBinary: Boolean,
  binary: Boolean,
  numFmtIds: Map[Int, Int]
):
  private var palette = Option.empty[(String, PivotDxfTable.Palette)]
  def importDxfs(ids: Vector[Int]): XLResult[Map[Int, Int]] =
    if ids.isEmpty then Right(Map.empty)
    else
      val open = palette match
        case Some((_, table)) => Right(table)
        case None =>
          for
            rel <- sourceBook
              .findByType(XmlUtil.relTypeStyles)
              .toRight(XLError.InvalidWorkbook("missing source pivot differential styles"))
            src <- source.target(main, rel)
            original <- source.part(src)
            targetRels <- out.relations(destMain)
            tr <- targetRels
              .findByType(XmlUtil.relTypeStyles)
              .toRight(XLError.InvalidWorkbook("missing destination pivot differential styles"))
            dst = Path
              .of(ConversionPackage.parent(destMain))
              .resolve(tr.target)
              .normalize()
              .toString
              .replace('\\', '/')
              .stripPrefix("/")
            fresh <- out.bytes(dst)
            table <- PivotDxfTable.open(
              src,
              original,
              dst,
              fresh,
              sourceBinary,
              binary,
              numFmtIds
            )
          yield { palette = Some(dst -> table); table }
      open.flatMap(_.ids(ids))
  def flush(): Unit =
    palette.foreach { (path, table) =>
      if table.changed then
        out.add(
          path,
          table.bytes,
          if binary then "application/vnd.ms-excel.styles" else XmlUtil.ctStyles
        )
    }
