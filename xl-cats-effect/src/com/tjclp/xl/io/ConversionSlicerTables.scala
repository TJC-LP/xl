package com.tjclp.xl.io

import java.util.Locale
import java.nio.file.Path
import scala.util.boundary, boundary.break
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlUtil
import com.tjclp.xl.ooxml.xlsb.{XlsbListSlicerSource, XlsbSlicers}
import com.tjclp.xl.sheets.{AutoFilterState, FilterColumn, FilterCriteria}

/**
 * Locate a slicer's ListObject by its persistent source ID, then rebind it to the authored target.
 */
private[io] object ConversionSlicerTables:
  private case class Entry(path: String, table: XlsbListSlicerSource.Table)
  private def key(s: String) = s.toUpperCase(Locale.ROOT)
  def index(
    source: XlsbImport.Package,
    out: ConversionPackage,
    sheets: Vector[ConversionSlicers.Sheet],
    sourceBinary: Boolean,
    binary: Boolean,
    palette: ConversionStylePalette
  ): XLResult[XlsbSlicers.ListCache => XLResult[XlsbSlicers.ListCache]] = boundary:
    def take[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    val sourceTables = Vector.newBuilder[Entry]
    val destTables = Vector.newBuilder[Entry]
    sheets.foreach { sheet =>
      val relPath = ConversionPackage.relsPath(sheet.source)
      if source.entry(relPath).nonEmpty then
        take(source.relationships(relPath)).findAllByType(XmlUtil.relTypeTable).foreach { r =>
          val path = take(source.target(sheet.source, r))
          sourceTables += Entry(
            path,
            take(XlsbListSlicerSource.read(path, take(source.part(path)), sourceBinary))
          )
        }
      take(out.relations(sheet.target)).findAllByType(XmlUtil.relTypeTable).foreach { r =>
        val path = Path
          .of(ConversionPackage.parent(sheet.target))
          .resolve(r.target)
          .normalize()
          .toString
          .replace('\\', '/')
          .stripPrefix("/")
        destTables += Entry(
          path,
          take(XlsbListSlicerSource.read(path, take(out.bytes(path)), binary))
        )
      }
    }
    val sources = sourceTables.result().groupBy(_.table.id)
    val targets = destTables.result().groupBy(e => key(e.table.name))
    val done = scala.collection.mutable.Set.empty[String]
    def bind(c: XlsbSlicers.ListCache): XLResult[XlsbSlicers.ListCache] = boundary:
      def get[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
      def bad(msg: String): Nothing = break(Left(XLError.InvalidWorkbook(msg)))
      val original = sources.get(c.tableId) match
        case Some(Vector(e)) => e
        case _ => bad("table slicer references a missing or ambiguous ListObject ID")
      val target = targets.get(key(original.table.name)) match
        case Some(Vector(e)) => e
        case _ => bad("table slicer references an omitted or ambiguous ListObject")
      val field = original.table.fields.getOrElse(c.columnId, bad("unknown table slicer column ID"))
      val matching = target.table.fields.iterator.collect {
        case (id, n) if key(n) == key(field) => id
      }.toVector
      val col = matching match
        case Vector(id) => id
        case _ => bad("table slicer references an omitted or ambiguous field")
      if !done(original.path) then
        val next = get(
          XlsbListSlicerSource.filter(original.path, get(source.part(original.path)), sourceBinary)
        )
        next.collect { case f: AutoFilterState.Filtered => f }.foreach { f =>
          val ids = f.columns.collect {
            case FilterColumn(_, FilterCriteria.ColorFilter(id, _, _), _, _) => id
          }
          val map = get(palette.importDxfs(ids))
          val mapped = f.copy(columns = f.columns.map { col =>
            col.criterion match
              case FilterCriteria.ColorFilter(id, fill, d) =>
                col.copy(criterion = FilterCriteria.ColorFilter(map.getOrElse(id, id), fill, d))
              case _ => col
          })
          val b = get(
            XlsbListSlicerSource
              .withFilter(target.path, get(out.bytes(target.path)), binary, mapped)
          )
          out.add(
            target.path,
            b,
            if binary then "application/vnd.ms-excel.table"
            else "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"
          )
        }
        done += original.path
      Right(c.copy(tableId = target.table.id, columnId = col))
    Right(bind)
