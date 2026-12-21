package com.tjclp.xl.io

import java.util.Locale
import scala.util.boundary, boundary.break
import com.tjclp.xl.context.SourceContext
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.ContentTypes
import com.tjclp.xl.ooxml.xlsb.{XlsbCellTable, XlsbFormulaTables, XlsbRemovedNames}
import com.tjclp.xl.workbooks.{DefinedName, DefinedNameIndex, Workbook}

/** Compact the source name table before encoding new or changed formulas against its ordinals. */
private[io] object XlsbRemovalParts:
  def plan(
    pkg: XlsbImport.Package,
    ctx: SourceContext,
    beforeNames: Vector[DefinedName],
    after: Workbook,
    afterNames: Vector[DefinedName]
  ): XLResult[Map[String, Array[Byte]]] = boundary:
    def ok[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    val catalog = ok(pkg.catalog(model = true))
    val positions = after.sheets.zipWithIndex
      .flatMap((s, i) => ctx.sheetPathMapping.get(s.name).map(_ -> i))
      .toMap
    def key(n: String, tab: Option[Int]) = DefinedNameIndex.caseKey(n) -> tab
    val previous = beforeNames.map(n => key(n.name, n.localSheetId)).toSet
    val keep = afterNames.map(n => key(n.name, n.localSheetId)).toSet
    def deletedName(name: XlsbFormulaTables.Name): Boolean = name.scope match
      case -1 => previous(key(name.name, None)) && !keep(key(name.name, None))
      case scope =>
        catalog.tabs
          .lift(scope)
          .exists(t =>
            t.kind.isEmpty && t.path.exists { p =>
              positions.get(p) match
                case None => true
                case next =>
                  previous(key(name.name, catalog.positions.toModel(scope))) && !keep(
                    key(name.name, next)
                  )
            }
          )
    val removed = catalog.book.tables.names.iterator.zipWithIndex.collect {
      case (name, i) if deletedName(name) => i + 1
    }.toSet
    if removed.isEmpty then break(Right(Map.empty))
    val tables = catalog.book.tables
    val self = tables.xtis.zipWithIndex.collect {
      case (x, i)
          if x.first == -2 && x.last == -2 && tables.suppliers
            .lift(x.supplier)
            .contains(XlsbFormulaTables.Supplier.Self) =>
        i
    }.toSet
    val editor = new XlsbRemovedNames(tables.names.size, removed, self)
    val types = ok(
      ContentTypes
        .fromXml(ok(pkg.xmlPart("[Content_Types].xml")))
        .left
        .map(XLError.ParseError("[Content_Types].xml", _))
    )
    val edits = Map.newBuilder[String, Array[Byte]]
    val grids = catalog.tabs
      .collect { case tab if tab.kind.isEmpty || tab.kind.exists(_.isMacro) => tab.path }
      .flatten
      .toSet
    val deleted = catalog.worksheets.map(_._2).toSet -- positions.keySet
    pkg.manifest.entries.keysIterator.filterNot(deleted).toVector.sorted.foreach { p =>
      val kind = types
        .contentType(p)
        .getOrElse("")
        .toLowerCase(Locale.ROOT)
        .stripPrefix("application/vnd.ms-excel.")
      val book = p == catalog.main
      val grid = grids(p)
      val table = kind == "table" || kind == "tablesinglecells"
      // Revision logs carry historic name ordinals in addition to formula tokens.
      if kind == "revisionlog" then
        break(
          Left(
            XLError.UnsupportedCapability(
              "remove XLSB defined name",
              p,
              "Revision history references the original workbook name table."
            )
          )
        )
      if book || grid || table || Set(
          "pivottable",
          "pivotcachedefinition",
          "querytable",
          "dialogsheet",
          "chartsheet",
          "connections",
          "sheetmetadata",
          "slicercache",
          "slicer",
          "styles"
        )(kind)
      then
        val old = ok(pkg.part(p))
        val changed = ok(
          editor.rewrite(
            p,
            old,
            book,
            grid,
            table,
            Set("pivottable", "pivotcachedefinition", "connections", "querytable")(kind)
          )
        )
        if !(old eq changed) then
          edits += p -> changed
          val relPath = XlsbImport.relsPath(p)
          if grid && old.length != changed.length && pkg.entry(relPath).isDefined then
            ok(pkg.relationships(relPath)).relationships
              .filter(r =>
                r.`type`.endsWith("/xlBinaryIndex") || r.`type`.endsWith("/xlBinaryIndexMS")
              )
              .foreach { rel =>
                edits += ok(pkg.target(p, rel)) -> ok(XlsbCellTable.index(p, changed))
              }
    }
    Right(edits.result())
