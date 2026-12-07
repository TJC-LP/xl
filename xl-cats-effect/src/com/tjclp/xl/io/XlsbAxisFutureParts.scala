package com.tjclp.xl.io

import java.util.{Arrays, Locale}
import scala.collection.mutable
import scala.util.Using
import scala.util.boundary
import scala.util.boundary.break
import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLException, XLResult}
import com.tjclp.xl.ooxml.ContentTypes
import com.tjclp.xl.ooxml.xlsb.{XlsbFormula, XlsbFutureHeaders, XlsbFormulaTables}
import com.tjclp.xl.io.streaming.{XlsbRawRecords, ZipEntryGuard}

/**
 * Adjust source future records in BIFF12 parts outside the already-processed workbook and cell
 * grids. Find owners through local OPC relationships. External-book caches belong to their external
 * grid, and DrawingML and embedded objects have their own physical formats.
 */
private[io] object XlsbAxisFutureParts:
  private val kinds = Set(
    "binindexms",
    "binindexws",
    "calcchain",
    "chartsheet",
    "comments",
    "connections",
    "dialogsheet",
    "pivotcachedefinition",
    "pivotcacherecords",
    "pivottable",
    "querytable",
    "revisionheaders",
    "revisionlog",
    "sharedstrings",
    "sheetmetadata",
    "slicer",
    "slicercache",
    "styles",
    "table",
    "tablesinglecells",
    "usernames",
    "volatiledependencies",
    "wssortmap"
  )
  private val sheetOwned = Set(
    "binindexms",
    "binindexws",
    "comments",
    "pivottable",
    "querytable",
    "slicer",
    "table",
    "tablesinglecells",
    "wssortmap"
  )
  private val ownerRelationships = sheetOwned ++ Set("xlbinaryindex", "xlbinaryindexms", "sortmap")
  def apply(
    pkg: XlsbImport.Package,
    c: XlsbImport.Catalog,
    values: XlsbAxisTableParts,
    staged: Map[String, Array[Byte]],
    removed: Set[String]
  ): XLResult[Map[String, Array[Byte]]] = boundary:
    def ok[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    val ct = ContentTypes
      .fromXml(ok(pkg.xmlPart("[Content_Types].xml")))
      .fold(e => break(Left(XLError.ParseError("[Content_Types].xml", e))), identity)
    val defaults = ct.defaults.map((k, v) => k.toLowerCase(Locale.ROOT) -> v)
    val all = pkg.manifest.entries.keySet
    val labels = all.iterator.flatMap { p =>
      val ext = p.lastIndexOf('.')
      val mime = ct.overrides
        .get("/" + p)
        .orElse(
          Option
            .when(ext >= 0)(p.drop(ext + 1))
            .map(_.toLowerCase(Locale.ROOT))
            .flatMap(defaults.get)
        )
      mime
        .map(_.toLowerCase(Locale.ROOT))
        .filter(_.startsWith("application/vnd.ms-excel."))
        .map(_.stripPrefix("application/vnd.ms-excel."))
        .filter(kinds)
        .map(p -> _)
    }.toMap
    val owners = mutable.Map.empty[String, Set[String]]
    val pending = mutable.Queue.empty[(String, String)]
    c.tabs.foreach(t => t.path.foreach(p => pending.enqueue(p -> t.tab.name.value)))
    while pending.nonEmpty do
      val (part, sheet) = pending.dequeue()
      if !owners.getOrElse(part, Set.empty)(sheet) then
        owners.update(part, owners.getOrElse(part, Set.empty) + sheet)
        val rels = XlsbImport.relsPath(part)
        if all(rels) then
          ok(pkg.relationships(rels)).relationships.iterator
            .filter(r =>
              r.targetMode.forall(_ == "Internal") && ownerRelationships(
                r.`type`.substring(r.`type`.lastIndexOf('/') + 1).toLowerCase(Locale.ROOT)
              )
            )
            .foreach { rel =>
              val target = ok(pkg.target(part, rel))
              if labels.get(target).exists(sheetOwned) then pending.enqueue(target -> sheet)
            }
    val single =
      c.tabs.filter(t => t.kind.isEmpty || t.kind.exists(_.isMacro)).map(_.tab.name.value) match
        case Vector(one) => Some(one)
        case _ => None
    val bySheet =
      c.tabs
        .flatMap(slot => slot.path.flatMap(values.contexts.get).map(slot.tab.name.value -> _))
        .toMap
    val current = c.book.tables.xtis.zipWithIndex.collect {
      case (x, i)
          if c.book.tables.suppliers
            .lift(x.supplier)
            .contains(XlsbFormulaTables.Supplier.CurrentSheet) =>
        i
    }.toSet
    val unknown = values.contexts.valuesIterator.nextOption().getOrElse(XlsbFormula.Context())
    val global = unknown.copy(sheets = unknown.sheets -- current, currentSheet = None)
    def hasFuture(path: String): Boolean = ok(
      pkg
        .openPart(path)
        .flatMap(in =>
          Using.resource(in) { source =>
            try
              Right(boundary[Boolean] {
                new XlsbRawRecords(path, source, pkg.config)
                  .foreach(r => if r.kind == 35 then break(true) else r.skip())
                false
              })
            catch
              case e: XLException => Left(e.error)
              case e: ZipEntryGuard.LimitExceeded => Left(e.error)
          }
        )
    )
    var result = staged
    labels.keysIterator.filterNot(removed).toVector.sorted.foreach { path =>
      if hasFuture(path) then
        val original = ok(pkg.part(path)); val bytes = result.getOrElse(path, original)
        val keep =
          if original eq bytes then None
          else Some(ok(XlsbFutureHeaders.retained(path, original, bytes)))
        val owner = owners.get(path) match
          case Some(s) if s.size == 1 => s.headOption
          case Some(_) => None
          case None => single
        val context = owner.flatMap(bySheet.get).getOrElse(global)
        val moved = ok(
          values.steps.foldM(bytes)((b, s) =>
            XlsbFutureHeaders(
              path,
              b,
              owner,
              s.edit,
              context.copy(tables = s.tables),
              values.external,
              retained = keep
            )
          )
        )
        if !Arrays.equals(bytes, moved) then result = result.updated(path, moved)
    }
    Right(result)
