package com.tjclp.xl.ooxml.xlsb

import java.nio.charset.StandardCharsets
import java.util.Locale

import com.tjclp.xl.ooxml.OpcPartName
import scala.annotation.tailrec
import scala.xml.Elem

import cats.syntax.all.*

import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{Relationship, Relationships, XmlUtil}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.tables.TableSpec
import com.tjclp.xl.workbooks.Workbook

/**
 * Package-level source table and drawing edit planning. Build a catalog once per save and reserve
 * each plan's new paths before planning another sheet. No destination IO occurs here.
 */
private[xl] object XlsbObjectParts:
  type Plan = XlsbAnnotationParts.Plan
  final case class Catalog(
    paths: Set[String],
    incoming: Map[String, Set[String]],
    tableIds: Map[String, Long],
    pivotCacheDefinitions: Vector[String] = Vector.empty,
    axisSteps: Map[String, Vector[com.tjclp.xl.context.XlsbAxisStep]] = Map.empty,
    connectionParts: Vector[String] = Vector.empty,
    drawingDonors: Map[String, (String, Sheet)] = Map.empty
  ):
    def exclusive(part: String, owner: String): Boolean = incoming.get(part).contains(Set(owner))
    def reserve(plan: Plan): Catalog = copy(paths = paths ++ plan.parts.keySet -- plan.removed)

  def catalog(paths: Set[String], access: XlsbObjectReader.Access): XLResult[Catalog] =
    val owners = paths.iterator
      .filter(_.endsWith(".rels"))
      .flatMap { p =>
        if p == "_rels/.rels" then Some("")
        else
          val slash = p.lastIndexOf('/')
          val prefix = p.take(slash + 1)
          Option.when(prefix.endsWith("_rels/"))(
            prefix.dropRight(6) + p.drop(slash + 1).stripSuffix(".rels")
          )
      }
      .toVector
      .distinct
      .sorted
    for
      edges <- owners.traverse { owner =>
        access
          .relationships(owner)
          .flatMap(
            _.relationships.toVector
              .filter(_.targetMode.forall(_ == "Internal"))
              .traverse(r => access.resolve(owner, r).map(target => (owner, r.`type`, target)))
          )
      }
      all = edges.flatten
      tablePaths = all.collect {
        case (_, typ, p)
            if typ == XmlUtil.relTypeTable || typ == XmlUtil.relTypeTable + "SingleCells" =>
          p
      }.distinct
      tables <- tablePaths.traverse { p =>
        access
          .bytes(p)
          .flatMap { bytes =>
            Biff12
              .foldFrames(p, bytes, (0, Option.empty[Long])) { case ((depth, found), r) =>
                r.kind match
                  case 35 | 37 => Right((depth + 1, found))
                  case 36 | 38 if depth > 0 => Right((depth - 1, found))
                  case 343 if depth == 0 && found.isEmpty =>
                    r.int(20).map(n => (0, Some(n.toLong & 0xffffffffL)))
                  case _ => Right((depth, found))
              }
              .flatMap(_._2.toRight(XLError.ParseError(p, "missing table identity")))
          }
          .map(p -> _)
      }
      _ <- Either.cond(
        tables.distinctBy(_._2).size == tables.size,
        (),
        XLError.InvalidWorkbook("duplicate workbook table IDs")
      )
    yield Catalog(
      paths,
      all.groupMap(_._3)(_._1).view.mapValues(_.toSet).toMap,
      tables.toMap,
      all.collect { case (_, t, p) if t.endsWith("/pivotCacheDefinition") => p }.distinct.sorted,
      connectionParts = all
        .collect {
          case (_, t, p)
              if t == "http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections" =>
            p
        }
        .distinct
        .sorted
    )

  def patch(
    path: String,
    bytes: Array[Byte],
    before: Sheet,
    after: Sheet,
    workbook: Workbook,
    rels: Relationships,
    access: XlsbObjectReader.Access,
    catalog: Catalog,
    context: XlsbFormula.Context,
    checkTableRemoval: (Long, String) => XLResult[Unit],
    checkTableColumns: (Long, TableSpec, TableSpec) => XLResult[Unit] = (_, before, after) =>
      Either.cond(
        before.columns.map(_.id) == after.columns.map(_.id),
        (),
        XLError.UnsupportedCapability(
          "change table columns",
          before.name,
          "a structured-reference check is required"
        )
      )
  ): XLResult[Plan] =
    val initial = XlsbAnnotationParts.Plan(bytes, rels, Map.empty, Set.empty, Map.empty, Map.empty)
    for
      tables <-
        if before.tables == after.tables then Right(initial)
        else
          tableChanges(
            path,
            initial,
            before,
            after,
            workbook,
            access,
            catalog,
            context,
            checkTableRemoval,
            checkTableColumns
          )
      result <-
        if before.drawings == after.drawings then Right(tables)
        else
          XlsbDrawingOverlay.patch(
            path,
            tables,
            before,
            after,
            workbook,
            access,
            catalog.reserve(tables)
          )
    yield result

  private[xlsb] def uniquePath(prefix: String, suffix: String, blocked: Set[String]): String =
    @tailrec def loop(i: Long): String = {
      val p = s"$prefix$i$suffix"; if blocked(p) then loop(i + 1) else p
    }
    loop(1)
  private[xlsb] def relId(rels: Relationships): String =
    @tailrec def loop(i: Int): String = {
      val id = s"rIdXlObject$i"; if rels.findById(id).isDefined then loop(i + 1) else id
    }
    loop(1)
  private[xlsb] def relsPath(p: String): String =
    val (dir, name) = p.splitAt(p.lastIndexOf('/') + 1)
    dir + "_rels/" + name + ".rels"
  private[xlsb] def xmlBytes(e: Elem): Array[Byte] =
    XmlUtil.compact(e).getBytes(StandardCharsets.UTF_8)
  private def key(t: TableSpec) = t.name.toLowerCase(Locale.ROOT)

  /** New table IDs use the workbook-wide order used to emit the corresponding ListObjects. */
  def newTableId(maxSourceId: Long, orderedNames: Vector[String], table: TableSpec): Long =
    maxSourceId + 1 + orderedNames.indexOf(key(table))

  def tableNames(wb: Workbook): Vector[String] = wb.sheets.flatMap(_.allTables.map(key)).sorted

  private final case class OldTable(
    spec: TableSpec,
    rel: Relationship,
    path: String,
    id: Long,
    bytes: Array[Byte]
  )

  private def tableChanges(
    path: String,
    initial: Plan,
    before: Sheet,
    after: Sheet,
    wb: Workbook,
    access: XlsbObjectReader.Access,
    catalog: Catalog,
    context: XlsbFormula.Context,
    removal: (Long, String) => XLResult[Unit],
    schema: (Long, TableSpec, TableSpec) => XLResult[Unit]
  ): XLResult[Plan] =
    lazy val connectionIds: XLResult[Set[Long]] = catalog.connectionParts
      .flatTraverse { p =>
        access
          .bytes(p)
          .flatMap(b =>
            Biff12.foldWithContext(p, b, Vector.empty[Long]) { (ids, r, blocks) =>
              if blocks.isEmpty && r.kind == 201 then
                r.int(18).map(id => ids :+ Integer.toUnsignedLong(id))
              else Right(ids)
            }
          )
      }
      .flatMap(ids =>
        Either.cond(
          ids.distinct.size == ids.size,
          ids.toSet,
          XLError.InvalidWorkbook("duplicate workbook connection ID")
        )
      )
    val src = initial.sheet
    val oldModel = before.tables.values.map(t => key(t) -> t).toMap
    val current = after.tables.values.toVector.sortBy(key)
    val allNames = tableNames(wb)
    for
      _ <- Either.cond(
        allNames.distinct.size == allNames.size,
        (),
        XLError.InvalidWorkbook("duplicate table name across workbook")
      )
      frames <- XlsbWorksheetSpans.collect(path, src)
      old <- frames.all(661).traverse { r =>
        for
          id <- r.string(0, 255)
          rel <- initial.relationships
            .findById(id)
            .filter(q =>
              q.`type` == XmlUtil.relTypeTable || q.`type` == XmlUtil.relTypeTable + "SingleCells"
            )
            .toRight(r.invalid("missing table link"))
          target <- access.resolve(path, rel); data <- access.bytes(target)
          parsed <- XlsbTableReader.read(target, data, (_, _) => Right(None))
          model <- oldModel
            .get(key(parsed.table))
            .toRight(r.invalid("source table disagrees with workbook"))
        yield OldTable(model, rel, target, parsed.id, data)
      }
      _ <- Either.cond(
        old.size == oldModel.size,
        (),
        XLError.ParseError(path, "missing source table")
      )
      reserved = current.map(key).toSet
      pairs = current.map { t =>
        val exact = old.find(o => key(o.spec) == key(t))
        val renamed = old.filter(o =>
          !reserved(key(o.spec)) && o.spec.range == t.range && o.spec.columns.map(_.id) == t.columns
            .map(_.id)
        )
        t -> exact.orElse(Option.when(renamed.size == 1)(renamed(0)))
      }
      used = pairs.flatMap(_._2.map(_.path))
      _ <- Either.cond(
        used.distinct.size == used.size,
        (),
        XLError.InvalidWorkbook("ambiguous table identity")
      )
      deleted = old.filterNot(o => used.contains(o.path))
      _ <- pairs.traverse_ {
        case (t, Some(o)) if o.spec.columns.map(_.id) != t.columns.map(_.id) =>
          schema(o.id, o.spec, t)
        case _ => Right(())
      }
      _ <- deleted.traverse_(o => removal(o.id, o.spec.name))
      shared = (deleted ++ pairs.collect { case (t, Some(o)) if o.spec != t => o }).find(o =>
        !catalog.exclusive(o.path, path)
      )
      _ <- Either.cond(
        shared.isEmpty,
        (),
        XLError.UnsupportedCapability(
          "edit XLSB table",
          path,
          "table part also belongs to another source part"
        )
      )
      removedQueries <- deleted.flatTraverse(t =>
        XlsbQueryTableAxis.removeOwned(t.path, access, catalog)
      )
      removed = deleted
        .flatMap(t => Vector(t.path, relsPath(t.path)).filter(catalog.paths))
        .toSet ++ removedQueries
      cleanRels = Relationships(
        initial.relationships.relationships.filterNot(r => deleted.exists(_.rel.id == r.id))
      )
      base = initial.copy(relationships = cleanRels, removed = removed)
      built <- pairs.foldM(base -> Vector.empty[String]) { case ((plan, ids), (t, source)) =>
        source match
          case Some(o) if t == o.spec => Right(plan -> (ids :+ o.rel.id))
          case Some(o) =>
            val steps = catalog.axisSteps.getOrElse(path, Vector.empty)
            for
              query <- XlsbQueryTableAxis.prepare(
                o.path,
                o.bytes,
                o.spec,
                t,
                steps,
                access,
                catalog,
                connectionIds
              )
              bytes <- XlsbTableOverlay.patch(
                o.path,
                o.bytes,
                o.spec,
                t,
                o.id,
                context,
                steps,
                query
              )
              parts = plan.parts.updated(o.path, bytes) ++ query
                .filter(_.changed)
                .map(q => q.part -> q.bytes)
                .toList
            yield plan.copy(parts = parts) -> (ids :+ o.rel.id)
          case None =>
            val tid = newTableId(catalog.tableIds.values.maxOption.getOrElse(0L), allNames, t)
            val part = uniquePath("xl/tables/table", ".bin", catalog.paths ++ plan.parts.keySet)
            val rel = Relationship(
              relId(plan.relationships),
              XmlUtil.relTypeTable,
              OpcPartName.relative(path, part)
            )
            XlsbTables.write(t, tid, context).map { b =>
              plan.copy(
                relationships = Relationships(plan.relationships.relationships :+ rel),
                parts = plan.parts.updated(part, b),
                overrides = plan.overrides.updated("/" + part, "application/vnd.ms-excel.table")
              ) -> (ids :+ rel.id)
            }
      }
      (withTables, ids) = built
      pivotChanges = pairs.collect {
        case (t, Some(o)) if o.spec != t => XlsbPivotTableSources.Change(o.spec, Some(t))
      } ++ deleted.map(o => XlsbPivotTableSources.Change(o.spec, None))
      cacheParts <-
        if pivotChanges.isEmpty then Right(Vector.empty[(String, Array[Byte])])
        else
          catalog.pivotCacheDefinitions
            .traverse { p =>
              access
                .bytes(p)
                .flatMap(b => XlsbPivotTableSources.patch(p, b, after.name.value, pivotChanges))
                .map(_.map(p -> _))
            }
            .map(_.flatten)
      plan = withTables.copy(parts = withTables.parts ++ cacheParts)
      // Keep existing relationship order and bytes for table edits that do not add/remove parts.
      result <-
        if deleted.isEmpty && pairs.forall(_._2.nonEmpty) then Right(plan)
        else
          val records =
            if ids.isEmpty then Array.emptyByteArray
            else
              Biff12Out.encode { p =>
                p.record(660, Biff12Out.encode(_.int(ids.size)))
                ids.foreach(id => p.record(661, Biff12Out.encode(_.wideString(id))))
                p.record(662)
              }
          val change = frames
            .range(660, 662)
            .fold(frames.insertion(660, records))((a, b) => XlsbWorksheetSpans.Patch(a, b, records))
          XlsbWorksheetSpans.render(path, src, Vector(change)).map(s => plan.copy(sheet = s))
    yield result
