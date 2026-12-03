package com.tjclp.xl.io

import java.nio.file.Path
import scala.collection.mutable
import scala.util.boundary, boundary.break
import scala.xml.{Elem, UnprefixedAttribute, Null}
import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.io.streaming.DataSourceRecords
import com.tjclp.xl.ooxml.{Relationships, XmlUtil}
import com.tjclp.xl.ooxml.xlsb.{
  Biff12,
  Biff12Out,
  XlsbPivotCacheDefinition,
  XlsbPivotCacheRecords,
  XlsbPivotTable,
  PivotDxfTable
}

/** Rebuild the workbook → cache → records and sheet → view → cache relationship graphs together. */
private[io] object ConversionPivots:
  private val prefix = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
  val cacheType = prefix + "pivotCacheDefinition"
  val tableType = prefix + "pivotTable"
  private val recordsType = prefix + "pivotCacheRecords"
  private def typ(k: String, bin: Boolean) = if bin then "application/vnd.ms-excel." + k
  else "application/vnd.openxmlformats-officedocument.spreadsheetml." + k + "+xml"

  def project(
    source: XlsbImport.Package,
    out: ConversionPackage,
    main: String,
    destMain: String,
    sourceBinary: Boolean,
    binary: Boolean,
    sheets: Vector[(String, String)],
    availableConnections: Set[Long],
    date1904: Boolean,
    numFmtIds: Map[Int, Int],
    loss: (String, String) => Unit
  ): XLResult[Set[String]] = boundary:
    import ConversionPackage.*
    def take[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    val consumed = mutable.Set.empty[String]
    def rels(owner: String): Relationships =
      val path = relsPath(owner)
      if source.entry(path).isDefined then {
        consumed += path; take(source.relationships(path))
      } else Relationships.empty
    def located(owner: String, r: com.tjclp.xl.ooxml.Relationship): String =
      take(source.target(owner, r))
    val book = rels(main)
    val ids =
      if sourceBinary then take(DataSourceRecords.cacheRefs(main, take(source.part(main))))
      else
        (take(source.xmlPart(main)) \ "pivotCaches" \ "pivotCache").toVector.map { e =>
          val id = take(
            (e \@ "cacheId").toLongOption
              .filter(i => i >= 0 && i <= 0xffffffffL)
              .toRight(XLError.ParseError(main, "invalid pivot cache ID"))
          )
          id -> take(
            e.attribute(XmlUtil.nsRelationships, "id")
              .map(_.text)
              .toRight(XLError.ParseError(main, "missing pivot cache r:id"))
          )
        }
    val registeredRids = ids.map(_._2).toSet
    book
      .findAllByType(cacheType)
      .filterNot(r => registeredRids(r.id))
      .foreach(r => loss(main, s"unregistered pivot cache relationship ${r.id}"))
    def formats(root: Elem): Elem =
      if numFmtIds.isEmpty then root
      else
        def walk(e: Elem): Elem =
          val n = e.copy(child = e.child.map { case c: Elem => walk(c); case c => c })
          if !Set("cacheField", "dataField", "pivotField")(e.label) then n
          else
            e.attribute("numFmtId")
              .flatMap(_.text.toIntOption)
              .flatMap(numFmtIds.get)
              .fold(n)(id =>
                n.copy(attributes =
                  new UnprefixedAttribute("numFmtId", id.toString, n.attributes.remove("numFmtId"))
                )
              )
        walk(root)
    val suffix = if binary then ".bin" else ".xml"
    val stored = mutable.LinkedHashMap.empty[Long, (String, String)]
    val registered = Vector.newBuilder[(Long, String)]
    val duplicate = ids.groupMapReduce(_._1)(_ => 1)(_ + _).exists(_._2 > 1)
    if duplicate then break(Left(XLError.InvalidWorkbook("duplicate pivot cache ID")))
    ids.zipWithIndex.foreach { case ((id, rid), i) =>
      val rel = take(
        book
          .findById(rid)
          .filter(_.`type` == cacheType)
          .toRight(XLError.ParseError(main, "unresolved pivot cache relationship"))
      )
      val path = located(main, rel); consumed += path
      val dst = s"xl/pivotCache/pivotCacheDefinition${i + 1}$suffix"
      val recordsDst = s"xl/pivotCache/pivotCacheRecords${i + 1}$suffix"
      val links = rels(path)
      val recordRel = links.findByType(recordsType)
      val recordsPart = recordRel.map(r => located(path, r)); recordsPart.foreach(consumed += _)
      def cache(): XLResult[(Array[Byte], Option[Array[Byte]])] = boundary:
        def check[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
        def bad(reason: String): Nothing = break(Left(XLError.ParseError(path, reason)))
        if links.relationships.exists(r =>
            r.`type` != recordsType && !r.targetMode.contains("External")
          ) || links.findAllByType(recordsType).size > 1
        then bad("unsupported pivot cache relationships")
        val definition =
          if sourceBinary then
            check(XlsbPivotCacheDefinition.fromBinary(path, check(source.part(path)), date1904))
          else check(source.xmlPart(path))
        (definition \ "cacheSource").filter(n => (n \@ "type") == "external").foreach { e =>
          if !(e \@ "connectionId").toLongOption.exists(availableConnections) then
            bad("pivot cache data connection was omitted or missing")
        }
        if definition.attribute(XmlUtil.nsRelationships, "id").map(_.text) != recordRel.map(_.id)
        then bad("pivot cache records relationship mismatch")
        val cols = XlsbPivotCacheRecords.fieldTypes(definition)
        val rows = recordsPart.map { p =>
          if rels(p).relationships.nonEmpty then
            bad("unsupported pivot cache records relationships")
          val xml =
            if sourceBinary then
              check(XlsbPivotCacheRecords.fromBinary(p, check(source.part(p)), cols))
            else check(source.xmlPart(p))
          if (definition \@ "recordCount").toLongOption.exists(n => n != (xml \ "r").size.toLong)
          then bad("pivot cache definition/records count mismatch")
          if binary then check(XlsbPivotCacheRecords.binary(p, xml, cols)) else xmlBytes(xml)
        }
        val b =
          if binary then check(XlsbPivotCacheDefinition.binary(path, formats(definition), date1904))
          else xmlBytes(formats(definition))
        Right(b -> rows)
      cache() match
        case Left(e) => loss(path, e.message)
        case Right((bytes, rows)) =>
          out.add(dst, bytes, typ("pivotCacheDefinition", binary))
          rows.foreach(b => out.add(recordsDst, b, typ("pivotCacheRecords", binary)))
          if links.relationships.nonEmpty then
            val mapped = links.relationships.map(r =>
              if r.`type` == recordsType then r.copy(target = relative(dst, recordsDst)) else r
            )
            out.add(relsPath(dst), xmlBytes(Relationships(mapped).toXml), XmlUtil.ctRelationships)
          val r = take(out.attach(destMain, cacheType, dst)); registered += id -> r;
          stored.update(id, path -> dst)
    }
    val refs = registered.result()
    if refs.nonEmpty then take(out.addPivotCaches(destMain, binary, refs))
    var palette = Option.empty[(String, PivotDxfTable.Palette)]
    def importDxfs(ids: Vector[Int]): XLResult[Map[Int, Int]] =
      if ids.isEmpty then Right(Map.empty)
      else
        val open = palette match
          case Some((_, table)) => Right(table)
          case None =>
            for
              rel <- book
                .findByType(XmlUtil.relTypeStyles)
                .toRight(XLError.InvalidWorkbook("missing source pivot differential styles"))
              src <- source.target(main, rel)
              original <- source.part(src)
              targetRels <- out.relations(destMain)
              tr <- targetRels
                .findByType(XmlUtil.relTypeStyles)
                .toRight(XLError.InvalidWorkbook("missing destination pivot differential styles"))
              dst = Path
                .of(parent(destMain))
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
    var ordinal = 0
    sheets.foreach { (src, dst) =>
      val rs = rels(src)
      rs.findAllByType(tableType).foreach { r =>
        ordinal += 1; val path = located(src, r); consumed += path; val links = rels(path)
        val dest = s"xl/pivotTables/pivotTable$ordinal$suffix"
        def view(): XLResult[(Array[Byte], String)] = boundary:
          def check[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
          def bad(reason: String): Nothing = break(Left(XLError.ParseError(path, reason)))
          if links.relationships.size != 1 || !links.relationships.forall(_.`type` == cacheType)
          then bad("unsupported pivot table relationships")
          val root = if sourceBinary then
            val (e, notes) = check(XlsbPivotTable.fromBinary(path, check(source.part(path))));
            notes.foreach(loss(path, _)); e
          else check(source.xmlPart(path))
          val (cacheSrc, cacheDst) = (root \@ "cacheId").toLongOption
            .flatMap(stored.get)
            .getOrElse(bad("pivot view references an omitted or missing cache"))
          if links.relationships.exists(e => located(path, e) != cacheSrc) then
            bad("pivot view cache ID and relationship disagree")
          val dxfIds = (root \ "formats" \ "format")
            .flatMap(_.attribute("dxfId").map(_.text))
            .map(v =>
              v.toIntOption.filter(_ >= 0).getOrElse(bad("invalid pivot differential style index"))
            )
            .toVector
          val bytes = if binary then
            val (b, notes) = check(XlsbPivotTable.binary(path, formats(root)));
            notes.foreach(loss(path, _));
            val mapped = check(importDxfs(dxfIds))
            if mapped.nonEmpty then
              check(Biff12.foldFrames(path, b, ()) { (_, r) =>
                if r.kind == 303 then
                  r.int(2).flatMap { id =>
                    if id == -1 then Right(())
                    else
                      mapped
                        .get(id)
                        .toRight(XLError.ParseError(path, "missing pivot differential style"))
                        .map(i => {
                          java.nio.ByteBuffer
                            .wrap(b)
                            .order(java.nio.ByteOrder.LITTLE_ENDIAN)
                            .putInt(r.payloadOffset + 2, i);
                          ()
                        })
                  }
                else Right(())
              })
            b
          else
            val mapped = check(importDxfs(dxfIds)); val styled = formats(root)
            xmlBytes(styled.copy(child = styled.child.map {
              case c: Elem if c.label == "formats" =>
                c.copy(child = c.child.map {
                  case f: Elem if f.label == "format" =>
                    f.attribute("dxfId")
                      .flatMap(_.text.toIntOption)
                      .flatMap(mapped.get)
                      .fold(f)(i =>
                        f.copy(attributes =
                          new UnprefixedAttribute("dxfId", i.toString, f.attributes.remove("dxfId"))
                        )
                      )
                  case n => n
                })
              case n => n
            }))
          Right(bytes -> cacheDst)
        view() match
          case Left(e) => loss(path, e.message)
          case Right((data, cacheDst)) =>
            out.add(dest, data, typ("pivotTable", binary)); take(out.attach(dst, tableType, dest));
            take(out.attach(dest, cacheType, cacheDst))
      }
    }
    palette.foreach { (path, table) =>
      if table.changed then
        out.add(
          path,
          table.bytes,
          if binary then "application/vnd.ms-excel.styles" else XmlUtil.ctStyles
        )
    }
    Right(consumed.toSet)
