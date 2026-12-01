package com.tjclp.xl.io

import java.io.{InputStream, OutputStream}
import java.nio.file.{FileSystems, Files, Path, StandardCopyOption}
import java.util.zip.ZipFile
import scala.jdk.CollectionConverters.*
import scala.util.Using
import scala.util.boundary, boundary.break
import scala.xml.{Elem, Null, UnprefixedAttribute}
import cats.effect.Sync
import cats.syntax.all.*

import com.tjclp.xl.addressing.{CellRange, SheetName}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.io.streaming.DataSourceRecords
import com.tjclp.xl.ooxml.{Relationships, XmlUtil}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.workbooks.DataSourceCatalog
import com.tjclp.xl.workbooks.DataSourceCatalog.*

/** Observe and edit pivot and connection settings without refreshing any external data. */
object WorkbookDataSourceIO:
  def inspect[F[_]: Sync](
    path: Path,
    config: ReaderConfig = ReaderConfig.default
  ): F[XLResult[DataSourceCatalog]] =
    Sync[F].blocking(withArchive(path, config)((pkg, bin) => catalog(pkg, bin, config)))

  /**
   * The last request for an object's setting wins. Unedited parts retain their original content.
   * Binary changes patch only the requested flag bytes while copying the stream.
   */
  def edit[F[_]: Sync](
    source: Path,
    target: Path,
    edits: Vector[Edit],
    config: ReaderConfig = ReaderConfig.default
  ): F[XLResult[Unit]] =
    Sync[F].blocking(XlsbFiles.withSnapshot(source) { (snapshot, _) =>
      withArchive(snapshot, config) { (pkg, bin) =>
        val filename = target.getFileName.toString.toLowerCase(java.util.Locale.ROOT)
        for
          _ <- Either.cond(
            !(bin && (filename.endsWith(".xlsx") || filename
              .endsWith(".xlsm"))) && !(!bin && filename.endsWith(".xlsb")),
            (),
            XLError.InvalidArgument(
              "edit data source",
              "destination must keep the workbook format; use WorkbookConversion for a format change"
            )
          )
          info <- catalog(pkg, bin, config)
          grouped <- plans(info, edits)
          signed <-
            if grouped.isEmpty then Right(false)
            else
              rels(pkg, "").map(rs =>
                rs.relationships.exists(_.`type`.endsWith("/digital-signature/origin")) ||
                  pkg.zip.entries().asScala.exists(_.getName.startsWith("_xmlsignatures/"))
              )
          _ <- Either.cond(
            !signed,
            (),
            XLError.UnsupportedCapability(
              "edit data source settings",
              "package signature",
              "Re-sign the workbook after an authorized edit."
            )
          )
          _ <- XlsbFiles.atomicWrite(target) { stage =>
            Files.copy(snapshot, stage, StandardCopyOption.REPLACE_EXISTING)
            if grouped.isEmpty then Right(())
            else
              Using.resource(FileSystems.newFileSystem(stage)) { fs =>
                grouped.toVector.sortBy(_._1).traverse_ { (part, requested) =>
                  val path = fs.getPath("/" + part)
                  if bin then
                    for
                      in <- pkg.openPart(part)
                      patches <- Using
                        .resource(in)(DataSourceRecords.changes(part, _, config, requested))
                      _ <-
                        if patches.isEmpty then Right(())
                        else
                          pkg.openPart(part).flatMap { raw =>
                            Using.resource(raw)(src =>
                              Using.resource(Files.newOutputStream(path))(out =>
                                copyPatched(src, out, patches)
                              )
                            )
                          }
                    yield ()
                  else
                    pkg.xmlPart(part).map { root =>
                      val updated = xmlEdit(root, requested)
                      Files.write(
                        path,
                        XmlUtil.compact(updated).getBytes(java.nio.charset.StandardCharsets.UTF_8)
                      )
                      ()
                    }
                }
              }
          }
        yield ()
      }
    })

  private def withArchive[A](path: Path, config: ReaderConfig)(
    f: (XlsbImport.Package, Boolean) => XLResult[A]
  ): XLResult[A] =
    Using(new ZipFile(path.toFile)) { z =>
      for
        pkg <- XlsbImport.forStream(z, config)
        binary <- WorkbookFile.binary(z, config)
        result <- f(pkg, binary)
      yield result
    }.toEither.left.map(e => XLError.IOError(e.toString)).flatten

  private val relRoot = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
  private def attr(e: scala.xml.Node, n: String) = e.attribute(n).map(_.text)
  private def rid(e: scala.xml.Node) = e.attribute(XmlUtil.nsRelationships, "id").map(_.text)
  private def flag(e: scala.xml.Node, n: String, default: Boolean = false) =
    attr(e, n).fold(default)(s => s == "1" || s == "true")
  private def number(value: Option[String], part: String, label: String): XLResult[Long] =
    value
      .flatMap(_.toLongOption)
      .filter(n => n >= 0 && n <= 0xffffffffL)
      .toRight(XLError.ParseError(part, s"invalid $label"))
  private def rels(pkg: XlsbImport.Package, path: String): XLResult[Relationships] =
    val rp = XlsbImport.relsPath(path)
    if Option(pkg.zip.getEntry(rp)).isEmpty then Right(Relationships.empty)
    else pkg.relationships(rp)
  private def imageOf[A](pkg: XlsbImport.Package, path: String)(
    body: InputStream => XLResult[A]
  ): XLResult[A] =
    pkg.openPart(path).flatMap(in => Using.resource(in)(body))

  private def catalog(
    pkg: XlsbImport.Package,
    bin: Boolean,
    cfg: ReaderConfig
  ): XLResult[DataSourceCatalog] = for
    root <- rels(pkg, "")
    rel <- root
      .findByType(XmlUtil.relTypeOfficeDocument)
      .toRight(XLError.InvalidWorkbook("no officeDocument"))
    main <- pkg.target("", rel)
    bookRels <- rels(pkg, main)
    x <- if bin then Right(None) else pkg.xmlPart(main).map(Some(_))
    tabs <- x match
      case Some(workbook) =>
        (workbook \ "sheets" \ "sheet").toVector.flatTraverse { n =>
          val declared =
            rid(n).flatMap(bookRels.findById).filter(_.`type` == XmlUtil.relTypeWorksheet)
          declared
            .traverse(r =>
              pkg.target(main, r).map(p => SheetName.unsafe(attr(n, "name").getOrElse("")) -> p)
            )
            .map(_.toList.toVector)
        }
      case None => pkg.catalog(model = false).map(_.worksheets.map((t, p) => t.name -> p))
    cacheIds <- x match
      case Some(workbook) =>
        (workbook \ "pivotCaches" \ "pivotCache").toVector.traverse(n =>
          for
            id <- number(attr(n, "cacheId"), main, "cacheId")
            link <- rid(n).toRight(XLError.ParseError(main, "missing pivot cache relationship"))
          yield id -> link
        )
      case None => pkg.part(main).flatMap(DataSourceRecords.cacheRefs(main, _))
    caches <- cacheIds.traverse { (id, rid) =>
      for
        rel <- bookRels
          .findById(rid)
          .filter(_.`type` == relRoot + "pivotCacheDefinition")
          .toRight(XLError.ParseError(main, s"missing pivot cache relationship $rid"))
        p <- pkg.target(main, rel)
        links <- rels(pkg, p)
        records <- links.findByType(relRoot + "pivotCacheRecords").traverse(pkg.target(p, _))
        cache <-
          if bin then imageOf(pkg, p)(DataSourceRecords.cache(id, p, _, cfg, records))
          else pkg.xmlPart(p).flatMap(cacheXml(id, p, records, _))
      yield cache
    }
    pivots <- tabs.flatTraverse { (tab, owner) =>
      for
        links <- rels(pkg, owner)
        found <- links.findAllByType(relRoot + "pivotTable").toVector.traverse { r =>
          for
            p <- pkg.target(owner, r)
            item <-
              if bin then imageOf(pkg, p)(DataSourceRecords.pivot(p, tab, _, cfg))
              else pkg.xmlPart(p).flatMap(pivotXml(p, tab, _))
          yield item
        }
      yield found
    }
    conns <- bookRels.findAllByType(relRoot + "connections").toVector.flatTraverse { r =>
      for
        p <- pkg.target(main, r)
        items <-
          if bin then imageOf(pkg, p)(DataSourceRecords.connections(p, _, cfg))
          else pkg.xmlPart(p).flatMap(connectionsXml(p, _))
      yield items
    }
    _ <- Either.cond(
      caches
        .map(_.id)
        .distinct
        .size == caches.size && conns.map(_.id).distinct.size == conns.size &&
        pivots.distinctBy(p => (p.sheet, p.name)).size == pivots.size,
      (),
      XLError.InvalidWorkbook("duplicate pivot or connection identity")
    )
  yield DataSourceCatalog(pivots, caches, conns)

  private def cacheXml(
    id: Long,
    p: String,
    records: Option[String],
    e: Elem
  ): XLResult[PivotCache] = for
    src <- (e \ "cacheSource").headOption.toRight(XLError.ParseError(p, "missing cacheSource"))
    sh = (src \ "worksheetSource").headOption
    range <- sh
      .flatMap(attr(_, "ref"))
      .traverse(s => CellRange.parse(s).left.map(XLError.ParseError(p, _)))
    conn <- attr(src, "connectionId").traverse(s => number(Some(s), p, "connectionId"))
    count <- attr(e, "recordCount").traverse(s => number(Some(s), p, "recordCount"))
  yield PivotCache(
    id,
    Source(
      attr(src, "type").getOrElse("worksheet"),
      sh.flatMap(attr(_, "sheet")),
      range,
      sh.flatMap(attr(_, "name")),
      conn
    ),
    (e \ "cacheFields" \ "cacheField").map(n => attr(n, "name").getOrElse("")).toVector,
    count,
    flag(e, "refreshOnLoad"),
    flag(e, "enableRefresh", true),
    p,
    records
  )

  private def pivotXml(p: String, sheet: SheetName, e: Elem): XLResult[PivotTable] = for
    id <- number(attr(e, "cacheId"), p, "cacheId")
    name <- attr(e, "name").filter(_.nonEmpty).toRight(XLError.ParseError(p, "missing pivot name"))
    loc <- (e \ "location").headOption
      .flatMap(attr(_, "ref"))
      .toRight(XLError.ParseError(p, "missing pivot output range"))
    r <- CellRange.parse(loc).left.map(XLError.ParseError(p, _))
  yield PivotTable(name, sheet, id, r, !flag(e, "disableFieldList"), p)

  private def connectionsXml(p: String, e: Elem): XLResult[Vector[Connection]] =
    (e \ "connection").toVector.traverse { n =>
      for
        id <- number(attr(n, "id"), p, "connection ID")
        typ <- number(attr(n, "type").orElse(Some("0")), p, "connection type")
        interval <- number(attr(n, "interval").orElse(Some("0")), p, "refresh interval")
        _ <- Either.cond(interval <= 65535, (), XLError.ParseError(p, "invalid refresh interval"))
      yield Connection(
        id,
        attr(n, "name").getOrElse(""),
        typ,
        flag(n, "refreshOnLoad"),
        flag(n, "background"),
        interval.toInt,
        p
      )
    }

  private def plans(
    c: DataSourceCatalog,
    edits: Vector[Edit]
  ): XLResult[Map[String, Vector[Edit]]] =
    def key(e: Edit): String = e match
      case Edit.CacheRefreshOnOpen(id, _) => s"cache:$id"
      case Edit.ConnectionRefreshOnOpen(id, _) => s"connection:$id"
      case Edit.PivotFieldList(sheet, name, _) => s"pivot:${sheet.value.length}:${sheet.value}$name"
    edits.reverse
      .distinctBy(key)
      .reverse
      .traverse { e =>
        val found = e match
          case Edit.CacheRefreshOnOpen(id, on) =>
            c.pivotCaches.find(_.id == id).map(v => v.part -> (v.refreshOnOpen != on))
          case Edit.ConnectionRefreshOnOpen(id, on) =>
            c.connections.find(_.id == id).map(v => v.part -> (v.refreshOnOpen != on))
          case Edit.PivotFieldList(sh, n, on) =>
            c.pivotTables
              .find(p => p.sheet == sh && p.name == n)
              .map(v => v.part -> (v.fieldListEnabled != on))
        found.toRight(XLError.InvalidArgument("edit data source", s"unknown ${key(e)}")).map {
          (p, changed) => Option.when(changed)(p -> e)
        }
      }
      .map(_.flatten.groupMap(_._1)(_._2))

  private def xmlEdit(e: Elem, ops: Vector[Edit]): Elem =
    def set(n: Elem, k: String, b: Boolean) =
      n % new UnprefixedAttribute(k, if b then "1" else "0", Null)
    val conns = ops.collect { case Edit.ConnectionRefreshOnOpen(id, v) => id -> v }.toMap
    if conns.nonEmpty then
      e.copy(child = e.child.map {
        case n: Elem if n.label == "connection" =>
          attr(n, "id")
            .flatMap(_.toLongOption)
            .flatMap(conns.get)
            .fold(n)(set(n, "refreshOnLoad", _))
        case n => n
      })
    else
      ops.foldLeft(e) { (n, op) =>
        op match
          case Edit.CacheRefreshOnOpen(_, v) => set(n, "refreshOnLoad", v)
          case Edit.PivotFieldList(_, _, v) => set(n, "disableFieldList", !v)
          case _ => n
      }

  private def copyPatched(
    in: InputStream,
    out: OutputStream,
    changes: Vector[DataSourceRecords.Bit]
  ): XLResult[Unit] = boundary:
    val buffer = new Array[Byte](8192)
    var pos = 0L
    changes.foreach { edit =>
      while pos < edit.offset do
        val size = in.read(buffer, 0, (edit.offset - pos).min(buffer.length.toLong).toInt)
        if size < 1 then break(Left(XLError.InvalidWorkbook("truncated data-source setting")))
        out.write(buffer, 0, size); pos += size
      val b = in.read()
      if b < 0 then break(Left(XLError.InvalidWorkbook("missing data-source flag")))
      out.write(if edit.on then b | edit.mask else b & ~edit.mask)
      pos += 1
    }
    in.transferTo(out)
    Right(())
