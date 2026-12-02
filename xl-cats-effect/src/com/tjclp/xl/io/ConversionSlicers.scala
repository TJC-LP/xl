package com.tjclp.xl.io

import java.nio.file.Path
import java.util.Locale
import scala.collection.mutable
import scala.util.boundary, boundary.break
import scala.xml.Elem
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{Relationships, XmlUtil}
import com.tjclp.xl.io.streaming.DataSourceRecords
import com.tjclp.xl.ooxml.xlsb.{
  XlsbPivotCacheDefinition,
  XlsbPivotTable,
  XlsbSlicerDefaults,
  XlsbSlicerRefs,
  XlsbSlicers
}

/**
 * Transcode interactive slicers as a workbook cache, a pivot binding and sheet-owned drawing
 * controls.
 */
private[io] object ConversionSlicers:
  final case class Sheet(source: String, target: String, originalId: Long, id: Long)
  private final case class Pivot(id: Long, fields: Map[String, Int])
  private def key(s: String) = s.toUpperCase(Locale.ROOT)
  private def dest(owner: String, target: String) = Path
    .of(ConversionPackage.parent(owner))
    .resolve(target)
    .normalize()
    .toString
    .replace('\\', '/')
    .stripPrefix("/")
  private def slicerMime(k: String, b: Boolean) =
    "application/vnd.ms-excel." + k + (if b then "" else "+xml")

  def project(
    source: XlsbImport.Package,
    out: ConversionPackage,
    main: String,
    destMain: String,
    sourceBinary: Boolean,
    binary: Boolean,
    sheets: Vector[Sheet],
    declarations: Map[String, Vector[String]],
    owners: Set[String],
    date1904: Boolean,
    numFmtIds: Map[Int, Int],
    loss: (String, String) => Unit
  ): XLResult[Set[String]] = boundary:
    import ConversionPackage.*
    def take[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    if declarations.isEmpty && owners.isEmpty then break(Right(Set.empty))
    val used = mutable.Set.empty[String]
    def rels(owner: String): Relationships =
      val p = relsPath(owner)
      if source.entry(p).nonEmpty then { used += p; take(source.relationships(p)) }
      else Relationships.empty
    def refs(owner: String, book: Boolean): Vector[String] =
      val kind = if book then XlsbSlicerRefs.cacheRel else XlsbSlicerRefs.viewRel
      val r = rels(owner); val ids = declarations.getOrElse(owner, Vector.empty);
      val active = ids.toSet
      r.findAllByType(kind)
        .filterNot(x => active(x.id))
        .foreach(x => loss(owner, "unregistered slicer relationship " + x.id))
      ids.flatMap { id =>
        r.findById(id).filter(x => x.`type` == kind && !x.targetMode.contains("External")) match
          case None => loss(owner, "unresolved slicer reference " + id); None
          case Some(x) =>
            val part = take(source.target(owner, x)); used += part
            if rels(part).relationships.nonEmpty then {
              loss(part, "unsupported slicer part relationships"); None
            } else Some(part)
      }
    def appendRefs(owner: String, book: Boolean, ids: Vector[String]): Unit =
      if ids.nonEmpty then
        if binary then
          take(out.editBinary(owner)(b => XlsbSlicerRefs.withBinary(owner, b, book, ids)))
        else take(out.editXml(owner)(r => XlsbSlicerRefs.withXml(r, book, ids)))
    def allocate(stem: String, i: Int): String =
      val suffix = if binary then ".bin" else ".xml"
      Iterator
        .from(i)
        .map(n => stem + n + suffix)
        .find(p => !out.hasPart(p))
        .getOrElse(stem + i + suffix)
    val bookRels = take(out.relations(destMain))
    val sourceBook = rels(main)
    for
      oldStyle <- sourceBook.findByType(XmlUtil.relTypeStyles);
      destStyle <- bookRels.findByType(XmlUtil.relTypeStyles)
    do
      val src = take(source.target(main, oldStyle)); val dst = dest(destMain, destStyle.target)
      val defaults =
        if sourceBinary then take(XlsbSlicerDefaults.fromBinary(src, take(source.part(src))))
        else take(XlsbSlicerDefaults.fromXml(src, take(source.xmlPart(src))))
      defaults.omissions.foreach(loss(src, _))
      if defaults.values.nonEmpty then
        if binary then
          take(out.editBinary(dst)(b => XlsbSlicerDefaults.binary(dst, b, defaults.values)))
        else take(out.editXml(dst)(e => XlsbSlicerDefaults.xml(e, defaults.values)))
    val cacheIds =
      if binary then take(DataSourceRecords.cacheRefs(destMain, take(out.bytes(destMain))))
      else
        (take(out.xml(destMain)) \ "pivotCaches" \ "pivotCache").toVector.map { c =>
          val id = (c \@ "cacheId").toLongOption.getOrElse(
            break(Left(XLError.ParseError(destMain, "invalid pivot cache id")))
          )
          id -> c.attribute(XmlUtil.nsRelationships, "id").fold("")(_.text)
        }
    val pivotIds = mutable.Map.empty[Long, Pivot]
    cacheIds.foreach { (workbookId, rid) =>
      bookRels.findById(rid).filter(_.`type` == ConversionPivots.cacheType).foreach { r =>
        val path = dest(destMain, r.target)
        val xml =
          if binary then
            take(XlsbPivotCacheDefinition.fromBinary(path, take(out.bytes(path)), date1904))
          else take(out.xml(path))
        val ext = (xml \ "extLst" \ "ext").flatMap(_.child.collect {
          case e: Elem if e.namespace == XlsbSlicers.ns && e.label == "pivotCacheDefinition" => e
        })
        ext.flatMap(e => (e \@ "pivotCacheId").toLongOption).filter(_ > 0).foreach { id =>
          if pivotIds.contains(id) then
            break(Left(XLError.ParseError(path, "duplicate slicer pivot-cache ID")))
          val fields = (xml \ "cacheFields" \ "cacheField").map { e =>
            key(e \@ "name") -> (e \ "sharedItems").headOption.fold(0)(
              _.child.count(_.isInstanceOf[Elem])
            )
          }.toMap
          pivotIds.update(id, Pivot(workbookId, fields))
        }
      }
    }
    val targetPivots = sheets.flatMap { sheet =>
      take(out.relations(sheet.target)).findAllByType(ConversionPivots.tableType).map { r =>
        val path = dest(sheet.target, r.target)
        val e =
          if binary then take(XlsbPivotTable.fromBinary(path, take(out.bytes(path))))._1
          else take(out.xml(path))
        (sheet.originalId, key(e \@ "name")) -> (sheet.id, (e \@ "cacheId").toLongOption)
      }
    }.toMap
    val palette = new ConversionStylePalette(
      source,
      out,
      main,
      destMain,
      sourceBook,
      sourceBinary,
      binary,
      numFmtIds
    )
    lazy val tableBindings =
      ConversionSlicerTables.index(source, out, sheets, sourceBinary, binary, palette)
    val known = mutable.Set.empty[String]
    val cacheRels = refs(main, true).zipWithIndex.flatMap { (path, idx) =>
      val parsed =
        if sourceBinary then source.part(path).flatMap(XlsbSlicers.cacheFromBinary(path, _))
        else source.xmlPart(path).flatMap(XlsbSlicers.cacheFromXml(path, _))
      val adjusted = parsed match
        case Left(e) => loss(path, e.message); None
        case Right(c: XlsbSlicers.Cache) =>
          val selected = pivotIds.get(c.pivotCacheId)
          val capacity = selected.flatMap(_.fields.get(key(c.field)))
          if capacity.isEmpty || c.items.exists(i => i.index >= capacity.getOrElse(0)) then
            loss(path, "slicer cache references a missing pivot field, cache or item"); None
          else if known(key(c.name)) then { loss(path, "duplicate slicer cache name"); None }
          else
            val bound = c.pivots.flatMap { v =>
              targetPivots.get(v.sheetId -> key(v.name)) match
                case Some((id, b)) if b == selected.map(_.id) => Some(v.copy(sheetId = id))
                case _ =>
                  loss(path, "slicer binding refers to an omitted or mismatched PivotTable"); None
            }
            if c.pivots.nonEmpty && bound.isEmpty then None
            else Some(c.copy(pivots = bound))
        case Right(c: XlsbSlicers.ListCache) =>
          tableBindings.flatMap(_(c)) match
            case Right(value) => Some(value)
            case Left(err) => loss(path, err.message); None
      adjusted.flatMap { c =>
        if !known.add(key(c.name)) then { loss(path, "duplicate slicer cache name"); None }
        else
          val target = allocate("xl/slicerCaches/slicerCache", idx + 1)
          val bytes =
            if binary then take(XlsbSlicers.cacheBinary(target, c))
            else xmlBytes(XlsbSlicers.cacheXml(c))
          out.add(target, bytes, slicerMime("slicerCache", binary))
          Some(take(out.attach(destMain, XlsbSlicerRefs.cacheRel, target)))
      }
    }
    palette.flush()
    appendRefs(destMain, true, cacheRels)
    val viewNames = mutable.Set.empty[String]
    sheets.zipWithIndex.foreach { (sh, index) =>
      val registered = declarations.contains(sh.source) || owners.contains(sh.source)
      if registered then
        val views = refs(sh.source, false).flatMap { p =>
          val v =
            if sourceBinary then source.part(p).flatMap(XlsbSlicers.viewsFromBinary(p, _))
            else source.xmlPart(p).flatMap(XlsbSlicers.viewsFromXml(p, _))
          v match
            case Left(e) => loss(p, e.message); Vector.empty
            case Right(items) =>
              items.filter { x =>
                if !known(key(x.cache)) then {
                  loss(p, "slicer view refers to an omitted or missing cache"); false
                } else if !viewNames.add(key(x.name)) then {
                  loss(p, "duplicate workbook slicer name"); false
                } else true
              }
        }
        val shown = views.map { v =>
          v.style match
            case Some(style) if !XlsbSlicerDefaults.builtIn(style) =>
              loss(sh.source, "untranslated custom slicer style " + style); v.copy(style = None)
            case _ => v
        }
        if shown.nonEmpty then
          val target = allocate("xl/slicers/slicer", index + 1)
          val bytes =
            if binary then take(XlsbSlicers.viewsBinary(target, shown))
            else xmlBytes(XlsbSlicers.viewsXml(shown))
          out.add(target, bytes, slicerMime("slicer", binary))
          appendRefs(
            sh.target,
            false,
            Vector(take(out.attach(sh.target, XlsbSlicerRefs.viewRel, target)))
          )
        val keep = views.map(v => key(v.name)).toSet
        // A removed slicer must not leave a dangling interactive object in the copied drawing.
        take(out.relations(sh.target)).findAllByType(XmlUtil.relTypeDrawing).foreach { r =>
          val path = dest(sh.target, r.target); val drawing = take(out.xml(path))
          val badAnchors = drawing.child
            .collect {
              case e: Elem if Set("twoCellAnchor", "oneCellAnchor", "absoluteAnchor")(e.label) =>
                val names = (e \\ "slicer").collect {
                  case x: Elem
                      if x.namespace == "http://schemas.microsoft.com/office/drawing/2010/slicer" =>
                    key(x \@ "name")
                }
                val removed = names.exists(n => !keep(n))
                if removed && (names.exists(keep) || (e \\ "grpSp").nonEmpty) then
                  break(
                    Left(
                      XLError.UnsupportedCapability(
                        "convert slicer drawing",
                        path,
                        "an omitted slicer shares its anchor with other drawing objects"
                      )
                    )
                  )
                Option.when(removed)(e)
            }
            .flatten
            .toSet
          if badAnchors.nonEmpty then
            loss(path, "drawing anchor for an omitted or missing slicer view")
            take(
              out.editXml(path)(root =>
                root.copy(child = root.child.filterNot {
                  case e: Elem => badAnchors(e); case _ => false
                })
              )
            )
        }
    }
    Right(used.toSet)
