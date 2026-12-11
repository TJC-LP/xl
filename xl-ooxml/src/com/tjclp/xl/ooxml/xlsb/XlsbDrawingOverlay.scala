package com.tjclp.xl.ooxml.xlsb

import java.io.ByteArrayInputStream
import com.tjclp.xl.ooxml.OpcPartName
import scala.util.Try
import scala.xml.{Elem, Node, PrefixedAttribute, UnprefixedAttribute, XML}
import cats.syntax.all.*

import com.tjclp.xl.drawings.{Drawing, DrawingAnchor}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{Relationship, Relationships, XmlSecurity, XmlUtil}
import com.tjclp.xl.ooxml.drawing.OoxmlDrawing
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook

private[xlsb] object XlsbDrawingOverlay:
  import XlsbObjectParts.*

  private final case class Source(model: Drawing, node: Elem, relId: Option[String])
  private final case class Build(
    parts: Map[String, Array[Byte]],
    rels: Relationships,
    nodes: Vector[Elem],
    overrides: Map[String, String],
    defaults: Map[String, String],
    images: Map[(String, String), String]
  )
  private val objTypes = Set(XmlUtil.relTypeChart, XmlUtil.relTypeImage)

  private def parse(path: String, b: Array[Byte]): XLResult[Elem] = Try(
    XML
      .withSAXParser(XmlSecurity.secureSaxParserFactory().newSAXParser())
      .load(new ByteArrayInputStream(b))
  ).toEither.left.map(e => XLError.ParseError(path, e.toString))
  private def descendants(e: Elem) = (e \\ "_").collect { case v: Elem => v }.toVector
  private def attr(e: Elem, k: String) = e.attribute(k).map(_.text)
  private def rel(e: Elem, k: String) = e.attribute(XmlUtil.nsRelationships, k).map(_.text)
  private def refs(e: Elem): Set[String] = (e +: descendants(e)).iterator.flatMap { n =>
    n.attributes.asAttrMap.iterator.collect {
      case (k, v)
          if k.contains(":") && n.scope.getURI(k.takeWhile(_ != ':')) == XmlUtil.nsRelationships =>
        v
    }
  }.toSet
  private def source(d: Drawing, n: Elem): Source =
    val relId = d match
      case _: Drawing.ChartFrame =>
        descendants(n)
          .find(x => x.namespace == XmlUtil.nsChart && x.label == "chart")
          .flatMap(rel(_, "id"))
      case _: Drawing.Picture =>
        descendants(n)
          .find(x => x.namespace == XmlUtil.nsDrawingMain && x.label == "blip")
          .flatMap(rel(_, "embed"))
      case _ => None
    Source(d, n, relId)

  def patch(
    owner: String,
    in: Plan,
    before: Sheet,
    after: Sheet,
    workbook: Workbook,
    access: XlsbObjectReader.Access,
    cat: Catalog
  ): XLResult[Plan] =
    for
      sheet <- XlsbWorksheetSpans.collect(owner, in.sheet)
      oldRef <- sheet.first(550).traverse(r => r.string(0, 255))
      sheetRel <- oldRef.traverse(id =>
        in.relationships
          .findById(id)
          .filter(_.`type` == XmlUtil.relTypeDrawing)
          .toRight(XLError.ParseError(owner, s"missing drawing relationship $id"))
      )
      donor = cat.drawingDonors.get(owner)
      oldPath <- donor match
        case None => sheetRel.traverse(access.resolve(owner, _))
        case Some((source, _)) =>
          for
            original <- access.bytes(source).flatMap(XlsbWorksheetSpans.collect(source, _))
            id <- original.first(550).traverse(_.string(0, 255))
            rels <- access.relationships(source)
            target <- id.traverse(rid =>
              rels
                .findById(rid)
                .filter(_.`type` == XmlUtil.relTypeDrawing)
                .toRight(XLError.ParseError(source, s"missing drawing relationship $rid"))
                .flatMap(access.resolve(source, _))
            )
          yield target
      sourceDrawings = donor.fold(before.drawings)(_._2.drawings)
      original <- oldPath.traverse(p => access.bytes(p).flatMap(parse(p, _)))
      sourceRels <- oldPath.traverse(access.relationships).map(_.getOrElse(Relationships.empty))
      srcNodes = original.toList.flatMap(_.child.collect { case e: Elem => e }).toVector
      _ <- Either.cond(
        srcNodes.size == sourceDrawings.size,
        (),
        XLError.ParseError(owner, "source drawing anchors differ from original sheet")
      )
      src = sourceDrawings.zip(srcNodes).map(source)
      preliminary = XlsbObjectMatching.assign(sourceDrawings, after.drawings) {
        case (a: Drawing.Picture, b: Drawing.Picture) =>
          a.anchor == b.anchor || a.image == b.image || a.name.nonEmpty && a.name == b.name
        case (a: Drawing.ChartFrame, b: Drawing.ChartFrame) =>
          a.anchor == b.anchor || a.chart == b.chart || a.name.nonEmpty && a.name == b.name
        case _ => false
      }
      usedEarlier = preliminary.flatten.toSet
      matches = preliminary.zipWithIndex.map { (found, i) =>
        found.orElse(
          Option.when(
            sourceDrawings.size == after.drawings.size && !usedEarlier(i) &&
              sourceDrawings(i).ordinal == after.drawings(i).ordinal && !sourceDrawings(i)
                .isInstanceOf[Drawing.Preserved]
          )(i)
        )
      }
      drawPath = oldPath
        .filter(cat.exclusive(_, owner))
        .getOrElse(uniquePath("xl/drawings/drawing", ".xml", cat.paths ++ in.parts.keySet))
      forked = oldPath.exists(_ != drawPath)
      rels <-
        if forked then
          sourceRels.relationships.toVector
            .traverse { r =>
              if r.targetMode.contains("External") then Right(r)
              else
                access
                  .resolve(oldPath.getOrElse(drawPath), r)
                  .map(p => r.copy(target = OpcPartName.relative(drawPath, p)))
            }
            .map(Relationships.apply)
        else Right(sourceRels)
      maxId = srcNodes
        .flatMap(n =>
          descendants(n).filter(_.label == "cNvPr").flatMap(attr(_, "id").flatMap(_.toLongOption))
        )
        .maxOption
        .getOrElse(0L)
      used = srcNodes.flatMap(refs).groupMapReduce(identity)(_ => 1)(_ + _)
      images = src.collect { case Source(p: Drawing.Picture, _, Some(id)) =>
        (p.image.sha256, p.image.format.extension) -> id
      }.toMap
      base = Build(in.parts, rels, Vector.empty, in.overrides, in.defaults, images)
      built <- after.drawings.zipWithIndex.foldM(base) { case (state, (d, i)) =>
        val previous = matches(i).map(src)
        if previous.exists(_.model == d) then
          Right(state.copy(nodes = state.nodes ++ previous.map(_.node).toList))
        else
          drawObject(
            state,
            d,
            previous,
            workbook,
            access,
            cat,
            oldPath,
            drawPath,
            maxId + i + 1,
            used
          )
      }
      drawingUsed = built.nodes.flatMap(refs).toSet
      oldIds = srcNodes.flatMap(refs).toSet
      dropped = sourceRels.relationships.filter(r =>
        objTypes(r.`type`) && oldIds(r.id) && !drawingUsed(r.id)
      )
      remaining = Relationships(
        built.rels.relationships.filterNot(r => dropped.exists(_.id == r.id))
      )
      liveTargets <- remaining.relationships.toVector
        .filter(_.targetMode.forall(_ == "Internal"))
        .traverse(access.resolve(drawPath, _))
        .map(_.toSet)
      canDrop = oldPath.exists(cat.exclusive(_, owner))
      stale <-
        if !canDrop then Right(Vector.empty[String])
        else
          dropped.toVector
            .traverse(r => access.resolve(oldPath.getOrElse(drawPath), r))
            .map(_.filter(p => cat.exclusive(p, drawPath) && !liveTargets(p)))
      result <- finish(
        owner,
        in,
        sheet,
        original,
        srcNodes,
        sourceRels,
        built,
        remaining,
        oldPath,
        sheetRel,
        drawPath,
        oldRef,
        cat,
        stale
      )
    yield result

  private def drawObject(
    s: Build,
    d: Drawing,
    old: Option[Source],
    wb: Workbook,
    access: XlsbObjectReader.Access,
    cat: Catalog,
    originalPath: Option[String],
    drawPath: String,
    id: Long,
    uses: Map[String, Int]
  ): XLResult[Build] =
    val oldId = old.flatMap(_.relId)
    val previousRel = oldId.flatMap(s.rels.findById)
    val allocated = cat.paths ++ s.parts.keySet
    d match
      case Drawing.Preserved(xml) =>
        XmlSecurity.parseSafe(xml, drawPath).flatMap { n =>
          Either.cond(
            refs(n).isEmpty,
            s.copy(nodes = s.nodes :+ n),
            XLError.InvalidWorkbook("a new preserved drawing anchor needs its source relationships")
          )
        }
      case pic: Drawing.Picture =>
        val key = pic.image.sha256 -> pic.image.format.extension
        val (next, rid) = s.images.get(key) match
          case Some(existing) => (s, existing)
          case None =>
            val part = uniquePath("xl/media/image", "." + pic.image.format.extension, allocated)
            val r = Relationship(
              relId(s.rels),
              XmlUtil.relTypeImage,
              OpcPartName.relative(drawPath, part)
            )
            (
              s.copy(
                parts = s.parts.updated(part, pic.image.bytes.toArray),
                rels = Relationships(s.rels.relationships :+ r),
                images = s.images.updated(key, r.id),
                defaults =
                  s.defaults.updated(pic.image.format.extension, pic.image.format.contentType)
              ),
              r.id
            )
        anchor(pic, old, rid, id).map(n => next.copy(nodes = next.nodes :+ n))
      case ch: Drawing.ChartFrame =>
        val oldChart = old.collect { case Source(c: Drawing.ChartFrame, _, _) => c }
        val unchanged = oldChart.exists(_.chart == ch.chart)
        for
          srcPath <- previousRel.traverse(access.resolve(drawPath, _))
          chart <-
            if unchanged then Right(None)
            else
              (srcPath, oldChart) match
                case (Some(path), Some(was)) =>
                  access
                    .bytes(path)
                    .flatMap(parse(path, _))
                    .flatMap(XlsbChartOverlay.patch(path, _, was.chart, ch.chart, wb))
                    .map(Some(_))
                case _ => XlsbChartOverlay.fresh(ch.chart, wb).map(Some(_))
          direct = srcPath.exists(p => cat.exclusive(p, drawPath)) && oldId.exists(k =>
            uses.getOrElse(k, 0) == 1
          )
          part =
            if direct || unchanged then
              srcPath.getOrElse(uniquePath("xl/charts/chart", ".xml", allocated))
            else uniquePath("xl/charts/chart", ".xml", allocated)
          relation =
            previousRel
              .filter(_ => direct || unchanged)
              .getOrElse(
                Relationship(
                  relId(s.rels),
                  XmlUtil.relTypeChart,
                  OpcPartName.relative(drawPath, part)
                )
              )
          forkedRels <- srcPath.filter(_ != part).filter(access.hasRelationships).traverse {
            previous =>
              access
                .relationships(previous)
                .flatMap(rs =>
                  rs.relationships.toVector.traverse { r =>
                    if r.targetMode.contains("External") || r.target.startsWith("#") then Right(r)
                    else
                      val (path, fragment) = r.target.span(_ != '#')
                      access
                        .resolve(previous, r.copy(target = path))
                        .map(target =>
                          r.copy(target = OpcPartName.relative(part, target) + fragment)
                        )
                  }
                )
                .map(rs => relsPath(part) -> xmlBytes(Relationships(rs).toXml))
          }
          n <- anchor(ch, old, relation.id, id)
        yield s.copy(
          nodes = s.nodes :+ n,
          parts = s.parts ++ chart.map(x => part -> xmlBytes(x)).toList ++ forkedRels.toList,
          rels =
            if previousRel.contains(relation) then s.rels
            else Relationships(s.rels.relationships :+ relation),
          overrides =
            if srcPath.contains(part) then s.overrides
            else s.overrides.updated("/" + part, XmlUtil.ctChart)
        )

  /** Keep the original nonvisual shape ID and all geometry/decorations outside the altered data. */
  private def anchor(
    draw: Drawing,
    original: Option[Source],
    rid: String,
    newId: Long
  ): XLResult[Elem] =
    val fresh = OoxmlDrawing.build(Vector(draw), Map(0 -> rid), Map(0 -> rid), None).toXml
    XmlSecurity.parseSafe(XmlUtil.compact(fresh), "new drawing anchor").flatMap { ws =>
      ws.child
        .collectFirst { case n: Elem => n }
        .toRight(XLError.InvalidWorkbook("could not serialize drawing anchor"))
        .map { authored =>
          original match
            case None =>
              transform(authored) { node =>
                if node.namespace == XmlUtil.nsSpreadsheetDrawing && node.label == "cNvPr" then
                  set(node, "id", Some(newId.toString))
                else node
              }
            case Some(src) =>
              def geom(d: Drawing): Option[DrawingAnchor] = d match
                case p: Drawing.Picture => Some(p.anchor)
                case p: Drawing.ChartFrame => Some(p.anchor)
                case _ => None
              val original = src.node
              val markers = Set("from", "to", "pos", "ext")
              val raw =
                if geom(draw) == geom(src.model) then original
                else
                  val geo = authored.child.collect {
                    case e: Elem
                        if markers(e.label) && e.namespace == XmlUtil.nsSpreadsheetDrawing =>
                      e
                  }
                  val rest = original.child.filterNot {
                    case e: Elem => markers(e.label) && e.namespace == XmlUtil.nsSpreadsheetDrawing;
                    case _ => false
                  }
                  set(
                    original.copy(label = authored.label, child = geo ++ rest),
                    "editAs",
                    attr(authored, "editAs")
                  )
              transform(raw) { node =>
                if node.namespace == XmlUtil.nsSpreadsheetDrawing && node.label == "cNvPr" then
                  (src.model, draw) match
                    case (a: Drawing.ChartFrame, b: Drawing.ChartFrame) =>
                      if a.name == b.name then node else set(node, "name", Some(b.name))
                    case (a: Drawing.Picture, b: Drawing.Picture) =>
                      val n = if a.name == b.name then node else set(node, "name", Some(b.name))
                      if a.description == b.description then n
                      else set(n, "descr", Option.when(b.description.nonEmpty)(b.description))
                    case _ => node
                else if !src.relId.contains(
                    rid
                  ) && node.namespace == XmlUtil.nsChart && node.label == "chart"
                then setRel(node, "id", rid)
                else if !src.relId.contains(
                    rid
                  ) && node.namespace == XmlUtil.nsDrawingMain && node.label == "blip"
                then setRel(node, "embed", rid)
                else node
              }
        }
    }
  private def transform(e: Elem)(f: Elem => Elem): Elem = f(e.copy(child = e.child.map {
    case n: Elem => transform(n)(f); case n => n
  }))
  private def set(e: Elem, k: String, v: Option[String]): Elem =
    val attrs = e.attributes.remove(k)
    e.copy(attributes = v.fold(attrs)(x => new UnprefixedAttribute(k, x, attrs)))
  private def setRel(e: Elem, k: String, v: String): Elem =
    val existing =
      e.attributes.iterator.find(a => a.key == k && Option(a.prefixedKey).exists(_.contains(":")))
    val prefix = existing.map(_.prefixedKey.takeWhile(_ != ':')).getOrElse("r")
    e.copy(attributes =
      new PrefixedAttribute(prefix, k, v, e.attributes.remove(XmlUtil.nsRelationships, e.scope, k))
    )

  private def finish(
    owner: String,
    in: Plan,
    sheet: XlsbWorksheetSpans.SheetRecords,
    original: Option[Elem],
    oldNodes: Vector[Elem],
    originalRels: Relationships,
    s: Build,
    remaining: Relationships,
    oldPath: Option[String],
    sheetRel: Option[Relationship],
    outPath: String,
    oldId: Option[String],
    cat: Catalog,
    stale: Vector[String]
  ): XLResult[Plan] =
    val exists = s.nodes.nonEmpty
    val relation = Option.when(exists)(
      sheetRel.fold(
        Relationship(
          relId(in.relationships),
          XmlUtil.relTypeDrawing,
          OpcPartName.relative(owner, outPath)
        )
      ) { r =>
        if oldPath.contains(outPath) then r
        else r.copy(target = OpcPartName.relative(owner, outPath))
      }
    )
    val marker = sheet.first(550)
    val correction = (marker, relation) match
      case (Some(r), None) =>
        Vector(XlsbWorksheetSpans.Patch(r.frameOffset, r.endOffset, Array.emptyByteArray))
      case (None, Some(r)) =>
        Vector(
          sheet.insertion(
            550,
            Biff12Out.encode(_.record(550, Biff12Out.encode(_.wideString(r.id))))
          )
        )
      case _ => Vector.empty
    XlsbWorksheetSpans.render(owner, in.sheet, correction).map { bytes =>
      val sheetRels =
        if relation == sheetRel then in.relationships
        else
          Relationships(
            in.relationships.relationships.filterNot(r => oldId.contains(r.id)) ++ relation.toList
          )
      val oldDrawingDrop = oldPath.filter(p => !exists && cat.exclusive(p, owner)).toList
      val orphaned =
        (oldDrawingDrop ++ stale).flatMap(p => Vector(p, relsPath(p)).filter(cat.paths)).toSet
      val root =
        original.getOrElse(OoxmlDrawing.build(Vector.empty, Map.empty, Map.empty, None).toXml)
      val part =
        if exists && (!oldPath.contains(outPath) || oldNodes != s.nodes) then
          Map(outPath -> xmlBytes(root.copy(child = s.nodes)))
        else Map.empty
      val relationships =
        if exists && remaining.relationships.nonEmpty && (!oldPath
            .contains(outPath) || remaining != originalRels)
        then Map(relsPath(outPath) -> xmlBytes(remaining.toXml))
        else Map.empty
      val dropRels = Option
        .when(
          exists && remaining.relationships.isEmpty && oldPath.contains(outPath) && cat
            .paths(relsPath(outPath))
        )(relsPath(outPath))
        .toList
      in.copy(
        sheet = bytes,
        relationships = sheetRels,
        parts = s.parts ++ part ++ relationships,
        removed = in.removed ++ orphaned ++ dropRels,
        overrides =
          if exists && !oldPath.contains(outPath) then
            s.overrides.updated("/" + outPath, XmlUtil.ctDrawing)
          else s.overrides,
        defaults = s.defaults
      )
    }
