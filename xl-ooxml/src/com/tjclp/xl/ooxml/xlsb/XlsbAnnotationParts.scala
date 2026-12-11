package com.tjclp.xl.ooxml.xlsb

import com.tjclp.xl.ooxml.OpcPartName
import scala.annotation.tailrec

import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{ContentTypes, Relationship, Relationships, XmlUtil}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.styles.font.Font

/**
 * A sheet's annotations can update its binary data, relationships, content types, comments and
 * legacy drawing. All mutations are returned together for the package writer's atomic commit.
 */
private[xl] object XlsbAnnotationParts:
  final case class Plan(
    sheet: Array[Byte],
    relationships: Relationships,
    parts: Map[String, Array[Byte]],
    removed: Set[String],
    overrides: Map[String, String],
    defaults: Map[String, String]
  ):
    def contentTypes(source: ContentTypes): ContentTypes =
      source.copy(
        defaults = source.defaults ++ defaults,
        overrides = (source.overrides -- removed.map("/" + _)) ++ overrides
      )

  /** `exists` covers source entries and paths allocated for earlier sheets in the same save. */
  def patch(
    path: String,
    bytes: Array[Byte],
    before: Sheet,
    after: Sheet,
    sheetIndex: Int,
    rels: Relationships,
    access: XlsbObjectReader.Access,
    exists: String => Boolean,
    fonts: Vector[Font],
    rawFontIds: Map[String, Int] = Map.empty,
    axisSteps: Vector[com.tjclp.xl.context.XlsbAxisStep] = Vector.empty
  ): XLResult[Plan] =
    XlsbHyperlinkOverlay.patch(path, bytes, before, after, rels, axisSteps).flatMap { links =>
      val initial =
        Plan(links.bytes, links.relationships, Map.empty, Set.empty, Map.empty, Map.empty)
      if before.comments == after.comments then Right(initial)
      else notes(path, initial, before, after, sheetIndex, access, exists, fonts, rawFontIds)
    }

  private def notes(
    path: String,
    initial: Plan,
    before: Sheet,
    after: Sheet,
    index: Int,
    access: XlsbObjectReader.Access,
    exists: String => Boolean,
    fonts: Vector[Font],
    rawFontIds: Map[String, Int]
  ): XLResult[Plan] =
    val rels = initial.relationships
    val commentRel = rels.findByType(XmlUtil.relTypeComments)
    val oldRefs = before.comments.keySet
    val newRefs = after.comments.keySet
    for
      records <- XlsbWorksheetSpans.collect(path, initial.sheet)
      marker = records.first(551)
      vmlRel <- marker.traverse(r =>
        r.string(0, 255)
          .flatMap(id =>
            rels
              .findById(id)
              .filter(_.`type` == XmlUtil.relTypeVmlDrawing)
              .toRight(r.invalid("missing legacy drawing relationship"))
          )
      )
      oldComments <- commentRel.traverse(access.resolve(path, _))
      oldVml <- vmlRel.traverse(access.resolve(path, _))
      commentsPath = oldComments.getOrElse(freePart("xl/comments", ".bin", index, exists))
      vmlPath = oldVml.getOrElse(freePart("xl/drawings/vmlDrawing", ".vml", index, exists))
      oldNotes <- oldComments.traverse(access.bytes)
      data <- XlsbNoteOverlay.comments(
        commentsPath,
        oldNotes,
        before.comments,
        after.comments,
        fonts,
        rawFontIds
      )
      vml <-
        if oldRefs == newRefs then Right(Map.empty[String, Array[Byte]])
        else
          for
            original <- oldVml.traverse(access.bytes)
            changed <- XlsbNoteOverlay.vml(vmlPath, original, oldRefs, newRefs, index)
          yield changed.map(vmlPath -> _).toList.toMap
      keepVml = if oldRefs == newRefs then oldVml.isDefined else vml.contains(vmlPath)
      nextComments =
        if data.isDefined then
          Some(commentRel.getOrElse(freshRel(rels, path, XmlUtil.relTypeComments, commentsPath)))
        else None
      withNotes = reconcile(rels, commentRel, nextComments)
      nextVml =
        if keepVml then
          Some(vmlRel.getOrElse(freshRel(withNotes, path, XmlUtil.relTypeVmlDrawing, vmlPath)))
        else None
      replacements = (marker, nextVml) match
        case (None, Some(rel)) =>
          Vector(
            records.insertion(
              551,
              Biff12Out.encode(_.record(551, Biff12Out.encode(_.wideString(rel.id))))
            )
          )
        case (Some(r), None) =>
          Vector(XlsbWorksheetSpans.Patch(r.frameOffset, r.endOffset, Array.emptyByteArray))
        case _ => Vector.empty
      sheet <- XlsbWorksheetSpans.render(path, initial.sheet, replacements)
      removed = oldComments
        .filterNot(_ => data.isDefined)
        .toList
        .toSet ++ oldVml.filterNot(_ => keepVml).toList.toSet
    yield initial.copy(
      sheet = sheet,
      relationships = reconcile(withNotes, vmlRel, nextVml),
      parts = vml ++ data.map(commentsPath -> _).toList.toMap,
      removed = removed,
      overrides =
        data.map(_ => ("/" + commentsPath) -> "application/vnd.ms-excel.comments").toList.toMap,
      defaults = Option.when(keepVml)("vml" -> XmlUtil.ctVmlDrawing).toList.toMap
    )

  private def freshRel(
    rels: Relationships,
    owner: String,
    kind: String,
    path: String
  ): Relationship =
    @tailrec def next(i: Int): String =
      val id = s"rIdXlAnnotation$i"
      if rels.findById(id).isDefined then next(i + 1) else id
    Relationship(next(1), kind, OpcPartName.relative(owner, path))

  private def reconcile(
    rels: Relationships,
    old: Option[Relationship],
    next: Option[Relationship]
  ): Relationships =
    if old == next then rels
    else Relationships(rels.relationships.filterNot(r => old.exists(_.id == r.id)) ++ next.toList)

  private def freePart(
    prefix: String,
    suffix: String,
    index: Int,
    exists: String => Boolean
  ): String =
    @tailrec def next(n: Long): String =
      val name = s"$prefix$n$suffix"
      if exists(name) then next(n + 1L) else name
    next(index.toLong + 1)
