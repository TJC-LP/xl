package com.tjclp.xl.ooxml.xlsb

import java.io.ByteArrayInputStream

import scala.collection.immutable.ArraySeq
import scala.util.Try
import scala.xml.{Elem, XML}

import cats.syntax.all.*

import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{Relationship, Relationships, XmlSecurity, XmlUtil}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.styles.font.Font

/** Load sheet-owned parts with the package reader's existing resolver and ZIP limits. */
private[xl] object XlsbObjectReader:
  /**
   * `relationships` and `hasRelationships` take owner part paths. The former returns
   * Relationships.empty when the optional relationships part is absent.
   */
  final case class Access(
    bytes: String => XLResult[Array[Byte]],
    relationships: String => XLResult[Relationships],
    hasRelationships: String => Boolean,
    resolve: (String, Relationship) => XLResult[String]
  )

  def sheet(
    path: String,
    bytes: Array[Byte],
    initial: Sheet,
    access: Access,
    fonts: Vector[Font],
    stringLimit: Int,
    decodeFormula: (Array[Byte], ARef) => XLResult[Option[String]],
    dxfs: Vector[Option[com.tjclp.xl.styles.Dxf]] = Vector.empty,
    runProperties: Vector[Option[String]] = Vector.empty
  ): XLResult[Sheet] =
    for
      refs <- XlsbSheetObjects.references(path, bytes)
      filter <- XlsbFilters.read(path, bytes, dxfs)
      rels <- access.relationships(path)
      linked <- XlsbSheetObjects.withHyperlinks(path, initial, refs, rels)
      notes <- rels.findByType(XmlUtil.relTypeComments).traverse { r =>
        for
          p <- access.resolve(path, r)
          b <- access.bytes(p)
          c <- XlsbSheetObjects.readComments(p, b, fonts, stringLimit, runProperties)
        yield c
      }
      tableParts <- refs.tables.traverse { id =>
        for
          r <- relationship(
            path,
            rels,
            id,
            Set(XmlUtil.relTypeTable, XmlUtil.relTypeTable + "SingleCells")
          )
          p <- access.resolve(path, r)
          b <- access.bytes(p)
          t <- XlsbTableReader.read(p, b, decodeFormula)
        yield t.table
      }
      drawing <- refs.drawing.traverse { id =>
        for
          r <- relationship(path, rels, id, Set(XmlUtil.relTypeDrawing))
          p <- access.resolve(path, r)
          drawings <- drawingPart(p, access)
        yield drawings
      }
    yield linked.copy(
      autoFilter = filter.state.orElse(linked.autoFilter),
      comments = notes.getOrElse(initial.comments),
      tables = initial.tables ++ tableParts.map(t => t.name -> t),
      drawings = drawing.fold(initial.drawings)(d => initial.drawings ++ d)
    )

  private def relationship(path: String, rels: Relationships, id: String, allowed: Set[String]) =
    rels
      .findById(id)
      .filter(r => allowed(r.`type`))
      .toRight(XLError.ParseError(path, s"missing or incorrectly typed relationship $id"))

  private def xml(path: String, bytes: Array[Byte]): XLResult[Elem] =
    Try(
      XML
        .withSAXParser(XmlSecurity.secureSaxParserFactory().newSAXParser())
        .load(new ByteArrayInputStream(bytes))
    ).toEither.left.map(e => XLError.ParseError(path, e.toString))

  private def drawingPart(
    path: String,
    access: Access
  ): XLResult[Vector[com.tjclp.xl.drawings.Drawing]] =
    for
      bytes <- access.bytes(path)
      elem <- xml(path, bytes)
      rels <- access.relationships(path)
      scoped = rels.relationships.filter(r =>
        r.targetMode.forall(
          _ == "Internal"
        ) && (r.`type` == XmlUtil.relTypeImage || r.`type` == XmlUtil.relTypeChart)
      )
      resolved <- scoped.toVector.traverse(r => access.resolve(path, r).map(actual => (r, actual)))
      // DrawingReader uses standard xl-prefixed archive keys. Aliases give relocated OPC parts
      // that same local namespace without changing the source package or following external links.
      aliases = resolved.map { (r, actual) =>
        val alias = if actual.startsWith("xl/") then actual else "xl/__relocated__/" + actual
        (r, actual, alias)
      }
      targets = aliases.map((r, _, alias) => r.id -> r.copy(target = "/" + alias)).toMap
      normalized = Relationships(rels.relationships.map(r => targets.getOrElse(r.id, r)))
      images <- aliases
        .filter(_._1.`type` == XmlUtil.relTypeImage)
        .map((_, actual, alias) => actual -> alias)
        .distinct
        .traverse { (actual, alias) =>
          access.bytes(actual).map(b => alias -> ArraySeq.unsafeWrapArray(b))
        }
      charts <- aliases
        .filter(_._1.`type` == XmlUtil.relTypeChart)
        .map((_, actual, alias) => actual -> alias)
        .distinct
        .traverse { (actual, alias) =>
          if access.hasRelationships(actual) then Right((alias, None, true))
          else access.bytes(actual).flatMap(xml(actual, _)).map(e => (alias, Some(e), false))
        }
      media = images.toMap
      chartXml = charts.collect { case (alias, Some(content), _) => alias -> content }.toMap
      dependent = charts.collect { case (alias, _, true) => alias }.toSet
    yield XlsbChartProjection.drawings(elem, normalized, media, chartXml, dependent)
