package com.tjclp.xl.ooxml.xlsb

import scala.collection.immutable.ArraySeq
import scala.xml.{Elem, Null}

import com.tjclp.xl.drawings.Drawing
import com.tjclp.xl.ooxml.{Relationships, XmlUtil}
import com.tjclp.xl.ooxml.drawing.{ChartPartAccess, DrawingReader}

/**
 * Source-backed XLSB can expose chart data while the physical drawing/plot styling is retained in
 * the original package. Keep strict DrawingReader projection for fresh OOXML round trips.
 */
private[xlsb] object XlsbChartProjection:
  private val creationIdNamespace = "http://schemas.microsoft.com/office/drawing/2014/main"
  private val creationIdExtension = "{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}"

  def drawings(
    wsDr: Elem,
    rels: Relationships,
    media: Map[String, ArraySeq[Byte]],
    charts: Map[String, Elem],
    hasRels: Set[String]
  ): Vector[Drawing] =
    val original = ChartPartAccess(p => charts.get(p).map(_.toString), hasRels)
    val strict = DrawingReader.fromElem(wsDr, rels, media.get, original).drawings
    if charts.isEmpty || !strict.exists { case _: Drawing.Preserved => true; case _ => false } then
      strict
    else
      val sourceBacked = ChartPartAccess(
        p => charts.get(p).filterNot(hasExternalContent).map(e => chartData(e).toString),
        hasRels
      )
      val projected =
        DrawingReader.fromElem(frameGeometry(wsDr), rels, media.get, sourceBacked).drawings
      strict.zip(projected).map {
        case (_: Drawing.Preserved, c: Drawing.ChartFrame) => c
        case (original, _) => original
      }

  private def hasExternalContent(e: Elem): Boolean =
    e.attributes.asAttrMap.keysIterator.exists { attr =>
      val colon = attr.indexOf(':')
      colon > 0 && e.scope.getURI(attr.take(colon)) == XmlUtil.nsRelationships
    } || e.child.collect { case child: Elem => child }.exists(hasExternalContent)

  private def chartData(root: Elem): Elem =
    def visit(e: Elem): Elem =
      val children = e.child.flatMap {
        case c: Elem
            if c.namespace == XmlUtil.nsChart && e.namespace == XmlUtil.nsChart &&
              (c.label == "spPr" && Set("plotArea", "title", "majorGridlines", "catAx", "valAx")(
                e.label
              )
                || c.label == "layout" && e.label == "title" && c.child.forall(_.text.trim.isEmpty)
                || (e.label, c.label) == ("chart", "showDLblsOverMax") && c
                  .attribute("val")
                  .exists(_.text == "0")
                || (e.label, c.label) == ("ser", "invertIfNegative") && c
                  .attribute("val")
                  .exists(_.text == "0")) =>
          Seq.empty
        case r: Elem
            if r.namespace == XmlUtil.nsDrawingMain && Set("defRPr", "rPr")(r.label) &&
              r.child.forall(_.text.trim.isEmpty) =>
          Seq(r.copy(attributes = Null, child = Seq.empty))
        case child: Elem => Seq(visit(child))
        case other => Seq(other)
      }
      e.copy(child = children)
    visit(root)

  private def frameGeometry(root: Elem): Elem =
    def onlyCreationIds(e: Elem): Boolean =
      val exts = e.child.collect { case x: Elem => x }
      exts.nonEmpty && exts.forall { ext =>
        ext.namespace == XmlUtil.nsDrawingMain && ext.label == "ext" &&
        ext.attribute("uri").exists(_.text.equalsIgnoreCase(creationIdExtension)) &&
        (ext.child.collect { case child: Elem => child } match
          case Seq(id) =>
            id.namespace == creationIdNamespace && id.label == "creationId" && id.child.forall(
              _.text.trim.isEmpty
            )
          case _ => false)
      }
    def visit(e: Elem): Elem = e.copy(child = e.child.flatMap {
      case c: Elem
          if e.label == "cNvPr" && e.namespace == XmlUtil.nsSpreadsheetDrawing &&
            c.label == "extLst" && c.namespace == XmlUtil.nsDrawingMain && onlyCreationIds(c) =>
        Seq.empty
      case child: Elem => Seq(visit(child))
      case other => Seq(other)
    })
    visit(root)
