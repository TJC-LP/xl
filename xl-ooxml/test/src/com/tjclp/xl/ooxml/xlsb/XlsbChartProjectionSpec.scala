package com.tjclp.xl.ooxml.xlsb

import java.util.zip.ZipFile

import scala.util.Using
import scala.xml.Elem

import munit.FunSuite

import com.tjclp.xl.drawings.Drawing
import com.tjclp.xl.ooxml.{Relationships, TestFixtures, XmlSecurity, XmlUtil}
import com.tjclp.xl.ooxml.drawing.{ChartPartAccess, DrawingReader}

class XlsbChartProjectionSpec extends FunSuite:
  private def mapTree(e: Elem)(f: Elem => Elem): Elem =
    f(e.copy(child = e.child.map {
      case child: Elem => mapTree(child)(f)
      case node => node
    }))

  test("source-backed decorated chart retains its typed series while unrelated anchors stay raw") {
    Using.resource(new ZipFile(TestFixtures.copyToTemp("chart-bar.xlsx").toFile)) { zip =>
      def part(path: String): Elem = Using.resource(zip.getInputStream(zip.getEntry(path)))(in =>
        XmlSecurity
          .parseSafe(new String(in.readAllBytes(), java.nio.charset.StandardCharsets.UTF_8), path)
          .fold(e => fail(e.message), identity)
      )
      val drawing = part("xl/drawings/drawing1.xml")
      val path = "xl/charts/chart1.xml"
      val chart = part(path)
      val rels =
        Relationships.fromXml(part("xl/drawings/_rels/drawing1.xml.rels")).fold(fail(_), identity)
      val original = DrawingReader
        .fromElem(drawing, rels, _ => None, ChartPartAccess(_ => Some(chart.toString), _ => false))
        .drawings
      val expected = original
        .collectFirst { case cf: Drawing.ChartFrame => cf }
        .getOrElse(fail("fixture must contain typed chart"))
      val ext =
        <a:extLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:ext uri={
          "{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}"
        }><a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id={
          "{7AB476D4-DA77-6BBE-A779-CE2788DC236D}"
        }/></a:ext></a:extLst>
      val decorated =
        mapTree(drawing)(e => if e.label == "cNvPr" then e.copy(child = e.child :+ ext) else e)
      val shadow =
        <c:spPr xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:solidFill><a:srgbClr val="CCCCCC"/></a:solidFill></c:spPr>
      val colored =
        mapTree(chart)(e => if e.label == "plotArea" then e.copy(child = e.child :+ shadow) else e)
      val opaque =
        <xdr:twoCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><xdr:sp/><xdr:clientData/></xdr:twoCellAnchor>
      val extended = decorated.copy(child = decorated.child :+ opaque)
      val strict = DrawingReader
        .fromElem(
          extended,
          rels,
          _ => None,
          ChartPartAccess(_ => Some(colored.toString), _ => false)
        )
        .drawings
      assert(strict.forall { case _: Drawing.Preserved => true; case _ => false })
      val result =
        XlsbChartProjection.drawings(extended, rels, Map.empty, Map(path -> colored), Set.empty)
      assertEquals(result.collect { case f: Drawing.ChartFrame => f }, Vector(expected))
      assertEquals(result.lastOption, strict.lastOption)
      val withDependentPart =
        XlsbChartProjection.drawings(extended, rels, Map.empty, Map(path -> colored), Set(path))
      assertEquals(withDependentPart, strict)
    }
  }
