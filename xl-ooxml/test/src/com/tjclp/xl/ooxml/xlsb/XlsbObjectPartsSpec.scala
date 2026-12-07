package com.tjclp.xl.ooxml.xlsb

import java.io.{ByteArrayInputStream, ByteArrayOutputStream}
import java.net.URI
import java.nio.charset.StandardCharsets
import java.nio.file.Files
import java.util.zip.ZipInputStream

import scala.collection.immutable.ArraySeq
import scala.util.Using
import munit.FunSuite

import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.charts.{Chart, DataRef, Series}
import com.tjclp.xl.drawings.{Drawing, DrawingAnchor, ImageData, ImageFormat}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{Relationship, Relationships, TestFixtures, XmlSecurity, XmlUtil}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.styles.font.Font
import com.tjclp.xl.tables.{TableColumn, TableSpec, TableStyle}
import com.tjclp.xl.workbooks.Workbook

class XlsbObjectPartsSpec extends FunSuite:
  private def expect[A](v: XLResult[A]): A = v.fold(e => fail(e.message), identity)
  private def zip(b: Array[Byte]): Map[String, Array[Byte]] =
    Using.resource(new ZipInputStream(new ByteArrayInputStream(b))) { in =>
      val map = Map.newBuilder[String, Array[Byte]]
      Iterator
        .continually(Option(in.getNextEntry))
        .takeWhile(_.nonEmpty)
        .flatten
        .foreach(e => map += e.getName -> in.readAllBytes())
      map.result()
    }
  private val path = "xl/worksheets/sheet1.bin"
  private val blank = Sheet(SheetName.unsafe("Sales"))
  private val rect = CellRange(ARef.from0(1, 0), ARef.from0(2, 3))
  private val ctx = XlsbFormula.Context()
  private val permit: (Long, String) => XLResult[Unit] = (_, _) => Right(())
  private def access(parts: Map[String, Array[Byte]]) = XlsbObjectReader.Access(
    p => parts.get(p).toRight(XLError.ParseError(p, "not present")),
    owner =>
      parts
        .get(XlsbObjectParts.relsPath(owner))
        .fold[XLResult[Relationships]](Right(Relationships.empty))(b =>
          XmlSecurity
            .parseSafe(new String(b, StandardCharsets.UTF_8), owner)
            .flatMap(e => Relationships.fromXml(e).left.map(XLError.ParseError(owner, _)))
        ),
    owner => parts.contains(XlsbObjectParts.relsPath(owner)),
    (owner, r) => Right(new URI("/" + owner).resolve(r.target).normalize().getRawPath.drop(1))
  )
  private def snapshot(parts: Map[String, Array[Byte]], s: Sheet = blank): Sheet =
    expect(
      XlsbObjectReader.sheet(
        path,
        parts(path),
        s,
        access(parts),
        Vector(Font.default),
        32767,
        (_, _) => Right(None)
      )
    )
  private def plan(
    parts: Map[String, Array[Byte]],
    before: Sheet,
    after: Sheet,
    delete: (Long, String) => XLResult[Unit] = permit
  ) =
    val a = access(parts)
    XlsbObjectParts.patch(
      path,
      parts(path),
      before,
      after,
      Workbook(after),
      expect(a.relationships(path)),
      a,
      expect(XlsbObjectParts.catalog(parts.keySet, a)),
      ctx,
      delete
    )
  private def applyPlan(parts: Map[String, Array[Byte]], p: XlsbObjectParts.Plan) =
    (parts -- p.removed) ++ p.parts ++ Map(
      path -> p.sheet,
      XlsbObjectParts.relsPath(path) -> XlsbObjectParts.xmlBytes(p.relationships.toXml)
    )

  test("rename an Excel table and column without losing its numeric ID or original extensions") {
    val table = TableSpec(
      "SalesTable",
      "SalesTable",
      rect,
      Vector(TableColumn(12, "Name"), TableColumn(19, "Amount"))
    )
    val input = zip(expect(XlsbWriter.writeToBytes(Workbook(blank.withTable(table)))))
    val target = "xl/tables/table1.bin"
    val initial = input(target)
    val t = expect(
      Biff12.foldFrames(target, initial, Vector.empty[Biff12.Record])((rs, r) => Right(rs :+ r))
    )
    val columnEnd = t.find(_.kind == 348).getOrElse(fail("missing end"))
    val extension = Biff12Out.encode { p =>
      p.record(35, Biff12Out.encode(_.int(17))); p.record(1111, Array[Byte](2, 4, 6)); p.record(36)
    }
    val raw =
      initial.take(columnEnd.frameOffset) ++ extension ++ initial.drop(columnEnd.frameOffset)
    val parts = input.updated(target, raw)
    val before = snapshot(parts)
    val changed = table.copy(
      name = "Revenues2027",
      displayName = "Revenues2027",
      columns = table.columns.updated(0, table.columns(0).copy(name = "Longer header")),
      style = TableStyle.Dark(11)
    )
    val after = before.removeTable("SalesTable").withTable(changed)
    val updated = expect(plan(parts, before, after))
    assertEquals(updated.parts.keySet, Set(target))
    assertEquals(updated.sheet.toVector, parts(path).toVector)
    assertEquals(
      expect(XlsbTableReader.read(target, updated.parts(target), (_, _) => Right(None))).id,
      1L
    )
    assertEquals(snapshot(applyPlan(parts, updated)).tables.values.toVector, Vector(changed))
    assert(updated.parts(target).toVector.containsSlice(extension.toVector))
    val blocked = plan(
      parts,
      before,
      before.removeTable("SalesTable"),
      (_, _) => Left(XLError.InvalidWorkbook("referenced by a pivot"))
    )
    assert(blocked.isLeft)
  }

  test(
    "add and remove an image, table and chart with collision-free paths and valid relationships"
  ) {
    val input = zip(expect(XlsbWriter.writeToBytes(Workbook(blank))))
    val source = input
      .updated("xl/tables/table1.bin", Array[Byte](70))
      .updated("xl/charts/chart1.xml", Array[Byte](71))
    val chart =
      expect(
        Chart.bar(
          Vector(Series(DataRef(blank.name, CellRange(ARef.from0(2, 1), ARef.from0(2, 3)))))
        )
      )
    val imgFile = zip(Files.readAllBytes(TestFixtures.copyToTemp("image.xlsx")))
    val png = imgFile
      .collectFirst { case (n, b) if n.startsWith("xl/media/") => b }
      .getOrElse(fail("missing fixture image"))
    val pic: Drawing.Picture = Drawing.Picture(
      DrawingAnchor.over(rect),
      ImageData(ArraySeq.unsafeWrapArray(png), ImageFormat.Png),
      "logo",
      "alt"
    )
    val table = TableSpec(
      "Accounts",
      "Accounts",
      rect,
      Vector(TableColumn(1, "Name"), TableColumn(2, "Value"))
    )
    val authored = blank
      .copy(drawings = Vector(Drawing.ChartFrame(DrawingAnchor.over(rect), chart, "Revenue"), pic))
      .withTable(table)
    val update = expect(plan(source, blank, authored))
    val parts = applyPlan(source, update)
    assertEquals(update.overrides("/xl/tables/table2.bin"), "application/vnd.ms-excel.table")
    assertEquals(update.overrides("/xl/charts/chart2.xml"), XmlUtil.ctChart)
    assertEquals(update.defaults("png"), "image/png")
    val read = snapshot(parts)
    assertEquals(read.charts.size, 1)
    assert(read.drawings.exists {
      case p: Drawing.Picture => p.image.sha256 == pic.image.sha256; case _ => false
    })
    assertEquals(read.tables("Accounts"), table)
    val remove = expect(plan(parts, read, read.copy(tables = Map.empty, drawings = Vector.empty)))
    assert(remove.removed.contains("xl/tables/table2.bin"))
    assert(remove.removed.contains("xl/charts/chart2.xml"))
    assert(remove.removed.exists(_.startsWith("xl/media/")))
    assertEquals(snapshot(applyPlan(parts, remove)).drawings, Vector.empty)
    assertEquals(parts("xl/charts/chart1.xml").toVector, Vector(71.toByte))
  }

  test(
    "modify a decorated chart title and series without normalizing the source axes and drawing markup"
  ) {
    val donor = zip(Files.readAllBytes(TestFixtures.copyToTemp("chart-bar.xlsx")))
    val cp = "xl/charts/chart1.xml"
    val dp = "xl/drawings/drawing1.xml"
    val dr = XlsbObjectParts.relsPath(dp)
    val sr = XlsbObjectParts.relsPath(path)
    val rels = Relationships(Seq(Relationship("rId38", XmlUtil.relTypeDrawing, "/" + dp)))
    def decorated(bytes: Array[Byte])(edit: scala.xml.Elem => scala.xml.Elem) = {
      def visit(e: scala.xml.Elem): scala.xml.Elem = edit(e.copy(child = e.child.map {
        case c: scala.xml.Elem => visit(c); case a => a
      }))
      XlsbObjectParts.xmlBytes(
        visit(expect(XmlSecurity.parseSafe(new String(bytes, StandardCharsets.UTF_8), "fixture")))
      )
    }
    val decoration =
      <c:spPr xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:solidFill><a:srgbClr val="77DD88"/></a:solidFill></c:spPr>
    val raw = decorated(donor(cp))(e =>
      if e.label == "plotArea" then e.copy(child = e.child :+ decoration) else e
    )
    val sh = Biff12Out.encode { p =>
      p.record(129); p.record(145); p.record(146);
      p.record(550, Biff12Out.encode(_.wideString("rId38"))); p.record(130)
    }
    val parts = Map(
      cp -> raw,
      dp -> donor(dp),
      dr -> donor(dr),
      sr -> XlsbObjectParts.xmlBytes(rels.toXml),
      path -> sh
    )
    val initial = snapshot(parts)
    val frame = initial.charts.headOption.getOrElse(fail("styled chart should be recognized"))
    val old = frame.chart
    val lengthened = old.series.updated(
      0,
      old
        .series(0)
        .copy(values = DataRef(blank.name, CellRange(ARef.from0(1, 1), ARef.from0(1, 4))))
    )
    val chart = old.copy(title = Some("Updated revenue"), series = lengthened)
    val edited = initial.copy(drawings = Vector(frame.copy(chart = chart)))
    val update = expect(plan(parts, initial, edited))
    assertEquals(update.parts.keySet, Set(cp))
    val xml = new String(update.parts(cp), StandardCharsets.UTF_8)
    assert(xml.contains("77DD88"))
    val result =
      snapshot(applyPlan(parts, update)).charts.headOption.getOrElse(fail("edited chart missing"))
    assertEquals(result.chart.title, Some("Updated revenue"))
    assertEquals(result.chart.series(0).values, lengthened(0).values)
    assertEquals(result.anchor, frame.anchor)
    val shared = parts
      .updated("xl/drawings/another.xml", donor(dp))
      .updated("xl/drawings/_rels/another.xml.rels", donor(dr))
    val fork = expect(plan(shared, initial, edited))
    assert(!fork.parts.contains(cp))
    assert(!fork.removed(cp))
    assert(fork.parts.contains("xl/charts/chart2.xml"))
    assertEquals(snapshot(applyPlan(shared, fork)).charts(0).chart.title, Some("Updated revenue"))
  }
