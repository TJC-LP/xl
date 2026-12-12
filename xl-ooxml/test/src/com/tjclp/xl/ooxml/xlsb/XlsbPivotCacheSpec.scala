package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import com.tjclp.xl.error.XLResult

class XlsbPivotCacheSpec extends FunSuite:
  private def ok[A](result: XLResult[A]) = result.fold(e => fail(e.message), identity)

  test(
    "worksheet source, revision UID, cache metadata and mixed dictionary values survive both encodings"
  ) {
    val src =
      <pivotCacheDefinition xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xr:uid="{E13F4137-0A37-4768-81DF-25F5816D9CF2}" r:id="records" refreshedBy="Workbook owner" recordCount="2" refreshOnLoad="1" createdVersion="8"><cacheSource type="worksheet"><worksheetSource sheet="Data" ref="A1:B3"/></cacheSource><cacheFields count="2"><cacheField name="Division"><sharedItems count="3" containsBlank="1"><s v="Europe"/><s v="Americas" u="1"/><m/></sharedItems></cacheField><cacheField name="Revenue" numFmtId="7"><sharedItems containsString="0" containsSemiMixedTypes="0" containsNumber="1" minValue="-1.25" maxValue="12.5"/></cacheField></cacheFields></pivotCacheDefinition>
    val bytes = ok(XlsbPivotCacheDefinition.binary("cache", src))
    val xml = ok(XlsbPivotCacheDefinition.fromBinary("cache", bytes))
    assertEquals((xml \\ "worksheetSource").head \@ "ref", "A1:B3")
    assertEquals((xml \\ "s")(1) \@ "u", "1")
    assertEquals((xml \\ "cacheField")(1) \@ "numFmtId", "7")
    val encodedAgain = ok(XlsbPivotCacheDefinition.binary("cache", xml))
    assert(bytes.sameElements(encodedAgain))
    val fields = XlsbPivotCacheRecords.fieldTypes(xml)
    assertEquals(fields.map(_.kind), Vector(26, 21))
    val compact = Biff12Out.encode { o =>
      o.record(193, Biff12Out.encode(_.int(2)));
      Vector((0, 12.5), (1, -1.25)).foreach((i, n) =>
        o.record(33, Biff12Out.encode(p => { p.int(i); p.double(n) }))
      );
      o.record(194)
    }
    val rows = ok(XlsbPivotCacheRecords.fromBinary("rows", compact, fields))
    assertEquals((rows \\ "n").map(_ \@ "v").toVector, Vector("12.5", "-1.25"))
    assertEquals(
      ok(
        XlsbPivotCacheRecords
          .fromBinary("rows", ok(XlsbPivotCacheRecords.binary("rows", rows, fields)), fields)
      ),
      rows
    )
  }

  test(
    "typed record rows keep Boolean, error, blank, string and leap-day timestamp; invalid indices and counts fail"
  ) {
    val src =
      <pivotCacheRecords count="1"><r><b v="1"/><e v="#DIV/0!"/><m/><s v="FY26"/><d v="2024-02-29T01:02:03"/></r></pivotCacheRecords>
    val fields = Vector.fill(5)(XlsbPivotCacheRecords.Field(24))
    val bytes = ok(XlsbPivotCacheRecords.binary("rows", src, fields))
    def values(e: scala.xml.Elem) = (e \ "r")
      .flatMap(_.child.collect { case t: scala.xml.Elem => t.label -> (t \@ "v") })
      .toVector
    assertEquals(values(ok(XlsbPivotCacheRecords.fromBinary("rows", bytes, fields))), values(src))
    val wrong = <pivotCacheRecords count="2"><r><x v="5"/></r></pivotCacheRecords>
    assert(
      XlsbPivotCacheRecords.binary("rows", wrong, Vector(XlsbPivotCacheRecords.Field(26, 2))).isLeft
    )
  }

  test("calculated pivot fields refer to source and other calculated fields by cache-local index") {
    val src =
      <pivotCacheDefinition><cacheSource type="worksheet"><worksheetSource name="Ledger"/></cacheSource><cacheFields><cacheField name="Cost"/><cacheField name="Sales FY"/><cacheField name="Margin" databaseField="0" formula="'Sales FY'-Cost"/><cacheField name="Total" databaseField="0" formula="SUM(Margin,'Sales FY')"/></cacheFields></pivotCacheDefinition>
    val result = ok(
      XlsbPivotCacheDefinition.fromBinary(
        "cache",
        ok(XlsbPivotCacheDefinition.binary("cache", src))
      )
    )
    assertEquals(
      (result \\ "cacheField").flatMap(_.attribute("formula").map(_.text)).toVector,
      Vector("'Sales FY'-'Cost'", "SUM('Margin','Sales FY')")
    )
  }

  test(
    "Excel 16 default pivot layout uses three independent Boolean bytes and accepts the published packed layout"
  ) {
    val uri = "{747A6164-185A-40DC-8AA5-F01512510D54}"
    val xml =
      <pivotTableDefinition name="Report" cacheId="7" dataCaption="Totals"><location ref="B2:C5" firstHeaderRow="0" firstDataRow="1" firstDataCol="1"/><extLst><ext uri={
        uri
      }><xpdl:pivotTableDefinition16 xmlns:xpdl="http://schemas.microsoft.com/office/spreadsheetml/2016/pivotdefaultlayout" EnabledSubtotalsDefault="0" SubtotalsOnTopDefault="1" InsertBlankRowDefault="1"/></ext></extLst></pivotTableDefinition>
    val (bytes, notes) = ok(XlsbPivotTable.binary("pivot", xml))
    assertEquals(notes, Vector.empty)
    val frames =
      ok(Biff12.foldFrames("pivot", bytes, Vector.empty[Biff12.Record])((v, r) => Right(v :+ r)))
    val start = frames.find(_.kind == 5000).getOrElse(fail("missing Excel layout"))
    assertEquals(start.payloadBytes.toVector, Vector[Byte](0, 1, 1))
    def settings(b: Array[Byte]) = {
      val (root, losses) = ok(XlsbPivotTable.fromBinary("pivot", b));
      assertEquals(losses, Vector.empty)
      (root \\ "pivotTableDefinition16").head.attributes.asAttrMap
    }
    val end = frames.find(_.kind == 5001).getOrElse(fail("missing layout end"))
    val packed = Biff12Out.encode { out =>
      out.record(1064, Biff12Out.encode(c => { c.int(0); c.byte(6) })); out.record(1065)
    }
    assertEquals(
      settings(bytes),
      settings(bytes.take(start.frameOffset) ++ packed ++ bytes.drop(end.endOffset))
    )
    val bad = bytes.clone(); bad(start.payloadOffset) = 2
    assert(XlsbPivotTable.fromBinary("pivot", bad).isLeft)
  }

  test("pivot cache date bounds include XML seconds and use the workbook date system") {
    val src =
      <pivotCacheDefinition saveData="0"><cacheSource type="worksheet"><worksheetSource name="D"/></cacheSource><cacheFields><cacheField name="Day"><sharedItems containsDate="1" containsNonDate="0" containsString="0" containsSemiMixedTypes="0" minDate="1904-01-02T00:00:00" maxDate="1904-01-02T12:00:00"/></cacheField></cacheFields></pivotCacheDefinition>
    val bytes = ok(XlsbPivotCacheDefinition.binary("cache", src, true))
    val bounds = ok(
      Biff12.foldFrames("cache", bytes, Vector.empty[Double])((a, r) =>
        if r.kind == 189 then for lo <- r.double(6); hi <- r.double(14) yield Vector(lo, hi)
        else Right(a)
      )
    )
    assertEquals(bounds, Vector(1.0, 1.5))
    val shared =
      (ok(XlsbPivotCacheDefinition.fromBinary("cache", bytes, true)) \\ "sharedItems").head
    assertEquals(shared \@ "minDate", "1904-01-02T00:00:00");
    assertEquals(shared \@ "maxDate", "1904-01-02T12:00:00")
  }

  test(
    "LibreOffice groupwithcalcfields retains the parent/base links, all 18 source-item mappings and both group labels"
  ) {
    import java.util.zip.ZipFile
    import java.nio.charset.StandardCharsets.UTF_8
    import scala.util.Using
    import com.tjclp.xl.ooxml.TestFixtures
    val source = TestFixtures.copyToTemp("xlsb-interoperability/groupwithcalcfields.xlsx")
    val name = "xl/pivotCache/pivotCacheDefinition1.xml"
    val original = Using.resource(new ZipFile(source.toFile)) { zip =>
      Using.resource(zip.getInputStream(zip.getEntry(name)))(in =>
        scala.xml.XML.loadString(new String(in.readAllBytes(), UTF_8))
      )
    }
    val bytes = ok(XlsbPivotCacheDefinition.binary(name, original))
    val restored = ok(XlsbPivotCacheDefinition.fromBinary("cache.bin", bytes))
    def links(root: scala.xml.Elem) = (root \\ "fieldGroup").map { g =>
      (
        (g \@ "par", g \@ "base"),
        (g \ "discretePr" \ "x").map(_ \@ "v").toVector,
        (g \ "groupItems" \ "s").map(_ \@ "v").toVector
      )
    }.toVector
    assertEquals(links(restored), links(original))
    assertEquals(links(restored).flatMap(_._2).size, 18)
    assertEquals(links(restored).flatMap(_._3), Vector("Group1", "Group2"))
    assert((restored \\ "cacheField").exists(n => n.attribute("formula").isDefined))
  }

  test("day grouping bounds use workbook epoch, and bad child indices and parent cycles fail") {
    val dates =
      <pivotCacheDefinition saveData="0"><cacheSource type="worksheet"><worksheetSource name="DateSource"/></cacheSource><cacheFields><cacheField name="Days"><fieldGroup base="0"><rangePr groupBy="days" autoStart="0" autoEnd="0" startDate="1904-01-02T00:00:00" endDate="1904-02-01T00:00:00" groupInterval="7"/><groupItems count="1"><s v="Week"/></groupItems></fieldGroup></cacheField></cacheFields></pivotCacheDefinition>
    val b = ok(XlsbPivotCacheDefinition.binary("cache", dates, true))
    val positions = ok(
      Biff12.foldFrames("cache", b, Vector.empty[Double])((a, r) =>
        if r.kind == 223 then
          for lo <- r.double(2); hi <- r.double(10); inc <- r.double(18) yield Vector(lo, hi, inc)
        else Right(a)
      )
    )
    assertEquals(positions, Vector(1.0, 31.0, 7.0))
    val xml = ok(XlsbPivotCacheDefinition.fromBinary("cache", b, true))
    assertEquals((xml \\ "rangePr").head \@ "startDate", "1904-01-02T00:00:00")
    val cyclic =
      scala.xml.XML.loadString(dates.toString.replace("base=\"0\"", "base=\"0\" par=\"0\""))
    assert(XlsbPivotCacheDefinition.binary("cache", cyclic).isLeft)
  }

  test(
    "cube metadata retains optional hierarchy/KPI strings, measure mappings and member property dictionaries"
  ) {
    val src =
      <pivotCacheDefinition saveData="0"><cacheSource type="external" connectionId="7"/><cacheFields><cacheField name="Dimension" hierarchy="0" mappingCount="1"><sharedItems><s v="[A]" c="A" cp="1"><x v="0"/></s></sharedItems><mpMap v="1"/></cacheField><cacheField name="Property"><sharedItems><s v="Value"/></sharedItems></cacheField></cacheFields><cacheHierarchies><cacheHierarchy uniqueName="[Dim]" caption="Dim" count="1" hidden="1" unbalanced="0" memberValueDatatype="12" displayFolder="Sales"><fieldsUsage><fieldUsage x="0"/></fieldsUsage></cacheHierarchy></cacheHierarchies><kpis><kpi uniqueName="[Margin]" caption="Margin" value="[Measures].[Margin]" goal="[Goal]" status="[Status]" measureGroup="Revenue"/></kpis><dimensions><dimension name="Dim" uniqueName="[Dim]" caption="Dim"/></dimensions><measureGroups><measureGroup name="Revenue" caption="Revenue"/></measureGroups><maps><map dimension="0" measureGroup="0"/></maps></pivotCacheDefinition>
    val b = ok(XlsbPivotCacheDefinition.binary("cache", src));
    val xml = ok(XlsbPivotCacheDefinition.fromBinary("cache", b))
    assertEquals((xml \\ "cacheHierarchy").head \@ "unbalanced", "0");
    assertEquals((xml \\ "cacheHierarchy").head \@ "displayFolder", "Sales")
    assertEquals((xml \\ "kpi").head \@ "value", "[Measures].[Margin]")
    assertEquals((xml \\ "kpi").head \@ "goal", "[Goal]");
    assertEquals((xml \\ "s").head \@ "c", "A")
    assertEquals((xml \\ "mpMap").head \@ "v", "1");
    assertEquals((xml \\ "map").head \@ "dimension", "0")
    val missing = scala.xml.XML.loadString(
      src.toString
        .replace("""dimension="0" measureGroup="0"""", """dimension="8" measureGroup="0"""")
    )
    assert(XlsbPivotCacheDefinition.binary("cache", missing).isLeft)
  }

  test(
    "Microsoft OLAP PivotChart retains every one of its 207 formatting areas and 414 member selections"
  ) {
    import scala.util.Using
    import java.util.zip.GZIPInputStream
    import java.nio.charset.StandardCharsets.UTF_8
    val resource = "/fixtures/openxml-sdk/OlapPivotA3-pivotTable1.xml.gz"
    val src = Using.resource(
      new GZIPInputStream(
        Option(getClass.getResourceAsStream(resource))
          .getOrElse(fail("missing pivot chart fixture"))
      )
    ) { stream => scala.xml.XML.loadString(new String(stream.readAllBytes(), UTF_8)) }
    val (wire, notes) = ok(XlsbPivotTable.binary("view.xml", src));
    assertEquals(notes, Vector.empty)
    val (result, losses) = ok(XlsbPivotTable.fromBinary("view.bin", wire));
    assertEquals(losses, Vector.empty)
    def areas(doc: scala.xml.Elem) = (doc \\ "chartFormat").map { f =>
      val area = (f \ "pivotArea").head
      (
        f \@ "chart",
        f \@ "format",
        f \@ "series",
        area \@ "type",
        area \@ "outline",
        area \@ "fieldPosition",
        (area \\ "reference")
          .map(r => (r \@ "field", r \@ "selected", (r \ "x").map(_ \@ "v").toVector))
          .toVector
      )
    }.toVector
    assertEquals(areas(result), areas(src)); assertEquals(areas(src).size, 207)
    val frames =
      ok(Biff12.foldFrames("view", wire, Vector.empty[Int])((k, r) => Right(k :+ r.kind)))
    assertEquals(frames.count(_ == 481), 207); assertEquals(frames.count(_ == 251), 414)
  }

  test("pivot area reference offsets and subtotals occupy the documented PRuleHeaderData bits") {
    val x =
      <pivotTableDefinition name="Sample" cacheId="0" dataCaption="Values"><location ref="A1:C5" firstHeaderRow="0" firstDataRow="1" firstDataCol="1"/><chartFormats><chartFormat chart="1" format="2" series="1"><pivotArea field="2" type="normal" dataOnly="0" labelOnly="1" outline="1" offset="A2:B4" axis="axisRow" fieldPosition="7" collapsedLevelsAreSubtotals="1"><references><reference field="2" sumSubtotal="1"><x v="5"/></reference></references></pivotArea></chartFormat></chartFormats></pivotTableDefinition>
    val (bytes, _) = ok(XlsbPivotTable.binary("view", x));
    val frame = ok(
      Biff12.foldFrames("view", bytes, Vector.empty[Byte])((out, r) =>
        Right(if r.kind == 247 then r.payloadBytes.toVector else out)
      )
    )
    assertEquals(frame.take(8), Vector[Byte](2, 0, 0, 0, 1, 0xe2.toByte, 0x71, 0))
    val (round, _) = ok(XlsbPivotTable.fromBinary("view", bytes));
    assertEquals((round \\ "pivotArea").head \@ "offset", "A2:B4")
    assertEquals((round \\ "reference").head \@ "sumSubtotal", "1")
  }

  test(
    "pivot DXFs append transactionally, preserving destination indices, sparse fill colors and internal borders"
  ) {
    import java.nio.charset.StandardCharsets.UTF_8
    val source =
      <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dxfs><dxf><fill><patternFill patternType="solid"><bgColor rgb="FFFF0000"/></patternFill></fill><border><vertical style="dashed"><color indexed="8"/></vertical></border><alignment textRotation="255"/><protection locked="0"/></dxf><dxf><fill><gradientFill/></fill></dxf></dxfs></styleSheet>
    val existing = <dxf><font><b/></font></dxf>
    val rb = ok(PivotDxfProperties.encode("original", existing))
    val target = Biff12Out.encode { o =>
      o.record(278); o.record(505, Biff12Out.encode(_.int(1))); o.record(507, rb); o.record(506);
      o.record(279)
    }
    val plan = ok(
      PivotDxfTable.open(
        "source.xml",
        source.toString.getBytes(UTF_8),
        "styles.bin",
        target,
        false,
        true,
        Map.empty
      )
    )
    assert(plan.ids(Vector(0, 1)).isLeft); assert(!plan.changed)
    assertEquals(ok(plan.ids(Vector(0))), Map(0 -> 1));
    assertEquals(ok(plan.ids(Vector(0))), Map(0 -> 1))
    val entries = ok(
      Biff12.foldFrames("styles", plan.bytes, Vector.empty[Biff12.Record])((a, r) =>
        Right(if r.kind == 507 then a :+ r else a)
      )
    )
    assertEquals(entries.size, 2); assert(entries(0).payloadBytes.sameElements(rb));
    assertEquals(entries(1).payloadBytes(0).toInt, 1)
    val x = ok(PivotDxfProperties.decode("styles", entries(1)))
    assertEquals((x \\ "bgColor").head \@ "rgb", "FFFF0000"); assert((x \\ "fgColor").isEmpty)
    assertEquals((x \\ "vertical" \ "color").head \@ "indexed", "8");
    assertEquals((x \ "alignment").head \@ "textRotation", "255")
    assertEquals((x \ "protection").head \@ "locked", "0")
  }

  test(
    "the two original LibreOffice label-rotation DXFs survive the sparse binary representation"
  ) {
    import java.util.zip.ZipFile
    import java.nio.charset.StandardCharsets.UTF_8
    import scala.util.Using
    import com.tjclp.xl.ooxml.TestFixtures
    val file =
      TestFixtures.copyToTemp("xlsb-interoperability/tdf122473_PivotTableLabelRotation.xlsx")
    val source = Using.resource(new ZipFile(file.toFile))(z =>
      Using.resource(z.getInputStream(z.getEntry("xl/styles.xml")))(_.readAllBytes())
    )
    val target = Biff12Out.encode { o => o.record(278); o.record(279) }
    val plan =
      ok(PivotDxfTable.open("styles.xml", source, "styles.bin", target, false, true, Map.empty))
    assertEquals(ok(plan.ids(Vector(0, 1))), Map(0 -> 0, 1 -> 1))
    val records = ok(
      Biff12.foldFrames("styles", plan.bytes, Vector.empty[Biff12.Record])((rs, r) =>
        Right(if r.kind == 507 then rs :+ r else rs)
      )
    )
    val result = records.map(r =>
      (ok(PivotDxfProperties.decode("styles", r)) \ "alignment").head \@ "textRotation"
    )
    assertEquals(result, Vector("90", "255"))
  }

  test("17-digit double spellings encode as their binary64 value; non-finite numbers still fail") {
    val fields = Vector(XlsbPivotCacheRecords.Field(24), XlsbPivotCacheRecords.Field(24))
    val src =
      <pivotCacheRecords count="1"><r><n v="0.10000000000000001"/><n v="2.2999999999999998"/></r></pivotCacheRecords>
    val back = ok(
      XlsbPivotCacheRecords
        .fromBinary("rows", ok(XlsbPivotCacheRecords.binary("rows", src, fields)), fields)
    )
    assertEquals((back \\ "n").map(_ \@ "v").toVector, Vector("0.1", "2.3"))
    val shared =
      <pivotCacheDefinition xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="records" recordCount="1"><cacheSource type="worksheet"><worksheetSource sheet="Data" ref="A1:A2"/></cacheSource><cacheFields count="1"><cacheField name="Rate"><sharedItems count="1"><n v="0.10000000000000001"/></sharedItems></cacheField></cacheFields></pivotCacheDefinition>
    val defn = ok(
      XlsbPivotCacheDefinition
        .fromBinary("cache", ok(XlsbPivotCacheDefinition.binary("cache", shared)))
    )
    assertEquals((defn \\ "n").map(_ \@ "v").toVector, Vector("0.1"))
    Vector("1e400", "NaN", "Infinity", "0x1p3").foreach { bad =>
      val e = <pivotCacheRecords count="1"><r><n v={bad}/></r></pivotCacheRecords>
      assert(XlsbPivotCacheRecords.binary("rows", e, fields.take(1)).isLeft, bad)
    }
  }

  test("value-sort scope and repeated labels survive conversion on their owning pivot field") {
    val xml =
      <pivotTableDefinition name="Report" cacheId="0" dataCaption="Values">
        <location ref="A1:B5" firstHeaderRow="0" firstDataRow="1" firstDataCol="1"/>
        <pivotFields count="1"><pivotField axis="axisRow" sortType="descending">
          <autoSortScope><pivotArea dataOnly="0" outline="0"><references count="1">
            <reference field="4294967294" selected="0"><x v="0"/></reference>
          </references></pivotArea></autoSortScope>
          <extLst><ext uri="{2946ED86-A175-432a-8AC1-64E0C546D7DE}">
            <x14:pivotField xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" fillDownLabels="1"/>
          </ext></extLst>
        </pivotField></pivotFields>
      </pivotTableDefinition>
    val (bytes, losses) = ok(XlsbPivotTable.binary("view", xml))
    assertEquals(losses, Vector.empty)
    val (round, notes) = ok(XlsbPivotTable.fromBinary("view", bytes))
    assertEquals(notes, Vector.empty)
    val field = (round \ "pivotFields" \ "pivotField").head
    assertEquals(field \@ "sortType", "descending")
    assertEquals((field \\ "reference").head \@ "field", "4294967294")
    assertEquals((field \ "extLst" \ "ext" \ "pivotField").head \@ "fillDownLabels", "1")
  }
