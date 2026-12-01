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
