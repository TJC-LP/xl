package com.tjclp.xl.ooxml.xlsb

import java.nio.charset.StandardCharsets.UTF_8
import java.util.zip.ZipFile
import scala.util.Using
import munit.FunSuite
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.TestFixtures

class XlsbSlicersSpec extends FunSuite:
  private def ok[A](x: XLResult[A]) = x.fold(e => fail(e.message), identity)
  private def part(ext: String, key: String) =
    Using.resource(new ZipFile(TestFixtures.copyToTemp("slicer-interop/Revenue." + ext).toFile)) {
      z =>
        Using.resource(z.getInputStream(z.getEntry(key)))(_.readAllBytes())
    }
  test(
    "independent native and XML slicer parts agree on the selected item indices, bound pivot and view layout"
  ) {
    val cache = "xl/slicerCaches/slicerCache1"; val view = "xl/slicers/slicer1"
    val raw = part("xlsb", cache + ".bin")
    val c = ok(XlsbSlicers.cacheFromBinary(cache, raw)) match
      case c: XlsbSlicers.Cache => c
      case _ => fail("expected pivot slicer cache")
    assertEquals(
      c,
      ok(
        XlsbSlicers.cacheFromXml(
          cache,
          scala.xml.XML.loadString(new String(part("xlsx", cache + ".xml"), UTF_8))
        )
      )
    )
    assertEquals(c.name, "Slicer_Region"); assertEquals(c.field, "Region")
    assertEquals(c.pivots, Vector(XlsbSlicers.Pivot(1, "RegionalSales")))
    assertEquals(
      c.items.map(v => v.index -> v.selected),
      Vector(0L -> true, 2L -> false, 3L -> true, 1L -> true)
    )
    val b = ok(XlsbSlicers.cacheBinary(cache, c)); assert(b.sameElements(raw))
    val native = part("xlsb", view + ".bin");
    val views = ok(XlsbSlicers.viewsFromBinary(view, native))
    assertEquals(
      views,
      ok(
        XlsbSlicers.viewsFromXml(
          view,
          scala.xml.XML.loadString(new String(part("xlsx", view + ".xml"), UTF_8))
        )
      )
    )
    val v = views.head;
    assertEquals(
      (v.name, v.cache, v.caption, v.columns, v.rowHeight),
      ("RegionSelector", "Slicer_Region", Some("Revenue regions"), 2, 228600L)
    )
    val vw = ok(XlsbSlicers.viewsBinary(view, views)); assert(vw.sameElements(native))
  }
  test("slicer cache and view reject duplicate identities and invalid selection mappings") {
    val c = XlsbSlicers.Cache(
      "C",
      "Region",
      Vector.empty,
      5,
      true,
      true,
      true,
      1,
      Vector(XlsbSlicers.Item(0, true, false), XlsbSlicers.Item(0, false, false)),
      None
    )
    assert(XlsbSlicers.cacheBinary("cache", c).isLeft)
    val v = XlsbSlicers.View("Region", "C", None, 0, 1, 0, 100, None, true, false, None)
    assert(XlsbSlicers.viewsBinary("views", Vector(v, v.copy(name = "REGION"))).isLeft)
  }
