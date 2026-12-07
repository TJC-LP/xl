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

  test(
    "Office 2013 table slicer registrations coexist with Office 2010 PivotTable registrations and keep their namespaces"
  ) {
    val path = "refs"
    for book <- Vector(true, false) do
      val empty = Biff12Out.encode { o =>
        o.record(if book then 131 else 129); o.record(if book then 132 else 130)
      }
      val pivot = ok(XlsbSlicerRefs.withBinary(path, empty, book, Vector("rId5")))
      val both = ok(XlsbSlicerRefs.withBinary(path, pivot, book, Vector("rId7"), table = true))
      val expected = Vector(XlsbSlicerRefs.Ref("rId5", false), XlsbSlicerRefs.Ref("rId7", true))
      assertEquals(ok(XlsbSlicerRefs.refsBinary(path, both, book)), expected)
      val all = ok(Biff12.foldFrames(path, both, Vector.empty[(Int, Int)]) { (a, r) =>
        Right(a :+ (r.kind -> (if r.kind == 35 then ok(r.int(0)) else 0)))
      })
      assertEquals(all.collect { case (35, v) => v }, Vector(0x0e02, 0x0f03))
      assertEquals(
        all.filterNot(v => Set(35, 36)(v._1)).map(_._1),
        if book then Vector(131, 1070, 1072, 1073, 1071, 2075, 2076, 132)
        else Vector(129, 1079, 1081, 1082, 1080, 1079, 1081, 1082, 1080, 130)
      )
      val root =
        if book then
          <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>
        else <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>
      val ext = XlsbSlicerRefs.withXml(
        XlsbSlicerRefs.withXml(root, book, Vector("rId5")),
        book,
        Vector("rId7"),
        table = true
      )
      assertEquals(ok(XlsbSlicerRefs.refsXml(path, ext, book)), expected)
      val children = (ext \ "extLst" \ "ext").flatMap(_.child.collect { case e: scala.xml.Elem =>
        e
      })
      assertEquals(
        children.map(_.namespace).toVector,
        Vector(
          XlsbSlicers.ns,
          if book then "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
          else XlsbSlicers.ns
        )
      )
      assert(XlsbSlicerRefs.withBinary(path, both, book, Vector("rId8"), table = true).isLeft)
      assert(XlsbSlicerRefs.withBinary(path, pivot, book, Vector("rId5"), table = true).isLeft)
  }

  test("slicer registrations precede the final worksheet revision UID and workbook data model") {
    val uid = ok(XlsbStyleUids.prefixValue(Some("{00000001-0000-0000-0000-000000000001}")))
    val original = Biff12Out.encode(o => { o.record(129); o.bytes(uid); o.record(130) })
    val sheet =
      ok(XlsbSlicerRefs.withBinary("sheet", original, false, Vector("rId5"), table = true))
    def ids(b: Array[Byte]) =
      ok(Biff12.foldFrames("parent", b, Vector.empty[Int])((xs, r) => Right(xs :+ r.kind)))
    assert(ids(sheet).indexOf(1079) < ids(sheet).indexOf(37))
    val withModel = Biff12Out.encode(o => {
      o.record(131); o.record(2121); o.record(2122); o.record(132)
    })
    val book = ok(XlsbSlicerRefs.withBinary("book", withModel, true, Vector("rId8"), table = true))
    assert(ids(book).indexOf(2075) < ids(book).indexOf(2121))
  }
