package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import com.tjclp.xl.cells.ArrayMode

class XlsbExtensionIdentitySpec extends FunSuite:
  private def target(product: Int) = Biff12Out.encode { o =>
    o.short(0x0e02); o.short(product)
  }
  private def ac(products: Int*) = Biff12Out.encode { o =>
    o.short(products.size); products.foreach(p => o.bytes(target(p | 0x8000)))
  }

  test("vendors can reuse an Excel workbook record ID without changing Excel settings") {
    val bytes = Biff12Out.encode { o =>
      o.record(131)
      o.record(35, target(1)); o.record(2091, Array[Byte](1)); o.record(5097, Array[Byte](99));
      o.record(36)
      o.record(35, target(0)); o.record(2091, Array[Byte](0)); o.record(36)
      o.record(132)
    }
    assertEquals(
      XlsbBookExtensions.fromBinary("book.bin", bytes),
      Right(XlsbBookExtensions.Values(chartTracking = Some(false)))
    )
  }

  test(
    "only AC selectors for Excel carry a font marker; remove the marker without discarding its vendor sibling"
  ) {
    val vendor = Biff12Out.encode { o => o.record(37, ac(1)); o.record(1025); o.record(38) }
    assertEquals(XlsbFontMetrics.knownBinary("styles", vendor), Right(false))
    val source = Biff12Out.encode { o =>
      o.bytes(vendor); o.record(37, ac(1, 0)); o.record(1025); o.record(2222, Array[Byte](9));
      o.record(38)
    }
    val expected = Biff12Out.encode { o =>
      o.bytes(vendor); o.record(37, ac(1, 0)); o.record(2222, Array[Byte](9)); o.record(38)
    }
    assertEquals(XlsbFontMetrics.knownBinary("styles", source), Right(true))
    assertEquals(
      XlsbFontMetrics.clearKnown("styles", source).map(_.toVector),
      Right(expected.toVector)
    )
  }

  test("a vendor's future record cannot manufacture a dynamic array") {
    val b = Biff12Out.encode { out =>
      Biff12
        .foldFrames("meta", XlsbDynamicMetadata.part, ()) { (_, r) =>
          out.record(r.kind, if r.kind == 35 then target(1) else r.payloadBytes)
          Right(())
        }
        .fold(e => fail(e.message), identity)
    }
    assertEquals(XlsbDynamicMetadata.read("meta", b), Right(Map.empty[Int, ArrayMode.Dynamic]))
  }

  test("a vendor's alternate-content GUID cannot be assigned to the next note") {
    val b = Biff12Out.encode { out =>
      out.record(37, ac(1)); out.record(3072, new Array[Byte](16)); out.record(38); out.record(635)
    }
    assertEquals(XlsbStyleUids.read("notes", b, 635).map(_.size), Right(0))
  }

  test("dynamic metadata keeps its Excel producer and remains readable from earlier XL writers") {
    val original = XlsbDynamicMetadata.part
    val ids = Biff12.foldFrames("meta", original, Vector.empty[Vector[Byte]]) { (s, r) =>
      Right(if r.kind == 35 then s :+ r.payloadBytes.toVector else s)
    }
    assertEquals(ids, Right(Vector(Vector[Byte](2, 0, 2, 0))))
    val legacy = Biff12Out.encode { out =>
      Biff12
        .foldFrames("meta", original, ()) { (_, r) =>
          out.record(r.kind, if r.kind == 35 then Array[Byte](2, 2, 0, 0) else r.payloadBytes);
          Right(())
        }
        .fold(e => fail(e.message), identity)
    }
    assertEquals(
      XlsbDynamicMetadata.read("legacy", legacy),
      XlsbDynamicMetadata.read("original", original)
    )
  }
