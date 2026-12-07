package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import com.tjclp.xl.cells.ArrayMode

class XlsbMetadataAppendSpec extends FunSuite:
  test("append a dynamic future block and cell directory without disturbing the old one") {
    val old = Biff12Out.encode { o =>
      Biff12.foldFrames("meta", XlsbDynamicMetadata.part, ()) { (_, r) =>
        o.record(r.kind, if r.kind == 4097 then Array[Byte](0, 0) else r.payloadBytes); Right(())
      }
    }
    val (updated, idx) =
      XlsbMetadataAppend.dynamic("meta", old).fold(e => fail(e.message), identity)
    assertEquals(idx, 2)
    assertEquals(
      XlsbDynamicMetadata.read("meta", updated),
      Right(Map[Int, ArrayMode.Dynamic](2 -> ArrayMode.Dynamic()))
    )
    val (same, again) =
      XlsbMetadataAppend.dynamic("meta", updated).fold(e => fail(e.message), identity)
    assertEquals(again, 2); assert(same eq updated)
  }
  test("create missing directory sections inside an empty metadata envelope in spec order") {
    val b = Biff12Out.encode(p => { p.record(332); p.record(333) })
    val (out, i) = XlsbMetadataAppend.dynamic("meta", b).fold(e => fail(e.message), identity)
    assertEquals(i, 1); assert(out.sameElements(XlsbDynamicMetadata.part))
  }
