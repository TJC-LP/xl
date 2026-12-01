package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import com.tjclp.xl.cells.ArrayMode

class XlsbDynamicMetadataSpec extends FunSuite:
  test("the authored XLDAPR block is resolved using the one-based cell index") {
    assertEquals(
      XlsbDynamicMetadata.read("metadata", XlsbDynamicMetadata.part),
      Right(Map[Int, ArrayMode.Dynamic](1 -> ArrayMode.Dynamic()))
    )
  }

  test("value-only blocks and unrelated future metadata do not classify cells") {
    val copy = XlsbDynamicMetadata.part
    val framed = Biff12.foldFrames("metadata", copy, ()) { (_, r) =>
      if r.kind == 337 then copy(r.payloadOffset + 4) = 0
      Right(())
    }
    assert(framed.isRight)
    assertEquals(
      XlsbDynamicMetadata.read("metadata", copy),
      Right(Map.empty[Int, ArrayMode.Dynamic])
    )
  }
