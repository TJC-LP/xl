package com.tjclp.xl.io

import java.io.ByteArrayInputStream
import munit.FunSuite
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.{Biff12Out, XlsbExternalNames}

class XlsbExternalHeaderSpec extends FunSuite:
  test(
    "archive-only name discovery stops before external cached rows and preserves omitted-body name slots"
  ) {
    val prefix = Biff12Out.encode { p =>
      p.record(360, Biff12Out.encode(q => { q.short(0); q.wideString("external"); q.int(-1) }))
      p.record(359, Biff12Out.encode(q => { q.int(2); q.wideString("S"); q.wideString("Local") }))
      p.record(577, Biff12Out.encode(_.wideString("Unavailable")))
      p.record(586, Biff12Out.encode(q => { q.short(0); q.int(2); q.byte(0) })); p.record(587)
      p.record(577, Biff12Out.encode(_.wideString("Value")))
      p.record(585, Biff12Out.encode(q => { q.int(2); q.byte(0x1c); q.byte(0x17) }))
      p.record(586, Biff12Out.encode(q => { q.short(0); q.int(0); q.byte(0) })); p.record(587)
      p.record(363, Biff12Out.encode(q => { q.int(0); q.byte(0) }))
    }
    val bytes = prefix ++ new Array[Byte](1024 * 1024)
    val in = new ByteArrayInputStream(bytes)
    val names =
      XlsbExternalHeader.read("xl/externalLinks/externalLink1.bin", in, ReaderConfig.default)
    assertEquals(
      names,
      Right(
        XlsbExternalNames.Symbols(
          Vector("S", "Local"),
          Vector("Unavailable" -> Some(1), "Value" -> None)
        )
      )
    )
    assert(bytes.length - in.available() <= 16384)
  }
  test("OLE cache records never become workbook external name declarations") {
    val bytes = Biff12Out.encode { p =>
      p.record(
        360,
        Biff12Out.encode(q => { q.short(2); q.wideString("opaque"); q.wideString("topic") })
      )
      p.record(577, Biff12Out.encode(_.wideString("opaque-item"))); p.record(588)
    }
    assertEquals(
      XlsbExternalHeader.read("link", new ByteArrayInputStream(bytes), ReaderConfig.default),
      Right(XlsbExternalNames.Symbols(Vector.empty, Vector.empty))
    )
  }

  test("DDE catalogs retain case-sensitive item slots while skipping the cached values") {
    val bytes = Biff12Out.encode { p =>
      p.record(
        360,
        Biff12Out.encode(q => { q.short(1); q.wideString("MTX"); q.wideString("DATA") })
      )
      for name <- Vector("Spot", "SPOT") do
        p.record(577, Biff12Out.encode(_.wideString(name)))
        p.record(586, Array[Byte](2, 0, 0, 0, 0, 0, 1)); p.record(587)
      p.record(588)
    }
    assertEquals(
      XlsbExternalHeader.read("link", new ByteArrayInputStream(bytes), ReaderConfig.default),
      Right(
        XlsbExternalNames.Symbols(Vector.empty, Vector("Spot" -> None, "SPOT" -> None), dde = true)
      )
    )
  }
