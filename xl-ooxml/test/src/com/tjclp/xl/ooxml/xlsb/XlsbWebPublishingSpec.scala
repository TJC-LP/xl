package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite

class XlsbWebPublishingSpec extends FunSuite:
  test("workbook web preferences retain all flags, screen enum, pixel resolution and code page") {
    val xml =
      <webPublishing css="0" thicket="1" longFileNames="0" vml="1" allowPng="1" dpi="240" targetScreenSize="1152x882" characterSet="UTF-8"/>
    val settings = XlsbWebPublishing.fromXml(xml).getOrElse(fail("unrepresented settings"))
    val book = Biff12Out.encode { out =>
      out.record(131); out.record(143); out.record(144); out.record(157); out.record(155);
      out.record(132)
    }
    val values = XlsbBookExtensions.Values(web = Some(settings), chartTracking = Some(true))
    val bytes =
      XlsbBookExtensions.toBinary("book", book, values).fold(e => fail(e.message), identity)
    assertEquals(XlsbBookExtensions.fromBinary("book", bytes), Right(values))
    val frame = Biff12
      .foldFrames("book", bytes, Vector.empty[(Int, Vector[Byte])]) { (acc, r) =>
        Right(acc :+ (r.kind -> r.payloadBytes.toVector))
      }
      .fold(e => fail(e.message), identity)
    assertEquals(frame.map(_._1), Vector(131, 143, 144, 157, 553, 155, 35, 2091, 36, 132))
    assertEquals(
      frame.find(_._1 == 553).map(_._2),
      Some(Vector(0x32, 0, 5, 240, 0, 0, 0, 0xe9, 0xfd, 0, 0).map(_.toByte))
    )
    val root = XlsbBookExtensions.toXml(<workbook><sheets/><fileRecoveryPr/></workbook>, values)
    assertEquals(
      root.child.collect { case e: scala.xml.Elem => e.label }.toList,
      List("sheets", "webPublishing", "fileRecoveryPr", "extLst")
    )
    assertEquals(XlsbBookExtensions.fromXml(root), Right(values))
  }

  test("unrepresentable publishing settings appear in the conversion loss inventory") {
    val unknown = <webPublishing characterSet="vendor-character-set"/>
    val conflict = <webPublishing characterSet="utf-8" codePage="1252"/>
    assert(!XlsbBookExtensions.recognizedXml(unknown))
    assert(!XlsbBookExtensions.recognizedXml(conflict))
    assert(!XlsbBookExtensions.recognizedXml(<webPublishing dpi="481"/>))
    assert(!XlsbBookExtensions.recognizedXml(<webPublishing><vendor/></webPublishing>))
  }
