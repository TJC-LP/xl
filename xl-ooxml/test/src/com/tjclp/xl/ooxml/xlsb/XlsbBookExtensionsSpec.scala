package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import com.tjclp.xl.ooxml.XmlSecurity

class XlsbBookExtensionsSpec extends FunSuite:
  test("workbook path and chart tracking survive both XML and length-framed binary encodings") {
    val values = XlsbBookExtensions.Values(Some("C:\\invented\\forecast & plan\\"), Some(true))
    val skeleton = Biff12Out.encode { p =>
      p.record(131); p.record(143); p.record(144); p.record(132)
    }
    val bin =
      XlsbBookExtensions.toBinary("book.bin", skeleton, values).fold(e => fail(e.message), identity)
    assertEquals(XlsbBookExtensions.fromBinary("book.bin", bin), Right(values))
    val root =
      <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets/></workbook>
    val emitted = XlsbBookExtensions.toXml(root, values).toString
    val xml = XmlSecurity.parseSafe(emitted, "workbook.xml").fold(e => fail(e.message), identity)
    assertEquals(XlsbBookExtensions.fromXml(xml), Right(values))
    assertEquals(
      xml.child.collect { case e: scala.xml.Elem => e.label }.toList,
      List("AlternateContent", "sheets", "extLst")
    )
  }

  test("preserving one chart tracking extension does not account for an unknown sibling") {
    val root = <workbook><extLst><ext uri="other"><other/></ext></extLst></workbook>
    val withKnown =
      XlsbBookExtensions.toXml(root, XlsbBookExtensions.Values(chartTracking = Some(false)))
    val list = withKnown.child
      .collectFirst { case e: scala.xml.Elem if e.label == "extLst" => e }
      .getOrElse(fail("missing list"))
    assert(!XlsbBookExtensions.recognizedXml(list))
    assertEquals(
      XlsbBookExtensions.fromXml(withKnown),
      Right(XlsbBookExtensions.Values(chartTracking = Some(false)))
    )
  }
