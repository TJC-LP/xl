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

  test("calculation engine feature names survive binary and XML with their original order") {
    val values = XlsbBookExtensions.Values(
      chartTracking = Some(true),
      calcFeatures = Vector("microsoft.com:RD", "microsoft.com:LAMBDA_WF", "vendor:Future<&>")
    )
    val source = Biff12Out.encode { out => out.record(131); out.record(132) }
    val bytes =
      XlsbBookExtensions.toBinary("book.bin", source, values).fold(e => fail(e.message), identity)
    assertEquals(XlsbBookExtensions.fromBinary("book.bin", bytes), Right(values))
    val wire = Biff12.foldFrames("book.bin", bytes, Vector.empty[Int]) { (kinds, rec) =>
      Right(kinds :+ rec.kind)
    }
    assertEquals(wire, Right(Vector(131, 35, 2091, 36, 35, 5095, 5097, 5097, 5097, 5096, 36, 132)))
    val root = XlsbBookExtensions.toXml(<workbook><sheets/></workbook>, values)
    val parsed =
      XmlSecurity.parseSafe(root.toString, "book.xml").fold(e => fail(e.message), identity)
    assertEquals(XlsbBookExtensions.fromXml(parsed), Right(values))
    assert(
      parsed.child
        .collect { case e: scala.xml.Elem if e.label == "extLst" => e }
        .exists(XlsbBookExtensions.recognizedXml)
    )
  }

  test("out-of-place and incomplete calculation engine features are diagnosed") {
    val feature = Biff12Out.encode { data => data.int(0); data.wideString("vendor:Future") }
    def source(rec: Biff12Out => Unit): Array[Byte] = Biff12Out.encode { out =>
      out.record(131); out.record(35, Array[Byte](0, 17, 0, 0)); rec(out); out.record(36);
      out.record(132)
    }
    assert(XlsbBookExtensions.fromBinary("book.bin", source(_.record(5097, feature))).isLeft)
    assert(
      XlsbBookExtensions
        .fromBinary(
          "book.bin",
          source { out =>
            out.record(5095); out.record(5096)
          }
        )
        .isLeft
    )
    assert(
      XlsbBookExtensions
        .fromBinary(
          "book.bin",
          source { out =>
            out.record(5095); out.record(5097, feature)
          }
        )
        .isLeft
    )
  }

  test(
    "2010 workbook image options retain the original high-fidelity DPI and unsigned accuracy version"
  ) {
    val ext =
      <ext uri="{79F54976-1DA5-4618-B147-4CDE4B953A38}"><x14:workbookPr xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" defaultImageDpi="32767" discardImageEditData="1" accuracyVersion="4294967295"/></ext>
    val value = XlsbImageOptions.fromXml(ext).getOrElse(fail("missing image options"))
    val source = Biff12Out.encode { o => o.record(131); o.record(144); o.record(132) }
    val state = XlsbBookExtensions.Values(chartTracking = Some(false), image = Some(value))
    val bin =
      XlsbBookExtensions.toBinary("book.bin", source, state).fold(e => fail(e.message), identity)
    assertEquals(XlsbBookExtensions.fromBinary("book.bin", bin), Right(state))
    val wire = Biff12.foldFrames("book.bin", bin, Vector.empty[Int]) { (ks, r) =>
      Right(ks :+ r.kind)
    }
    assertEquals(wire, Right(Vector(131, 144, 35, 1117, 36, 35, 2091, 36, 132)))
    val root = XlsbBookExtensions.toXml(<workbook><sheets/></workbook>, state)
    assertEquals(XlsbBookExtensions.fromXml(root), Right(state))
    assert(XlsbBookExtensions.recognizedXml(<extLst>{ext}</extLst>))
  }
