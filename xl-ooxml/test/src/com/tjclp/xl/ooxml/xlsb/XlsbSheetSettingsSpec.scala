package com.tjclp.xl.ooxml.xlsb

import com.tjclp.xl.addressing.CellRange
import com.tjclp.xl.error.XLResult
import munit.FunSuite

class XlsbSheetSettingsSpec extends FunSuite:
  private def ok[A](v: XLResult[A]): A = v.fold(e => fail(e.message), identity)
  private def area(s: String) = CellRange.parse(s).fold(fail(_), identity)
  private val blank = XlsbTabs.blankWorksheet

  test(
    "the worksheet calculation flag and all nine error checks round trip at their grammar positions"
  ) {
    val input =
      <worksheet><sheetData/><sheetCalcPr fullCalcOnLoad="true"/><ignoredErrors><ignoredError
      sqref="A1 B2:C3" evalError="1" emptyCellReference="1" numberStoredAsText="1"
      formulaRange="1" formula="1" twoDigitTextYear="1" unlockedFormula="1"
      listDataValidation="1" calculatedColumn="1"/></ignoredErrors><drawing/></worksheet>
    val settings = ok(XlsbSheetSettings.fromXml("sheet", input))
    assertEquals(
      settings,
      XlsbSheetSettings.Values(
        Some(true),
        Vector(XlsbSheetSettings.Rule(Vector(area("A1"), area("B2:C3")), 511))
      )
    )
    val binary = ok(XlsbSheetSettings.toBinary("sheet", blank, settings))
    assertEquals(ok(XlsbSheetSettings.fromBinary("sheet", binary)), settings)
    val kinds =
      ok(Biff12.foldFrames("sheet", binary, Vector.empty[Int])((v, r) => Right(v :+ r.kind)))
    assertEquals(
      kinds.filter(Set(146, 663, 648, 649, 650, 130)),
      Vector(146, 663, 648, 649, 650, 130)
    )
    val emitted = XlsbSheetSettings.toXml(<worksheet><sheetData/><drawing/></worksheet>, settings)
    assertEquals(
      emitted.child.collect { case e: scala.xml.Elem => e.label }.toVector,
      Vector("sheetData", "sheetCalcPr", "ignoredErrors", "drawing")
    )
    assertEquals(ok(XlsbSheetSettings.fromXml("sheet", emitted)), settings)
    val moved = ok(
      XlsbSheetSettings.moveIgnoredTargets(
        "sheet",
        binary,
        r => Option.when(r.start == area("A1").start)(area("A4"))
      )
    )
    assertEquals(
      ok(XlsbSheetSettings.fromBinary("sheet", moved)).ignored,
      Vector(XlsbSheetSettings.Rule(Vector(area("A4")), 511))
    )
    val cleared = ok(XlsbSheetSettings.moveIgnoredTargets("sheet", moved, _ => None))
    assertEquals(
      ok(XlsbSheetSettings.fromBinary("sheet", cleared)),
      XlsbSheetSettings.Values(recalculate = Some(true))
    )
  }

  test("malformed counts fail, and unrelated XML fields remain visible to the conversion audit") {
    val invalid = Biff12Out.encode { out =>
      out.record(129); out.record(648);
      out.record(649, Biff12Out.encode { f => f.int(4); f.int(8192) })
      out.record(650); out.record(130)
    }
    assert(XlsbSheetSettings.fromBinary("sheet", invalid).isLeft)
    assert(
      !XlsbSheetSettings.recognized(
        <ignoredErrors><ignoredError sqref="A1" vendor="1"/></ignoredErrors>
      )
    )
    assert(!XlsbSheetSettings.recognized(<sheetCalcPr xmlns="urn:vendor" fullCalcOnLoad="1"/>))
    val source = <workbook><sheets/><oleSize ref="G11:H12"/></workbook>
    val state = ok(XlsbBookExtensions.fromXml(source))
    assertEquals(state.embeddedRange, Some(area("G11:H12")))
    val skeleton = Biff12Out.encode { out =>
      out.record(131); out.record(144); out.record(157); out.record(132)
    }
    val wire = ok(XlsbBookExtensions.toBinary("book", skeleton, state))
    assertEquals(ok(XlsbBookExtensions.fromBinary("book", wire)), state)
    val xml =
      XlsbBookExtensions.toXml(<workbook><sheets/><calcPr/><customWorkbookViews/></workbook>, state)
    assertEquals(
      xml.child.collect { case e: scala.xml.Elem => e.label }.toVector,
      Vector("sheets", "calcPr", "oleSize", "customWorkbookViews")
    )
  }

  test("read Excel's worksheet limit and emit the BIFF12 page-break header limits") {
    def breaks(count: Int) = Biff12Out.encode { out =>
      out.record(129); out.record(145); out.record(146)
      out.record(392, Biff12Out.encode(p => { p.int(count); p.int(count) }))
      (0 until count).foreach(i =>
        out.record(396, Biff12Out.encode(p => Vector(i, 0, 20, 1, 0).foreach(p.int)))
      )
      out.record(393); out.record(130)
    }
    val values = ok(XlsbSheetSettings.fromBinary("sheet", breaks(1026)))
    assertEquals(values.breaks.map(_.entries.size), Vector(1026))
    assert(XlsbSheetSettings.toBinary("sheet", blank, values).isLeft)
    assert(XlsbSheetSettings.fromBinary("sheet", breaks(1027)).isLeft)
    val group = XlsbPageBreaks.Group(
      false,
      Vector(
        XlsbPageBreaks.Entry(1, 0, 20, true, false),
        XlsbPageBreaks.Entry(2, 0, 20, false, true)
      )
    )
    val counts =
      ok(Biff12.foldFrames("breaks", group.binary, Vector.empty[(Int, Int)]) { (found, r) =>
        if r.kind == 394 then
          for total <- r.int(0); manual <- r.int(4) yield found :+ (total -> manual)
        else Right(found)
      })
    assertEquals(counts, Vector(2 -> 2))
    assertEquals(group.xml \@ "manualBreakCount", "1")
  }
