package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.sheets.{CellStore, Sheet}
import com.tjclp.xl.workbooks.Workbook

class XlsbCallableNamesSpec extends FunSuite:
  private def ok[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)
  private val s = SheetName.unsafe("S")
  private def source(text: String) =
    Workbook(Vector(Sheet(s, CellStore.of(Cell(ARef.from0(1, 0), CellValue.Formula(text))))))
  private def parts(w: Workbook) = ok(XlsbWriter.parts(w)).toMap
  test(
    "ordinary callable without a supplied implementation uses Excel's zero-expression name declaration"
  ) {
    val book = parts(source("unknownFunction()"))("xl/workbook.bin")
    val records = ok(
      Biff12.fold("book", book, 131, 132, Vector.empty[Vector[Byte]])((s, r) =>
        Right(if r.kind == 39 then s :+ r.payloadBytes.toVector else s)
      )
    )
    // BrtName #2 in the Apache POI bug66682.xlsb Excel fixture, whose C9 calls unknownFunction().
    val original = java.util.HexFormat
      .of()
      .parseHex(
        "0000000000ffffffff0f00000075006e006b006e006f0077006e00460075006e006300740069006f006e000000000000000000ffffffff"
      )
      .toVector
    assertEquals(records, Vector(original))
    val parsed = ok(XlsbParts.workbook("book", book, model = true))
    assertEquals(
      ok(parsed.tables.definitions(parsed.tabs, Map.empty)).map(x => (x.name, x.formula)),
      Vector("unknownFunction" -> "")
    )
    val context = parsed.context(parsed.tabs(0), Map.empty)
    val at = ARef.from0(1, 0)
    val encoded = ok(XlsbFormula.encode("unknownFunction()", at, context))
    assertEquals(
      encoded.slice(4, 13).toVector,
      Vector(0x23, 1, 0, 0, 0, 0x42, 1, 255, 0).map(_.toByte)
    )
    assertEquals(
      ok(XlsbFormula.decode(encoded, at, context))
        .asInstanceOf[XlsbFormula.Decoded.Expression]
        .text,
      "unknownFunction()"
    )
  }
  test("source registry appends previously unbound calls once and leaves earlier ids in place") {
    val file = parts(source("=_xlfn.XLOOKUP(A1,B1,C1)"))("xl/workbook.bin")
    val (augmented, parsed) =
      ok(XlsbFutureSymbols.append("book", file, Vector("IF(A1,hello(A1),HELLO(1))", "SUM(A1:A2)")))
    assertEquals(parsed.tables.names.map(_.name), Vector("_xlfn.XLOOKUP", "hello"))
    val (same, _) = ok(XlsbFutureSymbols.append("book", augmented, Vector("HELLO(1)")))
    assert(java.util.Arrays.equals(same, augmented))
  }

  test("XLL add-in calls use PtgNameX and keep their supporting link, including source appends") {
    val b = parts(source("_xll.MyCustomFunction(A1)"))("xl/workbook.bin")
    val book = ok(XlsbParts.workbook("book", b, model = true))
    val ctx = book.context(book.tabs(0), Map.empty)
    assertEquals(book.tables.names.size, 0)
    assertEquals(ctx.externalNames, Map((1, 1) -> "_xll.MyCustomFunction"))
    val wire = ok(XlsbFormula.encode("_xll.MyCustomFunction(A1)", ARef.from0(1, 0), ctx))
    assertEquals(wire(4), 0x39.toByte)
    val (updated, append) =
      ok(XlsbFutureSymbols.append("book", b, Vector("_xll.Extra(1)+OtherCall(2)")))
    assertEquals(append.tables.suppliers, book.tables.suppliers)
    assertEquals(append.tables.xtis, book.tables.xtis)
    assertEquals(
      append.context(append.tabs(0), Map.empty).externalNames,
      ctx.externalNames.updated((1, 2), "_xll.Extra")
    )
    assertEquals(append.tables.names.map(_.name), Vector("OtherCall"))
    val noExternals = parts(Workbook(Vector(Sheet(s))))("xl/workbook.bin")
    val (_, allocated) =
      ok(XlsbFutureSymbols.append("book", noExternals, Vector("_xll.Extra(1)+OtherCall(2)")))
    assertEquals(
      allocated.context(allocated.tabs(0), Map.empty).externalNames,
      Map((0, 1) -> "_xll.Extra")
    )
    assertEquals(allocated.tables.names.map(_.name), Vector("OtherCall"))
  }
