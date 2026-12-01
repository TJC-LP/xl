package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.XLResult

class XlsbExternalBookSpec extends FunSuite:
  private def ok[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)

  test("external workbook cache cells survive XML and BIFF12 projections") {
    val book = XlsbExternalBook(
      "external",
      Vector("Jan", "Sales Q2"),
      Vector(
        XlsbExternalBook.Cache(
          1,
          true,
          Vector(
            8 -> Vector(
              0 -> CellValue.Text("East"),
              3 -> CellValue.Number(19),
              5 -> CellValue.Bool(true)
            )
          )
        )
      ),
      Vector.empty
    )
    assertEquals(ok(XlsbExternalBook.fromXml("link.xml", book.xml)), book)
    assertEquals(ok(XlsbExternalBook.fromBinary("link.bin", ok(book.binary))), book)
  }

  test("quoted and unquoted external sheet formulas address the same XTI") {
    val ctx = XlsbFormula.Context(Map(1 -> "[1]Sheet1", 2 -> "[2]Sales Q2"))
    val at = ARef.from0(0, 0)
    val first = ok(XlsbFormula.encode("[1]Sheet1!A1", at, ctx))
    val quoted = ok(XlsbFormula.encode("'[1]Sheet1'!A1", at, ctx))
    assert(first.sameElements(quoted))
    assert(ok(XlsbFormula.encode("'[2]Sales Q2'!B7", at, ctx)).nonEmpty)
  }
