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

  test("17-digit external cache numbers read as their binary64 value and encode to BIFF12") {
    val book = XlsbExternalBook(
      "external",
      Vector("Jan"),
      Vector(
        XlsbExternalBook.Cache(0, false, Vector(0 -> Vector(0 -> CellValue.Number(BigDecimal(19)))))
      ),
      Vector.empty
    )
    val spelled = scala.xml.XML.loadString(
      com.tjclp.xl.ooxml.XmlUtil.compact(book.xml).replace("<v>19</v>", "<v>2.2999999999999998</v>")
    )
    assertNotEquals(spelled, book.xml)
    val parsed = ok(XlsbExternalBook.fromXml("link.xml", spelled))
    val expected = book.copy(caches =
      Vector(
        XlsbExternalBook.Cache(
          0,
          false,
          Vector(0 -> Vector(0 -> CellValue.Number(BigDecimal("2.3"))))
        )
      )
    )
    assertEquals(parsed, expected)
    assertEquals(ok(XlsbExternalBook.fromBinary("link.bin", ok(parsed.binary))), expected)
    // An exact-BigDecimal model value that is not a double's shortest spelling still encodes.
    val exact = book.copy(caches =
      Vector(
        XlsbExternalBook.Cache(
          0,
          false,
          Vector(0 -> Vector(0 -> CellValue.Number(BigDecimal("0.10000000000000001"))))
        )
      )
    )
    assert(exact.binary.isRight)
  }
