package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import java.nio.charset.StandardCharsets

import munit.FunSuite

import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.{CellError, CellValue}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig

class XlsbPartsSpec extends FunSuite:
  private def int(n: Int) = ByteBuffer.allocate(4).order(ByteOrder.LITTLE_ENDIAN).putInt(n).array()
  private def double(n: Double) =
    ByteBuffer.allocate(8).order(ByteOrder.LITTLE_ENDIAN).putDouble(n).array()
  private def wide(s: String) = int(s.length) ++ s.getBytes(StandardCharsets.UTF_16LE)
  private def varint(n: Int): Array[Byte] =
    if n < 128 then Array(n.toByte) else Array((n | 128).toByte) ++ varint(n >>> 7)
  private def record(id: Int, bytes: Array[Byte] = Array.emptyByteArray) =
    varint(id) ++ varint(bytes.length) ++ bytes
  private def cell(id: Int, col: Int, payload: Array[Byte]) =
    record(id, int(col) ++ int(0) ++ payload)
  private def sheet(body: Array[Byte]) =
    XlsbParts.worksheet(
      "sheet.bin",
      record(129) ++ record(145) ++ body ++ record(146) ++ record(130),
      SheetName.unsafe("Sample"),
      Vector("shared"),
      ReaderConfig()
    )
  private val row = record(0, int(12))

  test("decode sparse cells, RK encodings, UTF-16, and cached formula types") {
    val text = "😀 café " * 30 // multi-byte record length, including a surrogate pair
    val entries = Seq(
      (2, 0, int((-123 << 2) | 3), CellValue.Number(BigDecimal("-1.23"))),
      (2, 3, int(0x40590001), CellValue.Number(1)), // top bits of 100.0, divided by 100
      (5, 4, double(-123.625), CellValue.Number(BigDecimal("-123.625"))),
      (6, 5, wide(text), CellValue.Text(text)),
      (7, 7, int(0), CellValue.Text("shared")),
      (8, 8, wide(""), CellValue.Text("")),
      (9, 9, double(4.125), CellValue.Number(BigDecimal("4.125"))),
      (10, 10, Array(1.toByte), CellValue.Bool(true)),
      (11, 11, Array(0x07.toByte), CellValue.Error(CellError.Div0)),
      (3, 12, Array(0x2a.toByte), CellValue.Error(CellError.NA)),
      (4, 13, Array(0.toByte), CellValue.Bool(false)),
      (62, 14, Array(0.toByte) ++ wide("runs"), CellValue.Text("runs")),
      (1, 16383, Array.emptyByteArray, CellValue.Empty)
    )
    val body = entries.foldLeft(row) { case (bytes, (id, col, payload, _)) =>
      bytes ++ cell(id, col, payload)
    }
    val result = sheet(body).fold(e => fail(e.message), identity)
    entries.foreach { case (_, col, _, expected) =>
      assertEquals(result(ARef.from0(col, 12)).value, expected)
    }
    assertEquals(result.cells.size, entries.size)
  }

  test("reject incomplete frames, invalid rows, columns, numbers, strings and SST references") {
    val invalid = Seq(
      cell(4, 0, Array(0.toByte)), // no row
      record(0, int(1048576)),
      row ++ cell(4, 16384, Array(1.toByte)),
      row ++ cell(4, 0, Array(2.toByte)),
      row ++ cell(5, 0, double(Double.NaN)),
      row ++ cell(6, 0, int(Int.MaxValue)),
      row ++ cell(7, 0, int(1)),
      row ++ record(1, int(0)),
      row ++ Array(0x80.toByte, 0x80.toByte),
      row ++ Array[Byte](1, -1, -1, -1, -1),
      row ++ Array[Byte](1, 100)
    )
    invalid.foreach(body => assert(sheet(body).isLeft, body.toSeq.toString))
    assert(XlsbParts.strings("sst", record(159), 1024).isLeft)
  }

  test("extension records sharing a cell type cannot overwrite worksheet values") {
    val extension =
      record(35, int(0)) ++ record(37, int(0)) ++ cell(4, 0, Array(0.toByte)) ++ record(
        38
      ) ++ record(36)
    val result =
      sheet(row ++ cell(4, 0, Array(1.toByte)) ++ extension).fold(e => fail(e.message), identity)
    assertEquals(result(ARef.from0(0, 12)).value, CellValue.Bool(true))
    assert(sheet(row ++ record(35) ++ record(38)).isLeft)
  }

  test("workbook properties and relationship IDs are independent of sheet position") {
    val bundle = record(156, int(2) ++ int(37) ++ wide("rId99") ++ wide("Données"))
    val bytes =
      record(131) ++ record(153, int(1)) ++ record(143) ++ bundle ++ record(144) ++ record(132)
    val book = XlsbParts.workbook("book.bin", bytes).fold(e => fail(e.message), identity)
    assert(book.date1904)
    assertEquals(
      book.tabs.map(t => (t.name.value, t.relId, t.visibility)),
      Vector(("Données", "rId99", Some("veryHidden")))
    )
  }
