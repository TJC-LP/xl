package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import java.nio.charset.StandardCharsets
import java.util.zip.ZipFile
import scala.util.Using
import munit.FunSuite

import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.{CellValue, FormulaKind}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{TestFixtures, XlsxWriter}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.styles.{CellStyle, StyleRegistry}
import com.tjclp.xl.styles.units.StyleId
import com.tjclp.xl.workbooks.Workbook

class XlsbModelFormulaSpec extends FunSuite:
  private def ok[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)
  private val origin = ARef.from0(0, 0)
  private val sheetName = SheetName.unsafe("Sample")
  private def int(n: Int) = ByteBuffer.allocate(4).order(ByteOrder.LITTLE_ENDIAN).putInt(n).array()
  private def double(n: Double) =
    ByteBuffer.allocate(8).order(ByteOrder.LITTLE_ENDIAN).putDouble(n).array()
  private def wide(s: String) = int(s.length) ++ s.getBytes(StandardCharsets.UTF_16LE)
  private def varint(n: Int): Array[Byte] =
    if n < 128 then Array(n.toByte) else Array((n | 128).toByte) ++ varint(n >>> 7)
  private def rec(id: Int, data: Array[Byte] = Array.emptyByteArray) =
    varint(id) ++ varint(data.length) ++ data
  private def row(r: Int) = rec(0, int(r))
  private def f(col: Int, cache: Double, bytes: Array[Byte], flags: Int = 0, style: Int = 0) =
    rec(9, int(col) ++ int(style) ++ double(cache) ++ Array(flags.toByte, 0.toByte) ++ bytes)
  private def exp(r: Int, c: Int) = int(5) ++ Array[Byte](1) ++ int(r) ++ int(4) ++ int(c)
  private def simple(s: String) = ok(XlsbFormula.encode(s, origin))
  private def range(r0: Int, r1: Int, c0: Int, c1: Int) = int(r0) ++ int(r1) ++ int(c0) ++ int(c1)
  private def model(
    body: Array[Byte],
    registry: StyleRegistry = StyleRegistry.default,
    ctx: XlsbFormula.Context = XlsbFormula.Context()
  ): XLResult[Sheet] =
    XlsbParts.worksheetModel(
      "sheet",
      rec(129) ++ rec(145) ++ body ++ rec(146) ++ rec(130),
      sheetName,
      Vector.empty,
      ReaderConfig(),
      ctx,
      registry,
      (r, off) => r.string(off + 1, 100).map(CellValue.Text.apply)
    )

  test("Apache POI sample exposes its original SUM formula, cache, and number format index") {
    Using.resource(new ZipFile(TestFixtures.copyToTemp("poi-sample.xlsb").toFile)) { z =>
      def part(n: String) = Using.resource(z.getInputStream(z.getEntry(n)))(_.readAllBytes())
      val book = ok(XlsbParts.workbook("book", part("xl/workbook.bin"), model = true))
      val strings =
        ok(XlsbParts.strings("sst", part("xl/sharedStrings.bin"), 32767)).map(CellValue.Text.apply)
      val styles = ok(XlsbStyles.read("styles", part("xl/styles.bin")))
      val registry = StyleRegistry(
        styles.cellStyles,
        styles.cellStyles.zipWithIndex.map((s, i) => s.canonicalKey -> StyleId(i)).toMap
      )
      val tab = book.tabs(0)
      val sheet = ok(
        XlsbParts.worksheetModel(
          "sheet",
          part("xl/worksheets/sheet1.bin"),
          tab.name,
          strings,
          ReaderConfig(),
          book.context(tab),
          registry,
          (r, o) => r.string(o + 1, 32767).map(CellValue.Text.apply)
        )
      )
      assertEquals(
        sheet(ARef.from1(2, 10)).value,
        CellValue.Formula("SUM(B1:B9)", Some(CellValue.Number(4995)))
      )
    }
  }

  test("shared groups shift relative references for every member, including a preceding member") {
    val anchor = ARef.from0(1, 1)
    val shared = ok(XlsbFormula.encode("A1+$A$1", anchor, shared = true))
    val sheet = ok(
      model(
        row(2) ++ f(1, 11, exp(1, 1)) ++ row(1) ++ f(1, 5, exp(1, 1), flags = 2) ++
          rec(427, range(1, 2, 1, 1) ++ shared)
      )
    )
    assertEquals(
      sheet(anchor).value,
      CellValue.Formula("A1+$A$1", Some(CellValue.Number(5)), FormulaKind.Normal(ca = true))
    )
    assertEquals(
      sheet(ARef.from0(1, 2)).value,
      CellValue.Formula("A2+$A$1", Some(CellValue.Number(11)))
    )
  }

  test("array and data table definitions expose anchor records and cached interiors") {
    val first = ARef.from0(1, 1); val last = ARef.from0(1, 2)
    val area = CellRange(first, last)
    val head = row(1) ++ f(1, 3, exp(1, 1))
    val arr = ok(
      model(
        head ++ rec(426, range(1, 2, 1, 1) ++ Array[Byte](1) ++ simple("1+2")) ++ row(2) ++ f(
          1,
          4,
          exp(1, 1)
        )
      )
    )
    assertEquals(
      arr(first).value,
      CellValue.Formula(
        "1+2",
        Some(CellValue.Number(3)),
        FormulaKind.ArrayFormula(area, aca = true)
      )
    )
    assertEquals(arr(last).value, CellValue.Number(4))
    val dt = ok(
      model(
        row(1) ++ rec(5, int(1) ++ int(0) ++ double(5)) ++ rec(
          428,
          range(1, 2, 1, 1) ++ int(0) ++ int(4) ++ int(0) ++ int(0) ++ Array[Byte](0)
        ) ++ row(2) ++ rec(5, int(1) ++ int(0) ++ double(7))
      )
    )
    val dtKind = FormulaKind.DataTable(area, false, false, Some(ARef.from0(4, 0)), None)
    assertEquals(
      dt(first).value,
      CellValue.Formula("TABLE(,E1)", Some(CellValue.Number(5)), dtKind)
    )
    assertEquals(dt(last).value, CellValue.Number(7))
  }

  test("undefined tokens retain binary contents and cached value; detached XLSX export fails") {
    val raw = int(2) ++ Array[Byte](0x18, 0x1e) ++ int(0)
    val s = ok(model(row(0) ++ f(0, 17, raw)))
    s(origin).value match
      case CellValue.Formula(
            _,
            Some(CellValue.Number(n)),
            FormulaKind.OpaqueBinary(_, tokens, None)
          ) =>
        assertEquals(n, BigDecimal(17)); assertEquals(tokens, raw.toVector)
      case value => fail(value.toString)
    assert(s.cells.hasOpaqueBinaryFormulas)
    val view = com.tjclp.xl.ooxml.worksheet.OoxmlWorksheet
    assert(view.fromDomainChecked(s).isLeft)
    val xml = view.fromDomain(s).toXml
    assert((xml \\ "f").isEmpty)
    assertEquals(BigDecimal((xml \\ "v").text), BigDecimal(17))
    assert(
      XlsxWriter
        .writeToBytes(Workbook(s))
        .left
        .toOption
        .exists(_.isInstanceOf[XLError.UnsupportedCapability])
    )
  }

  test("supporting-link and name tables retain wire order, local scope and external sheet slots") {
    def tab(r: String, n: String, id: Int) = rec(156, int(0) ++ int(id) ++ wide(r) ++ wide(n))
    def name(n: String, scope: Int, expr: String) =
      rec(39, int(0) ++ Array[Byte](0) ++ int(scope) ++ wide(n) ++ simple(expr) ++ int(-1))
    val wb = rec(131) ++ tab("a", "Data", 20) ++ tab("b", "Sales", 27) ++ rec(
      355,
      wide("external")
    ) ++ rec(357) ++
      rec(362, int(2) ++ int(1) ++ int(1) ++ int(1) ++ int(0) ++ int(0) ++ int(0)) ++ name(
        "Quote",
        -1,
        "0.08"
      ) ++ name("Local", 1, "1+2") ++ rec(132)
    val b = ok(XlsbParts.workbook("book", wb, model = true));
    val ctx = b.context(b.tabs(0), Map("external" -> Vector("Remote")))
    assertEquals(ctx.sheets, Map(0 -> "Sales", 1 -> "[1]Remote"))
    assertEquals(ctx.names, Map(1 -> "Quote", 2 -> "Sales!Local"))
    assertEquals(b.context(b.tabs(1)).names(2), "Local")
    assertEquals(
      b.tables
        .definitions(b.tabs, Map.empty)
        .fold(e => fail(e.message), identity)
        .map(n => (n.name, n.formula, n.localSheetId)),
      Vector(("Quote", "0.08", None), ("Local", "1+2", Some(1)))
    )
    assertEquals(
      ok(
        XlsbFormulaTables.externalTabNames(
          "link",
          rec(360) ++ rec(359, int(2) ++ wide("A") ++ wide("B")) ++ rec(588)
        )
      ),
      Vector("A", "B")
    )
  }

  test("a style reference uses only the low 24 bits and must point at an XF") {
    val reg = StyleRegistry(Vector.fill(2)(CellStyle.default))
    val b = row(0) ++ f(0, 1, simple("1"), style = 0x01000001)
    assertEquals(ok(model(b, reg))(origin).styleId, Some(StyleId(1)))
    assert(model(b).isLeft)
  }

  test(
    "the Excel 2007 Beta 2 version record selects its tab layout and reads the original values"
  ) {
    Using.resource(new ZipFile(TestFixtures.copyToTemp("poi-beta2.xlsb").toFile)) { zip =>
      def part(p: String) = Using.resource(zip.getInputStream(zip.getEntry(p)))(_.readAllBytes())
      val book = ok(XlsbParts.workbook("book", part("xl/workbook.bin"), model = true))
      assert(book.legacyBeta2)
      val original = part("xl/workbook.bin")
      val edited = ok(XlsbRecordEdits.recalculate("book", original))
      val before = ok(Biff12.fold("book", original, 131, 132, Vector.empty[Biff12.Record]) {
        (rows, r) => Right(rows :+ r)
      })
      val calc = before.find(_.kind == 157).getOrElse(fail("missing source calculation properties"))
      assertEquals(calc.payloadSize, 25)
      val expected = original.clone()
      ByteBuffer.wrap(expected).order(ByteOrder.LITTLE_ENDIAN).putInt(calc.payloadOffset, 0)
      expected(calc.payloadOffset + 24) = (calc.payloadBytes(24) | 0x11).toByte
      assertEquals(edited.toVector, expected.toVector)
      assertEquals(
        ok(XlsbParts.workbook("book", edited, model = true)).calcPr.flatMap(_.calcId),
        Some(0)
      )
      val modernTruncation = rec(131) ++ rec(157, calc.payloadBytes) ++ rec(132)
      assert(XlsbRecordEdits.recalculate("book", modernTruncation).isLeft)
      assert(XlsbParts.workbook("book", modernTruncation, model = true).isLeft)
      assertEquals(
        book.tabs.map(t => t.name.value -> t.relId),
        Vector("Sheet1" -> "rId1", "Sheet2" -> "rId2", "Sheet3" -> "rId3")
      )
      val strings = ok(XlsbParts.strings("sst", part("xl/sharedStrings.bin"), 32767))
      val sheets = book.tabs.indices.map(i =>
        ok(
          XlsbParts.worksheet(
            "sheet",
            part(s"xl/worksheets/sheet${i + 1}.bin"),
            book.tabs(i).name,
            strings,
            ReaderConfig()
          )
        )
      )
      assertEquals(
        sheets(0)(origin).value,
        CellValue.Text("This is an example spreadsheet created with Microsoft Excel 2007 Beta 2.")
      )
      assert(sheets(1).cells.isEmpty && sheets(2).cells.isEmpty)
      val styles = ok(XlsbStyles.read("styles", part("xl/styles.bin")))
      assertEquals(styles.cellStyles.size, 1)
    }
    val legacyBundle = rec(156, int(0) ++ int(0) ++ int(1) ++ wide("rId1") ++ wide("Sheet1"))
    assert(
      XlsbParts
        .workbook(
          "modern",
          rec(131) ++ rec(128, Array.fill(32)(0.toByte)) ++ legacyBundle ++ rec(132)
        )
        .isLeft
    )
  }

  test("a very hidden module tab has no target relationship") {
    def book(state: Int) =
      rec(131) ++ rec(156, int(state) ++ int(65535) ++ int(-1) ++ wide("Module1")) ++ rec(132)
    assert(ok(XlsbParts.workbook("book", book(2))).tabs(0).isModuleSheet)
    assert(XlsbParts.workbook("book", book(0)).isLeft)
  }

  test(
    "an unavailable model cache requests recalculation while real empty returned strings survive both flag states"
  ) {
    val empty = Some(CellValue.Text(""))
    val provisional: CellValue.Formula = CellValue.Formula("2+3", None)
    val calculated: CellValue.Formula = CellValue.Formula("IF(FALSE,1,\"\")", empty)
    val calculateAgain = calculated.copy(kind = FormulaKind.Normal(ca = true))
    val encoded =
      Vector[CellValue.Formula](provisional, calculated, calculateAgain).zipWithIndex.map {
        (value, i) =>
          ok(
            XlsbCalculation.formulaRecord(
              value,
              ARef.from0(i, 0),
              int(i) ++ int(0),
              XlsbFormula.Context(),
              date1904 = false
            )
          )
      }
    val body = row(0) ++ encoded.flatten
    val flags = ok(Biff12.foldFrames("cells", body, Vector.empty[Int]) { (result, r) =>
      if r.kind == 0 then Right(result)
      else
        assertEquals(r.kind, 8)
        for cch <- r.int(8); flag <- r.byte(12) yield
          assertEquals(cch, 0)
          result :+ flag
    })
    assertEquals(flags, Vector(2, 0, 2))
    val reopened = ok(model(body))
    assertEquals(
      reopened.cells.valueAt(origin),
      provisional.copy(cachedValue = empty, kind = FormulaKind.Normal(ca = true))
    )
    assertEquals(reopened.cells.valueAt(ARef.from0(1, 0)), calculated)
    assertEquals(reopened.cells.valueAt(ARef.from0(2, 0)), calculateAgain)
  }
