package com.tjclp.xl.ooxml.xlsb

import java.io.ByteArrayInputStream
import java.util.zip.ZipInputStream

import scala.util.Using

import munit.FunSuite

import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.{Cell, CellError, CellValue}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.sheets.{CellStore, Sheet}
import com.tjclp.xl.workbooks.{Workbook, WorkbookMetadata}

class XlsbWriterSpec extends FunSuite:
  private def checked[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)
  private val name = SheetName.unsafe("Données")
  private val emptyName = SheetName.unsafe("Other")
  private val entries = Vector(
    Cell(ARef.from1(1, 2), CellValue.Text("e\u0301 🌱")),
    Cell(ARef.from1(2, 2), CellValue.Number(BigDecimal("-12.625"))),
    Cell(ARef.from1(1026, 2), CellValue.Bool(false)),
    Cell(ARef.from1(16384, 2), CellValue.Error(CellError.NA)),
    Cell(ARef.from1(7, 1048576), CellValue.Text("e\u0301 🌱"))
  )
  private def workbook(cells: Vector[Cell]) = Workbook(
    Vector(Sheet(name, CellStore.from(cells)), Sheet(emptyName, CellStore.empty)),
    WorkbookMetadata(
      date1904 = true,
      sheetStates = Map(name -> Some("visible"), emptyName -> Some("veryHidden"))
    )
  )

  private def unzip(bytes: Array[Byte]): Map[String, Array[Byte]] =
    Using.resource(new ZipInputStream(new ByteArrayInputStream(bytes))) { zip =>
      Iterator
        .continually(Option(zip.getNextEntry))
        .takeWhile(_.isDefined)
        .flatten
        .map { e =>
          e.getName -> zip.readAllBytes()
        }
        .toMap
    }

  test("independent package parts contain the complete sparse workbook") {
    val wb = workbook(entries)
    val files = unzip(checked(XlsbWriter.writeToBytes(wb)))
    val b = checked(XlsbParts.workbook("book", files("xl/workbook.bin")))
    assertEquals(b.tabs.map(_.name), Vector(name, emptyName))
    assertEquals(b.tabs.map(_.visibility), Vector(None, Some("veryHidden")))
    assert(b.date1904)
    val strings = checked(XlsbParts.strings("sst", files("xl/sharedStrings.bin"), 32767))
    assertEquals(strings, Vector("e\u0301 🌱"))
    val cells = checked(
      XlsbParts.worksheet(
        "sheet1",
        files("xl/worksheets/sheet1.bin"),
        name,
        strings,
        ReaderConfig()
      )
    ).cells
    assertEquals(cells.iterator.toVector, entries)
    val empty = checked(
      XlsbParts.worksheet(
        "sheet2",
        files("xl/worksheets/sheet2.bin"),
        emptyName,
        strings,
        ReaderConfig()
      )
    )
    assert(empty.cells.isEmpty)
    val xml = new String(files("[Content_Types].xml"), java.nio.charset.StandardCharsets.UTF_8)
    assert(xml.contains("application/vnd.ms-excel.sheet.binary.macroEnabled.main"))
    assert(xml.contains("""PartName="/xl/worksheets/sheet2.bin""""))
  }

  test("row header contains one permissible span per occupied 1024-column segment") {
    val b = checked(XlsbWriter.parts(workbook(entries))).toMap.apply("xl/worksheets/sheet1.bin")
    val rows = checked(Biff12.fold("sheet", b, 129, 130, Vector.empty[(Int, Vector[(Int, Int)])]) {
      (found, record) =>
        if record.kind != 0 then Right(found)
        else
          for
            row <- record.int(0)
            count <- record.int(13)
            cols = Vector.tabulate(count)(i =>
              checked(record.int(17 + i * 8)) -> checked(record.int(21 + i * 8))
            )
          yield found :+ (row -> cols)
    })
    assertEquals(
      rows,
      Vector(1 -> Vector(0 -> 1, 1025 -> 1025, 16383 -> 16383), 1048575 -> Vector(6 -> 6))
    )
  }

  test("package bytes and string indices are independent of cell insertion order") {
    val forward = checked(XlsbWriter.writeToBytes(workbook(entries)))
    val backward = checked(XlsbWriter.writeToBytes(workbook(entries.reverse)))
    assert(forward.sameElements(backward))
  }

  test("unsupported or unrepresentable cell content is a typed failure") {
    for content <- Vector(
        CellValue.Number(BigDecimal("1e400")),
        CellValue.Number(BigDecimal("1.000000000000000000001")),
        CellValue.formula("1+)", None).fold(e => fail(e.message), identity),
        CellValue.Text("x" * 32768)
      )
    do
      val wb = workbook(Vector(Cell(ARef.from0(0, 0), content)))
      assert(XlsbWriter.writeToBytes(wb).isLeft)
  }

  test("a literal edit retains the complete source cell header and uses inline strings") {
    val header = Array[Byte](3, 0, 0, 0, 7, 2, 1, 1)
    val encoded = checked(XlsbWriter.literalRecord(CellValue.Text("🧮"), header, false))
    assertEquals(encoded(0), 6.toByte)
    assert(encoded.slice(2, 10).sameElements(header))
    assertEquals(
      encoded.drop(10).toVector,
      Vector[Byte](2, 0, 0, 0, 0x3e, 0xd8.toByte, 0xee.toByte, 0xdd.toByte)
    )
    assert(XlsbWriter.literalRecord(CellValue.Empty, Array.emptyByteArray, false).isLeft)
  }

  test("chart and external hyperlink are attached to the binary sheet through OPC relationships") {
    import com.tjclp.xl.charts.{Chart, DataRef, Series}
    import com.tjclp.xl.macros.ref

    val chart = checked(
      Chart.bar(Vector(Series(DataRef(name, ref"B2:B3"), None, None)), title = Some("Sales"))
    )
    val sheet = Sheet(name)
      .put(Cell(ref"B2", CellValue.Number(12)).withHyperlink("https://example.com/report#total"))
      .put(Cell(ref"B3", CellValue.Number(17)))
      .addChart(chart, ref"E2:K12")
    val files = checked(XlsbWriter.parts(Workbook(sheet))).toMap
    def xml(path: String) = new String(files(path), java.nio.charset.StandardCharsets.UTF_8)
    assert(xml("xl/charts/chart1.xml").contains("Sales"))
    assert(xml("xl/drawings/_rels/drawing1.xml.rels").contains("../charts/chart1.xml"))
    val rels = xml("xl/worksheets/_rels/sheet1.bin.rels")
    assert(rels.contains("""Target="../drawings/drawing1.xml""""))
    assert(rels.contains("""Target="https://example.com/report""""))
    val references = checked(
      Biff12.fold("sheet", files("xl/worksheets/sheet1.bin"), 129, 130, Vector.empty[String]) {
        (refs, r) =>
          r.kind match
            case 550 => r.string(0, 255).map(refs :+ _)
            case 494 =>
              r.string(16, 255).flatMap { id =>
                r.string(20 + id.length * 2, 2083).map(location => refs :+ s"$id#$location")
              }
            case _ => Right(refs)
      }
    )
    assertEquals(references, Vector("rIdHL1#total", "rIdDr1"))
  }

  test("cell styles and rich runs resolve to the workbook font table, dates use a date XF") {
    import com.tjclp.xl.richtext.{RichText, TextRun}
    import com.tjclp.xl.styles.{CellStyle, StyleRegistry}
    import com.tjclp.xl.styles.font.Font
    import com.tjclp.xl.styles.numfmt.NumFmt
    val base = Font.default.withName("Arial")
    val emphasis = Font.default.withItalic()
    val (registry, id) = StyleRegistry.default.register(CellStyle.default.withFont(base))
    val rich =
      CellValue.RichText(RichText(Vector(TextRun("styled", Some(emphasis)), TextRun(" base"))))
    val data = Sheet(
      name,
      CellStore.of(
        Cell(ARef.from0(0, 0), rich).withStyle(id),
        Cell(ARef.from0(1, 0), rich),
        Cell(ARef.from0(2, 0), CellValue.DateTime(java.time.LocalDateTime.of(1904, 1, 2, 0, 0)))
      ),
      styleRegistry = registry
    )
    val wb = Workbook(Vector(data), WorkbookMetadata(date1904 = true))
    val files = checked(XlsbWriter.parts(wb)).toMap
    val styles = checked(XlsbStyles.read("styles", files("xl/styles.bin")))
    assert(styles.fonts.exists(f => f.name == "Arial"))
    val xfs = checked(
      Biff12.fold("sheet", files("xl/worksheets/sheet1.bin"), 129, 130, Vector.empty[(Int, Int)]) {
        (acc, r) =>
          if r.kind == 5 || r.kind == 7 then r.int(4).map(v => acc :+ (r.kind -> v)) else Right(acc)
      }
    )
    assertEquals(styles.cellStyles(xfs(2)._2).numFmt, NumFmt.DateTime)
    val sst =
      checked(Biff12.fold("sst", files("xl/sharedStrings.bin"), 159, 160, Vector.empty[CellValue]) {
        (acc, r) =>
          if r.kind == 19 then
            XlsbRichString.read(r, 0, styles.fonts, 32767).map(v => acc :+ v.value)
          else Right(acc)
      })
    assertEquals(sst.size, 2)
    assert(sst.distinct.size == 2, "the inherited font must return to the correct XF on each cell")
  }

  test("write property-only rows around the cell data in physical row order") {
    import com.tjclp.xl.addressing.Row
    import com.tjclp.xl.sheets.RowProperties
    val wb = workbook(entries)
    val configured = wb
      .sheets(0)
      .copy(rowProperties =
        Map(
          Row.from0(0) -> RowProperties(hidden = true),
          Row.from0(3) -> RowProperties(height = Some(26.25))
        )
      )
    val parts = checked(XlsbWriter.parts(wb.copy(sheets = wb.sheets.updated(0, configured)))).toMap
    val data = parts("xl/worksheets/sheet1.bin")
    val rows = checked(Biff12.fold("sheet", data, 129, 130, Vector.empty[Int]) { (rows, r) =>
      if r.kind == 0 then r.int(0).map(rows :+ _) else Right(rows)
    })
    assertEquals(rows, Vector(0, 1, 3, 1048575))
    val decoded = checked(XlsbLayoutReader.read("sheet", data, Sheet(name)))
    assert(decoded.rowProperties(Row.from0(0)).hidden)
    assertEquals(decoded.rowProperties(Row.from0(3)).height, Some(26.25))
  }

  test("cross-sheet and defined-name formulas retain their source expressions and numeric caches") {
    import com.tjclp.xl.macros.ref
    import com.tjclp.xl.workbooks.DefinedName
    val f = checked(CellValue.formula("Other!B2*Tax", Some(CellValue.Number(7))))
    val s = Sheet(name).put(Cell(ref"B3", f))
    val b = Workbook(
      Vector(s, Sheet(emptyName)),
      WorkbookMetadata(definedNames = Vector(DefinedName("Tax", "0.1")))
    )
    val files = checked(XlsbWriter.parts(b)).toMap
    val data = files("xl/worksheets/sheet1.bin")
    val r = checked(Biff12.fold("sheet", data, 129, 130, Option.empty[XlsbFormula.Decoded]) {
      (acc, rec) =>
        if rec.kind != 9 then Right(acc)
        else
          for
            value <- rec.double(8)
            _ = assertEquals(value, 7.0)
            len <- rec.int(18)
            tokens = Array.tabulate(8 + len)(i => checked(rec.byte(18 + i)).toByte)
            decoded <- XlsbFormula
              .decode(tokens, ref"B3", XlsbFormula.Context(Map(1 -> "Other"), Map(1 -> "Tax")))
          yield Some(decoded)
    })
    r match
      case Some(XlsbFormula.Decoded.Expression(expr, _)) => assertEquals(expr, "Other!B2*Tax")
      case other => fail(s"missing decoded expression: $other")
    val ids = checked(
      Biff12.fold("book", files("xl/workbook.bin"), 131, 132, Vector.empty[Int])((seen, r) =>
        Right(seen :+ r.kind)
      )
    )
    assert(ids.containsSlice(Vector(353, 357, 362, 354, 39, 157)))
  }

  test("classic notes include binary author and rich text records and their VML attachment") {
    import com.tjclp.xl.cells.Comment
    import com.tjclp.xl.macros.ref
    val wb = Workbook(Sheet(name).comment(ref"D4", Comment.plainText("Review", Some("Alice"))))
    val files = checked(XlsbWriter.parts(wb)).toMap
    val notes = files("xl/comments1.bin")
    val authors =
      checked(Biff12.fold("comments", notes, 628, 629, Vector.empty[String]) { (acc, r) =>
        if r.kind == 632 then r.string(0, 54).map(acc :+ _) else Right(acc)
      })
    assertEquals(authors, Vector("Alice"))
    val text = checked(Biff12.fold("comments", notes, 628, 629, Option.empty[String]) { (acc, r) =>
      if r.kind != 637 then Right(acc)
      else
        for
          flags <- r.byte(0)
          _ = assertEquals(flags, 1)
          t <- r.string(1, 32767)
        yield Some(t)
    })
    assertEquals(text, Some("Alice:\nReview"))
    assert(files.contains("xl/drawings/vmlDrawing1.vml"))
    assert(
      new String(
        files("xl/worksheets/_rels/sheet1.bin.rels"),
        java.nio.charset.StandardCharsets.UTF_8
      ).contains("../comments1.bin")
    )
  }

  test(
    "table parts have workbook-unique IDs, column totals, and a filter excluding the totals row"
  ) {
    import com.tjclp.xl.macros.ref
    import com.tjclp.xl.tables.*
    val spec = TableSpec(
      "Sales",
      "Sales",
      ref"B2:C5",
      Vector(
        TableColumn(1, "Region", totalsRowLabel = Some("All")),
        TableColumn(2, "Amount", totalsRowFunction = Some(TotalsRowFunction.Sum))
      ),
      showTotalsRow = true,
      autoFilter = Some(TableAutoFilter(true))
    )
    val sheet = Sheet(name).withTable(spec)
    val pieces = checked(XlsbWriter.parts(Workbook(sheet))).toMap
    val ids =
      checked(Biff12.fold("table", pieces("xl/tables/table1.bin"), 343, 344, Vector.empty[Int]) {
        (ids, r) =>
          if r.kind == 161 then assertEquals(checked(r.int(4)), 3)
          if r.kind == 347 && checked(r.int(0)) == 2 then assertEquals(checked(r.int(4)), 6)
          Right(ids :+ r.kind)
      })
    assert(ids.containsSlice(Vector(161, 162, 345, 347, 348, 347, 348, 346, 513)))
    val sheetIds = checked(
      Biff12.fold("sheet", pieces("xl/worksheets/sheet1.bin"), 129, 130, Vector.empty[Int])(
        (acc, r) => Right(acc :+ r.kind)
      )
    )
    assert(sheetIds.containsSlice(Vector(660, 661, 662)))
    assert(
      new String(
        pieces("xl/worksheets/_rels/sheet1.bin.rels"),
        java.nio.charset.StandardCharsets.UTF_8
      ).contains("../tables/table1.bin")
    )
  }

  test(
    "dynamic and CSE arrays emit a PtgExp for every member, retain caches, and cover empty rows"
  ) {
    import com.tjclp.xl.cells.{ArrayMode, FormulaKind}
    import com.tjclp.xl.macros.ref
    val range = ref"B2:C3"
    for mode <- List(ArrayMode.Legacy, ArrayMode.Dynamic()) do
      val anchor = CellValue.Formula(
        "A1*2",
        Some(CellValue.Number(4)),
        FormulaKind.ArrayFormula(range, mode = mode)
      )
      val sheet = Sheet(name).put(Cell(ref"B2", anchor)).put(Cell(ref"C2", CellValue.Text("saved")))
      val files = checked(XlsbWriter.parts(Workbook(sheet))).toMap
      assertEquals(files.contains("xl/metadata.bin"), mode == ArrayMode.Dynamic())
      assert(
        !files.contains("xl/sharedStrings.bin"),
        "a formula's saved text must not inflate the SST count"
      )
      val ids = checked(
        Biff12.fold("sheet", files("xl/worksheets/sheet1.bin"), 129, 130, Vector.empty[Int]) {
          (seen, r) =>
            if r.kind == 49 then assertEquals(checked(r.int(0)), 1)
            if r.kind == 148 then assertEquals(checked(r.int(4)), 2)
            Right(seen :+ r.kind)
        }
      )
      assertEquals(ids.count(k => k >= 8 && k <= 11), 4)
      assertEquals(ids.count(_ == 426), 1)
      assertEquals(ids.count(_ == 49), if mode == ArrayMode.Dynamic() then 1 else 0)
  }

  test("what-if table writes its input references and retained corner cache") {
    import com.tjclp.xl.cells.FormulaKind
    import com.tjclp.xl.macros.ref
    val kind: FormulaKind.DataTable =
      FormulaKind.DataTable(ref"C3:D4", dt2D = true, dtr = true, Some(ref"A1"), Some(ref"B1"))
    val anchor =
      CellValue.Formula(FormulaKind.displayExpression(kind), Some(CellValue.Number(10)), kind)
    val sheet = Sheet(name).put(Cell(ref"C3", anchor))
    val files = checked(XlsbWriter.parts(Workbook(sheet))).toMap
    val ids =
      checked(Biff12.fold("sheet", files("xl/worksheets/sheet1.bin"), 129, 130, Vector.empty[Int]) {
        (seen, r) =>
          if r.kind == 428 then
            assertEquals(checked(r.int(20)), 0)
            assertEquals(checked(r.int(28)), 1)
            assertEquals(checked(r.byte(32)), 3)
          Right(seen :+ r.kind)
      })
    assert(ids.containsSlice(Vector(5, 428)))
  }

  test("validation and conditional format records reference workbook differential styles") {
    import com.tjclp.xl.cf.{CfOperator, CfRule}
    import com.tjclp.xl.macros.ref
    import com.tjclp.xl.sheets.{DataValidation, DvKind}
    import com.tjclp.xl.styles.Dxf
    import com.tjclp.xl.styles.fill.Fill
    import com.tjclp.xl.styles.color.Color
    val range = ref"D4:D20"
    val dxf = Dxf(fill = Some(Fill.Solid(Color.Rgb(0xffffff00))))
    val sheet = Sheet(name)
      .conditionalFormat(range, CfRule.cellIs(CfOperator.GreaterThan, "C4", dxf))
      .copy(dataValidations = Vector(DataValidation.Rules(Vector(range), DvKind.Custom("C4>3"))))
    val parts = checked(XlsbWriter.parts(Workbook(sheet))).toMap
    val bytes = parts("xl/worksheets/sheet1.bin")
    val decode: XlsbRuleFields.Decode = (b, at) =>
      XlsbFormula.decode(b, at, shared = true).map {
        case XlsbFormula.Decoded.Expression(text, _) => Some(text)
        case _ => None
      }
    val styles = checked(XlsbDxfs.read("styles", parts("xl/styles.bin")))
    assertEquals(styles, Vector(Some(dxf)))
    val cf = checked(XlsbConditionalFormats.read("sheet", bytes, decode, styles))
    assertEquals(cf.blocks, sheet.conditionalFormats)
    val dv = checked(XlsbValidations.read("sheet", bytes, decode))
    assertEquals(dv, sheet.dataValidations)
  }

  test("collapse repeated OOXML what-if table declarations into one BrtTable with member values") {
    import com.tjclp.xl.cells.FormulaKind
    import com.tjclp.xl.macros.ref
    val dt: FormulaKind.DataTable =
      FormulaKind.DataTable(ref"D4:E5", true, false, Some(ref"A1"), Some(ref"B1"))
    val cells = dt.ref.cellsRowMajor.map(r =>
      Cell(
        r,
        CellValue.Formula("TABLE(A1,B1)", Some(CellValue.Number(11)), dt.copy(ca = r == ref"E5"))
      )
    )
    val bytes = checked(XlsbWriter.parts(Workbook(Sheet(name, CellStore.from(cells))))).toMap
      .apply("xl/worksheets/sheet1.bin")
    val ids = checked(Biff12.fold("sheet", bytes, 129, 130, Vector.empty[Int]) { (acc, r) =>
      if r.kind == 428 then assertEquals(checked(r.byte(32)) & 16, 16)
      Right(acc :+ r.kind)
    })
    assertEquals(ids.count(_ == 428), 1)
    assertEquals(ids.count(_ == 5), 4)
  }

  test("Xnum accepts canonical decimals and exact binary expansions and enforces ties-to-even") {
    val binaryExpansion = BigDecimal(new java.math.BigDecimal(0.1d))
    assertEquals(XlsbNumber.exact(binaryExpansion, "A1"), Right(0.1d))
    assertEquals(XlsbNumber.exact(BigDecimal("0.1"), "A1"), Right(0.1d))
    val high = java.lang.Math.nextUp(1.0)
    val midpoint = BigDecimal(
      new java.math.BigDecimal(1.0)
        .add(new java.math.BigDecimal(high))
        .divide(java.math.BigDecimal.valueOf(2))
    )
    val projection = XlsbNumber.nearest(midpoint, "A1").fold(e => fail(e.message), identity)
    assertEquals(projection.value, 1.0d)
    assertEquals(
      projection.absoluteError,
      Some(
        new java.math.BigDecimal(java.lang.Math.ulp(1.0)).divide(java.math.BigDecimal.valueOf(2))
      )
    )
    assert(XlsbNumber.exact(midpoint, "A1").isLeft)
    List("1e-400", "1e-310", "-1e-310", "1e309").foreach(s =>
      assert(XlsbNumber.nearest(BigDecimal(s), "A1").isLeft, s)
    )
    assert(!XlsbNumber.normalOrZero(-0.0d))
    assert(XlsbFormula.encode("1e-400", com.tjclp.xl.addressing.ARef.from0(0, 0)).isLeft)
    assert(XlsbFormula.encode("1e-310", com.tjclp.xl.addressing.ARef.from0(0, 0)).isLeft)
  }

  test("native formula caches use the nearest binary64 value") {
    val examples = Vector(
      "1/3" -> (BigDecimal(1) / BigDecimal(3)),
      "2/3*3" -> (BigDecimal(2) / BigDecimal(3) * 3),
      "0.1+0.2" -> BigDecimal("0.3")
    )
    val cells = examples.zipWithIndex.map { case ((expr, value), i) =>
      Cell(ARef.from0(i, 0), CellValue.Formula(expr, Some(CellValue.Number(value))))
    }
    val parts = checked(XlsbWriter.parts(workbook(cells))).toMap
    val saved =
      checked(Biff12.foldFrames("sheet", parts("xl/worksheets/sheet1.bin"), Vector.empty[Double]) {
        (v, r) =>
          if r.kind == 9 then r.double(8).map(v :+ _) else Right(v)
      })
    assertEquals(saved, examples.map(_._2.toDouble))
  }

  test("wide strings preserve unpaired code units and the following field boundary") {
    val unpaired = "A" + 0xdb75.toChar + 0xdb62.toChar + "B"
    val links = Biff12Out.encode { o =>
      o.record(360)
      o.record(
        359,
        Biff12Out.encode { p => p.int(2); p.wideString(unpaired); p.wideString("Next") }
      )
      o.record(588)
    }
    assertEquals(
      checked(XlsbFormulaTables.externalTabNames("link", links)),
      Vector(unpaired, "Next")
    )
    val bytes =
      checked(XlsbWriter.literalRecord(CellValue.Text(unpaired), Array.fill[Byte](8)(0), false))
    val value = checked(Biff12.foldFrames("sheet", bytes, "")((_, r) => r.string(8, 32767)))
    assertEquals(value, unpaired)
  }
