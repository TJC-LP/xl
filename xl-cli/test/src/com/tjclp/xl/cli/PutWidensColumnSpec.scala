package com.tjclp.xl.cli

import munit.FunSuite

import java.nio.file.{Files, Path}

import cats.effect.{IO, unsafe}
import com.tjclp.xl.{Workbook, Sheet}
import com.tjclp.xl.addressing.{ARef, Column}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.cli.commands.WriteCommands
import com.tjclp.xl.extensions.style
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.ooxml.writer.WriterConfig
import com.tjclp.xl.sheets.ColumnProperties
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.numfmt.NumFmt

/**
 * GH-869: `put`, `putf` and `batch` widen a never-sized column when a formatted number written to
 * it would not fit — what Excel does when such a value is typed — so the saved book does not open
 * showing `#####`. An explicit width, text, General numbers and values that fit are left alone.
 */
class PutWidensColumnSpec extends FunSuite:

  given unsafe.IORuntime = unsafe.IORuntime.global

  private val config: WriterConfig = WriterConfig.default

  private def withOut[A](body: Path => A): A =
    val path = Files.createTempFile("put-widens", ".xlsx")
    try body(path)
    finally Files.deleteIfExists(path)

  private def col(letter: String): Column =
    Column.fromLetter(letter).fold(e => fail(e), identity)

  private def widthOf(path: Path, letter: String): Option[Double] =
    val wb = ExcelIO.instance[IO].read(path).unsafeRunSync()
    val sheet = wb.sheets.headOption.getOrElse(fail("no sheet"))
    sheet.getColumnProperties(col(letter)).width

  private def batch(json: String, out: Path): String =
    val ops = Files.createTempFile("put-widens-ops", ".json")
    try
      Files.writeString(ops, json)
      val wb = Workbook(Sheet("Data"))
      WriteCommands.batch(wb, wb.sheets.headOption, ops.toString, out, config).unsafeRunSync()
    finally Files.deleteIfExists(ops)

  private def put(sheet: Sheet, ref: String, value: String, out: Path): String =
    val wb = Workbook(sheet)
    WriteCommands.put(wb, wb.sheets.headOption, ref, List(value), out, config).unsafeRunSync()

  // ===== put =====

  test("put: a detected currency too wide for the default column widens it (GH-869)") {
    withOut { out =>
      val message = put(Sheet("Data"), "B2", "$1,234,567.89", out)
      val width = widthOf(out, "B").getOrElse(fail("column B was not widened"))
      assert(width > 8.43, s"width $width should exceed the default 8.43")
      // the width is what `autofit` would give the column
      val read = ExcelIO.instance[IO].read(out).unsafeRunSync().sheets.head
      assertEqualsDouble(width, read.autoFitWidth(col("B")), 0.001)
      assert(message.contains("Widened column(s) B to"), message)
    }
  }

  test("put: a currency that fits leaves the column unsized (GH-869)") {
    withOut { out =>
      val message = put(Sheet("Data"), "B2", "$5.00", out)
      assertEquals(widthOf(out, "B"), None)
      assert(!message.contains("Widened"), message)
    }
  }

  test("put: a short date that Excel shows in full leaves the column unsized (GH-869)") {
    // 3/15/26 is narrower than the 64 px an unsized column has; the fit is compared in the same
    // units autofit returns (padding included), not against the UI's 8.43
    withOut { out =>
      put(Sheet("Data"), "C2", "2026-03-15", out)
      assertEquals(widthOf(out, "C"), None)
    }
  }

  test("put: long text and long General numbers do not widen (GH-869)") {
    withOut { out =>
      put(Sheet("Data"), "B2", "A heading much wider than the column", out)
      assertEquals(widthOf(out, "B"), None)
    }
    withOut { out =>
      put(Sheet("Data"), "C2", "123456789012", out)
      assertEquals(widthOf(out, "C"), None)
    }
  }

  test("put: an explicitly sized column keeps its width (GH-869)") {
    withOut { out =>
      val sheet = Sheet("Data").setColumnProperties(col("B"), ColumnProperties(width = Some(6.0)))
      put(sheet, "B2", "$1,234,567.89", out)
      assertEquals(widthOf(out, "B"), Some(6.0))
    }
  }

  test("put: a hidden column stays as it was (GH-869)") {
    withOut { out =>
      val sheet = Sheet("Data").setColumnProperties(col("B"), ColumnProperties(hidden = true))
      put(sheet, "B2", "$1,234,567.89", out)
      assertEquals(widthOf(out, "B"), None)
    }
  }

  test("put: a range of values widens each column to its widest entry (GH-869)") {
    withOut { out =>
      val wb = Workbook(Sheet("Data"))
      WriteCommands
        .put(
          wb,
          wb.sheets.headOption,
          "B2:C3",
          List("$1.00", "$9.00", "$98,765,432.10", "$2.00"),
          out,
          config
        )
        .unsafeRunSync()
      assert(widthOf(out, "B").exists(_ > 8.43), "B holds $98,765,432.10 and should widen")
      assertEquals(widthOf(out, "C"), None)
    }
  }

  // ===== putf =====

  test("putf: a formula whose formatted result overflows widens its column (GH-869)") {
    withOut { out =>
      val sheet = Sheet("Data")
        .put(ARef.from0(0, 0), CellValue.Number(BigDecimal(1234567)))
        .style(ARef.from0(1, 0), CellStyle.default.withNumFmt(NumFmt.Currency))
      val wb = Workbook(sheet)
      WriteCommands
        .putFormula(wb, wb.sheets.headOption, "B1", List("=A1*1000"), out, config)
        .unsafeRunSync()
      assert(widthOf(out, "B").exists(_ > 8.43), s"B is ${widthOf(out, "B")}")
    }
  }

  test("putf --no-recalc: the formula's own cached value still widens (GH-869)") {
    withOut { out =>
      val sheet = Sheet("Data")
        .put(ARef.from0(0, 0), CellValue.Number(BigDecimal(1234567)))
        .style(ARef.from0(1, 0), CellStyle.default.withNumFmt(NumFmt.Currency))
      val wb = Workbook(sheet)
      WriteCommands
        .putFormula(
          wb,
          wb.sheets.headOption,
          "B1",
          List("=A1*1000"),
          out,
          config,
          policy = WritePolicy.default.copy(noRecalc = true)
        )
        .unsafeRunSync()
      // a single putf caches its own value under --no-recalc, so B displays it and is widened
      assert(widthOf(out, "B").exists(_ > 8.43), s"B is ${widthOf(out, "B")}")
    }
  }

  private def cachedAt(path: Path, a1: String): Option[CellValue] =
    val wb = ExcelIO.instance[IO].read(path).unsafeRunSync()
    val sheet = wb.sheets.headOption.getOrElse(fail("no sheet"))
    val ref = ARef.parse(a1).fold(e => fail(e), identity)
    sheet.cells.valueAt(ref) match
      case CellValue.Formula(_, cached, _) => cached
      case other => fail(s"$a1 is not a formula: $other")

  test("put: a CELL(\"width\") reading the widened column is refreshed (GH-869 review)") {
    withOut { out =>
      // C1 was saved while B was unsized, so its cache is Excel's 8
      val sheet = Sheet("Data")
        .put(ARef.from0(2, 0), CellValue.Formula("CELL(\"width\",B1)", Some(CellValue.Number(8))))
      put(sheet, "B1", "$1,234,567.89", out)
      val width = widthOf(out, "B").getOrElse(fail("column B was not widened"))
      assertEquals(cachedAt(out, "C1"), Some(CellValue.Number(BigDecimal(math.round(width)))))
    }
  }

  test(
    "put: refreshing CELL(\"width\") keeps an iterative book's converged cycle (GH-869 review)"
  ) {
    withOut { out =>
      // D1 is an intended circular cell, converged at 2, and C1 reads it: the width refresh must
      // honor the book's iterative calculation, refreshing C1 and keeping D1
      val sheet = Sheet("Data")
        .put(
          ARef.from0(2, 0),
          CellValue.Formula("CELL(\"width\",B1)+D1*0", Some(CellValue.Number(8)))
        )
        .put(ARef.from0(3, 0), CellValue.Formula("D1*0.5+1", Some(CellValue.Number(2))))
      val wb = Workbook(sheet).withCalcPr(
        com.tjclp.xl.workbooks.CalcPr(
          iterativeCalculation = true,
          maxIterations = Some(100),
          maxChange = Some(BigDecimal("0.000001"))
        )
      )
      WriteCommands
        .put(wb, wb.sheets.headOption, "B1", List("$1,234,567.89"), out, config)
        .unsafeRunSync()
      val width = widthOf(out, "B").getOrElse(fail("column B was not widened"))
      assertEquals(cachedAt(out, "C1"), Some(CellValue.Number(BigDecimal(math.round(width)))))
      assertEquals(cachedAt(out, "D1"), Some(CellValue.Number(BigDecimal(2))))
    }
  }

  test("put: CELL formulas that do not read a widened width keep their caches (GH-869 review)") {
    withOut { out =>
      // xl gives CELL("protect") #VALUE!, so a needless recalculation would overwrite Excel's 1;
      // a "width" reader of column A (not widened) keeps even a stale cache, as main leaves it
      val data = Sheet("Data")
        .put(ARef.from0(3, 0), CellValue.Formula("CELL(\"width\",A1)", Some(CellValue.Number(99))))
      val notes = Sheet("Notes")
        .put(ARef.from0(0, 0), CellValue.Formula("CELL(\"protect\",A1)", Some(CellValue.Number(1))))
        .put(ARef.from0(1, 1), CellValue.Formula("CELL(\"width\",A1)", Some(CellValue.Number(99))))
      val wb = Workbook(data, notes)
      WriteCommands
        .put(wb, wb.sheets.headOption, "B1", List("$1,234,567.89"), out, config)
        .unsafeRunSync()
      assert(widthOf(out, "B").isDefined, "column B was not widened")
      val read = ExcelIO.instance[IO].read(out).unsafeRunSync()
      def cached(sheet: String, a1: String): Option[CellValue] =
        val s = read.sheets.find(_.name.value == sheet).getOrElse(fail(s"no sheet $sheet"))
        s.cells.valueAt(ARef.parse(a1).fold(e => fail(e), identity)) match
          case CellValue.Formula(_, c, _) => c
          case other => fail(s"$sheet!$a1 is not a formula: $other")
      assertEquals(cached("Data", "D1"), Some(CellValue.Number(BigDecimal(99))))
      assertEquals(cached("Notes", "A1"), Some(CellValue.Number(BigDecimal(1))))
      assertEquals(cached("Notes", "B2"), Some(CellValue.Number(BigDecimal(99))))
    }
  }

  test(
    "put: a CELL(\"width\") on another sheet naming the widened column is refreshed (GH-869 review)"
  ) {
    withOut { out =>
      val data = Sheet("Data")
      val notes = Sheet("Notes")
        .put(
          ARef.from0(0, 0),
          CellValue.Formula("CELL(\"width\",Data!$B$7)", Some(CellValue.Number(8)))
        )
      val wb = Workbook(data, notes)
      WriteCommands
        .put(wb, wb.sheets.headOption, "B1", List("$1,234,567.89"), out, config)
        .unsafeRunSync()
      val width = widthOf(out, "B").getOrElse(fail("column B was not widened"))
      val read = ExcelIO.instance[IO].read(out).unsafeRunSync()
      val s = read.sheets.find(_.name.value == "Notes").getOrElse(fail("no Notes"))
      s.cells.valueAt(ARef.from0(0, 0)) match
        case CellValue.Formula(_, c, _) =>
          assertEquals(c, Some(CellValue.Number(BigDecimal(math.round(width)))))
        case other => fail(s"not a formula: $other")
    }
  }

  // ===== batch =====

  test("batch: put and putf with a currency format widen their columns (GH-869)") {
    withOut { out =>
      val ops =
        """[{"op":"put","ref":"A1","value":"$4,500,000.00"},
          | {"op":"put","ref":"B1","value":2500000,"format":"currency"},
          | {"op":"putf","ref":"C1","formula":"=A1+B1","format":"currency"},
          | {"op":"put","ref":"D1","value":"Short label"}]""".stripMargin
      val message = batch(ops, out)
      for letter <- List("A", "B", "C") do
        assert(widthOf(out, letter).exists(_ > 8.43), s"$letter is ${widthOf(out, letter)}")
      assertEquals(widthOf(out, "D"), None)
      assert(message.contains("Widened column(s) A to"), message)
    }
  }

  test("batch: a CELL(\"width\") reading the widened column is refreshed (GH-869 review)") {
    withOut { out =>
      val ops =
        """[{"op":"put","ref":"B1","value":"$1,234,567.89"},
          | {"op":"putf","ref":"C1","formula":"=CELL(\"width\",B1)"}]""".stripMargin
      batch(ops, out)
      val width = widthOf(out, "B").getOrElse(fail("column B was not widened"))
      assertEquals(cachedAt(out, "C1"), Some(CellValue.Number(BigDecimal(math.round(width)))))
    }
  }

  test("batch: a width set in the same batch is kept (GH-869)") {
    withOut { out =>
      val ops =
        """[{"op":"colwidth","col":"A","width":7},
          | {"op":"put","ref":"A1","value":"$4,500,000.00"}]""".stripMargin
      batch(ops, out)
      assertEquals(widthOf(out, "A"), Some(7.0))
    }
  }

  test("batch: a put before rename-sheet widens the renamed sheet's column (GH-869 review)") {
    withOut { out =>
      val ops =
        """[{"op":"put","ref":"B1","value":"$1,234,567.89"},
          | {"op":"rename-sheet","from":"Data","to":"Report"}]""".stripMargin
      batch(ops, out)
      assert(widthOf(out, "B").exists(_ > 9.14), s"B is ${widthOf(out, "B")}")
    }
  }

  test("batch: ops spelling the sheet in another case are measured as one sheet (GH-869 review)") {
    withOut { out =>
      val ops =
        """[{"op":"put","sheet":"data","ref":"B1","value":"$1,234,567.89"},
          | {"op":"put","sheet":"Data","ref":"B2","value":"$987,654,321,000.00"}]""".stripMargin
      batch(ops, out)
      // fitted to the wider B2 in one pass, not locked at B1's width by a first, lower-case group
      val read = ExcelIO.instance[IO].read(out).unsafeRunSync().sheets.head
      assertEquals(widthOf(out, "B"), Some(read.autoFitWidth(col("B"))))
    }
  }

  // ===== #869 review: across separate commands =====

  private def putFile(in: Path, ref: String, value: String, out: Path): String =
    val wb = ExcelIO.instance[IO].read(in).unsafeRunSync()
    WriteCommands.put(wb, wb.sheets.headOption, ref, List(value), out, config).unsafeRunSync()

  test("put, then a wider put in a second command: the column is widened again") {
    withOut { first =>
      withOut { second =>
        put(Sheet("Data"), "B1", "$1,234,567.89", first)
        val w1 = widthOf(first, "B").getOrElse(fail("B was not widened"))
        val message = putFile(first, "B2", "$987,654,321,098.76", second)
        val w2 = widthOf(second, "B").getOrElse(fail("B lost its width"))
        assert(w2 > w1, s"B should widen from $w1, got $w2: $message")
      }
    }
  }

  test("autofit, then a wider put: a width autofit set stays locked") {
    withOut { first =>
      withOut { second =>
        val wb = Workbook(Sheet("Data").put(ARef.from0(1, 0), CellValue.Text("Total")))
        WriteCommands
          .autoFit(wb, wb.sheets.headOption, Some("B"), first, config)
          .unsafeRunSync()
        val fitted = widthOf(first, "B")
        putFile(first, "B2", "$987,654,321,098.76", second)
        assertEquals(widthOf(second, "B"), fitted)
      }
    }
  }

  test("a book whose unsized columns are wider (baseColWidth) is not narrowed") {
    withOut { out =>
      val sheet = Sheet("Data").copy(baseColumnWidth = Some(20))
      put(sheet, "B1", "$1,234,567.89", out)
      assertEquals(widthOf(out, "B"), None)
    }
  }
