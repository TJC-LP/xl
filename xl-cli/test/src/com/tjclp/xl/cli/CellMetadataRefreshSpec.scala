package com.tjclp.xl.cli

import munit.FunSuite

import java.nio.file.{Files, Path}

import cats.effect.{IO, unsafe}
import com.tjclp.xl.{Workbook, Sheet}
import com.tjclp.xl.addressing.{ARef, Column}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.cli.commands.WriteCommands
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.ooxml.writer.WriterConfig
import com.tjclp.xl.sheets.ColumnProperties

/**
 * #1001: an edit that changes only a style or a column's width or visibility leaves no value edge
 * to the CELL formulas reading it, so the cached `CELL("width"|"format"|"color"|"parentheses")`
 * stayed what they were while `--eval` computed the new answer. The verbs and ops that restyle or
 * resize now refresh the CELL formulas that read the change (and their dependents), and only those.
 */
class CellMetadataRefreshSpec extends FunSuite:

  given unsafe.IORuntime = unsafe.IORuntime.global

  private val config: WriterConfig = WriterConfig.default

  private def num(n: Int): CellValue = CellValue.Number(BigDecimal(n))

  private def formula(text: String, cached: CellValue): CellValue =
    CellValue.Formula(text, Some(cached))

  /** A book with cached values of what main's evaluator gives before the edit. */
  private def book: Workbook =
    val data = Sheet("Data")
      .put(ARef.from0(1, 1), CellValue.Number(BigDecimal("1234.5")))
      .put(ARef.from0(0, 0), formula("CELL(\"width\",B2)", num(8)))
      .put(ARef.from0(0, 1), formula("CELL(\"format\",B2)", CellValue.Text("G")))
      .put(ARef.from0(0, 2), formula("CELL(\"width\",D2)", num(8)))
      .put(ARef.from0(2, 0), formula("A1*2", num(16)))
    val summary = Sheet("Summary")
      .put(ARef.from0(0, 0), formula("CELL(\"width\",Data!B2)", num(8)))
    Workbook(Vector(data, summary))

  private def withBook[A](body: (Workbook, Path) => A): A =
    val out = Files.createTempFile("cell-metadata", ".xlsx")
    try body(book, out)
    finally Files.deleteIfExists(out)

  private def cached(path: Path, sheet: String, a1: String): Option[CellValue] =
    val wb = ExcelIO.instance[IO].read(path).unsafeRunSync()
    val s = wb.sheets.find(_.name.value == sheet).getOrElse(fail(s"no sheet $sheet"))
    val ref = ARef.parse(a1).fold(e => fail(e), identity)
    s.cells.valueAt(ref) match
      case CellValue.Formula(_, c, _) => c
      case other => fail(s"$a1 is not a formula: $other")

  private def style(
    wb: Workbook,
    range: String,
    out: Path,
    numFormat: Option[String],
    bg: Option[String] = None
  ): String =
    WriteCommands
      .style(
        wb,
        wb.sheets.headOption,
        range,
        bold = false,
        italic = false,
        underline = false,
        bg = bg,
        fg = None,
        fontSize = None,
        fontName = None,
        align = None,
        valign = None,
        wrap = false,
        numFormat = numFormat,
        border = None,
        borderTop = None,
        borderRight = None,
        borderBottom = None,
        borderLeft = None,
        borderColor = None,
        replace = false,
        outputPath = out,
        config = config
      )
      .unsafeRunSync()

  private def batch(
    wb: Workbook,
    json: String,
    out: Path,
    policy: WritePolicy = WritePolicy.default
  ): String =
    val ops = Files.createTempFile("cell-metadata-ops", ".json")
    try
      Files.writeString(ops, json)
      WriteCommands
        .batch(wb, wb.sheets.headOption, ops.toString, out, config, policy = policy)
        .unsafeRunSync()
    finally Files.deleteIfExists(ops)

  test("col --width: a cached CELL(\"width\") of the column follows, with its dependents (#1001)") {
    withBook { (wb, out) =>
      val message = WriteCommands
        .col(wb, wb.sheets.headOption, "B", Some(30.0), false, false, false, out, config)
        .unsafeRunSync()
      assertEquals(cached(out, "Data", "A1"), Some(num(29)))
      assertEquals(cached(out, "Data", "C1"), Some(num(58)))
      assertEquals(cached(out, "Summary", "A1"), Some(num(29)), "a reader on another sheet")
      assert(message.contains("Recalculated"), message)
      // the column no formula inspects, and the formula about another arm, keep their caches
      assertEquals(cached(out, "Data", "A3"), Some(num(8)))
    }
  }

  test("col --hide and --show: CELL(\"width\") is 0 while the column is hidden (#1001)") {
    withBook { (wb, out) =>
      WriteCommands
        .col(wb, wb.sheets.headOption, "B", None, true, false, false, out, config)
        .unsafeRunSync()
      assertEquals(cached(out, "Data", "A1"), Some(num(0)))
    }
  }

  test("style --format: a cached CELL(\"format\") follows the number format (#1001)") {
    withBook { (wb, out) =>
      val message = style(wb, "B2", out, Some("0.00"))
      assertEquals(cached(out, "Data", "A2"), Some(CellValue.Text("F2")))
      assert(message.contains("Recalculated 1 formula"), message)
    }
  }

  test("style: a change CELL cannot see (a fill) refreshes nothing and says nothing (#1001)") {
    withBook { (wb, out) =>
      val message = style(wb, "B2", out, None, bg = Some("#FFFF00"))
      assertEquals(cached(out, "Data", "A2"), Some(CellValue.Text("G")))
      assert(!message.contains("Recalculated"), message)
    }
  }

  test("style --no-recalc keeps every cache and notes it (#1001)") {
    withBook { (wb, out) =>
      val message = WriteCommands
        .style(
          wb,
          wb.sheets.headOption,
          "B2",
          false,
          false,
          false,
          None,
          None,
          None,
          None,
          None,
          None,
          false,
          Some("0.00"),
          None,
          None,
          None,
          None,
          None,
          None,
          false,
          out,
          config,
          policy = WritePolicy(noRecalc = true)
        )
        .unsafeRunSync()
      assertEquals(cached(out, "Data", "A2"), Some(CellValue.Text("G")))
      assert(message.contains("no-recalc") || message.contains("--no-recalc"), message)
    }
  }

  test("batch: colwidth and a numFormat style refresh their CELL readers (#1001)") {
    withBook { (wb, out) =>
      val message = batch(
        wb,
        """[{"op":"colwidth","col":"B","width":30},
          | {"op":"style","range":"B2","numFormat":"0%"}]""".stripMargin,
        out
      )
      assertEquals(cached(out, "Data", "A1"), Some(num(29)))
      assertEquals(cached(out, "Data", "A2"), Some(CellValue.Text("P0")))
      assertEquals(cached(out, "Data", "A3"), Some(num(8)))
      assert(message.contains("Recalculated"), message)
    }
  }

  test("batch: a styles-only edit of a book with no CELL formula recalculates nothing") {
    val plain = Workbook(Sheet("Data").put(ARef.from0(0, 0), formula("1+1", num(2))))
    val out = Files.createTempFile("cell-metadata-plain", ".xlsx")
    try
      val message = batch(plain, """[{"op":"colwidth","col":"B","width":30}]""", out)
      assert(!message.contains("Recalculated"), message)
    finally Files.deleteIfExists(out)
  }

  test("col --strict gates on the evaluation errors the width refresh leaves (#1001 review)") {
    val strictBook = Workbook(
      Sheet("Data")
        .put(ARef.from0(0, 0), formula("CELL(\"width\",B1)", num(8)))
        .put(ARef.from0(0, 1), formula("A1+CELL(\"row\",INDEX(A1:A3,1))", num(9)))
    )
    val out = Files.createTempFile("cell-metadata-strict", ".xlsx")
    try
      val attempt = WriteCommands
        .col(
          strictBook,
          strictBook.sheets.headOption,
          "B",
          Some(30.0),
          false,
          false,
          false,
          out,
          config,
          policy = WritePolicy(strict = true)
        )
        .attempt
        .unsafeRunSync()
      assert(attempt.isLeft, "a refresh that leaves an evaluation error must fail under --strict")
    finally Files.deleteIfExists(out)
  }

  test(
    "group-cols --collapsed hides columns: a CELL(\"width\") reading them is refreshed (#1001 review)"
  ) {
    withBook { (wb, out) =>
      WriteCommands
        .groupCols(wb, wb.sheets.headOption, "B:C", 1, true, out, config)
        .unsafeRunSync()
      assertEquals(cached(out, "Data", "A1"), Some(num(0)))
    }
  }
