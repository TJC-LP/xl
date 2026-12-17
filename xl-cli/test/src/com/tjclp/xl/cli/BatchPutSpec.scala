package com.tjclp.xl.cli

import munit.FunSuite

import java.nio.file.{Files, Path}

import cats.effect.{IO, unsafe}
import com.tjclp.xl.{Workbook, Sheet}
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.cli.commands.WriteCommands
import com.tjclp.xl.cli.contract.{CliError, CliException, ErrorCode, ExitCodes, WarningCode}
import com.tjclp.xl.cli.helpers.BatchParser
import com.tjclp.xl.cli.helpers.BatchParser.BatchOp
import com.tjclp.xl.formula.{FormulaParser, ParseError}
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.ooxml.writer.WriterConfig
import com.tjclp.xl.sheets.syntax.*
import com.tjclp.xl.styles.numfmt.NumFmt

/**
 * Integration tests for batch put and fill pattern functionality.
 */
@SuppressWarnings(
  Array("org.wartremover.warts.OptionPartial", "org.wartremover.warts.IterableOps")
)
class BatchPutSpec extends FunSuite:

  given unsafe.IORuntime = unsafe.IORuntime.global

  val outputPath: Path = Files.createTempFile("test", ".xlsx")
  val config: WriterConfig = WriterConfig.default

  override def afterEach(context: AfterEach): Unit =
    if Files.exists(outputPath) then Files.delete(outputPath)

  // ========== Put Command Mode Detection ==========

  test("put: single cell mode") {
    val wb = Workbook(Sheet("Test"))
    val result =
      WriteCommands
        .put(wb, Some(wb.sheets.head), "A1", List("100"), outputPath, config)
        .unsafeRunSync()

    assert(result.contains("Put: A1 = 100"))

    val imported = ExcelIO.instance[IO].read(outputPath).unsafeRunSync()
    val cellValue = imported.sheets.head.cells.get(ARef.from0(0, 0)).map(_.value)
    assertEquals(cellValue, Some(CellValue.Number(BigDecimal("100"))))
  }

  test("put: ISO date detection applies Date number format") {
    val wb = Workbook(Sheet("Test"))
    WriteCommands
      .put(wb, Some(wb.sheets.head), "A1", List("2025-11-10"), outputPath, config)
      .unsafeRunSync()

    val imported = ExcelIO.instance[IO].read(outputPath).unsafeRunSync()
    val sheet = imported.sheets.head
    val date = sheet.cells.get(ARef.from0(0, 0)).map(_.value) match
      case Some(CellValue.DateTime(dateTime)) => dateTime.toLocalDate
      case Some(CellValue.Number(serial)) =>
        CellValue.excelSerialToDateTime(serial.toDouble).toLocalDate
      case other => fail(s"Expected detected DateTime, got $other")
    assertEquals(date.toString, "2025-11-10")
    assertEquals(sheet.getCellStyle(ARef.from0(0, 0)).map(_.numFmt), Some(NumFmt.Date))
  }

  test("put: detect=false preserves ISO date-like input as text") {
    val wb = Workbook(Sheet("Test"))
    WriteCommands
      .put(
        wb,
        Some(wb.sheets.head),
        "A1",
        List("2025-11-10"),
        outputPath,
        config,
        detect = false
      )
      .unsafeRunSync()

    val imported = ExcelIO.instance[IO].read(outputPath).unsafeRunSync()
    val sheet = imported.sheets.head
    assertEquals(
      sheet.cells.get(ARef.from0(0, 0)).map(_.value),
      Some(CellValue.Text("2025-11-10"))
    )
    assertEquals(sheet.getCellStyle(ARef.from0(0, 0)).map(_.numFmt), None)
  }

  test("put: fill pattern mode (1 value, range)") {
    val wb = Workbook(Sheet("Test"))
    val result =
      WriteCommands
        .put(wb, Some(wb.sheets.head), "A1:A5", List("TBD"), outputPath, config)
        .unsafeRunSync()

    assert(result.contains("Filled 5 cells"))

    val imported = ExcelIO.instance[IO].read(outputPath).unsafeRunSync()
    val sheet = imported.sheets.head
    (0 to 4).foreach { row =>
      assertEquals(sheet.cells.get(ARef.from0(0, row)).map(_.value), Some(CellValue.Text("TBD")))
    }
  }

  test("put: batch values mode (N values, N-cell range)") {
    val wb = Workbook(Sheet("Test"))
    val result =
      WriteCommands
        .put(wb, Some(wb.sheets.head), "A1:A3", List("10", "20", "30"), outputPath, config)
        .unsafeRunSync()

    assert(result.contains("Put 3 values"))
    assert(result.contains("row-major"))

    val imported = ExcelIO.instance[IO].read(outputPath).unsafeRunSync()
    val sheet = imported.sheets.head
    assertEquals(
      sheet.cells.get(ARef.from0(0, 0)).map(_.value),
      Some(CellValue.Number(BigDecimal("10")))
    )
    assertEquals(
      sheet.cells.get(ARef.from0(0, 1)).map(_.value),
      Some(CellValue.Number(BigDecimal("20")))
    )
    assertEquals(
      sheet.cells.get(ARef.from0(0, 2)).map(_.value),
      Some(CellValue.Number(BigDecimal("30")))
    )
  }

  test("put: batch values 2D range (row-major)") {
    val wb = Workbook(Sheet("Test"))
    val result =
      WriteCommands
        .put(wb, Some(wb.sheets.head), "A1:B2", List("1", "2", "3", "4"), outputPath, config)
        .unsafeRunSync()

    val imported = ExcelIO.instance[IO].read(outputPath).unsafeRunSync()
    val sheet = imported.sheets.head
    // Row-major: A1, B1, A2, B2
    assertEquals(
      sheet.cells.get(ARef.from0(0, 0)).map(_.value),
      Some(CellValue.Number(BigDecimal("1")))
    ) // A1
    assertEquals(
      sheet.cells.get(ARef.from0(1, 0)).map(_.value),
      Some(CellValue.Number(BigDecimal("2")))
    ) // B1
    assertEquals(
      sheet.cells.get(ARef.from0(0, 1)).map(_.value),
      Some(CellValue.Number(BigDecimal("3")))
    ) // A2
    assertEquals(
      sheet.cells.get(ARef.from0(1, 1)).map(_.value),
      Some(CellValue.Number(BigDecimal("4")))
    ) // B2
  }

  test("put: error - count mismatch (too few values)") {
    val wb = Workbook(Sheet("Test"))
    val result = WriteCommands
      .put(wb, Some(wb.sheets.head), "A1:A5", List("1", "2", "3"), outputPath, config)
      .attempt
      .unsafeRunSync()

    assert(result.isLeft)
    val error = result.swap.getOrElse(throw new Exception("Expected error"))
    assert(error.getMessage.contains("5 cells but 3 values"))
    assert(error.getMessage.contains("Hint"))
  }

  test("put: error - count mismatch (too many values)") {
    val wb = Workbook(Sheet("Test"))
    val result = WriteCommands
      .put(wb, Some(wb.sheets.head), "A1:A2", List("1", "2", "3", "4"), outputPath, config)
      .attempt
      .unsafeRunSync()

    assert(result.isLeft)
    val error = result.swap.getOrElse(throw new Exception("Expected error"))
    assert(error.getMessage.contains("2 cells but 4 values"))
  }

  test("put: error - multiple values to single cell") {
    val wb = Workbook(Sheet("Test"))
    val result = WriteCommands
      .put(wb, Some(wb.sheets.head), "A1", List("1", "2", "3"), outputPath, config)
      .attempt
      .unsafeRunSync()

    assert(result.isLeft)
    val error = result.swap.getOrElse(throw new Exception("Expected error"))
    assert(error.getMessage.contains("Cannot put 3 values to single cell"))
    assert(error.getMessage.contains("Use a range"))
  }

  // ========== Putf Command Mode Detection ==========

  test("putf: single cell mode") {
    val wb = Workbook(Sheet("Test").put(ARef.from0(0, 0), CellValue.Number(BigDecimal("10"))))
    val result = WriteCommands
      .putFormula(wb, Some(wb.sheets.head), "B1", List("=A1*2"), outputPath, config)
      .unsafeRunSync()

    assert(result.contains("Put: B1"))

    val imported = ExcelIO.instance[IO].read(outputPath).unsafeRunSync()
    val sheet = imported.sheets.head
    sheet.cells.get(ARef.from0(1, 0)).map(_.value) match
      case Some(CellValue.Formula(formula, _, _)) =>
        assertEquals(formula, "A1*2")
      case other => fail(s"Expected Formula, got $other")
  }

  test("GH-479: putf canonicalises a padded formula (trim, one '=' off, trim) in every mode") {
    val wb = Workbook(
      Sheet("Test")
        .put(ARef.from0(0, 0), CellValue.Number(BigDecimal("10")))
        .put(ARef.from0(1, 0), CellValue.Number(BigDecimal("20")))
    )
    // the stored `<f>` text (the writes recalculate, so the cache is not under test here)
    def written(col: Int, row: Int): Option[String] =
      ExcelIO
        .instance[IO]
        .read(outputPath)
        .unsafeRunSync()
        .sheets
        .head
        .cells
        .get(ARef.from0(col, row))
        .map(_.value)
        .collect { case CellValue.Formula(expr, _, _) => expr }

    // single cell, explicit formulas over a range, and a dragged range — one rule for all three
    WriteCommands
      .putFormula(wb, Some(wb.sheets.head), "C1", List(" = SUM( A1:A2 ) "), outputPath, config)
      .unsafeRunSync()
    assertEquals(written(2, 0), Some("SUM( A1:A2 )"))

    WriteCommands
      .putFormula(
        wb,
        Some(wb.sheets.head),
        "D1:D2",
        List(" =A1*2 ", "\t=A2*2\n"),
        outputPath,
        config
      )
      .unsafeRunSync()
    assertEquals(written(3, 0), Some("A1*2"))
    assertEquals(written(3, 1), Some("A2*2"))

    WriteCommands
      .putFormula(wb, Some(wb.sheets.head), "E1:E2", List(" =A1*3 "), outputPath, config)
      .unsafeRunSync()
    assertEquals(written(4, 0), Some("A1*3"))
    assertEquals(written(4, 1), Some("A2*3"))
  }

  test("GH-479: batch putf ops canonicalise a padded formula the same way") {
    val wb = Workbook(
      Sheet("Test")
        .put(ARef.from0(0, 0), CellValue.Number(BigDecimal(1)))
        .put(ARef.from0(1, 0), CellValue.Number(BigDecimal(2)))
    )
    val ops = Vector(
      BatchOp.PutFormula("B1", " = SUM( A1:A2 ) ", None),
      BatchOp.PutFormulas("C1:C2", Vector(" =A1*2 ", "\t=A2*2\n"), None),
      BatchOp.PutFormulaDragging("D1:D2", " =A1*3 ", "D1", None)
    )
    val out = BatchParser.applyBatchOperations(wb, wb.sheets.headOption, ops).unsafeRunSync()
    val sheet = out.sheets.head
    def formulaAt(col: Int, row: Int): Option[String] =
      sheet.cells.get(ARef.from0(col, row)).map(_.value).collect {
        case CellValue.Formula(expr, _, _) => expr
      }
    assertEquals(formulaAt(1, 0), Some("SUM( A1:A2 )"))
    assertEquals(formulaAt(2, 0), Some("A1*2"))
    assertEquals(formulaAt(2, 1), Some("A2*2"))
    assertEquals(formulaAt(3, 0), Some("A1*3"))
    assertEquals(formulaAt(3, 1), Some("A2*3"))
  }

  test("GH-613: autofit after putf in one batch sizes to the value, not the formula text") {
    val wb = Workbook(
      Sheet("Test")
        .put(ARef.from0(1, 0), CellValue.Number(BigDecimal(1)))
        .put(ARef.from0(1, 1), CellValue.Number(BigDecimal(2)))
    )
    val ops = Vector(
      BatchOp.PutFormula("A1", "=SUM(B1:B2)+COUNTIF(B1:B2,\">0\")", None),
      BatchOp.AutoFit(Some("A"))
    )
    val fitted = BatchParser.applyBatchOperations(wb, wb.sheets.headOption, ops).unsafeRunSync()
    val width = fitted.sheets.headOption
      .flatMap(_.getColumnProperties(com.tjclp.xl.addressing.Column.from0(0)).width)
      .getOrElse(fail("expected a width"))
    // the value is 5 — one digit — so the width is the floor, never the 30-odd characters of text
    val valueWidth = Sheet("Test")
      .put(ARef.from0(0, 0), CellValue.Number(BigDecimal(5)))
      .autoFitWidth(com.tjclp.xl.addressing.Column.from0(0))
    assertEquals(width, valueWidth)
    assert(width < 10.0, s"width $width")
  }

  test("putf: formula dragging mode preserves $ anchors") {
    val wb = Workbook(
      Sheet("Test")
        .put(ARef.from0(0, 0), CellValue.Number(BigDecimal("10")))
        .put(ARef.from0(0, 1), CellValue.Number(BigDecimal("20")))
        .put(ARef.from0(0, 2), CellValue.Number(BigDecimal("30")))
    )

    val result = WriteCommands
      .putFormula(wb, Some(wb.sheets.head), "B1:B3", List("=SUM($A$1:A1)"), outputPath, config)
      .unsafeRunSync()

    assert(result.contains("with anchor-aware dragging"))

    val imported = ExcelIO.instance[IO].read(outputPath).unsafeRunSync()
    val sheet = imported.sheets.head
    // Verify $ anchors work
    sheet.cells.get(ARef.from0(1, 0)).map(_.value) match
      case Some(CellValue.Formula(formula, _, _)) => assert(formula.contains("$A$1"))
      case other => fail(s"Expected Formula with $$A$$1, got $other")
  }

  test("GH-455: putf dragging keeps grouping parens around a product divisor") {
    val wb = Workbook(
      Sheet("Test")
        .put(ARef.from0(0, 0), CellValue.Number(BigDecimal("4")))
        .put(ARef.from0(1, 0), CellValue.Number(BigDecimal("2")))
        .put(ARef.from0(2, 0), CellValue.Number(BigDecimal("2")))
    )

    val result = WriteCommands
      .putFormula(wb, Some(wb.sheets.head), "D1:D3", List("=A1/(B1*C1)"), outputPath, config)
      .unsafeRunSync()

    assert(result.contains("with anchor-aware dragging"))

    val imported = ExcelIO.instance[IO].read(outputPath).unsafeRunSync()
    val sheet = imported.sheets.head
    // Dragging reprints through FormulaPrinter: the divisor group must survive, or the
    // formula silently changes value (A2/B2*C2 is (A2/B2)*C2, not A2/(B2*C2)).
    sheet.cells.get(ARef.from0(3, 0)).map(_.value) match
      case Some(CellValue.Formula(formula, _, _)) => assertEquals(formula, "A1/(B1*C1)")
      case other => fail(s"Expected Formula, got $other")
    sheet.cells.get(ARef.from0(3, 1)).map(_.value) match
      case Some(CellValue.Formula(formula, _, _)) => assertEquals(formula, "A2/(B2*C2)")
      case other => fail(s"Expected Formula, got $other")
  }

  test("putf: batch formulas mode (no dragging)") {
    val wb = Workbook(
      Sheet("Test")
        .put(ARef.from0(0, 0), CellValue.Number(BigDecimal("1")))
        .put(ARef.from0(1, 0), CellValue.Number(BigDecimal("2")))
        .put(ARef.from0(0, 1), CellValue.Number(BigDecimal("3")))
        .put(ARef.from0(1, 1), CellValue.Number(BigDecimal("4")))
    )

    val result = WriteCommands
      .putFormula(
        wb,
        Some(wb.sheets.head),
        "C1:C3",
        List("=A1+B1", "=A2*B2", "=100"),
        outputPath,
        config
      )
      .unsafeRunSync()

    assert(result.contains("explicit, no dragging"))

    val imported = ExcelIO.instance[IO].read(outputPath).unsafeRunSync()
    val sheet = imported.sheets.head
    // Verify formulas are as-is (no dragging)
    sheet.cells.get(ARef.from0(2, 0)).map(_.value) match
      case Some(CellValue.Formula(formula, _, _)) => assertEquals(formula, "A1+B1")
      case other => fail(s"Expected Formula A1+B1, got $other")
    sheet.cells.get(ARef.from0(2, 1)).map(_.value) match
      case Some(CellValue.Formula(formula, _, _)) => assertEquals(formula, "A2*B2")
      case other => fail(s"Expected Formula A2*B2, got $other")
    sheet.cells.get(ARef.from0(2, 2)).map(_.value) match
      case Some(CellValue.Formula(formula, _, _)) => assertEquals(formula, "100")
      case other => fail(s"Expected Formula 100, got $other")
  }

  test("putf: error - count mismatch") {
    val wb = Workbook(Sheet("Test"))
    val result = WriteCommands
      .putFormula(wb, Some(wb.sheets.head), "B1:B5", List("=X", "=Y"), outputPath, config)
      .attempt
      .unsafeRunSync()

    assert(result.isLeft)
    val error = result.swap.getOrElse(throw new Exception("Expected error"))
    assert(error.getMessage.contains("5 cells but 2 formulas"))
    assert(error.getMessage.contains("Hint"))
  }

  // ========== Batch JSON: registry-backed parsing (ADR-017 §2.6) ==========

  private def parseError(json: String): CliError =
    BatchParser.parseBatchJson(json) match
      case Left(e: CliException) => e.error
      case Left(other) => fail(s"expected a CliException, got ${other.getClass.getName}: $other")
      case Right(r) => fail(s"expected a parse failure, got $r")

  private def parseOk(json: String): BatchParser.ParseResult =
    BatchParser.parseBatchJson(json) match
      case Right(r) => r
      case Left(e) => fail(s"unexpected parse failure: ${e.getMessage}")

  test("batch: an unknown op is BATCH_OP_UNKNOWN and suggests the nearest names") {
    val error = parseError("""[{"op":"putff","ref":"A1","value":"=1"}]""")
    assertEquals(error.code, ErrorCode.BATCH_OP_UNKNOWN)
    assert(
      error.message.startsWith("Object 1: Unknown operation 'putff'. Valid: put, putf, style"),
      error.message
    )
    assert(error.message.contains("Did you mean: putf, put"), error.message)
    assertEquals(error.candidates, Vector("putf", "put"))
    assertEquals(error.location.flatMap(_.opIndex), Some(1))
    assertEquals(error.exitCode, ExitCodes.usage)
  }

  test("batch: an unknown op with no near name keeps the historical text, no suggestion") {
    val error = parseError("""[{"op":"frobnicate","ref":"A1"}]""")
    assertEquals(error.code, ErrorCode.BATCH_OP_UNKNOWN)
    assert(!error.message.contains("Did you mean"), error.message)
    assert(
      error.message.endsWith(
        "header-footer, cf, define-name, remove-name, insert-rows, delete-rows, insert-cols, delete-cols"
      ),
      error.message
    )
    assertEquals(error.candidates, Vector.empty)
  }

  test("batch: op names are accepted in camelCase and kebab-case alike") {
    val result =
      parseOk("""[{"op":"removeComment","ref":"A1"},{"op":"remove-comment","ref":"A2"}]""")
    assertEquals(result.ops, Vector(BatchOp.RemoveComment("A1"), BatchOp.RemoveComment("A2")))
    assertEquals(result.warnings, Vector.empty)
  }

  test("batch: alias keys are honoured and raise no unknown-property warning") {
    val json = """[
      {"op":"put","ref":"A1","value":1,"numFormat":"percent"},
      {"op":"put","ref":"A2","value":1,"num-format":"percent"},
      {"op":"putf","ref":"B1:B2","value":"=A1","anchor":"B1"},
      {"op":"putf","ref":"B3","formula":"=A1"},
      {"op":"hyperlink","ref":"C1","url":"https://example.com"},
      {"op":"style","range":"A1","halign":"center","format":"percent","font-size":14,"border-top":"thin"},
      {"op":"page-setup","fit-to-height":0,"fit-to-width":1},
      {"op":"copy","source":"A1","target":"D1","values-only":true}
    ]"""
    val result = parseOk(json)
    assertEquals(result.warnings, Vector.empty, "aliases never warn")
    result.ops match
      case Vector(
            BatchOp.Put(_, _, Some(NumFmt.Percent)),
            BatchOp.Put(_, _, Some(NumFmt.Percent)),
            BatchOp.PutFormulaDragging("B1:B2", "=A1", "B1", None),
            BatchOp.PutFormula("B3", "=A1", None, false),
            BatchOp.Hyperlink("C1", Some("https://example.com")),
            BatchOp.Style("A1", props),
            BatchOp.SetPageSetup(None, None, Some(1), Some(0), None),
            BatchOp.CopyRange("A1", "D1", true)
          ) =>
        assertEquals(props.align, Some("center"))
        assertEquals(props.numFormat, Some("percent"))
        assertEquals(props.fontSize, Some(14.0))
        assertEquals(props.borderTop, Some("thin"))
      case other => fail(s"unexpected ops: $other")
  }

  test("batch: the canonical spelling wins when it and an alias are both present") {
    val result =
      parseOk("""[{"op":"put","ref":"A1","value":1,"format":"percent","numFormat":"currency"}]""")
    assertEquals(
      result.ops.map { case BatchOp.Put(_, _, f) => f; case _ => None },
      Vector(Some(NumFmt.Percent))
    )
    assertEquals(result.warnings, Vector.empty)
  }

  test("batch: an unknown key still warns, naming the op and index and the known properties") {
    val result = parseOk("""[{"op":"put","ref":"A1","value":1,"colour":"red"}]""")
    assertEquals(result.warnings.size, 1)
    val warning = result.warnings.head
    // ADR-017 §2.3: a typed warning — the vocabulary's code, the op's index as its location, and
    // a message that starts `Object N (op):` like every batch diagnostic (no `Warning:` prefix: the
    // renderer adds `Warning[CODE]:`)
    assertEquals(warning.code, WarningCode.UNKNOWN_PROPERTY)
    assertEquals(warning.location.flatMap(_.opIndex), Some(1))
    assert(
      warning.message.startsWith("Object 1 (put): unknown properties ignored: colour"),
      warning.message
    )
    assert(warning.message.contains("Known: "), warning.message)
    assert(
      warning.message.contains("format") && warning.message.contains("sheet") &&
        warning.message.contains("detect"),
      warning.message
    )
  }

  test("batch: a put/putf carrying both value and values is BATCH_OP_INVALID, as the schema says") {
    // The schema's oneOf rejects both keys; the parser must not silently prefer `values`
    val put = parseError("""[{"op":"put","ref":"A1","value":1,"values":[1,2]}]""")
    assertEquals(put.code, ErrorCode.BATCH_OP_INVALID)
    assertEquals(put.message, "Object 1 (put): give value or values, not both")
    assertEquals(put.location.flatMap(_.opIndex), Some(1))
    val putf = parseError(
      """[{"op":"merge","range":"A1:B1"},{"op":"putf","ref":"A1:A2","value":"=1","values":["=1","=2"]}]"""
    )
    assertEquals(putf.code, ErrorCode.BATCH_OP_INVALID)
    assertEquals(putf.message, "Object 2 (putf): give value or values, not both")
    assertEquals(putf.location.flatMap(_.opIndex), Some(2))
    // `formula` is an alias of `value`, so it collides with `values` the same way
    val aliased =
      parseError("""[{"op":"putf","ref":"A1:A2","formula":"=1","values":["=1","=2"]}]""")
    assertEquals(aliased.message, "Object 1 (putf): give value or values, not both")
    // Either key alone still parses
    assertEquals(parseOk("""[{"op":"put","ref":"A1:A2","values":[1,2]}]""").ops.size, 1)
    assertEquals(parseOk("""[{"op":"putf","ref":"A1","formula":"=1"}]""").ops.size, 1)
  }

  test("batch: a format hint that is dropped warns FORMAT_HINT_IGNORED at the op, string or not") {
    // GH-475: a string that is neither a name nor a code is dropped and warns
    val typo = parseOk("""[{"op":"put","ref":"A1","value":1,"format":"curency"}]""")
    assertEquals(typo.warnings.map(_.code), Vector(WarningCode.FORMAT_HINT_IGNORED))
    assertEquals(typo.warnings.map(_.location.flatMap(_.opIndex)), Vector(Some(1)))
    assert(typo.warnings.head.message.startsWith("Object 1 (put): format 'curency'"), typo.warnings)
    // A non-string `format` was dropped in silence; it now warns with the same code, naming the value
    val number = parseOk(
      """[{"op":"merge","range":"A1:B1"},{"op":"putf","ref":"A1","value":"=1","format":1}]"""
    )
    assertEquals(number.warnings.map(_.code), Vector(WarningCode.FORMAT_HINT_IGNORED))
    assertEquals(number.warnings.map(_.location.flatMap(_.opIndex)), Vector(Some(2)))
    val message = number.warnings.head.message
    assert(message.startsWith("Object 2 (putf): format must be a string"), message)
    assert(message.contains("got 1"), message)
    number.ops match
      case Vector(_, BatchOp.PutFormula(_, _, format, _)) => assertEquals(format, None)
      case other => fail(s"unexpected ops: $other")
    // A real name or code is silent
    assertEquals(
      parseOk("""[{"op":"put","ref":"A1","value":1,"format":"percent"}]""").warnings.size,
      0
    )
  }

  test("batch: a non-array document is BATCH_JSON_INVALID (exit 2)") {
    BatchParser
      .parseBatchOperations("""{"op":"put","ref":"A1","value":1}""")
      .attempt
      .unsafeRunSync() match
      case Left(e: CliException) =>
        assertEquals(e.error.code, ErrorCode.BATCH_JSON_INVALID)
        assertEquals(e.getMessage, "Batch input must be a JSON array")
        assertEquals(e.error.exitCode, ExitCodes.usage)
      case other => fail(s"expected a CliException, got $other")
    assertEquals(parseError("""{"op":"put"}""").code, ErrorCode.BATCH_JSON_INVALID)
    val malformed = parseError("""[{"op": "put", "ref": "A1", value: unquoted}]""")
    assertEquals(malformed.code, ErrorCode.BATCH_JSON_INVALID)
    assert(malformed.message.startsWith("JSON parse error"), malformed.message)
  }

  test("batch: a shape error is BATCH_OP_INVALID carrying the op index") {
    val missingValue = parseError("""[{"op":"put","ref":"A1"}]""")
    assertEquals(missingValue.code, ErrorCode.BATCH_OP_INVALID)
    assertEquals(missingValue.message, "Object 1: Missing 'value' field")
    assertEquals(missingValue.location.flatMap(_.opIndex), Some(1))
    assertEquals(missingValue.exitCode, ExitCodes.usage)
    val notObject = parseError("""[{"op":"put","ref":"A1","value":1}, 42]""")
    assertEquals(notObject.code, ErrorCode.BATCH_OP_INVALID)
    assertEquals(notObject.location.flatMap(_.opIndex), Some(2))
    val noOp = parseError("""[{"ref":"A1"}]""")
    assertEquals(noOp.code, ErrorCode.BATCH_OP_INVALID)
    assertEquals(noOp.message, "Object 1: Missing or invalid 'op' field")
    val badRow = parseError("""[{"op":"rowheight","row":"two","height":9}]""")
    assertEquals(badRow.code, ErrorCode.BATCH_OP_INVALID)
    assert(badRow.message.contains("'row'"), badRow.message)
  }

  // ========== GH-663: every putf shape parses its formula at parse time ==========

  private val unterminated = "=SUM(A1:A2"

  test("GH-663: batch putf refuses an unparseable formula in every shape, at parse time") {
    val single = parseError(
      s"""[{"op":"merge","range":"C1:D1"},{"op":"putf","ref":"A3","value":"$unterminated"}]"""
    )
    assertEquals(single.code, ErrorCode.BATCH_OP_INVALID)
    assertEquals(single.exitCode, ExitCodes.usage)
    assertEquals(single.location.flatMap(_.opIndex), Some(2))
    assert(
      single.message.startsWith(s"Object 2 (putf): the formula does not parse\n$unterminated\n"),
      single.message
    )
    assert(single.message.contains("Unexpected end of formula at position"), single.message)

    val dragged =
      parseError(s"""[{"op":"putf","ref":"A3:A5","value":"$unterminated","from":"A3"}]""")
    assertEquals(dragged.code, ErrorCode.BATCH_OP_INVALID)
    assertEquals(dragged.location.flatMap(_.opIndex), Some(1))
    assert(
      dragged.message.startsWith(s"Object 1 (putf): the formula does not parse\n$unterminated\n"),
      dragged.message
    )

    val listed =
      parseError(s"""[{"op":"putf","ref":"A3:A4","values":["=A1*2","$unterminated"]}]""")
    assertEquals(listed.code, ErrorCode.BATCH_OP_INVALID)
    assertEquals(listed.location.flatMap(_.opIndex), Some(1))
    assert(
      listed.message
        .startsWith(s"Object 1 (putf) values[1]: the formula does not parse\n$unterminated\n"),
      listed.message
    )
    assert(listed.message.contains("Unexpected end of formula"), listed.message)

    // the `formula` alias walks the same gate
    val aliased = parseError(s"""[{"op":"putf","ref":"A3","formula":"$unterminated"}]""")
    assertEquals(aliased.code, ErrorCode.BATCH_OP_INVALID)
  }

  test("GH-663: batch putf refuses an unknown function with the verb's caret and suggestion") {
    val error = parseError("""[{"op":"putf","ref":"A3","value":"=FOOBAR(1)"}]""")
    assertEquals(error.code, ErrorCode.BATCH_OP_INVALID)
    // the verb's own rendering: formula, caret, reason (ParseError.formatWithContext)
    val full = "=FOOBAR(1)"
    val parseFailure = FormulaParser.parse(full).swap.getOrElse(fail("the parser accepted FOOBAR"))
    val verb = ParseError.formatWithContext(parseFailure, full).split("\n").toList
    assertEquals(verb.size, 3, verb)
    // …verbatim on its own lines under the op heading: the renderer prefixes only the first line
    // with `Error: `, so an indented or shifted caret would land under the wrong character
    // (PR #679 review)
    assertEquals(
      error.message.split("\n").toList,
      "Object 1 (putf): the formula does not parse" :: verb
    )
    assert(verb(2).startsWith("Unknown function 'FOOBAR' at position"), verb(2))
    assert(verb(2).contains("Did you mean: FLOOR"), verb(2))
    assertEquals(error.candidates, Vector("FLOOR"))
  }

  test("GH-669: the grammar the gate refused in 0.23 — unions, intersections, arrays — passes") {
    val formulas = List(
      "=SUM((A1,A2))",
      "=SUM((A1:A2,B1:B2))",
      "=INDEX((A1:B2,A1:C2),1,1,2)",
      "=AREAS((A1,B1))",
      "=SUM((A1:B2 B1:C2))",
      "=(A1:B2 B1:C2)",
      "=SUM((A1~A2))",
      "=TRUE()",
      "=FALSE()",
      "={1,2;3,4}",
      "=SUM({1,2;3,4})",
      "=Sheet1!A1:Sheet1!B2",
      "=NOT"
    )
    val ops = formulas.zipWithIndex
      .map((f, i) => s"""{"op":"putf","ref":"C${i + 1}","value":"$f"}""")
      .mkString("[", ",", "]")
    assertEquals(parseOk(ops).ops.size, formulas.size)
  }

  test(
    "GH-681: a drag's re-parse is total — a code-built op fails with a typed FORMULA_ERROR cause"
  ) {
    // parseBatchJson refuses this text (BATCH_OP_INVALID); an op built in code skips that gate
    val wb = Workbook(Sheet("Test").put(ARef.from0(0, 0), CellValue.Number(BigDecimal(1))))
    val ops = Vector(BatchOp.PutFormulaDragging("B1:B2", unterminated, "B1", None))
    val failure = BatchParser
      .applyBatchOperations(wb, wb.sheets.headOption, ops)
      .attempt
      .unsafeRunSync()
      .swap
      .getOrElse(fail("an unparseable drag must fail"))
    // the op-indexed BATCH_OP_FAILED every apply-time failure is, carrying the typed domain cause
    // and its hint rather than an unclassified message
    val error = CliError.fromThrowable(failure)
    assertEquals(error.code, ErrorCode.BATCH_OP_FAILED)
    assertEquals(error.cause.map(_.code), Some("FORMULA_ERROR"))
    assertEquals(error.hint, Some("check the formula with `xl eval`"))
    assert(error.message.startsWith("Object 1 (putf): Formula error in"), error.message)
    assert(error.message.contains("Unexpected end of formula"), error.message)
    // the shared expression both batch appliers (in memory and --stream) shift
    assertEquals(BatchParser.dragExpression(unterminated).left.map(_.code), Left("FORMULA_ERROR"))
    assert(BatchParser.dragExpression(" =A1*3 ").isRight)
  }

  test("GH-663: a parseable putf in every shape still passes, leading '=' optional") {
    val ok = parseOk(
      """[{"op":"putf","ref":"A3","value":"SUM(A1:A2)"},
         {"op":"putf","ref":"B1:B2","value":"=A1*2","from":"B1"},
         {"op":"putf","ref":"C1:C2","values":["=A1","A2"]}]"""
    )
    assertEquals(ok.ops.size, 3)
  }

  test("GH-669: batch putf accepts qualified plain table columns in every shape") {
    List(
      """[{"op":"putf","ref":"D1","value":"=SUM(Table1[Col])"}]""",
      """[{"op":"putf","ref":"D1:D3","value":"=COUNTIF(Table1[Col],1)","from":"D1"}]""",
      """[{"op":"putf","ref":"D1:D2","values":["=SUM(Table1[Col])","=ROWS(Table1[Col])"]}]"""
    ).foreach(json => assert(parseOk(json).ops.nonEmpty))
  }

  // ========== GH-895: removing a sheet's last hyperlink sticks in the saved file ==========

  for (label, json) <- Seq(
      "hyperlink with no target" -> """[{"op":"hyperlink","ref":"B7"}]""",
      "contents clear" -> """[{"op":"clear","range":"B7"}]"""
    )
  do
    test(s"GH-895 batch: $label removes a file's only hyperlink, and it stays removed") {
      val b7 = ARef.parse("B7").toOption.get
      val src = Files.createTempFile("gh895-src", ".xlsx")
      val jsonPath = Files.createTempFile("gh895", ".json")
      try
        val seeded = Sheet("Summary").put(
          com.tjclp.xl.cells
            .Cell(b7, CellValue.Text("Example link"))
            .withHyperlink("https://example.com/")
        )
        ExcelIO.instance[IO].write(Workbook(seeded), src).unsafeRunSync()
        val wb = ExcelIO.instance[IO].read(src).unsafeRunSync()
        Files.writeString(jsonPath, json)
        WriteCommands
          .batch(wb, wb.sheets.headOption, jsonPath.toString, outputPath, config)
          .unsafeRunSync()

        val reread = ExcelIO.instance[IO].read(outputPath).unsafeRunSync()
        assertEquals(reread.sheets.head.cells.get(b7).flatMap(_.hyperlink), None)
      finally
        Files.deleteIfExists(src)
        Files.deleteIfExists(jsonPath)
    }
