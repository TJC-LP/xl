package com.tjclp.xl.cli

import munit.FunSuite

import java.nio.file.{Files, Path}

import cats.effect.unsafe
import com.tjclp.xl.{Sheet, Workbook}
import com.tjclp.xl.cli.commands.WriteCommands
import com.tjclp.xl.cli.contract.{CliException, ErrorCode}
import com.tjclp.xl.cli.helpers.BatchParser
import com.tjclp.xl.ooxml.writer.WriterConfig

/**
 * #1103: Excel opens a file that stores CELL("row", A2) but refuses one that stores CELL with a
 * value or an empty argument as its reference (an automation open fails), although typing it gives
 * `#VALUE!`. putf and batch putf refuse the text instead of writing a book Excel cannot load.
 */
class CellStoredReferenceCliSpec extends FunSuite:

  given unsafe.IORuntime = unsafe.IORuntime.global

  private val outputPath: Path = Files.createTempFile("xl-cell-ref", ".xlsx")
  private val config: WriterConfig = WriterConfig.default

  override def afterEach(context: AfterEach): Unit =
    if Files.exists(outputPath) then Files.delete(outputPath)

  private def putf(formula: String): Unit =
    val wb = Workbook(Sheet("S"))
    WriteCommands
      .putFormula(wb, Some(wb.sheets.head), "B1", List(formula), outputPath, config)
      .unsafeRunSync()

  private val refused = List(
    "=CELL(\"row\",\"x\")",
    "=CELL(\"row\",1+1)",
    "=CELL(\"row\",)",
    "=1+CELL(\"row\",2)",
    "=IF(A1>0,CELL(\"col\",\"x\"),0)"
  )

  refused.foreach { formula =>
    test(s"putf refuses $formula and writes nothing") {
      val error = intercept[Exception](putf(formula))
      assert(error.getMessage.contains("no cell reference"), error.getMessage)
      assert(!Files.exists(outputPath) || Files.size(outputPath) == 0L, "nothing must be written")
    }
  }

  test("putf keeps a CELL whose second argument is, or may be, a reference") {
    List(
      "=CELL(\"row\",A2)",
      "=CELL(\"row\")",
      "=CELL(\"row\",INDEX(A1:A3,2))",
      "=CELL(\"width\",Sheet2!B2)"
    ).foreach { formula =>
      putf(formula)
      assert(Files.size(outputPath) > 0L, formula)
    }
  }

  test("batch putf refuses it at parse time, so --dry-run refuses the same text") {
    refused.foreach { formula =>
      val json = s"""[{"op":"putf","ref":"B1","formula":${ujson.Str(formula)}}]"""
      BatchParser.parseBatchJson(json) match
        case Left(err: CliException) =>
          assertEquals(err.error.code, ErrorCode.BATCH_OP_INVALID)
          assert(err.getMessage.contains("no cell reference"), err.getMessage)
        case Left(other) => fail(s"expected a typed CliException, got $other")
        case Right(_) => fail(s"batch putf must refuse $formula")
    }
  }
