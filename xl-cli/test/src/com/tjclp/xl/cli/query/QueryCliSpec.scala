package com.tjclp.xl.cli.query

import java.nio.file.{Files, Path}

import cats.effect.{IO, Resource}
import munit.CatsEffectSuite

import com.tjclp.xl.cli.contract.{CliHarness, TestFixtures}

/** `xl query` through the real command tree: text, the `--json` envelope, usage and read errors. */
class QueryCliSpec extends CatsEffectSuite:

  private val books = Set(
    "acme_pnl_fy2025.xlsx",
    "acme_lbo_model.xlsx",
    "dunmore_lbo_model.xlsx",
    "everline_pnl_fy2025.xlsb",
    "everline_budget_2026.xlsx"
  )

  private val fixtures = ResourceSuiteLocalFixture(
    "query-fixtures",
    Resource.make(
      IO.blocking(Files.createTempDirectory("xl-query-")).flatTap(QueryFixtures.writeAll(_, books))
    )(TestFixtures.delete)
  )

  override def munitFixtures = List(fixtures)

  private def dir: Path = fixtures()

  test("text: the answer, its formula, labels, the folded link and what it reads") {
    CliHarness.run("query", "Q3 EBITDA for Acme", "--dir", dir.toString).map { run =>
      assertEquals(run.exit, 0, run.stderr)
      val lines = run.stdout.linesIterator.toVector
      assertEquals(lines.headOption, Some("'P&L'!E42 = 47.1    acme_pnl_fy2025.xlsx"))
      assert(lines.contains("formula: =SUM(E35:E38)"), run.stdout)
      assert(lines.contains("also at: Summary!E18"), run.stdout)
      assert(
        run.stdout.contains("row: EBITDA (B42)   column: Q3 / Fiscal Year 2025 (E4)"),
        run.stdout
      )
    }
  }

  test("--json: the envelope carries the answer object") {
    CliHarness.run("query", "Q3 EBITDA for Acme in Summary", "--dir", dir.toString, "--json").map {
      run =>
        assertEquals(run.exit, 0, run.stderr)
        val env = ujson.read(run.stdout)
        assertEquals(env("ok").bool, true)
        assertEquals(env("verb").str, "query")
        val data = env("data")
        assertEquals(data("status").str, "ok")
        assertEquals(data("answer")("ref").str, "Summary!E18")
        assertEquals(data("answer")("formula").str, "='P&L'!E42")
        assertEquals(data("answer")("precedents")(0)("ref").str, "'P&L'!E42")
        assertEquals(data("parsed")("sheet").str, "Summary")
    }
  }

  test("--return prunes the cell fields; -f searches one workbook") {
    val file = dir.resolve("dunmore_lbo_model.xlsx").toString
    CliHarness.run("-f", file, "query", "Dunmore MOIC", "--return", "value", "--json").map { run =>
      assertEquals(run.exit, 0, run.stderr)
      val answer = ujson.read(run.stdout)("data")("answer")
      assertEquals(answer("ref").str, "Returns!C8")
      assert(answer.obj.contains("value"))
      assert(!answer.obj.contains("formula") && !answer.obj.contains("precedents"), answer.toString)
    }
  }

  test("ambiguous and not_found are results (exit 0)") {
    for
      ambiguous <- CliHarness.run("query", "Everline Q3 revenue", "--dir", dir.toString)
      missing <- CliHarness.run("query", "Acme customer churn Q3 2025", "--dir", dir.toString)
    yield
      assertEquals(ambiguous.exit, 0)
      assert(ambiguous.stdout.startsWith("ambiguous (period)"), ambiguous.stdout)
      assertEquals(missing.exit, 0)
      assert(missing.stdout.startsWith("not found (no_label)"), missing.stdout)
  }

  test("usage: no --dir or -f, both, a bad --return (exit 2); an unreadable -f is exit 3") {
    val file = dir.resolve("acme_pnl_fy2025.xlsx").toString
    for
      none <- CliHarness.run("query", "Q3 EBITDA for Acme")
      both <- CliHarness.run("-f", file, "query", "x", "--dir", dir.toString)
      badReturn <- CliHarness.run("query", "x", "--dir", dir.toString, "--return", "colour")
      unreadable <- CliHarness.run("-f", dir.resolve("missing.xlsx").toString, "query", "x")
      json <- CliHarness.run("query", "x", "--json")
    yield
      assertEquals(none.exit, 2)
      assert(none.stderr.contains("code: USAGE"), none.stderr)
      assertEquals(both.exit, 2)
      assertEquals(badReturn.exit, 2)
      assert(badReturn.stderr.contains("colour"), badReturn.stderr)
      assertEquals(unreadable.exit, 3, unreadable.stderr)
      assertEquals(ujson.read(json.stdout)("error")("code").str, "USAGE")
  }
