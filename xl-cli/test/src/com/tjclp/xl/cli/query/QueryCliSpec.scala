package com.tjclp.xl.cli.query

import java.nio.file.{Files, Path}

import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite

import com.tjclp.xl.cli.contract.{CliHarness, TestFixtures}

/** `xl query` through the real command tree: text, the `--json` envelope, usage and read errors. */
class QueryCliSpec extends CatsEffectSuite:

  private val books = Set(
    "acme_pnl_fy2025.xlsx",
    "dunmore_board_summary_q3_2025.xlsx",
    "acme_lbo_model.xlsx",
    "dunmore_lbo_model.xlsx",
    "everline_pnl_fy2025.xlsb",
    "everline_budget_2026.xlsx",
    "acme_headcount_plan_2026.xlsx",
    "harbor_headcount_plan_2026.xlsx"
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

  test("`<label> in <period> for <Entity>` keeps the entity and answers from its workbooks") {
    for
      revenue <- CliHarness.run(
        "query",
        "revenue in Q3 2025 for Acme",
        "--dir",
        dir.toString,
        "--json"
      )
      heads <- CliHarness.run(
        "query",
        "Engineering headcount in Jun 2026 for Harbor",
        "--dir",
        dir.toString,
        "--json"
      )
    yield
      val r = ujson.read(revenue.stdout)("data")
      assertEquals(r("parsed")("entity").arr.map(_.str).toVector, Vector("acme"))
      assertEquals(r("status").str, "ok", r.toString)
      assertEquals(r("answer")("ref").str, "'P&L'!E10")
      val h = ujson.read(heads.stdout)("data")
      assertEquals(h("status").str, "ok", h.toString)
      assert(h("answer")("file").str.endsWith("harbor_headcount_plan_2026.xlsx"), h.toString)
  }

  test("--max-workbooks: matching workbooks left unsearched give a list, a count and a warning") {
    CliHarness
      .run("query", "Q3 2025 EBITDA", "--dir", dir.toString, "--max-workbooks", "3", "--json")
      .flatMap { json =>
        CliHarness
          .run("query", "Q3 2025 EBITDA", "--dir", dir.toString, "--max-workbooks", "3")
          .map { text =>
            val env = ujson.read(json.stdout)
            val data = env("data")
            assertEquals(data("status").str, "ambiguous")
            assertEquals(data("reason").str, "unsearched")
            assertEquals(data("answer"), ujson.Null)
            assertEquals(data("unsearchedWorkbooks").num, (books.size - 3).toDouble)
            assertEquals(data("workbooks").arr.size, 3)
            assert(data("candidates").arr.exists(_("ref").str == "'P&L'!E42"), data.toString)
            assert(env("warnings").arr.exists(_("code").str == "TRUNCATED"), env.toString)
            assert(text.stdout.contains(s"${books.size - 3} more match"), text.stdout)
          }
      }
  }

  test("-s, --range and --header-row limit where the answer and its labels may be") {
    val file = dir.resolve("acme_pnl_fy2025.xlsx").toString
    def data(args: String*) =
      CliHarness
        .run(("-f" +: file +: "query" +: args :+ "--json")*)
        .map(r => ujson.read(r.stdout)("data"))
    for
      summary <- data("Q3 EBITDA", "-s", "Summary")
      inRange <- data("Q3 EBITDA", "--range", "B1:F60")
      noLabel <- data("Q3 EBITDA", "--range", "C1:F60")
      header4 <- data("Q3 EBITDA", "--header-row", "4", "-s", "P&L")
      header2 <- data("Q3 EBITDA", "--header-row", "2", "-s", "P&L")
    yield
      assertEquals(summary("answer")("ref").str, "Summary!E18")
      assertEquals(inRange("answer")("ref").str, "'P&L'!E42")
      // the row label B42 lies outside C1:F60
      assertEquals(noLabel("status").str, "not_found")
      assertEquals(header4("answer")("ref").str, "'P&L'!E42")
      assertNotEquals(header2("status").str, "ok")
  }

  test("--candidates: runners-up beside the answer, capped") {
    CliHarness
      .run("query", "Q3 EBITDA for Acme", "--dir", dir.toString, "--candidates", "2", "--json")
      .map { run =>
        val data = ujson.read(run.stdout)("data")
        assertEquals(data("status").str, "ok")
        assert(data("candidates").arr.nonEmpty && data("candidates").arr.size <= 2, data.toString)
      }
  }

  test("the answer carries the sheet title's unit apart; a percent or a multiple never gets it") {
    def answer(q: String) =
      CliHarness
        .run("query", q, "--dir", dir.toString, "--json")
        .map(r => ujson.read(r.stdout)("data")("answer"))
    for
      ebitda <- answer("Q3 EBITDA for Acme")
      margin <- answer("Acme EBITDA margin Q3")
      multiple <- answer("Acme entry EV/EBITDA multiple")
      tax <- answer("Acme tax rate")
    yield
      assertEquals(ebitda("unit"), ujson.Null)
      assertEquals(ebitda("sheetUnit").str, "$ in millions")
      assertEquals(margin("ref").str, "'P&L'!E43")
      assertEquals((margin("unit"), margin("sheetUnit")), (ujson.Null, ujson.Null))
      assertEquals(multiple("unit").str, "x")
      assertEquals((tax("unit"), tax("sheetUnit")), (ujson.Null, ujson.Null))
  }

  test("one cell of several workbooks with no company named: the list says so") {
    CliHarness.run("query", "tax rate", "--dir", dir.toString).map { run =>
      val lines = run.stdout.linesIterator.toVector
      assertEquals(
        lines.headOption,
        Some(
          "ambiguous (close_scores): the same cell matches in several workbooks (name the company)"
        )
      )
      assert(
        lines.exists(_.contains("also at: dunmore_lbo_model.xlsx:Assumptions!C12")),
        run.stdout
      )
    }
  }

  test("a `YoY %` column on a `Revenue ($mm)` row has no unit") {
    CliHarness.run("query", "Dunmore revenue YoY %", "--dir", dir.toString, "--json").map { run =>
      val answer = ujson.read(run.stdout)("data")("answer")
      assertEquals(answer("columnLabel")("text").str, "YoY %")
      assertEquals((answer("unit"), answer("sheetUnit")), (ujson.Null, ujson.Null))
    }
  }

  test("cost of goods sold, cost of sales and COGS find the `Total COGS` row") {
    val qs = Vector("cost of goods sold", "cost of sales", "COGS").map(w => s"Everline $w Q1 2025")
    qs.traverse(q => CliHarness.run("query", q, "--dir", dir.toString, "--json")).map { runs =>
      runs.foreach { run =>
        val answer = ujson.read(run.stdout)("data")("answer")
        assertEquals(answer("ref").str, "'P&L'!C16", run.stdout)
      }
    }
  }

  test("possessive and `in <Sheet> for <Entity>` phrasings") {
    for
      possessive <- CliHarness.run("query", "Acme's Q3 EBITDA", "--dir", dir.toString, "--json")
      sheet <- CliHarness.run(
        "query",
        "Q3 EBITDA in Summary for Acme",
        "--dir",
        dir.toString,
        "--json"
      )
      sheetOf <- CliHarness.run(
        "query",
        "Q3 EBITDA in Summary of Acme",
        "--dir",
        dir.toString,
        "--json"
      )
    yield
      assertEquals(ujson.read(possessive.stdout)("data")("answer")("ref").str, "'P&L'!E42")
      assertEquals(ujson.read(sheet.stdout)("data")("answer")("ref").str, "Summary!E18")
      assertEquals(ujson.read(sheetOf.stdout)("data")("answer")("ref").str, "Summary!E18")
  }

  test("a budget or forecast question is not answered from actuals (`FY25 Total`, `Var`)") {
    val qs = Vector("Acme budget revenue FY25", "Everline Q3 2026 forecast revenue variance")
    qs.traverse(q => CliHarness.run("query", q, "--dir", dir.toString, "--json")).map { runs =>
      runs.foreach { run =>
        val data = ujson.read(run.stdout)("data")
        assertEquals(data("status").str, "not_found", run.stdout)
        assertEquals(data("answer"), ujson.Null)
      }
    }
  }

  test("a capped search with no match is not_found (unsearched), not no_label") {
    CliHarness
      .run("query", "Q3 EBITDA for Acme", "--dir", dir.toString, "--max-workbooks", "1", "--json")
      .map { run =>
        val data = ujson.read(run.stdout)("data")
        assertEquals(data("reason").str, "unsearched", data.toString)
        assertEquals(data("answer"), ujson.Null)
      }
  }

  test("-f with a company the workbook does not name: answered, with a warning") {
    val file = dir.resolve("everline_pnl_fy2025.xlsb").toString
    CliHarness.run("-f", file, "query", "Q3 EBITDA for Acme", "--json").map { run =>
      val env = ujson.read(run.stdout)
      assert(
        env("warnings").arr.exists(_("message").str.contains("'acme' matches neither")),
        env.toString
      )
    }
  }

  test("an unreadable workbook under --dir is skipped with one warning") {
    Resource
      .make(IO.blocking(Files.createTempDirectory("xl-query-bad-")))(TestFixtures.delete)
      .use { bad =>
        for
          _ <- QueryFixtures.writeAll(bad, Set("acme_pnl_fy2025.xlsx"))
          _ <- IO.blocking(Files.writeString(bad.resolve("acme_broken.xlsx"), "not a workbook"))
          run <- CliHarness.run("query", "Q3 EBITDA for Acme", "--dir", bad.toString, "--json")
        yield
          val env = ujson.read(run.stdout)
          assertEquals(env("data")("answer")("ref").str, "'P&L'!E42")
          val broken = env("warnings").arr.filter(_("message").str.contains("acme_broken.xlsx"))
          assertEquals(broken.size, 1, env.toString)
      }
  }

  test("--dir before the verb: the hint says where it goes") {
    CliHarness.run("--dir", dir.toString, "query", "Q3 EBITDA for Acme").map { run =>
      assertEquals(run.exit, 2)
      assert(run.stderr.contains("--dir is an option of query"), run.stderr)
    }
  }

  private def withLayouts[A](f: Path => IO[A]): IO[A] =
    Resource
      .make(IO.blocking(Files.createTempDirectory("xl-query-layouts-")))(TestFixtures.delete)
      .use(d => QueryFixtures.writeLayouts(d) *> f(d))

  private def data(args: String*): IO[ujson.Value] =
    CliHarness.run(args*).map(run => ujson.read(run.stdout)("data"))

  test("a link answers with the cell it reads from; a sheet hint keeps the link") {
    withLayouts { d =>
      for
        source <- data("query", "Pembroke liquidity headroom", "--dir", d.toString, "--json")
        link <- data(
          "query",
          "Pembroke liquidity headroom in Dashboard",
          "--dir",
          d.toString,
          "--json"
        )
        text <- CliHarness.run("query", "Pembroke liquidity headroom", "--dir", d.toString)
      yield
        val a = source("answer")
        assertEquals(a("ref").str, "Debt!D10")
        assertEquals(a("formula").str, "=75-D9")
        assertEquals(a("matchedAt").str, "Dashboard!C4")
        assertEquals(a("alsoAt").arr.map(_.str).toVector, Vector("Dashboard!C4", "Summary!D5"))
        assertEquals(a("rowLabel")("text").str, "Liquidity headroom")
        assertEquals(a("precedents")(0)("ref").str, "Debt!D9")
        val l = link("answer")
        assertEquals(l("ref").str, "Dashboard!C4")
        assertEquals(l("matchedAt"), ujson.Null)
        assertEquals(l("source").str, "Debt!D10")
        assert(text.stdout.contains("labels at: Dashboard!C4"), text.stdout)
    }
  }

  test("a link with a stale cache, or to its own sheet, stays the answer") {
    Resource
      .make(IO.blocking(Files.createTempDirectory("xl-query-links-")))(TestFixtures.delete)
      .use { d =>
        import com.tjclp.xl.{*, given}
        import com.tjclp.xl.addressing.ARef
        import com.tjclp.xl.cells.CellValue
        def at(a1: String) = ARef.parse(a1).fold(e => sys.error(e), identity)
        def cached(expr: String, v: Int) =
          CellValue.Formula(expr, Some(CellValue.Number(BigDecimal(v))))
        val data1 = Sheet("Data")
          .put(at("A2"), CellValue.Text("Revenue"))
          .put(at("B2"), CellValue.Number(BigDecimal(100)))
          .put(at("A3"), CellValue.Text("Opening cash"))
          .put(at("B3"), CellValue.Number(BigDecimal(5)))
          .put(at("A4"), CellValue.Text("Closing cash"))
          .put(at("B4"), cached("B3", 5))
        val summary = Sheet("Summary")
          .put(at("A2"), CellValue.Text("Headline revenue"))
          .put(at("B2"), cached("Data!B2", 90))
        for
          _ <- com.tjclp.xl.io.ExcelIO
            .instance[IO]
            .write(Workbook(Vector(data1, summary)), d.resolve("acme_links.xlsx"))
          stale <- data("query", "Acme headline revenue", "--dir", d.toString, "--json")
          own <- data("query", "Acme closing cash", "--dir", d.toString, "--json")
        yield
          assertEquals(stale("answer")("ref").str, "Summary!B2")
          assertEquals(stale("answer")("matchedAt"), ujson.Null)
          assertEquals(own("answer")("ref").str, "Data!B4")
      }
  }

  test("a sheet wider than 200 columns is searched whole; the cell budget still clips") {
    withLayouts { d =>
      CliHarness.run("query", "Tamarack revenue Mar 2029", "--dir", d.toString, "--json").map {
        run =>
          val env = ujson.read(run.stdout)
          assertEquals(env("data")("answer")("cell").str, "HX6")
          assertEquals(env("data")("truncatedSheets").arr.size, 0)
          assert(!env("warnings").arr.exists(_("code").str == "TRUNCATED"), env.toString)
      }
    } *> IO {
      val wide = com.tjclp.xl.addressing.CellRange.parse("A1:ZZ6").toOption.get
      assertEquals(CellQuery.clip(wide), wide)
      val big = com.tjclp.xl.addressing.CellRange.parse("A1:OJ9000").toOption.get
      // 5,000 rows leave room for 300 columns
      assertEquals(CellQuery.clip(big).toA1, "A1:KN5000")
    }
  }

  test("near matches carry their unmatched words") {
    withLayouts { d =>
      data("query", "Larkspur total revenue FY2025", "--dir", d.toString, "--json").map { data =>
        assertEquals(data("answer")("cell").str, "S8")
        assertEquals(data("answer")("unmatched").arr.map(_.str).toVector, Vector("total"))
      }
    }
  }

  test("`by store` needs a store label of the cell: the file name does not give the breakdown") {
    Resource
      .make(IO.blocking(Files.createTempDirectory("xl-query-by-")))(TestFixtures.delete)
      .use { d =>
        import com.tjclp.xl.{*, given}
        import com.tjclp.xl.addressing.ARef
        import com.tjclp.xl.cells.CellValue
        def at(a1: String) = ARef.parse(a1).fold(e => sys.error(e), identity)
        val kpis = Sheet("KPIs")
          .put(at("A1"), CellValue.Text("Tansy Goods"))
          .put(at("C4"), CellValue.Text("FY2025"))
          .put(at("B5"), CellValue.Text("Revenue"))
          .put(at("C5"), CellValue.Number(BigDecimal(9900)))
          .put(at("B6"), CellValue.Text("Stores"))
          .put(at("C6"), CellValue.Number(BigDecimal(96)))
        for
          _ <- com.tjclp.xl.io.ExcelIO
            .instance[IO]
            .write(Workbook(Vector(kpis)), d.resolve("tansy_store_kpis.xlsx"))
          by <- data("query", "Tansy revenue by store FY2025", "--dir", d.toString, "--json")
          plain <- data("query", "Tansy revenue FY2025", "--dir", d.toString, "--json")
        yield
          assertEquals(by("status").str, "not_found")
          assertEquals(plain("answer")("cell").str, "C5")
      }
  }
