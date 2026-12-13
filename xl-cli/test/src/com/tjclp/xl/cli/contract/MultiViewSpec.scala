package com.tjclp.xl.cli.contract

import java.nio.charset.StandardCharsets.UTF_8
import java.nio.file.{Files, Path}

import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite

import com.tjclp.xl.{Sheet, Workbook, given}
import com.tjclp.xl.addressing.{Column, Row}
import com.tjclp.xl.cli.ViewFormat
import com.tjclp.xl.cli.read.{Reads, ReadTestKit, SheetSource}
import com.tjclp.xl.sheets.{ColumnProperties, RowProperties}

/** GH-1190: several windows of one workbook, in argv order, with independent results. */
class MultiViewSpec extends CatsEffectSuite:
  private val excel = ReadTestKit.excel

  private def book: Workbook =
    val data = Sheet("NY, CT")
      .put("A1" -> "City", "B1" -> "Code", "C1" -> "Count", "A2" -> "New\nYork", "C2" -> 32)
      .put("A3" -> "hidden", "B4" -> "hidden column", "C5" -> 42)
      .setRowProperties(Row.from0(2), RowProperties(hidden = true))
      .setColumnProperties(Column.from0(1), ColumnProperties(hidden = true))
    val quoted = Sheet("O'Brien! \"Q1\"").put("A1" -> "quoted", "B2" -> 123)
    Workbook(Vector(Sheet("Summary").put("A1" -> "Revenue"), data, quoted))
      .setSheetState(data.name, Some("hidden"))
      .flatMap(_.setSheetState(quoted.name, Some("veryHidden")))
      .fold(e => fail(e.message), identity)

  private def temp(ext: String): Resource[IO, Path] =
    Resource.make(IO.blocking(Files.createTempFile("xl-multi-view-", ext)))(p =>
      IO.blocking(Files.deleteIfExists(p)).void
    )

  private def fixture(ext: String) = temp(ext).evalTap { p =>
    if ext == ".xlsb" then excel.writeXlsb(book, p).map(_.fold(e => fail(e.message), identity))
    else excel.write(book, p)
  }

  private def success(run: CliRun): ujson.Value =
    assertEquals(run.exit, 0, run.stderr + run.stdout.take(500))
    assertEquals(run.stderr, "")
    ujson.read(run.stdout)

  private val quoted = """'O''Brien! "Q1"'!A1:D8"""
  private val data = "'NY, CT'!A1:D8"

  List(".xlsx", ".xlsb").foreach { ext =>
    test(s"$ext: multiple windows match separate JSON reads, including hidden tabs and lines") {
      fixture(ext).use { p =>
        val args = List("-f", p.toString)
        val requests = List(quoted, data, "Summary!A1:B1", data)
        val flags = List("--format", "json", "--skip-empty", "--limit", "4", "--max-cols", "3")
        List(Nil, List("--skip-hidden")).traverse_ { skip =>
          for
            singles <- requests.traverse(r =>
              CliHarness.run(args ++ List("view", r) ++ flags ++ skip, "").map(success)
            )
            bare <- CliHarness.run(args ++ List("view") ++ requests ++ flags ++ skip, "")
            streamed <- CliHarness.run(
              args ++ List("--stream", "--json", "view") ++ requests ++ flags ++ skip,
              ""
            )
          yield
            assertEquals(success(bare)("views").arr.toList, singles)
            val envelope = success(streamed)
            assert(envelope("ok").bool)
            assertEquals(envelope("warnings").arr.size, 0)
            val views = envelope("data")("views").arr.toList
            val window = views(1)
            assertEquals(window("hiddenRows"), ujson.Arr(3))
            assertEquals(window("hiddenCols"), ujson.Arr("B"))
            assertEquals(window("totalRows").num, 8d)
            assertEquals(window("totalCols").num, 4d)
            assertEquals(window("truncated").bool, true)
            assertEquals(
              window("rows").arr.map(_("row").num.toInt).toList,
              if skip.isEmpty then List(1, 2, 3, 4) else List(1, 2)
            )
            assertEquals(
              views.map(_("sheet").str),
              List("O'Brien! \"Q1\"", "NY, CT", "Summary", "NY, CT")
            )
            assertEquals(views, singles)
        }
      }
    }

    test(s"$ext: errors are local, even if every request fails") {
      fixture(ext).use { p =>
        val args = List("-f", p.toString, "--stream", "--json", "view")
        val bad = List("Missing!A1", "Summary!A0", "B2")
        for
          mixed <- CliHarness.run(args ++ List(data) ++ bad ++ List("summary!A1"), "")
          failed <- CliHarness.run(args ++ bad, "")
        yield
          val all = success(mixed)("data")("views").arr
          assertEquals(all.size, 5)
          assertEquals(all(0)("sheet").str, "NY, CT")
          assertEquals(all(4)("sheet").str, "Summary")
          val errors = success(failed)("data")("views").arr
          assertEquals(errors.toList, all.slice(1, 4).toList)
          assertEquals(
            errors.map(_("error")("code").str).toList,
            List("SHEET_NOT_FOUND", "INVALID_REFERENCE", "SHEET_REQUIRED")
          )
          assert(errors.forall(_("error")("message").str.nonEmpty))
      }
    }

    test(s"$ext: NDJSON emits independent records, even with newlines, header reads and spans") {
      fixture(ext).use { p =>
        val args = List(
          "-f",
          p.toString,
          "--stream",
          "-s",
          "NY, CT",
          "view",
          "A:C",
          "missing!A1",
          "A1:C3",
          "Summary!A1",
          "--header-row",
          "1",
          "--skip-empty",
          "--format"
        )
        for
          json <- CliHarness.run(args :+ "json", "")
          lines <- CliHarness.run(args :+ "ndjson", "")
        yield
          assertEquals(lines.exit, 0, lines.stderr)
          assertEquals(lines.stderr, "")
          assert(lines.stdout.endsWith("\n"))
          val views = lines.stdout.linesIterator.map(s => ujson.read(s)).toList
          assertEquals(views.size, 4)
          assertEquals(views, success(json)("views").arr.toList)
          assertEquals(views(0)("records")(0)("City").str, "New\nYork")
          assertEquals(views(1)("error")("code").str, "SHEET_NOT_FOUND")
          assertEquals(views(3)("records"), ujson.Arr())
      }
    }
  }

  test("chart sheets give one failed entry and no extra worksheet") {
    temp(".xlsm").use { p =>
      PreservedSheetsFixture.write(p) *> List(Nil, List("--stream")).traverse_ { flags =>
        val args = List("-f", p.toString, "--json", "view", "Chart!A1", "Data!A1")
        CliHarness.run(args ++ flags, "").map { run =>
          val entries = success(run)("data")("views").arr
          assertEquals(entries.size, 2)
          assertEquals(entries(0)("error")("code").str, "SHEET_NOT_FOUND")
          assertEquals(entries(1)("rows")(0)("cells")(0)("value").num, 7d)
        }
      }
    }
  }

  test("a missing workbook is a command failure even with invalid requests") {
    temp(".xlsx").use { p =>
      CliHarness
        .run(
          "-f",
          p.resolveSibling(p.getFileName.toString + ".absent").toString,
          "--stream",
          "--json",
          "view",
          "bad",
          "Missing!A1"
        )
        .map { run =>
          assertEquals(run.exit, 3, run.stderr)
          val result = ujson.read(run.stdout)
          assertEquals(result("error")("code").str, "IO_READ")
          assertEquals(result("data"), ujson.Null)
        }
    }
  }

  test("multi-view JSON preserves number lexemes and matches the materialised bytes") {
    val number = "12345678901234567"
    val sheet = Sheet("P&L").put("A1" -> BigDecimal(number), "A2" -> "x\ny")
    val source = SheetSource.inMemory(Workbook(Vector(sheet)))
    val requests = List("'P&L'!A1:B2", "Bad!A1", "A3", "A2")
    List(
      (ViewFormat.Json, OutputMode.Json),
      (ViewFormat.Json, OutputMode.Text),
      (ViewFormat.Ndjson, OutputMode.Text)
    ).traverse_ { (format, mode) =>
      val q = ReadTestKit.view(None, format, skipEmpty = true).copy(ranges = requests)
      for
        payload <- Reads.run(q, source, None, mode, _ => IO.unit)
        actual <- Render.stream(mode)(Outcome.ok("view", payload), "test").compile.string
        gathered <- Payload.materialise(payload)
      yield
        assert(actual.contains(s""""value": $number"""), actual)
        assertEquals(actual, Render(mode)(Outcome.ok("view", gathered), "test").stdout + "\n")
    }
  }

  test("bad counts and conflicting formats are command errors, not failed windows") {
    fixture(".xlsx").use { p =>
      val args = List("-f", p.toString, "--json", "view", data, quoted)
      List(List("--limit", "-1"), List("--format", "csv"), List("--format", "ndjson")).traverse_ {
        flags =>
          CliHarness.run(args ++ flags, "").map { run =>
            assertEquals(run.exit, 2, run.stderr)
            assertEquals(ujson.read(run.stdout)("error")("code").str, "USAGE")
          }
      }
    }
  }

  test("each window uses its own offset and consults -s only when unqualified") {
    fixture(".xlsx").use { p =>
      val args = List(
        "-f",
        p.toString,
        "-s",
        "Missing",
        "view",
        data,
        "A1:A3",
        "Summary!A1",
        quoted,
        "--offset",
        "1",
        "--limit",
        "1",
        "--max-cols",
        "2"
      )
      List(Nil, List("--stream")).traverse_ { flags =>
        CliHarness.run(args ++ flags, "").map { run =>
          val windows = success(run)("views").arr
          assertEquals(windows(0)("range").str, "A2:B2")
          assertEquals(windows(1)("error")("code").str, "SHEET_NOT_FOUND")
          assertEquals(windows(2)("error")("code").str, "USAGE")
          assertEquals(windows(3)("range").str, "A2:B2")
        }
      }
    }
  }

  test("a single qualified range keeps the old JSON shape and error exit") {
    fixture(".xlsx").use { p =>
      val args = List("-f", p.toString, "--stream", "--json", "view")
      for
        single <- CliHarness.run(args :+ "Summary!A1", "")
        invalid <- CliHarness.run(args :+ "Missing!A1", "")
        ndjson <- CliHarness.run(
          "-f",
          p.toString,
          "--stream",
          "view",
          "Summary!A1",
          "--format",
          "ndjson"
        )
      yield
        val data = success(single)("data")
        assertEquals(data.obj.keySet.toSet, Set("sheet", "range", "rows"))
        assertEquals(data, success(ndjson))
        assertEquals(invalid.exit, 3)
        assertEquals(ujson.read(invalid.stdout)("error")("code").str, "SHEET_NOT_FOUND")
    }
  }

  test("a bad worksheet after the first row leaves valid JSON and does not block the next sheet") {
    fixture(".xlsx").use { p =>
      val malformed =
        """<worksheet><sheetData><row r="1"><c r="A1"><v>9</v></c></row><row r="2"><c></row>"""
      for
        _ <- ReadTestKit.rewriteZip(p) { (name, bytes) =>
          if name == "xl/worksheets/sheet2.xml" then malformed.getBytes(UTF_8) else bytes
        }
        run <- CliHarness.run(
          "-f",
          p.toString,
          "--stream",
          "--json",
          "view",
          "Summary!A1",
          "'NY, CT'!A1:A2",
          quoted
        )
      yield
        val views = success(run)("data")("views").arr
        assertEquals(views(0)("sheet").str, "Summary")
        assertEquals(views(1)("error")("code").str, "IO_READ")
        assertEquals(views(2)("sheet").str, "O'Brien! \"Q1\"")
    }
  }

  test("evaluation warnings and strict failures stay with the affected request") {
    temp(".xlsx").use { p =>
      val args = List("-f", p.toString, "--json", "view", "Data!A1", "Data!B1", "--eval")
      for
        _ <- excel.write(TestFixtures.circularBook(), p)
        advisory <- CliHarness.run(args, "")
        strict <- CliHarness.run(args :+ "--strict", "")
        streamed <- CliHarness.run(args :+ "--stream", "")
      yield
        val views = success(advisory)("data")("views").arr
        assertEquals(views(0)("warnings")(0)("code").str, "EVAL_FAILED")
        assert(!views(1).obj.contains("warnings"))
        val gated = success(strict)("data")("views").arr
        assertEquals(gated(0)("error")("code").str, "RECALC_GATE")
        assertEquals(gated(1), views(1))
        assertEquals(streamed.exit, 2)
        assertEquals(ujson.read(streamed.stdout)("error")("code").str, "UNSUPPORTED_IN_STREAM")
    }
  }

  test("an unreadable workbook fails before emitting a multi-view prefix") {
    temp(".xlsx").use { p =>
      CliHarness.run("-f", p.toString, "--stream", "--json", "view", data, quoted).map { run =>
        assertEquals(run.exit, 3)
        val doc = ujson.read(run.stdout)
        assertEquals(doc("error")("code").str, "IO_READ")
        assertEquals(doc("data"), ujson.Null)
      }
    }
  }
