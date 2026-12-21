package com.tjclp.xl.cli.contract

import java.nio.file.{Files, Path}

import cats.effect.{IO, Resource}
import munit.CatsEffectSuite

import com.tjclp.xl.cli.{Cli, CliIO}

/**
 * The global `--json` flag end to end (ADR-017 §2.4), through the in-process harness: every verb,
 * success or failure, prints exactly one envelope on stdout; `--format json` payloads ride inside
 * it unchanged (as text — no number is re-parsed); a pass-through verb with no `--format` uses its
 * JSON payload format; failures put one `Error: <message>` line on stderr while signals (findings,
 * gates) print nothing there; and every envelope validates against `envelope.schema.json`.
 */
class EnvelopeSpec extends CatsEffectSuite:

  private val fixtures = ResourceSuiteLocalFixture(
    "envelope-fixtures",
    Resource.make(TestFixtures.materialize)(TestFixtures.delete)
  )

  override def munitFixtures = List(fixtures)

  private def file(name: String): String = fixtures().resolve(name).toString

  /**
   * The envelope a run printed: stdout must be exactly one indented JSON document (plus the final
   * newline), valid against the schema, with the seven keys.
   */
  private def envelope(run: CliRun): ujson.Obj =
    val parsed = ujson.read(run.stdout)
    EnvelopeSchema.assertValid(parsed)
    // reformat, not read-then-write: the comparison must not round a 17-digit integer either
    assertEquals(
      run.stdout,
      ujson.reformat(run.stdout, indent = 2) + "\n",
      "stdout is the envelope alone"
    )
    assertEquals(
      parsed.obj.keys.toList,
      List("ok", "exitCode", "verb", "version", "data", "warnings", "error")
    )
    assertEquals(parsed("exitCode"), ujson.Num(run.exit), "exitCode mirrors the process exit code")
    assertEquals(parsed("ok"), ujson.Bool(parsed("error") == ujson.Null), "ok ⇔ error == null")
    parsed.obj

  private def oneErrorLine(run: CliRun, message: String): Unit =
    assertEquals(run.stderr, s"Error: $message\n", "one Error: line on stderr, nothing else")

  // ---------------------------------------------------------------------------------------------
  // Payload pass-through and the legacy Text bridge
  // ---------------------------------------------------------------------------------------------

  /**
   * The `data` block of an envelope as TEXT: `bare` reformatted to the envelope's indentation and
   * depth — what [[Render.json]] splices — so the comparison is lexeme for lexeme, never through a
   * ujson tree.
   */
  private def dataBlock(bare: String): String =
    "  \"data\": " + ujson.reformat(bare, indent = 2).replace("\n", "\n  ") + ",\n"

  test("view --json: data equals what view --format json prints bare, lexeme for lexeme") {
    val simple = file("simple.xlsx")
    for
      bare <- CliHarness.run("-f", simple, "-s", "Data", "view", "A1:C4", "--format", "json")
      wrapped <- CliHarness
        .run("-f", simple, "-s", "Data", "--json", "view", "A1:C4", "--format", "json")
    yield
      assertEquals(bare.exit, 0, bare.stderr)
      assertEquals(wrapped.exit, 0, wrapped.stderr)
      val e = envelope(wrapped)
      assertEquals(e("ok"), ujson.True)
      assertEquals(e("verb"), ujson.Str("view"))
      assert(wrapped.stdout.contains(dataBlock(bare.stdout)), wrapped.stdout)
      assertEquals(wrapped.stderr, "")
  }

  test("view --json without --format: data is the JSON payload, as with --format json") {
    val simple = file("simple.xlsx")
    for
      bare <- CliHarness.run("-f", simple, "-s", "Data", "view", "A1:B2", "--format", "json")
      wrapped <- CliHarness.run("-f", simple, "-s", "Data", "--json", "view", "A1:B2")
      text <- CliHarness.run("-f", simple, "-s", "Data", "view", "A1:B2")
    yield
      val e = envelope(wrapped)
      assertEquals(e("data")("sheet"), ujson.Str("Data"))
      assertEquals(e("data")("range"), ujson.Str("A1:B2"))
      assert(wrapped.stdout.contains(dataBlock(bare.stdout)), wrapped.stdout)
      // and text mode still defaults to the markdown table
      assert(text.stdout.startsWith("|   | A"), text.stdout)
  }

  test("view --json --format csv: an explicit text format still rides as data.text") {
    for
      text <- CliHarness
        .run("-f", file("simple.xlsx"), "-s", "Data", "view", "A1:B2", "--format", "csv")
      wrapped <- CliHarness
        .run("-f", file("simple.xlsx"), "-s", "Data", "--json", "view", "A1:B2", "--format", "csv")
      markdown <- CliHarness
        .run("-f", file("simple.xlsx"), "-s", "Data", "--json", "view", "A1:B2", "--format", "md")
    yield
      val e = envelope(wrapped)
      assertEquals(e("data")("text"), ujson.Str(text.stdout.stripSuffix("\n")))
      assertEquals(e("data")("saved"), ujson.Null)
      assertEquals(e("data")("written"), ujson.False)
      assert(envelope(markdown)("data")("text").str.startsWith("|   | A"), markdown.stdout)
  }

  test("a 17-digit integer keeps every digit in data: view, eval and evala") {
    val precise = file("precise.xlsx")
    val digits = "12345678901234567"
    for
      bare <- CliHarness.run("-f", precise, "view", "A1:A1", "--format", "json")
      view <- CliHarness.run("-f", precise, "--json", "view", "A1:A1")
      eval <- CliHarness.run("-f", precise, "--json", "eval", "=A1")
      constant <- CliHarness.run("--json", "eval", s"=$digits")
      evala <- CliHarness.run("-f", precise, "--json", "evala", "=TRANSPOSE(A1:A1)")
    yield
      assert(bare.stdout.contains(s"\"value\": $digits,"), bare.stdout)
      List("view" -> view, "eval" -> eval, "eval constant" -> constant, "evala" -> evala).foreach {
        (verb, run) =>
          assertEquals(run.exit, 0, s"$verb: ${run.stderr}")
          envelope(run)
          assert(run.stdout.contains(s"\"value\": $digits,"), s"$verb:\n${run.stdout}")
          assert(!run.stdout.contains("12345678901234568"), s"$verb rounded:\n${run.stdout}")
      }
      assertEquals(envelope(eval)("data")("result")("type"), ujson.Str("number"))
      assertEquals(envelope(evala)("data")("spillRange"), ujson.Str("Z1000:Z1000"))
  }

  test("--json never alters text-mode stdout: data.text is the text run's stdout") {
    val simple = file("simple.xlsx")
    // (global flags, verb and its arguments): --json goes between the two
    val cases: List[(List[String], List[String])] = List(
      (List("-f", simple), List("search", "Hello")),
      (List("-f", simple, "-s", "Data"), List("cell", "B4")),
      (List("-f", simple, "-s", "Data"), List("stats", "B1:B3")),
      (List("-f", simple), List("sheets")),
      (List("-f", simple, "-s", "Data"), List("bounds")),
      (Nil, List("eval", "=1+1"))
    )
    cases.foldLeft(IO.unit) { case (acc, (globals, rest)) =>
      acc *> {
        for
          text <- CliHarness.run(globals ++ rest, "")
          wrapped <- CliHarness.run(globals ++ ("--json" :: rest), "")
        yield
          assertEquals(text.exit, 0, s"$rest: ${text.stderr}")
          assertEquals(wrapped.exit, 0, s"$rest --json: ${wrapped.stderr}")
          val e = envelope(wrapped)
          e("data") match
            case obj: ujson.Obj if obj.value.contains("text") =>
              assertEquals(obj("text"), ujson.Str(text.stdout.stripSuffix("\n")), rest.toString)
            case _ => () // a typed verb: its shape is pinned by its own test below
      }
    }
  }

  // ---------------------------------------------------------------------------------------------
  // Writes: saved / written
  // ---------------------------------------------------------------------------------------------

  test("put --json success: ok:true, data.saved is the output path, data.written:true") {
    val out = file("put-json-out.xlsx")
    CliHarness
      .run("-f", file("simple.xlsx"), "-s", "Data", "-o", out, "--json", "put", "A5", "42")
      .map { run =>
        assertEquals(run.exit, 0, run.stderr)
        val e = envelope(run)
        assertEquals(e("ok"), ujson.True)
        assertEquals(e("verb"), ujson.Str("put"))
        assertEquals(e("data")("saved"), ujson.Str(out))
        assertEquals(e("data")("written"), ujson.True)
        assert(e("data")("text").str.startsWith("Put: A5 = 42 (number)"), e("data")("text").str)
        assert(e("data")("text").str.contains(s"Saved: $out"), e("data")("text").str)
        assertEquals(run.stderr, "")
        assert(Files.size(Path.of(out)) > 0L, "the file was written")
      }
  }

  test("#591: put reports the actual old value and detected edit on the resolved sheet") {
    val out = file("edited-precise.xlsx")
    for
      run <- CliHarness.run("-f", file("precise.xlsx"), "-o", out, "--json", "put", "Data!A1", "42")
      saved <- CliHarness.run("-f", out, "--json", "cell", "Data!A1")
    yield
      assertEquals(run.exit, 0, run.stderr)
      val data = envelope(run)("data")
      assertEquals(
        data("changes"),
        ujson.Arr(
          ujson.Obj(
            "sheet" -> "Data",
            "target" -> "A1",
            "before" -> ujson.Obj("type" -> "number", "value" -> "12345678901234567"),
            "after" -> ujson.Obj("type" -> "number", "value" -> "42")
          )
        )
      )
      assertEquals(data("changeCount"), ujson.Num(1))
      assertEquals(data("changesTruncated"), ujson.False)
      assertEquals(data("recalc")("errors"), ujson.Arr())
      assertEquals(envelope(saved)("data")("value"), ujson.Num(42))
      assert(!run.stdout.contains(".xl-"), run.stdout)
  }

  test("#591: a range larger than 32 bits must not accept four values and claim a full edit") {
    // 4100 columns x 1,047,553 rows = 2^32 + 4. Explicit values only, never a fill.
    val out = file("oversized-put.xlsx")
    val args = List("-f", file("simple.xlsx"), "-s", "Data", "-o", out, "--json")
    CliHarness.run(args ++ List("put", "A1:FAR1047553", "1", "2", "3", "4"), "").map { run =>
      assertEquals(run.exit, 3, run.stdout)
      val e = envelope(run)
      assertEquals(e("data"), ujson.Null)
      assertEquals(e("error")("code"), ujson.Str("VALUE_COUNT_MISMATCH"))
      assert(e("error")("message").str.contains("4294967300"))
      assert(!Files.exists(Path.of(out)))
    }
  }

  test("#591: report each direct target in row-major order, up to ten, including no-op edits") {
    def fill(range: String, out: String) =
      CliHarness.run(
        "-f",
        file("simple.xlsx"),
        "-s",
        "Data",
        "-o",
        file(out),
        "--json",
        "put",
        range,
        "10"
      )
    for
      ten <- fill("A1:B5", "ten.xlsx")
      twelve <- fill("A1:B6", "twelve.xlsx")
    yield
      val data = envelope(ten)("data")
      val more = envelope(twelve)("data")
      assertEquals(data("changeCount"), ujson.Num(10))
      assertEquals(data("changesTruncated"), ujson.False)
      assertEquals(more("changeCount"), ujson.Num(12))
      assertEquals(more("changesTruncated"), ujson.True)
      assertEquals(data("changes"), more("changes"))
      val cells = data("changes").arr
      assertEquals(cells.size, 10)
      assertEquals(cells(1)("target"), ujson.Str("B1"))
      assertEquals(cells(1)("before"), cells(1)("after"))
      assertEquals(cells(7)("before"), ujson.Obj("type" -> "formula", "value" -> "=SUM(B1:B3)"))
      assertEquals(cells(9)("target"), ujson.Str("B5"))
      assertEquals(cells(9)("before"), ujson.Null)
  }

  test("#591: report dragged formulas with canonical sheet names, and literal text unchanged") {
    val in = file("simple.xlsx")
    for
      drag <- CliHarness.run(
        "-f",
        in,
        "-o",
        file("drag.xlsx"),
        "--json",
        "putf",
        "Summary!A1:A2",
        "data!B1"
      )
      literal <- CliHarness.run(
        "-f",
        in,
        "-s",
        "Data",
        "-o",
        file("literal.xlsx"),
        "--json",
        "--no-recalc",
        "put",
        "B1",
        "10",
        "--no-detect"
      )
    yield
      val changes = envelope(drag)("data")("changes").arr
      assertEquals(changes(1)("sheet"), ujson.Str("Summary"))
      assertEquals(changes(1)("before"), ujson.Null)
      assertEquals(changes(1)("after"), ujson.Obj("type" -> "formula", "value" -> "=Data!B2"))
      val data = envelope(literal)("data")
      assertEquals(data("recalc"), ujson.Null)
      assertEquals(data("changes")(0)("before"), ujson.Obj("type" -> "number", "value" -> "10"))
      assertEquals(data("changes")(0)("after"), ujson.Obj("type" -> "text", "value" -> "10"))
  }

  test(
    "#591: array edits report the anchor, and a replacement sees the old formula before spill release"
  ) {
    val array = file("array-write.xlsx")
    for
      first <- CliHarness.run(
        "-f",
        file("simple.xlsx"),
        "-o",
        array,
        "--json",
        "putf",
        "Summary!C1",
        "SEQUENCE(3)",
        "--array"
      )
      next <- CliHarness.run("-f", array, "-i", "--json", "put", "Summary!C1", "9")
    yield
      val data = envelope(first)("data")
      assertEquals(data("changeCount"), ujson.Num(1))
      val formula = data("changes")(0)("after")
      assertEquals(formula, ujson.Obj("type" -> "formula", "value" -> "=SEQUENCE(3)"))
      val edited = envelope(next)("data")
      assertEquals(edited("saved"), ujson.Str(array))
      assertEquals(edited("written"), ujson.True)
      assertEquals(edited("changeCount"), ujson.Num(1))
      assertEquals(edited("changes")(0)("before"), formula)
      assertEquals(edited("changes")(0)("after"), ujson.Obj("type" -> "number", "value" -> "9"))
  }

  test(
    "#591: strict putf reports the evaluator failure, commits nothing and keeps the destination"
  ) {
    val out = file("strict-putf.xlsx")
    val in = file("simple.xlsx")
    for
      before <- IO.blocking(Files.readAllBytes(Path.of(in)))
      _ <- IO.blocking(Files.write(Path.of(out), before))
      run <- CliHarness.run(
        "-f",
        in,
        "-o",
        out,
        "-s",
        "Data",
        "--strict",
        "--json",
        "putf",
        "A1",
        "A1+1"
      )
      after <- IO.blocking(Files.readAllBytes(Path.of(out)))
    yield
      assertEquals(run.exit, 1, run.stderr)
      val e = envelope(run)
      assertEquals(e("error")("code"), ujson.Str("RECALC_GATE"))
      assertEquals(e("warnings"), ujson.Arr())
      oneErrorLine(run, e("error")("message").str)
      val data = e("data")
      assertEquals(data("saved"), ujson.Null)
      assertEquals(data("written"), ujson.False)
      assert(!data.obj.contains("changes"))
      assert(data("text").str.contains(s"NOT saved (--strict failure): nothing written to $out"))
      val recalc = data("recalc")
      assertEquals(recalc("errorCount"), ujson.Num(1))
      assertEquals(recalc("errorsTruncated"), ujson.False)
      val err = recalc("errors")(0)
      assertEquals(err("sheet"), ujson.Str("Data"))
      assertEquals(err("ref"), ujson.Str("A1"))
      assert(err("message").str.nonEmpty)
      assert(!run.stdout.contains(".xl-"), run.stdout)
      assert(java.util.Arrays.equals(before, after))
  }

  test("#591: an advisory keeps its warning and a computed Excel error never gates") {
    val in = file("simple.xlsx")
    for
      advisory <- CliHarness.run(
        "-f",
        in,
        "-s",
        "Data",
        "-o",
        file("advisory.xlsx"),
        "--json",
        "putf",
        "D1:D11",
        "D1+1"
      )
      excel <- CliHarness.run(
        "-f",
        in,
        "-s",
        "Data",
        "-o",
        file("div-zero.xlsx"),
        "--json",
        "--strict",
        "putf",
        "D1",
        "1/0"
      )
    yield
      assertEquals(advisory.exit, 0, advisory.stderr)
      val e = envelope(advisory)
      assertEquals(e("warnings").arr.map(_("code").str).toList, List("RECALC_ERRORS"))
      assertEquals(e("data")("written"), ujson.True)
      val recalc = e("data")("recalc")
      assertEquals(recalc("errorCount"), ujson.Num(11))
      assertEquals(recalc("errors").arr.size, 10)
      assertEquals(recalc("errorsTruncated"), ujson.True)
      assertEquals(excel.exit, 0, excel.stderr)
      assertEquals(envelope(excel)("data")("recalc")("errors"), ujson.Arr())
  }

  test(
    "put --json sheet-not-found: ok:false, SHEET_NOT_FOUND, exit 3, data:null, one stderr line"
  ) {
    val out = file("put-json-nope.xlsx")
    CliHarness
      .run("-f", file("simple.xlsx"), "-s", "Nope", "-o", out, "--json", "put", "A1", "1")
      .map { run =>
        assertEquals(run.exit, 3)
        val e = envelope(run)
        assertEquals(e("ok"), ujson.False)
        assertEquals(e("exitCode"), ujson.Num(3))
        assertEquals(e("verb"), ujson.Str("put"))
        assertEquals(e("data"), ujson.Null)
        assertEquals(e("error")("code"), ujson.Str("SHEET_NOT_FOUND"))
        assertEquals(
          e("error")("message"),
          ujson.Str("Sheet not found: Nope. Available: Data, Summary")
        )
        oneErrorLine(run, "Sheet not found: Nope. Available: Data, Summary")
        assert(!Files.exists(Path.of(out)), "nothing is written on a failure")
      }
  }

  test("sheets hide --json: the verb is the subcommand path and the write is recorded") {
    val out = file("hide-json-out.xlsx")
    CliHarness
      .run("-f", file("simple.xlsx"), "-o", out, "--json", "sheets", "hide", "Summary")
      .map { run =>
        assertEquals(run.exit, 0, run.stderr)
        val e = envelope(run)
        assertEquals(e("verb"), ujson.Str("sheets hide"))
        assertEquals(e("data")("saved"), ujson.Str(out))
        assertEquals(e("data")("written"), ujson.True)
      }
  }

  test("new --json: data.saved is the created file, written:true") {
    val out = fixtures().resolve("new-json.xlsx")
    CliHarness.run("--json", "new", out.toString).map { run =>
      assertEquals(run.exit, 0, run.stderr)
      val e = envelope(run)
      assertEquals(e("verb"), ujson.Str("new"))
      assertEquals(e("data")("saved"), ujson.Str(out.toAbsolutePath.toString))
      assertEquals(e("data")("written"), ujson.True)
      assert(e("data")("text").str.startsWith("Created "), e("data")("text").str)
    }
  }

  test(
    "-i --strict recalc --json on a cyclic book: exit 1, RECALC_GATE, written:false, input intact"
  ) {
    val input = fixtures().resolve("circular.xlsx")
    for
      before <- IO.blocking(Files.readAllBytes(input))
      run <- CliHarness.run("-f", input.toString, "-i", "--strict", "--json", "recalc")
      after <- IO.blocking(Files.readAllBytes(input))
    yield
      assertEquals(run.exit, 1, run.stderr)
      val e = envelope(run)
      assertEquals(e("ok"), ujson.False)
      assertEquals(e("exitCode"), ujson.Num(1))
      assertEquals(e("verb"), ujson.Str("recalc"))
      assertEquals(e("error")("code"), ujson.Str("RECALC_GATE"))
      assertEquals(e("data")("written"), ujson.False)
      assertEquals(e("data")("saved"), ujson.Null)
      assert(e("data")("text").str.contains("NOT saved (--strict failure)"), e("data")("text").str)
      assert(e("data")("text").str.contains("STRICT FAILURE (--strict)"), e("data")("text").str)
      // #933: the report is data, and the gate still echoes its one Error: line on stderr
      oneErrorLine(run, e("error")("message").str)
      assert(java.util.Arrays.equals(before, after), "-i leaves the input untouched")
  }

  test(
    "-o --strict recalc --json on a cyclic book: exit 1, RECALC_GATE, saved:null, written:false, " +
      "no file (#677)"
  ) {
    val out = file("strict-json-out.xlsx")
    CliHarness
      .run("-f", file("circular.xlsx"), "-o", out, "--strict", "--json", "recalc")
      .map { run =>
        assertEquals(run.exit, 1, run.stderr)
        val e = envelope(run)
        assertEquals(e("ok"), ujson.False)
        assertEquals(e("error")("code"), ujson.Str("RECALC_GATE"))
        assertEquals(e("data")("saved"), ujson.Null)
        assertEquals(e("data")("written"), ujson.False)
        assertEquals(e("data")("recalc")("errors")(0)("ref"), ujson.Str("A1"))
        assertEquals(e("data")("errorCells"), ujson.Arr())
        val text = e("data")("text").str
        assert(text.contains(s"NOT saved (--strict failure): nothing written to $out"), text)
        assert(text.contains("STRICT FAILURE (--strict)"), text)
        oneErrorLine(run, e("error")("message").str)
        assert(!Files.exists(Path.of(out)), "a failed --strict gate must not create the -o file")
      }
  }

  test("#678: recalc --json names the cycles that settled on error values as data") {
    val out = file("error-cycle-out.xlsx")
    CliHarness.run("-f", file("error-cycle.xlsx"), "-o", out, "--json", "recalc").map { run =>
      assertEquals(run.exit, 0, run.stderr)
      val data = envelope(run)("data")
      assert(data("text").str.contains("1 cycle settled on error values"), data("text").str)
      val cycles = data("errorValuedCycles").arr.map(_.arr.map(_.str).toSet).toVector
      assertEquals(cycles, Vector(Set("Data!A1", "Data!B1")))
    }
  }

  test("#692: recalc --json names the error-valued cells with the evaluator's reason") {
    val out = file("lookup-miss-out.xlsx")
    CliHarness.run("-f", file("lookup-miss.xlsx"), "-o", out, "--json", "recalc").map { run =>
      assertEquals(run.exit, 0, run.stderr)
      val data = envelope(run)("data")
      val text = data("text").str
      assert(
        text.contains(
          "Recalculated 3 formulas (2 error values: Data!D1 #N/A — VLOOKUP exact match not found: " +
            "VLOOKUP(42, A1:B3, 2, FALSE); Data!D3 #DIV/0! — Division by zero: 1 / 0)"
        ),
        text
      )
      assertEquals(
        data("errorCells"),
        ujson.Arr(
          ujson.Obj(
            "ref" -> "Data!D1",
            "error" -> "#N/A",
            "reason" -> "VLOOKUP exact match not found: VLOOKUP(42, A1:B3, 2, FALSE)"
          ),
          ujson.Obj("ref" -> "Data!D3", "error" -> "#DIV/0!", "reason" -> "Division by zero: 1 / 0")
        )
      )
      assertEquals(data("errorValuedCycles"), ujson.Arr())
    }
  }

  test("#692: the summary bounds a reason to one line; errorCells[].reason keeps the full text") {
    val out = file("lookup-miss-long-key-out.xlsx")
    CliHarness
      .run("-f", file("lookup-miss-long-key.xlsx"), "-o", out, "--json", "recalc")
      .map { run =>
        assertEquals(run.exit, 0, run.stderr)
        val data = envelope(run)("data")
        val text = data("text").str
        val summary = text.linesIterator.find(_.startsWith("Recalculated")).getOrElse("")
        assert(
          summary.startsWith(
            "Recalculated 1 formula (1 error value: Data!D1 #N/A — VLOOKUP exact match not found: " +
              "VLOOKUP(Line one line two line three four "
          ),
          summary
        )
        assert(summary.endsWith("…)"), summary)
        assert(summary.length < 250, summary.length)
        val reason = data("errorCells")(0)("reason").str
        assert(reason.contains(TestFixtures.LongMultiLineKey), reason)
        assert(reason.contains("\r\n") && reason.contains("\t"), reason)
        assertEquals(data("errorCells")(0)("ref"), ujson.Str("Data!D1"))
      }
  }

  test("#692: the summary strips a key's control characters; errorCells[].reason keeps them") {
    val out = file("lookup-miss-control-key-out.xlsx")
    CliHarness
      .run("-f", file("lookup-miss-control-key.xlsx"), "-o", out, "--json", "recalc")
      .map { run =>
        assertEquals(run.exit, 0, run.stderr)
        val data = envelope(run)("data")
        val text = data("text").str
        // the text is lines (`Recalculated …`, `Saved: …`): nothing but its line feeds is control
        assert(!text.exists(c => c.isControl && c != '\n'), text)
        assert(
          text.contains(
            "Data!D1 #N/A — VLOOKUP exact match not found: " +
              "VLOOKUP(red 31mtext 0m bell 0;title , A1:B3, 2, FALSE)"
          ),
          text
        )
        // the JSON field keeps the key as the cell holds it
        val reason = data("errorCells")(0)("reason").str
        assert(reason.contains(TestFixtures.ControlCharacterKey), reason)
        assert(reason.exists(_.isControl), reason)
      }
  }

  test("#678: a recalc with no error-valued cycle still carries the field, empty") {
    val out = file("simple-recalc-out.xlsx")
    CliHarness.run("-f", file("simple.xlsx"), "-o", out, "--json", "recalc").map { run =>
      assertEquals(run.exit, 0, run.stderr)
      val data = envelope(run)("data")
      assertEquals(data("errorValuedCycles"), ujson.Arr())
      assertEquals(data("errorCells"), ujson.Arr())
      assertEquals(data("written"), ujson.True)
    }
  }

  test("view --eval --strict --json on a cyclic book: the gate has no payload, data:null") {
    CliHarness
      .run(
        "-f",
        file("circular.xlsx"),
        "-s",
        "Data",
        "--json",
        "view",
        "A1:A1",
        "--eval",
        "--strict"
      )
      .map { run =>
        assertEquals(run.exit, 1)
        val e = envelope(run)
        assertEquals(e("ok"), ujson.False)
        assertEquals(e("error")("code"), ujson.Str("RECALC_GATE"))
        assertEquals(e("data"), ujson.Null)
        assertEquals(run.stderr.linesIterator.size, 1, run.stderr)
      }
  }

  // ---------------------------------------------------------------------------------------------
  // Typed payloads
  // ---------------------------------------------------------------------------------------------

  // GH-618: `data` is always an object; a listing verb keys its array by the noun, so
  // `sheets --json` is `{sheets: [...]}` exactly as `describe --json` carries it.
  test("sheets --json: typed {sheets: [{name, index, state, dimension}]}") {
    CliHarness.run("-f", file("simple.xlsx"), "--json", "sheets").map { run =>
      assertEquals(run.exit, 0, run.stderr)
      val e = envelope(run)
      assertEquals(e("verb"), ujson.Str("sheets"))
      assertEquals(
        e("data"),
        ujson.Obj(
          "sheets" -> ujson.Arr(
            ujson.Obj(
              "name" -> ujson.Str("Data"),
              "index" -> ujson.Num(1),
              "state" -> ujson.Str("visible"),
              "dimension" -> ujson.Str("A1:C4")
            ),
            ujson.Obj(
              "name" -> ujson.Str("Summary"),
              "index" -> ujson.Num(2),
              "state" -> ujson.Str("visible"),
              "dimension" -> ujson.Null
            )
          )
        )
      )
    }
  }

  test("GH-618: sheets --json elements are describe --json's data.sheets, in memory and --stream") {
    for
      sheets <- CliHarness.run("-f", file("simple.xlsx"), "--json", "sheets")
      streamed <- CliHarness.run("-f", file("simple.xlsx"), "--stream", "--json", "sheets")
      describe <- CliHarness.run("-f", file("simple.xlsx"), "--json", "describe")
      hidden <- CliHarness.run("-f", file("linked.xlsx"), "--json", "sheets")
      hiddenDescribe <- CliHarness.run("-f", file("linked.xlsx"), "--json", "describe")
    yield
      Vector(sheets, streamed, describe, hidden, hiddenDescribe).foreach(r =>
        assertEquals(r.exit, 0, r.stderr)
      )
      assertEquals(envelope(sheets)("data")("sheets"), envelope(describe)("data")("sheets"))
      assertEquals(envelope(streamed)("data"), envelope(sheets)("data"))
      assertEquals(envelope(hidden)("data")("sheets"), envelope(hiddenDescribe)("data")("sheets"))
      assertEquals(
        envelope(hidden)("data")("sheets").arr.map(_("state")).toVector,
        Vector(ujson.Str("visible"), ujson.Str("visible"), ujson.Str("hidden"))
      )
  }

  test("sheets --stats --json: {sheets: [...]} with cells and formulas added to each element") {
    CliHarness.run("-f", file("simple.xlsx"), "--json", "sheets", "--stats").map { run =>
      assertEquals(run.exit, 0, run.stderr)
      val e = envelope(run)
      assertEquals(e("data").obj.keySet, Set("sheets"))
      val data = e("data")("sheets").arr
      assertEquals(data.size, 2)
      assertEquals(data(0)("name"), ujson.Str("Data"))
      assertEquals(data(0)("index"), ujson.Num(1))
      assertEquals(data(0)("state"), ujson.Str("visible"))
      assertEquals(data(0)("dimension"), ujson.Str("A1:C4"))
      assertEquals(data(0)("cells"), ujson.Num(9))
      assertEquals(data(0)("formulas"), ujson.Num(1))
      assertEquals(data(1)("dimension"), ujson.Null)
      assertEquals(data(1)("cells"), ujson.Num(0))
    }
  }

  test("names --json: typed {names: [{name, refersTo, scope, hidden}]}; {names: []} without any") {
    for
      named <- CliHarness.run("-f", file("named.xlsx"), "--json", "names")
      streamed <- CliHarness.run("-f", file("named.xlsx"), "--stream", "--json", "names")
      describe <- CliHarness.run("-f", file("named.xlsx"), "--json", "describe")
      none <- CliHarness.run("-f", file("simple.xlsx"), "--json", "names")
    yield
      assertEquals(named.exit, 0, named.stderr)
      assertEquals(
        envelope(named)("data"),
        ujson.Obj(
          "names" -> ujson.Arr(
            ujson.Obj(
              "name" -> ujson.Str("Total"),
              "refersTo" -> ujson.Str("Data!$B$4"),
              "scope" -> ujson.Null,
              "hidden" -> ujson.False
            )
          )
        )
      )
      // GH-618: the elements are describe's definedNames, and --stream emits the same object
      assertEquals(envelope(named)("data")("names"), envelope(describe)("data")("definedNames"))
      assertEquals(envelope(streamed)("data"), envelope(named)("data"))
      assertEquals(none.exit, 0, none.stderr)
      assertEquals(envelope(none)("data"), ujson.Obj("names" -> ujson.Arr()))
  }

  test("bounds --json: typed {sheet, range, dimension}") {
    CliHarness.run("-f", file("simple.xlsx"), "-s", "Data", "--json", "bounds").map { run =>
      assertEquals(run.exit, 0, run.stderr)
      assertEquals(
        envelope(run)("data"),
        ujson.Obj(
          "sheet" -> ujson.Str("Data"),
          "range" -> ujson.Str("A1:C4"),
          "dimension" -> ujson.True
        )
      )
    }
  }

  test("eval --json: typed {formula, at, result: {type, value, formatted}, overrides}") {
    for
      constant <- CliHarness.run("--json", "eval", "=1+1")
      withRefs <- CliHarness
        .run("-f", file("simple.xlsx"), "-s", "Data", "--json", "eval", "=B1*2", "--with", "B1=5")
    yield
      assertEquals(constant.exit, 0, constant.stderr)
      val e = envelope(constant)
      assertEquals(e("verb"), ujson.Str("eval"))
      assertEquals(
        e("data"),
        ujson.Obj(
          "formula" -> ujson.Str("=1+1"),
          "at" -> ujson.Null,
          "result" -> ujson.Obj(
            "type" -> ujson.Str("number"),
            "value" -> ujson.Num(2),
            "formatted" -> ujson.Str("2")
          ),
          "overrides" -> ujson.Arr()
        )
      )
      assertEquals(withRefs.exit, 0, withRefs.stderr)
      val d = envelope(withRefs)("data")
      assertEquals(d("result")("value"), ujson.Num(10))
      assertEquals(d("overrides"), ujson.Arr(ujson.Str("B1=5")))
  }

  test("evala --json: typed {formula, spillRange, result, overrides} with the view JSON grid") {
    CliHarness
      .run("-f", file("simple.xlsx"), "-s", "Data", "--json", "evala", "=TRANSPOSE(A1:B2)")
      .map { run =>
        assertEquals(run.exit, 0, run.stderr)
        val e = envelope(run)
        assertEquals(e("verb"), ujson.Str("evala"))
        val d = e("data")
        assertEquals(d("formula"), ujson.Str("=TRANSPOSE(A1:B2)"))
        assertEquals(d("spillRange"), ujson.Str("Z1000:AA1001"))
        assertEquals(d("overrides"), ujson.Arr())
        assertEquals(d("result")("range"), ujson.Str("Z1000:AA1001"))
        val rows = d("result")("rows").arr
        assertEquals(rows.size, 2)
        assertEquals(rows(0)("cells")(0)("value"), ujson.Str("Hello"))
        assertEquals(rows(1)("cells")(0)("value"), ujson.Num(10))
      }
  }

  test("functions --json: typed {functions: [{name, …}]}") {
    CliHarness.run("--json", "functions").map { run =>
      assertEquals(run.exit, 0, run.stderr)
      val e = envelope(run)
      assertEquals(e("verb"), ujson.Str("functions"))
      assertEquals(e("data").obj.keySet, Set("functions"))
      val names = e("data")("functions").arr.map(_("name").str)
      assert(names.contains("SUM"), names.mkString(", "))
      assert(names.size > 100, names.size.toString)
    }
  }

  test("rasterizers --json: typed {backends: [{name, status, note}], anyAvailable}") {
    CliHarness.run("--json", "rasterizers").map { run =>
      assertEquals(run.exit, 0, run.stderr)
      val d = envelope(run)("data")
      val backends = d("backends").arr
      assertEquals(
        backends.map(_("name").str).toList,
        List("batik", "cairosvg", "rsvg-convert", "resvg", "imagemagick")
      )
      backends.foreach { b =>
        assert(Set("available", "missing", "broken", "unavailable").contains(b("status").str))
        assert(b("note").strOpt.isDefined, b("note").toString)
      }
      assert(d("anyAvailable").boolOpt.isDefined, d("anyAvailable").toString)
    }
  }

  test(
    "batch --dry-run --json: data is {ops: [{index, op, summary}]} with 1-based index; parse warnings ride in warnings[]"
  ) {
    val stdin =
      """[{"op":"put","ref":"A1","value":"$1,234.56"},{"op":"merge","range":"A1:B1"},{"op":"put","ref":"A2","value":1,"bogus":true}]"""
    CliHarness.run(List("--json", "batch", "--dry-run", "-"), stdin).map { run =>
      assertEquals(run.exit, 0, run.stderr)
      val e = envelope(run)
      assertEquals(e("verb"), ujson.Str("batch"))
      val d = e("data")
      // `index` is the op's 1-based position — the number every `Object N` message and
      // `location.opIndex` carry (ADR-017 §2.6) — and `data` holds nothing but the ops
      assertEquals(
        d,
        ujson.Obj(
          "ops" -> ujson.Arr(
            ujson.Obj(
              "index" -> ujson.Num(1),
              "op" -> ujson.Str("PUT"),
              "summary" -> ujson.Str("PUT A1 = Number(1234.56) (Currency)")
            ),
            ujson.Obj(
              "index" -> ujson.Num(2),
              "op" -> ujson.Str("MERGE"),
              "summary" -> ujson.Str("MERGE A1:B1")
            ),
            ujson.Obj(
              "index" -> ujson.Num(3),
              "op" -> ujson.Str("PUT"),
              "summary" -> ujson.Str("PUT A2 = Number(1.0)")
            )
          )
        )
      )
      // The parse warning is an envelope warning like any other, located at its op
      val warnings = e("warnings").arr
      assertEquals(warnings.size, 1, warnings.mkString("; "))
      assertEquals(warnings(0)("code"), ujson.Str("UNKNOWN_PROPERTY"))
      assert(warnings(0)("message").str.contains("bogus"), warnings(0)("message").str)
      assertEquals(warnings(0)("location")("opIndex"), ujson.Num(3))
      assertEquals(run.stderr, "", "under --json the warning rides in the envelope, not on stderr")
    }
  }

  // ---------------------------------------------------------------------------------------------
  // Findings, gates, failures
  // ---------------------------------------------------------------------------------------------

  test(
    "diff --json: differences are ok:false / DIFFERENCES_FOUND / exit 1 with the report as data"
  ) {
    val simple = file("simple.xlsx")
    for
      differs <- CliHarness.run("-f", simple, "--json", "diff", "-g", file("changed.xlsx"))
      typed <- CliHarness
        .run("-f", simple, "--json", "diff", "-g", file("changed.xlsx"), "--format", "json")
      same <- CliHarness.run("-f", simple, "--json", "diff", "-g", file("simple-copy.xlsx"))
    yield
      assertEquals(differs.exit, 1)
      val e = envelope(differs)
      assertEquals(e("verb"), ujson.Str("diff"))
      assertEquals(e("error")("code"), ujson.Str("DIFFERENCES_FOUND"))
      // no --format under --json: the JSON report, exactly as --format json gives it
      assertEquals(e("data")("identical"), ujson.False)
      assertEquals(e("data"), envelope(typed)("data"))
      // #933: findings keep the report as data and echo their one Error: line
      oneErrorLine(differs, e("error")("message").str)

      assertEquals(typed.exit, 1)
      assertEquals(envelope(typed)("data")("identical"), ujson.False)
      assertEquals(typed.stderr, differs.stderr)

      assertEquals(same.exit, 0, same.stderr)
      val s = envelope(same)
      assertEquals(s("ok"), ujson.True)
      assertEquals(s("data")("identical"), ujson.True)
  }

  test("diff --json --format markdown: the explicit text format rides as data.text") {
    CliHarness
      .run(
        "-f",
        file("simple.xlsx"),
        "--json",
        "diff",
        "-g",
        file("changed.xlsx"),
        "--format",
        "markdown"
      )
      .map { run =>
        assertEquals(run.exit, 1)
        val e = envelope(run)
        assert(e("data")("text").str.startsWith("Comparing "), e("data")("text").str)
        oneErrorLine(run, e("error")("message").str)
      }
  }

  test("lint --json: clean is ok:true with the JSON report as data; --format text rides as text") {
    val simple = file("simple.xlsx")
    for
      plain <- CliHarness.run("--json", "lint", simple)
      typed <- CliHarness.run("--json", "lint", simple, "--format", "json")
      text <- CliHarness.run("--json", "lint", simple, "--format", "text")
    yield
      assertEquals(plain.exit, 0, plain.stderr)
      val e = envelope(plain)
      assertEquals(e("verb"), ujson.Str("lint"))
      assertEquals(e("data")("clean"), ujson.True)
      assertEquals(e("data"), envelope(typed)("data"))
      assertEquals(typed.exit, 0, typed.stderr)
      assertEquals(envelope(text)("data")("text"), ujson.Str(s"$simple: clean (no findings)"))
  }

  test("a missing input file is IO_READ, exit 3, with the file in error.location") {
    CliHarness.run("-f", file("nope.xlsx"), "--json", "sheets").map { run =>
      assertEquals(run.exit, 3)
      val e = envelope(run)
      assertEquals(e("error")("code"), ujson.Str("IO_READ"))
      assertEquals(e("error")("location")("file"), ujson.Str(file("nope.xlsx")))
      assertEquals(e("data"), ujson.Null)
      assertEquals(run.stderr.linesIterator.size, 1, run.stderr)
    }
  }

  test("--json with a usage failure still yields an envelope (UNKNOWN_VERB / USAGE, exit 2)") {
    for
      unknown <- CliHarness.run("frob", "--json")
      flagAfterVerb <- CliHarness
        .run("-f", file("simple.xlsx"), "--json", "view", "A1:B2", "-s", "Data")
      // W2.4: `view` no longer needs a range (it defaults to the used range); `cell` still does
      missingArg <- CliHarness.run("-f", file("simple.xlsx"), "-s", "Data", "--json", "cell")
      noArgs <- CliHarness.run("--json")
    yield
      assertEquals(unknown.exit, 2)
      val u = envelope(unknown)
      assertEquals(u("ok"), ujson.False)
      assertEquals(u("exitCode"), ujson.Num(2))
      assertEquals(u("error")("code"), ujson.Str("UNKNOWN_VERB"))
      assertEquals(u("error")("message"), ujson.Str("unknown verb 'frob'"))
      assertEquals(u("data"), ujson.Null)
      oneErrorLine(unknown, "unknown verb 'frob'")

      // ADR-017 §2.2: a global after the verb is hoisted, so this is now a plain success
      assertEquals(flagAfterVerb.exit, 0, flagAfterVerb.stderr)
      val f = envelope(flagAfterVerb)
      assertEquals(f("ok"), ujson.True)
      assertEquals(f("verb"), ujson.Str("view"))

      assertEquals(missingArg.exit, 2)
      val m = envelope(missingArg)
      assertEquals(m("error")("code"), ujson.Str("USAGE"))
      assertEquals(m("verb"), ujson.Str("cell"))
      assertEquals(m("error")("hint"), ujson.Str("run `xl cell --help` for the usage"))
      assertEquals(missingArg.stderr.linesIterator.size, 1, missingArg.stderr)

      assertEquals(noArgs.exit, 2)
      assertEquals(envelope(noArgs)("error")("code"), ujson.Str("USAGE"))
  }

  test("GH-620: `--help` is a result — stdout in text mode, `data.usage` under --json") {
    for
      text <- CliHarness.run("delete-rows", "--help")
      json <- CliHarness.run("--json", "delete-rows", "--help")
      top <- CliHarness.run("--json", "--help")
    yield
      assertEquals(text.exit, 0)
      assertEquals(text.stderr, "")
      assert(text.stdout.startsWith("Usage:"), text.stdout)
      assertEquals(json.exit, 0)
      assertEquals(json.stderr, "")
      val e = envelope(json)
      assertEquals(e("ok"), ujson.True)
      assertEquals(e("verb"), ujson.Str("delete-rows"))
      assertEquals(e("error"), ujson.Null)
      assertEquals(e("data")("usage"), ujson.Str(text.stdout.stripSuffix("\n")))
      assert(e("data")("usage").str.startsWith("Usage:"), e("data")("usage").str)
      val t = envelope(top)
      assertEquals(t("ok"), ujson.True)
      assertEquals(t("verb"), ujson.Str(""))
      assert(t("data")("usage").str.contains("Exit codes:"), t("data")("usage").str)
  }

  test("`--` ends the --json scan: a literal --json after it keeps the text-mode usage error") {
    CliHarness.run("-f", file("simple.xlsx"), "search", "--", "--json", "extra").map { run =>
      assertEquals(run.exit, 2)
      assertEquals(run.stdout, "", "no envelope: that --json was data, not a flag")
      assert(run.stderr.startsWith("Error: Unexpected argument: extra"), run.stderr)
      assert(run.stderr.contains(Cli.usage), run.stderr)
      assert(run.stderr.contains("  code: USAGE"), run.stderr)
    }
  }

  test("Argv.verbOf names the verb a usage envelope reports; an unknown one is not a verb") {
    assertEquals(Argv.verbOf(List("-s", "view", "--json", "cell", "A1")), Some("cell"))
    assertEquals(Argv.verbOf(List("--file=view", "--json", "cell")), Some("cell"))
    assertEquals(Argv.verbOf(List("-f", "x.xlsx", "search", "--", "view")), Some("search"))
    assertEquals(Argv.verbOf(List("-s")), None)
    assertEquals(Argv.verbOf(List("-f", "view")), None)
    for
      missingFile <- CliHarness.run("-s", "view", "--json", "cell", "A1")
      unknown <- CliHarness.run("--json", "frob", "A1")
    yield
      assertEquals(missingFile.exit, 2)
      val e = envelope(missingFile)
      assertEquals(e("error")("code"), ujson.Str("USAGE"))
      assertEquals(e("verb"), ujson.Str("cell"))
      assertEquals(envelope(unknown)("verb"), ujson.Str(""))
  }

  test("bounds on a missing input file is IO_READ, exit 3, like every other verb") {
    for
      dimension <- CliHarness.run("-f", file("nope.xlsx"), "-s", "Data", "--json", "bounds")
      scan <- CliHarness.run("-f", file("nope.xlsx"), "-s", "Data", "--json", "bounds", "--scan")
      text <- CliHarness.run("-f", file("nope.xlsx"), "-s", "Data", "bounds")
    yield
      assertEquals(dimension.exit, 3)
      assertEquals(envelope(dimension)("error")("code"), ujson.Str("IO_READ"))
      assertEquals(scan.exit, 3)
      assertEquals(envelope(scan)("error")("code"), ujson.Str("IO_READ"))
      assertEquals(text.exit, 3)
      assert(text.stderr.contains("  code: IO_READ"), text.stderr)
  }

  test("Argv.verbs is the parser's own verb list, so a usage envelope's verb cannot drift") {
    // decline names one subcommand per usage line: `xl [globals] <verb>`
    val usage = Cli.command(CliIO.system).showHelp.linesIterator.toVector
    val names = usage.takeWhile(_.trim.nonEmpty).drop(1).map(_.trim.split(" ").last).distinct
    assertEquals(names, Argv.verbs)
    // and the no-argument run still reports usage (exit 2) without listing them all
    CliHarness.run().map { run =>
      assertEquals(run.exit, 2)
      assert(run.stderr.contains(Cli.usage), run.stderr)
      assert(!run.stderr.contains("Missing expected command ("), run.stderr)
    }
  }

  test("-i with -o under --json is a USAGE envelope, exit 2, nothing written") {
    val out = file("both-json.xlsx")
    CliHarness
      .run("-f", file("simple.xlsx"), "-s", "Data", "-o", out, "-i", "--json", "put", "A1", "1")
      .map { run =>
        assertEquals(run.exit, 2)
        val e = envelope(run)
        assertEquals(e("error")("code"), ujson.Str("USAGE"))
        assertEquals(e("verb"), ujson.Str("put"))
        assert(!Files.exists(Path.of(out)))
      }
  }

  // ---------------------------------------------------------------------------------------------
  // Warnings
  // ---------------------------------------------------------------------------------------------

  test(
    "--stream view --format csv --limit: TRUNCATED in warnings[], stderr empty; text mode warns"
  ) {
    val notice = "… showing 2 of 4 rows (use --limit to raise; --limit 0 = no limit)"
    val common = List("-f", file("simple.xlsx"), "-s", "Data", "--stream")
    val verb = List("view", "A1:C4", "--format", "csv", "--limit", "2")
    for
      wrapped <- CliHarness.run(common ++ ("--json" :: verb), "")
      text <- CliHarness.run(common ++ verb, "")
    yield
      assertEquals(wrapped.exit, 0, wrapped.stderr)
      val e = envelope(wrapped)
      assertEquals(e("ok"), ujson.True)
      assertEquals(
        e("warnings"),
        ujson.Arr(ujson.Obj("code" -> ujson.Str("TRUNCATED"), "message" -> ujson.Str(notice)))
      )
      assert(e("data")("text").str.startsWith("Hello,10,"), e("data")("text").str)
      assertEquals(wrapped.stderr, "", "the notice is in the envelope, not on stderr")
      assertEquals(text.exit, 0, text.stderr)
      assertEquals(
        text.stderr,
        s"Warning[TRUNCATED]: $notice\n",
        "same channel as the in-memory view"
      )
  }

  test(
    "view --eval without --strict on a cyclic book: ok:true, one EVAL_FAILED warning, stderr empty"
  ) {
    for
      wrapped <- CliHarness
        .run("-f", file("circular.xlsx"), "-s", "Data", "--json", "view", "A1:A1", "--eval")
      text <- CliHarness.run("-f", file("circular.xlsx"), "-s", "Data", "view", "A1:A1", "--eval")
    yield
      assertEquals(wrapped.exit, 0, wrapped.stderr)
      val e = envelope(wrapped)
      assertEquals(e("ok"), ujson.True)
      val warnings = e("warnings").arr
      assertEquals(warnings.size, 1, warnings.toString)
      assertEquals(warnings.headOption.map(_("code")), Some(ujson.Str("EVAL_FAILED")))
      assert(
        warnings.headOption.exists(_("message").str.startsWith("Formula evaluation failed: ")),
        warnings.toString
      )
      // no --format under --json: the JSON grid, with the formula's (uncached) cell
      assertEquals(e("data")("rows")(0)("cells")(0)("formula"), ujson.Str("=A1+1"))
      assertEquals(wrapped.stderr, "")
      assertEquals(text.exit, 0)
      assert(
        text.stderr.startsWith("Warning[EVAL_FAILED]: Formula evaluation failed: "),
        text.stderr
      )
      assertEquals(text.stderr.linesIterator.size, 1, text.stderr)
  }

  test(
    "view --format csv --limit: TRUNCATED rides in warnings[]; text mode prints Warning[TRUNCATED]"
  ) {
    val notice = "… showing 2 of 4 rows (use --limit to raise; --limit 0 = no limit)"
    for
      wrapped <- CliHarness.run(
        "-f",
        file("simple.xlsx"),
        "-s",
        "Data",
        "--json",
        "view",
        "A1:C4",
        "--format",
        "csv",
        "--limit",
        "2"
      )
      text <- CliHarness
        .run(
          "-f",
          file("simple.xlsx"),
          "-s",
          "Data",
          "view",
          "A1:C4",
          "--format",
          "csv",
          "--limit",
          "2"
        )
    yield
      assertEquals(wrapped.exit, 0, wrapped.stderr)
      val e = envelope(wrapped)
      assertEquals(
        e("warnings"),
        ujson.Arr(ujson.Obj("code" -> ujson.Str("TRUNCATED"), "message" -> ujson.Str(notice)))
      )
      assertEquals(e("data")("text"), ujson.Str("Hello,10,1/15/24\nWorld,20,6/30/24"))
      assertEquals(wrapped.stderr, "", "warnings are in the envelope, not on stderr")
      assertEquals(text.exit, 0, text.stderr)
      assertEquals(text.stderr, s"Warning[TRUNCATED]: $notice\n")
      assertEquals(text.stdout, "Hello,10,1/15/24\nWorld,20,6/30/24\n")
  }
