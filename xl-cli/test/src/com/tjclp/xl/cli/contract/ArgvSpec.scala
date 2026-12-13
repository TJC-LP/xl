package com.tjclp.xl.cli.contract

import java.nio.file.{Files, Path}

import scala.concurrent.duration.*

import cats.effect.{IO, Resource}
import munit.CatsEffectSuite
import munit.ScalaCheckSuite
import org.scalacheck.{Gen, Prop}
import org.scalacheck.Prop.forAll

import com.tjclp.xl.cli.{Cli, CliIO}

/**
 * The argv contract (ADR-017 §2.2): global flags are accepted anywhere on the command line, an
 * unknown verb gets a suggestion and a one-line usage, and a wrong command line is one usage line
 * plus the first parser error — never the full subcommand dump.
 */
class ArgvSpec extends CatsEffectSuite with ScalaCheckSuite:

  // Parsing every verb with every global flag in both positions can exceed 30 s under load (#913).
  override def munitIOTimeout: Duration = 2.minutes

  private val fixtures = ResourceSuiteLocalFixture(
    "argv-fixtures",
    Resource.make(TestFixtures.materialize)(TestFixtures.delete)
  )

  override def munitFixtures = List(fixtures)

  private def file(name: String): String = fixtures().resolve(name).toString

  // ---------------------------------------------------------------------------------------------
  // wantsJson: the flag, not a value spelled like it

  test("wantsJson: --json anywhere before `--` is the flag; as a global's value it is data") {
    assertEquals(Argv.wantsJson(List("--json", "sheets")), true)
    assertEquals(Argv.wantsJson(List("-f", "a.xlsx", "view", "A1", "--json")), true)
    assertEquals(Argv.wantsJson(List("-o", "--json", "put", "A1", "1")), false)
    assertEquals(Argv.wantsJson(List("--output", "--json", "put", "A1", "1")), false)
    assertEquals(Argv.wantsJson(List("-s", "--json", "--json", "view", "A1")), true)
    assertEquals(Argv.wantsJson(List("--file=--json", "--json", "sheets")), true)
    assertEquals(Argv.wantsJson(List("search", "--", "--json")), false)
    assertEquals(Argv.wantsJson(Nil), false)
  }

  test(
    "wantsJson agrees with hoist: the mode a usage failure renders is the mode a parse would run"
  ) {
    val globals = Argv.globals.keys.toList
    val gen = Gen.listOfN(6, Gen.oneOf(globals ++ List("--json", "view", "A1", "x.xlsx", "--")))
    Prop.forAll(gen) { args =>
      // hoisting never changes whether --json is the flag
      Argv.wantsJson(Argv.hoist(args)) == Argv.wantsJson(args)
    }
  }

  // ---------------------------------------------------------------------------------------------
  // hoist: laws
  // ---------------------------------------------------------------------------------------------

  /** Tokens that are neither a global nor `--`: verbs, refs, values, a verb's own flags. */
  private val genPlain: Gen[String] =
    Gen.oneOf("view", "A1:B2", "5", "--format", "json", "--eval", "put", "x.xlsx", "Data", "-5")

  /**
   * A well-formed global: a switch, or a value-taking flag WITH its value (`-f x` or `--file=x`). A
   * value-taking flag left dangling at the end is a malformed line decline rejects; its hoisting is
   * pinned by a unit test below, not by the laws.
   */
  private val genGlobal: Gen[List[String]] =
    Gen.oneOf(Argv.globals.toList).flatMap { (name, takesValue) =>
      if takesValue then
        Gen.oneOf(
          Gen.oneOf("f.xlsx", "Data", "out.xlsx", "500").map(v => List(name, v)),
          if name.startsWith("--") then Gen.const(List(s"$name=value"))
          else Gen.const(List(name, "value"))
        )
      else Gen.const(List(name))
    }

  private val genArgs: Gen[List[String]] =
    Gen.listOf(Gen.frequency(3 -> genPlain.map(List(_)), 2 -> genGlobal)).map(_.flatten)

  private val genPlainArgs: Gen[List[String]] = Gen.listOf(genPlain)

  property("hoist is idempotent (on well-formed command lines)") {
    forAll(genArgs) { args =>
      Argv.hoist(Argv.hoist(args)) == Argv.hoist(args)
    }
  }

  property("hoist is a permutation: no token appears, disappears or changes") {
    forAll(genArgs) { args =>
      Argv.hoist(args).sorted == args.sorted
    }
  }

  property("a command line without globals is untouched") {
    forAll(genPlainArgs) { args =>
      Argv.hoist(args) == args
    }
  }

  property("a global and its value move in front of the verb; every other token keeps its order") {
    val gen = for
      before <- genPlainArgs.map(_.filterNot(_ == "view"))
      after <- genPlainArgs
      global <- genGlobal
    yield (before, after, global)
    forAll(gen) { (before, after, global) =>
      // `view` first so --strict (the one verb-owned global) is never what we hoist here
      val plain = "view" :: before ++ after
      val hoisted = Argv.hoist(("view" :: before) ++ global ++ after)
      global.headOption.contains("--strict") || hoisted == global ++ plain
    }
  }

  property("`--` ends hoisting: everything after it stays where it is, verbatim") {
    forAll(genArgs, genArgs) { (head, tail) =>
      val cut = head.takeWhile(_ != "--")
      Argv.hoist(cut ++ ("--" :: tail)) == Argv.hoist(cut) ++ ("--" :: tail)
    }
  }

  test("`--` shields a positional that spells a global: `search -- --json` keeps its pattern") {
    // Without the escape the flag is hoisted and `search` is left with no pattern (a usage error);
    // after `--` the same token is data, so `search` looks for the text `--json`.
    assertEquals(
      Argv.hoist(List("-f", "a.xlsx", "search", "--json")),
      List("-f", "a.xlsx", "--json", "search")
    )
    assertEquals(
      Argv.hoist(List("-f", "a.xlsx", "search", "--", "--json")),
      List("-f", "a.xlsx", "search", "--", "--json")
    )
  }

  // ---------------------------------------------------------------------------------------------
  // hoist: the verb-owned exceptions and the --flag=value form
  // ---------------------------------------------------------------------------------------------

  test("view owns --strict: `view A1:B2 --eval --strict` is not hoisted") {
    assertEquals(
      Argv.hoist(List("-f", "f.xlsx", "view", "A1:B2", "--eval", "--strict")),
      List("-f", "f.xlsx", "view", "A1:B2", "--eval", "--strict")
    )
  }

  test("`recalc --strict` is hoisted (the write gate is the global flag)") {
    assertEquals(
      Argv.hoist(List("-f", "f.xlsx", "recalc", "--strict", "-o", "out.xlsx")),
      List("-f", "f.xlsx", "--strict", "-o", "out.xlsx", "recalc")
    )
  }

  test(
    "new owns --sheet and --backend: `new out.xlsx --sheet Data --backend saxstax` is untouched"
  ) {
    val args =
      List("new", "out.xlsx", "--sheet", "Data", "--sheet", "Summary", "--backend", "saxstax")
    assertEquals(Argv.hoist(args), args)
  }

  test("the --flag=value form hoists as one token") {
    assertEquals(
      Argv.hoist(List("view", "A1:B2", "--file=f.xlsx", "--sheet=Data")),
      List("--file=f.xlsx", "--sheet=Data", "view", "A1:B2")
    )
  }

  test("globals after the verb land in front of it, in their original order") {
    assertEquals(
      Argv.hoist(List("view", "A1:B2", "-f", "f.xlsx", "--json", "-s", "Data")),
      List("-f", "f.xlsx", "--json", "-s", "Data", "view", "A1:B2")
    )
  }

  test("a value-taking global as the last token stays put (decline reports it, not a bogus verb)") {
    assertEquals(Argv.hoist(List("view", "A1", "-f")), List("view", "A1", "-f"))
    assertEquals(Argv.verbOf(Argv.hoist(List("view", "A1", "-f"))), Some("view"))
  }

  test("verbOf skips every flag, known or not: decline reports the unknown one") {
    assertEquals(Argv.verbOf(List("--frobnicate", "view")), Some("view"))
    assertEquals(Argv.verbOf(List("-f", "x.xlsx", "--frobnicate", "view", "A1:B2")), Some("view"))
    assertEquals(Argv.verbOf(List("--frobnicate")), None)
  }

  test("an unknown flag is decline's `Unexpected option`, never an unknown verb") {
    for
      unknownFlag <- CliHarness.run("-f", file("simple.xlsx"), "--frobnicate", "view", "A1:B2")
      dangling <- CliHarness.run("view", "A1:B2", "-f")
      bareFlag <- CliHarness.run("--frobnicate")
    yield
      assertEquals(unknownFlag.exit, 2)
      assert(
        unknownFlag.stderr.startsWith("Error: Unexpected option: --frobnicate"),
        unknownFlag.stderr
      )
      assertEquals(dangling.exit, 2)
      assert(!dangling.stderr.contains("unknown verb"), dangling.stderr)
      assert(dangling.stderr.contains("  code: USAGE"), dangling.stderr)
      assertEquals(bareFlag.exit, 2)
      assert(!bareFlag.stderr.contains("unknown verb"), bareFlag.stderr)
  }

  test("a verb missing its sub-verb keeps decline's own short list") {
    for
      name <- CliHarness.run("-f", file("simple.xlsx"), "name")
      cf <- CliHarness.run("-f", file("simple.xlsx"), "-s", "Data", "cf")
    yield
      assertEquals(name.exit, 2)
      assert(name.stderr.contains("Missing expected command (add or rm)!"), name.stderr)
      assert(name.stderr.contains("run `xl name --help`"), name.stderr)
      assertEquals(cf.exit, 2)
      assert(cf.stderr.contains("Missing expected command (add or list)!"), cf.stderr)
  }

  // ---------------------------------------------------------------------------------------------
  // verbOf and verbs
  // ---------------------------------------------------------------------------------------------

  test("verbOf skips globals and their values, --help/--version, and stops at --") {
    assertEquals(Argv.verbOf(List("-s", "view", "--json", "cell", "A1")), Some("cell"))
    assertEquals(Argv.verbOf(List("--file=view", "--json", "cell")), Some("cell"))
    assertEquals(Argv.verbOf(List("-f", "x.xlsx", "search", "--", "view")), Some("search"))
    assertEquals(Argv.verbOf(List("-s")), None)
    assertEquals(Argv.verbOf(List("-f", "view")), None)
    assertEquals(Argv.verbOf(List("--help")), None)
    assertEquals(Argv.verbOf(List("-f", "x.xlsx", "--version")), None)
    assertEquals(Argv.verbOf(List("view", "--help")), Some("view"))
    assertEquals(Argv.verbOf(List("viwe", "A1")), Some("viwe"))
    assertEquals(Argv.verbOf(Nil), None)
  }

  test("Argv.verbs is exactly the subcommand list decline renders, in usage order") {
    val usage = Cli.command(CliIO.system).showHelp.linesIterator.toVector
    val rendered = usage
      .takeWhile(_.trim.nonEmpty)
      .drop(1) // "Usage:"
      .map(_.trim.split(" ").last)
      .distinct
    assertEquals(rendered, Argv.verbs)
    assert(Argv.verbs.containsSlice(Vector("describe", "audit", "deps")), Argv.verbs.toString)
    assertEquals(Argv.verbs.distinct, Argv.verbs, "no verb listed twice")
  }

  test("globals is the documented table: value-taking flags true, switches false") {
    val valueTaking =
      Set("-f", "--file", "-s", "--sheet", "-o", "--output", "--backend", "--max-size")
    val switches =
      Set(
        "-i",
        "--in-place",
        "--stream",
        "--no-recalc",
        "--preserve-caches",
        "--compact-strings",
        "--json",
        "--strict"
      )
    assertEquals(Argv.globals.keySet, valueTaking ++ switches)
    valueTaking.foreach(k => assertEquals(Argv.globals(k), true, k))
    switches.foreach(k => assertEquals(Argv.globals(k), false, k))
  }

  // ---------------------------------------------------------------------------------------------
  // Through the harness
  // ---------------------------------------------------------------------------------------------

  test("`xl view A1:B2 -f f -s Data` ≡ `xl -f f -s Data view A1:B2` (exit, stdout, stderr)") {
    val simple = file("simple.xlsx")
    for
      canonical <- CliHarness.run("-f", simple, "-s", "Data", "view", "A1:B2")
      trailing <- CliHarness.run("view", "A1:B2", "-f", simple, "-s", "Data")
      mixed <- CliHarness.run("-s", "Data", "view", "-f", simple, "A1:B2")
    yield
      assertEquals(canonical.exit, 0, canonical.stderr)
      assertEquals(trailing, canonical)
      assertEquals(mixed, canonical)
  }

  test("`--json` after the verb still yields the envelope") {
    CliHarness.run("-f", file("simple.xlsx"), "-s", "Data", "view", "A1:B2", "--json").map { run =>
      assertEquals(run.exit, 0, run.stderr)
      val envelope = ujson.read(run.stdout)
      assertEquals(envelope("ok"), ujson.True)
      assertEquals(envelope("verb"), ujson.Str("view"))
    }
  }

  test("`xl -f f recalc --strict -o out` gates: --strict after the verb is the write gate") {
    val out = file("recalc-strict-after-verb.xlsx")
    for
      trailing <- CliHarness.run("-f", file("circular.xlsx"), "recalc", "--strict", "-o", out)
      leading <- CliHarness.run("-f", file("circular.xlsx"), "--strict", "-o", out, "recalc")
      created <- IO.blocking(Files.exists(Path.of(out)))
    yield
      assertEquals(trailing.exit, 1, trailing.stderr)
      assertEquals(trailing, leading)
      assert(!created, "a failed --strict gate writes nothing, however the flag is placed (#677)")
  }

  test("`view A1:B2 --eval --strict` keeps --strict as view's own flag") {
    CliHarness
      .run("-f", file("circular.xlsx"), "-s", "Data", "view", "A1:B2", "--eval", "--strict")
      .map { run =>
        assertEquals(run.exit, 1, run.stderr)
        assertEquals(run.stdout, "")
        assert(run.stderr.contains("Error:"), run.stderr)
      }
  }

  test("an unknown verb exits 2 with UNKNOWN_VERB, a did-you-mean line and fewer than 10 lines") {
    CliHarness.run("-f", file("simple.xlsx"), "viwe", "A1").map { run =>
      assertEquals(run.exit, 2)
      assertEquals(run.stdout, "")
      assert(run.stderr.contains("  did you mean: view"), run.stderr)
      assert(run.stderr.contains("  code: UNKNOWN_VERB"), run.stderr)
      assert(run.stderr.startsWith("Error: unknown verb 'viwe'\n"), run.stderr)
      assert(
        run.stderr.contains("usage: xl [-f FILE] [-s SHEET] [-o OUT | -i] [--json] <verb>"),
        run.stderr
      )
      assert(run.stderr.linesIterator.size < 10, run.stderr)
    }
  }

  test("an unknown verb under --json is the UNKNOWN_VERB envelope with candidates") {
    CliHarness.run("--json", "viwe").map { run =>
      assertEquals(run.exit, 2)
      val envelope = ujson.read(run.stdout)
      assertEquals(envelope("ok"), ujson.False)
      assertEquals(envelope("verb"), ujson.Str(""))
      assertEquals(envelope("error")("code"), ujson.Str("UNKNOWN_VERB"))
      assertEquals(envelope("error")("candidates"), ujson.Arr(ujson.Str("view")))
      assertEquals(run.stderr, "Error: unknown verb 'viwe'\n")
    }
  }

  test("a wrong command line is one usage line plus the first parser error, never the verb dump") {
    for
      // W2.4: `view` no longer needs a range (it defaults to the used range); `cell` still does
      missing <- CliHarness.run("-f", file("simple.xlsx"), "-s", "Data", "cell")
      noArgs <- CliHarness.run()
    yield
      assertEquals(missing.exit, 2)
      assertEquals(missing.stdout, "")
      val lines = missing.stderr.linesIterator.toVector
      // Error: first, as on every failure (the stderr contract); the usage line closes the block
      assertEquals(lines.headOption, Some("Error: Missing expected positional argument!"))
      assertEquals(
        lines.lastOption,
        Some("usage: xl [-f FILE] [-s SHEET] [-o OUT | -i] [--json] <verb> …")
      )
      assert(lines.contains("  code: USAGE"), missing.stderr)
      assert(lines.exists(_.contains("run `xl cell --help`")), missing.stderr)
      assert(lines.size < 10, missing.stderr)
      assert(!missing.stderr.contains("ungroup-cols"), "no subcommand dump: " + missing.stderr)

      assertEquals(noArgs.exit, 2)
      assert(noArgs.stderr.startsWith("Error: "), noArgs.stderr)
      assert(noArgs.stderr.contains("usage: xl "), noArgs.stderr)
      assert(noArgs.stderr.linesIterator.size < 10, noArgs.stderr)
      assert(!noArgs.stderr.contains("ungroup-cols"), "no subcommand dump: " + noArgs.stderr)
  }

  test("--help, <verb> --help and --version keep working") {
    for
      help <- CliHarness.run("--help")
      verbHelp <- CliHarness.run("put", "--help")
      version <- CliHarness.run("--version")
      verbHelpAfterGlobals <- CliHarness.run("-f", file("simple.xlsx"), "view", "--help")
    yield
      assertEquals(help.exit, 0)
      assert(help.stdout.startsWith("Usage:"), help.stdout)
      assertEquals(verbHelp.exit, 0)
      assert(verbHelp.stdout.contains("Write value(s) to cell or range."), verbHelp.stdout)
      assertEquals(verbHelp.stderr, "")
      assertEquals(version.exit, 0)
      assert(version.stdout.trim.nonEmpty)
      assertEquals(verbHelpAfterGlobals.exit, 0)
      assert(verbHelpAfterGlobals.stdout.contains("View a range"), verbHelpAfterGlobals.stdout)
  }

  test("GH-619: positionalFile names the workbook an agent passed without -f") {
    assertEquals(Argv.positionalFile(List("view", "input.xlsx", "A1:B4")), Some("input.xlsx"))
    assertEquals(Argv.positionalFile(List("view", "A1:B4", "in.XLSM")), Some("in.XLSM"))
    assertEquals(Argv.positionalFile(List("-s", "Data", "view", "in.xlsx")), Some("in.xlsx"))
    // the value of -f/--file, -o or -g is not a misplaced -f
    assertEquals(Argv.positionalFile(List("-f", "in.xlsx", "view", "A1")), None)
    assertEquals(Argv.positionalFile(List("--file=in.xlsx", "view", "A1")), None)
    assertEquals(Argv.positionalFile(List("-o", "out.xlsx", "put", "A1", "1")), None)
    assertEquals(Argv.positionalFile(List("diff", "-g", "b.xlsx")), None)
    // verbs whose own positional is a file, tokens behind --, flags, and non-workbook names
    assertEquals(Argv.positionalFile(List("lint", "book.xlsx")), None)
    assertEquals(Argv.positionalFile(List("new", "book.xlsx")), None)
    assertEquals(Argv.positionalFile(List("search", "--", "report.xlsx")), None)
    assertEquals(Argv.positionalFile(List("view", "--eval", "A1", "data.csv")), None)
    assertEquals(Argv.positionalFile(List("view", ".xlsx")), None)
    assertEquals(Argv.positionalFile(Nil), None)
  }

  test("GH-619: misplacedFile needs the parser's evidence, not just a workbook-looking token") {
    val view = List("view", "input.xlsx", "A1:B4")
    // the displaced range is the unexpected argument: the workbook sat in the range's slot
    assertEquals(Argv.misplacedFile(view, List("Unexpected argument: A1:B4")), Some("input.xlsx"))
    // decline named the token itself
    assertEquals(
      Argv.misplacedFile(List("sheets", "book.xlsx"), List("Unexpected argument: book.xlsx")),
      Some("book.xlsx")
    )
    // the missing --file, with the token where the first positional goes
    assertEquals(
      Argv.misplacedFile(List("put", "in.xlsx", "A1", "5"), List("Missing expected flag --file!")),
      Some("in.xlsx")
    )
    // a workbook-looking VALUE in a later slot is data: no hint on the missing --file
    assertEquals(
      Argv.misplacedFile(List("put", "A1", "report.xlsx"), List("Missing expected flag --file!")),
      None
    )
    // a failure about something else keeps the --help hint
    assertEquals(
      Argv.misplacedFile(List("view", "input.xlsx", "--limit", "x"), List("Invalid integer: x")),
      None
    )
    assertEquals(Argv.misplacedFile(view, Nil), None)
  }

  test("GH-620: --help behind globals is the verb's help; withoutGlobals strips them") {
    assertEquals(
      Argv.helpCandidates(List("-f", "a.xlsx", "view", "A1:B2", "--help", "--json")),
      Vector(
        List("view", "A1:B2", "--help"),
        List("view", "--help"),
        List("--help")
      )
    )
    assertEquals(Argv.withoutGlobals(List("--json", "view", "--help")), List("view", "--help"))
    assertEquals(Argv.withoutGlobals(List("-f", "a.xlsx", "--help")), List("--help"))
    assertEquals(
      Argv.withoutGlobals(List("-f", "a.xlsx", "name", "add", "--help", "--", "-f")),
      List("name", "add", "--help", "--", "-f")
    )
    for
      behindFile <- CliHarness.run("-f", file("simple.xlsx"), "--help")
      subVerb <- CliHarness.run("-f", file("simple.xlsx"), "-o", "x.xlsx", "name", "add", "--help")
      afterArgs <- CliHarness.run("-f", file("simple.xlsx"), "view", "A1:B2", "--help", "--json")
    yield
      assertEquals(behindFile.exit, 0, behindFile.stderr)
      assert(behindFile.stdout.startsWith("Usage:"), behindFile.stdout)
      assertEquals(subVerb.exit, 0, subVerb.stderr)
      assert(subVerb.stdout.contains("Add or replace a named range"), subVerb.stdout)
      assertEquals(afterArgs.exit, 0, afterArgs.stderr)
      assert(ujson.read(afterArgs.stdout)("data")("usage").str.contains("View a range"))
  }

  test("GH-619: a positional workbook gets the -f hint in text and --json usage errors") {
    for
      text <- CliHarness.run("view", "input.xlsx", "A1:B4")
      json <- CliHarness.run("--json", "view", "input.xlsx", "A1:B4")
      // A second positional is now a window (#1190). Use an invalid option for plain usage.
      plain <- CliHarness.run("-f", file("simple.xlsx"), "view", "A1:B4", "--limit", "extra")
      value <- CliHarness.run("put", "A1", "report.xlsx")
    yield
      // a workbook-looking value with the file merely missing keeps the plain hint
      assertEquals(value.exit, 2)
      assert(value.stderr.contains("  hint: run `xl put --help` for the usage"), value.stderr)
      assertEquals(text.exit, 2)
      assertEquals(text.stdout, "")
      assert(text.stderr.startsWith("Error: Missing expected flag --file!"), text.stderr)
      assert(
        text.stderr.contains(
          "  hint: did you mean -f input.xlsx? xl takes the file as -f/--file; " +
            "the positional argument is the range or verb argument"
        ),
        text.stderr
      )
      assertEquals(json.exit, 2)
      val error = ujson.read(json.stdout)("error")
      assertEquals(error("code"), ujson.Str("USAGE"))
      assert(error("hint").str.startsWith("did you mean -f input.xlsx?"), error("hint").str)
      // with -f given, the usual --help hint stands
      assertEquals(plain.exit, 2)
      assert(plain.stderr.contains("  hint: run `xl view --help` for the usage"), plain.stderr)
  }

  test("`search -- --json` searches for the text `--json`; `search --json` is a usage error") {
    for
      escaped <- CliHarness.run("-f", file("simple.xlsx"), "search", "--", "--json")
      hoisted <- CliHarness.run("-f", file("simple.xlsx"), "search", "--json")
    yield
      assertEquals(escaped.exit, 0, escaped.stderr)
      assert(escaped.stdout.startsWith("Found 0 matches"), escaped.stdout)
      // the hoisted --json puts the run in JSON mode: the usage error is an envelope on stdout
      assertEquals(hoisted.exit, 2, hoisted.stdout)
      val envelope = ujson.read(hoisted.stdout)
      assertEquals(envelope("ok"), ujson.False)
      assertEquals(envelope("error")("code"), ujson.Str("USAGE"))
  }

  test("decline's own `--` handling: `put A1 -- -5` stores -5") {
    val out = file("put-negative.xlsx")
    for
      put <- CliHarness.run("-f", file("single.xlsx"), "-o", out, "put", "A1", "--", "-5")
      cell <- CliHarness.run("-f", out, "cell", "A1")
    yield
      assertEquals(put.exit, 0, put.stderr)
      assert(Files.exists(Path.of(out)))
      assertEquals(cell.exit, 0, cell.stderr)
      assert(cell.stdout.contains("-5"), cell.stdout)
  }

  // ---------------------------------------------------------------------------------------------
  // GH-667: an output flag on a verb that never writes
  // ---------------------------------------------------------------------------------------------

  test("GH-667: outputOnReadOnlyVerb names the verb and the flag, from the registry's Needs") {
    // the four verbs the dogfood hit, the flag in every spelling and position
    assertEquals(
      Argv.outputOnReadOnlyVerb(List("-f", "f.xlsx", "view", "A1:B2", "-o", "out.xlsx")),
      Some(("view", "-o/--output"))
    )
    assertEquals(
      Argv.outputOnReadOnlyVerb(List("-f", "f.xlsx", "-s", "Data", "-o", "o.xlsx", "eval", "=1")),
      Some(("eval", "-o/--output"))
    )
    assertEquals(
      Argv.outputOnReadOnlyVerb(List("-f", "f.xlsx", "--output=o.xlsx", "evala", "=A1:B2")),
      Some(("evala", "-o/--output"))
    )
    assertEquals(
      Argv.outputOnReadOnlyVerb(List("-f", "f.xlsx", "describe", "--full", "-i")),
      Some(("describe", "-i/--in-place"))
    )
    assertEquals(
      Argv.outputOnReadOnlyVerb(List("-f", "f.xlsx", "--in-place", "names")),
      Some(("names", "-i/--in-place"))
    )
    // a write verb, a verb with a writing form (`sheets hide`), no output flag at all
    assertEquals(
      Argv.outputOnReadOnlyVerb(List("-f", "f.xlsx", "-o", "o.xlsx", "put", "A1", "1")),
      None
    )
    assertEquals(Argv.outputOnReadOnlyVerb(List("-f", "f.xlsx", "-o", "o.xlsx", "sheets")), None)
    assertEquals(Argv.outputOnReadOnlyVerb(List("-f", "f.xlsx", "view", "A1:B2")), None)
    // `-o` as a global's VALUE is data, and behind `--` it is the verb's argument
    assertEquals(Argv.outputOnReadOnlyVerb(List("-f", "f.xlsx", "-s", "-o", "view", "A1")), None)
    assertEquals(Argv.outputOnReadOnlyVerb(List("-f", "f.xlsx", "search", "--", "-o")), None)
    // an unknown verb is UNKNOWN_VERB's business
    assertEquals(
      Argv.outputOnReadOnlyVerb(List("-f", "f.xlsx", "-o", "o.xlsx", "viwe", "A1")),
      None
    )
    assertEquals(Argv.outputOnReadOnlyVerb(Nil), None)
  }

  test("GH-667: -o on a read-only verb is a usage error naming the flag, not the verb") {
    val out = file("never-written.xlsx")
    for
      view <- CliHarness.run("-f", file("simple.xlsx"), "view", "A1:B2", "-o", out)
      eval <- CliHarness.run("-f", file("simple.xlsx"), "-s", "Data", "-o", out, "eval", "=1+1")
      evala <- CliHarness.run(
        "-f",
        file("simple.xlsx"),
        "-s",
        "Data",
        "evala",
        "=A1:B2",
        "--at",
        "J3",
        "-o",
        out
      )
      describe <- CliHarness.run("-f", file("simple.xlsx"), "--output", out, "describe")
      inPlace <- CliHarness.run("-f", file("simple.xlsx"), "-i", "view", "A1")
      json <- CliHarness.run("--json", "-f", file("simple.xlsx"), "-o", out, "view", "A1")
    yield
      val runs = Vector("view" -> view, "eval" -> eval, "evala" -> evala, "describe" -> describe)
      runs.foreach { (verb, run) =>
        assertEquals(run.exit, 2, s"$verb: ${run.stderr}")
        assertEquals(run.stdout, "", verb)
        assert(
          run.stderr.startsWith(s"Error: $verb is read-only and does not take -o/--output\n"),
          s"$verb: ${run.stderr}"
        )
        assert(!run.stderr.contains("Unexpected argument"), s"$verb: ${run.stderr}")
        assert(run.stderr.contains("  code: USAGE"), s"$verb: ${run.stderr}")
        assert(run.stderr.contains("  hint: drop -o/--output"), s"$verb: ${run.stderr}")
        assert(run.stderr.contains(s"`xl $verb --help`"), s"$verb: ${run.stderr}")
        assert(
          run.stderr.endsWith("usage: xl [-f FILE] [-s SHEET] [-o OUT | -i] [--json] <verb> …\n"),
          s"$verb: ${run.stderr}"
        )
        assert(run.stderr.linesIterator.size < 10, s"$verb: ${run.stderr}")
      }
      assert(!Files.exists(Path.of(out)), "a read-only verb writes nothing")
      assertEquals(inPlace.exit, 2, inPlace.stderr)
      assert(
        inPlace.stderr.startsWith("Error: view is read-only and does not take -i/--in-place\n"),
        inPlace.stderr
      )
      assertEquals(json.exit, 2, json.stdout)
      val envelope = ujson.read(json.stdout)
      assertEquals(envelope("ok"), ujson.False)
      assertEquals(envelope("verb"), ujson.Str("view"))
      assertEquals(envelope("error")("code"), ujson.Str("USAGE"))
      assertEquals(
        envelope("error")("message"),
        ujson.Str("view is read-only and does not take -o/--output")
      )
      assert(envelope("error")("hint").str.startsWith("drop -o/--output"), json.stdout)
  }

  // ---------------------------------------------------------------------------------------------
  // GH-676: -s on a verb that never takes it, -o on `new`; GH-681: the real mistake first
  // ---------------------------------------------------------------------------------------------

  /** decline's first error for a command line, or `None` when it parses (or renders help). */
  private def declineError(args: List[String]): Option[String] =
    Cli.command(CliIO.system).parse(args, Map.empty) match
      case Left(help) => help.errors.headOption
      case Right(_) => None

  test("GH-676: sheetlessVerbs is exactly the verbs whose every parser refuses -s") {
    // Derived from the parser itself: a verb refuses -s when adding it to a command line decline
    // otherwise gets past the verb turns the first error into "Unexpected argument: <verb>"
    val refusing = Argv.verbs.filter { verb =>
      val bases = Vector(List(verb), List("-f", "f.xlsx", verb), List(verb, "out.xlsx"))
      val unexpected = s"Unexpected argument: $verb"
      bases.find(base => !declineError(base).contains(unexpected)).exists { base =>
        declineError("-s" :: "Data" :: base).contains(unexpected)
      }
    }
    assertEquals(refusing.toSet, Argv.sheetlessVerbs.keySet)
  }

  test("GH-676: sheetOnSheetlessVerb reads -s as decline does, never for a verb that takes it") {
    assertEquals(
      Argv.sheetOnSheetlessVerb(List("-f", "f.xlsx", "-s", "Data", "names")),
      Some("names")
    )
    assertEquals(
      Argv.sheetOnSheetlessVerb(List("-f", "f.xlsx", "sheets", "--sheet=Data")),
      Some("sheets")
    )
    assertEquals(Argv.sheetOnSheetlessVerb(List("-s", "Data", "lint", "f.xlsx")), Some("lint"))
    // `new --sheet` AFTER the verb is new's own repeatable option; before it, every spelling is
    // the global, which new refuses
    assertEquals(Argv.sheetOnSheetlessVerb(List("new", "out.xlsx", "--sheet", "Data")), None)
    assertEquals(Argv.sheetOnSheetlessVerb(List("new", "out.xlsx", "--sheet=Data")), None)
    assertEquals(Argv.sheetOnSheetlessVerb(List("-s", "Data", "new", "out.xlsx")), Some("new"))
    assertEquals(Argv.sheetOnSheetlessVerb(List("--sheet", "Data", "new", "out.xlsx")), Some("new"))
    assertEquals(Argv.sheetOnSheetlessVerb(List("--sheet=Data", "new", "out.xlsx")), Some("new"))
    // a verb that takes -s, -s as another global's value, -s behind `--`
    assertEquals(Argv.sheetOnSheetlessVerb(List("-f", "f.xlsx", "-s", "Data", "view", "A1")), None)
    assertEquals(Argv.sheetOnSheetlessVerb(List("-f", "-s", "names")), None)
    assertEquals(Argv.sheetOnSheetlessVerb(List("-f", "f.xlsx", "names", "--", "-s")), None)
  }

  test("GH-676: -s on a workbook verb names the flag, not the verb") {
    for
      names <- CliHarness.run("-f", file("simple.xlsx"), "-s", "Data", "names")
      sheets <- CliHarness.run("-f", file("simple.xlsx"), "sheets", "-s", "Data")
      lint <- CliHarness.run("-s", "Data", "lint", file("simple.xlsx"))
      schema <- CliHarness.run("--sheet", "Data", "schema")
      json <- CliHarness.run("--json", "-f", file("simple.xlsx"), "-s", "Data", "names")
    yield
      val runs = Vector("names" -> names, "sheets" -> sheets, "lint" -> lint, "schema" -> schema)
      runs.foreach { (verb, run) =>
        assertEquals(run.exit, 2, s"$verb: ${run.stderr}")
        assertEquals(run.stdout, "", verb)
        assert(
          run.stderr.startsWith(s"Error: $verb does not take -s/--sheet\n"),
          s"$verb: ${run.stderr}"
        )
        assert(!run.stderr.contains("Unexpected argument"), s"$verb: ${run.stderr}")
        assert(run.stderr.contains("  code: USAGE"), s"$verb: ${run.stderr}")
        assert(run.stderr.contains("  hint: drop -s/--sheet;"), s"$verb: ${run.stderr}")
      }
      assert(sheets.stderr.contains("sheets hide <name>"), sheets.stderr)
      assertEquals(json.exit, 2, json.stdout)
      val envelope = ujson.read(json.stdout)
      assertEquals(envelope("verb"), ujson.Str("names"))
      assertEquals(envelope("error")("code"), ujson.Str("USAGE"))
      assertEquals(envelope("error")("message"), ujson.Str("names does not take -s/--sheet"))
  }

  test("GH-676: `new -o out.xlsx` points at the positional") {
    val out = file("new-by-flag.xlsx")
    val positional = file("new-positional.xlsx")
    for
      flag <- CliHarness.run("new", "-o", out)
      eq <- CliHarness.run("--output=" + out, "new")
      // the line already names its output positionally: -o is still the only mistake
      beside <- CliHarness.run("new", positional, "-o", out)
      withSheets <- CliHarness.run("new", positional, "--sheet", "Data", "-o", out)
      sheet <- CliHarness.run("-s", "Data", "new", out)
      // before the verb, the long form is the global too; only after it is it new's option
      long <- CliHarness.run("--sheet", "Data", "new", out)
      longEq <- CliHarness.run("--sheet=Data", "new", out)
    yield
      Vector(flag, eq, beside, withSheets).foreach { run =>
        assertEquals(run.exit, 2, run.stderr)
        assert(run.stderr.startsWith("Error: new does not take -o/--output\n"), run.stderr)
        assert(!run.stderr.contains("Unexpected argument"), run.stderr)
        assert(
          run.stderr.contains(s"hint: new takes its output as a positional: `xl new $out`"),
          run.stderr
        )
      }
      assert(!Files.exists(Path.of(out)), "a refused command line writes nothing")
      assert(!Files.exists(Path.of(positional)), "a refused command line writes nothing")
      Vector(sheet, long, longEq).foreach { run =>
        assertEquals(run.exit, 2, run.stderr)
        assert(run.stderr.startsWith("Error: new does not take -s/--sheet\n"), run.stderr)
        assert(run.stderr.contains("--sheet after the verb"), run.stderr)
      }
  }

  test("GH-681: an unknown option beside -o on a read-only verb is reported first") {
    val out = file("never-written-681.xlsx")
    for
      bogus <- CliHarness.run("-f", file("simple.xlsx"), "view", "--bogus", "-o", out)
      sheetToo <- CliHarness.run("-f", file("simple.xlsx"), "-s", "Data", "names", "--bogus")
      newToo <- CliHarness.run("new", "-o", out, "--bogus")
      newBeside <- CliHarness.run("new", out, "-o", out, "--bogus")
      // -o the only mistake: GH-667's message stands
      only <- CliHarness.run("-f", file("simple.xlsx"), "view", "A1", "-o", out)
      // two flag mistakes and nothing else: the first rule's message
      both <- CliHarness.run("-f", file("simple.xlsx"), "-s", "Data", "-o", out, "names")
    yield
      Vector(bogus, sheetToo, newToo, newBeside).foreach { run =>
        assertEquals(run.exit, 2, run.stderr)
        assert(run.stderr.startsWith("Error: Unexpected option: --bogus\n"), run.stderr)
      }
      assert(
        only.stderr.startsWith("Error: view is read-only and does not take -o/--output\n"),
        only.stderr
      )
      assert(
        both.stderr.startsWith("Error: names is read-only and does not take -o/--output\n"),
        both.stderr
      )
      assert(!Files.exists(Path.of(out)))
  }

  // ---------------------------------------------------------------------------------------------
  // GH-766: every global a verb does not take is named; lint and batch --dry-run take --max-size
  // ---------------------------------------------------------------------------------------------

  /** The verb's own arguments to try, in order: the first that parses is the verb's base line. */
  private val baseArgs: Vector[List[String]] = Vector(
    Nil,
    List("A1"),
    List("A1", "1"),
    List("A1:B2"),
    List("=1+1"),
    List("1"),
    List("A"),
    List("1", "1"),
    List("A", "1"),
    List("Data"),
    List("Data", "Copy"),
    List("A1:B2", "D1"),
    List("A1", "note"),
    List("A1:B2", "--by", "A"),
    List("b.json"),
    List("data.csv", "A1"),
    List("data.md", "A1"),
    List("add", "Total", "Data!A1"),
    List("list"),
    List("add", "--type", "bar", "--data", "A1:B2", "--at", "D1"),
    List("image.png", "A1"),
    List("--zoom", "100"),
    List("FF0000"),
    List("--orientation", "landscape"),
    List("--header", "x"),
    List("Data", "--to", "1"),
    List("image.png", "--at", "A1"),
    List("-g", "g.xlsx"),
    List("--where", "A > 1")
  )

  /** The global flags each base starts from: the write chain needs -f and -o, the reads -f. */
  private val basePrefixes: Vector[List[String]] =
    Vector(Nil, List("-f", "f.xlsx"), List("-f", "f.xlsx", "-o", "o.xlsx"))

  /** The first command line for `verb` that decline parses, or `None`. */
  private def baseLine(verb: String): Option[List[String]] =
    (for
      prefix <- basePrefixes.iterator
      args <- baseArgs.iterator
      line = prefix ++ (verb :: args)
      if parses(line)
    yield line).nextOption()

  private def parses(line: List[String]): Boolean =
    Cli.command(CliIO.system).parse(Argv.hoist(line), Map.empty).isRight

  /**
   * Forms of a verb whose globals differ from its base line's: the standalone `batch --dry-run` and
   * `batch --schema` (no `-f`) take only --max-size, --stream and --json; `sheets hide` writes.
   */
  private val formBases: Vector[(String, List[String])] = Vector(
    "batch" -> List("batch", "--dry-run", "b.json"),
    "batch" -> List("batch", "--schema"),
    "sheets" -> List("-f", "f.xlsx", "-o", "o.xlsx", "sheets", "hide", "Data")
  )

  test("GH-766: every verb, and every extra form, has a base command line that parses") {
    val missing = Argv.verbs.filter(baseLine(_).isEmpty)
    assertEquals(missing, Vector.empty[String])
    assertEquals(formBases.filterNot((_, line) => parses(line)), Vector.empty)
  }

  /** A value for each value-taking global, by long name. */
  private val globalValues: Map[String, String] = Map(
    "--file" -> "g.xlsx",
    "--sheet" -> "Data",
    "--output" -> "p.xlsx",
    "--backend" -> "saxstax",
    "--max-size" -> "0"
  )

  /**
   * Every spelling of every global, as the tokens it adds to a command line: the bare flag (with
   * its value) and, for a value-taking long flag, the `--name=value` form.
   */
  private val globalSpellings: Vector[(String, List[String])] =
    Argv.globals.toVector.sortBy(_._1).flatMap { (name, takesValue) =>
      val long = Argv.longName(name)
      if takesValue then
        val value = globalValues.getOrElse(long, "x")
        if name.startsWith("--") then
          Vector(name -> List(name, value), name -> List(s"$name=$value"))
        else Vector(name -> List(name, value))
      else Vector(name -> List(name))
    }

  test(
    "GH-766: every verb x every global, before or after the verb, parses or names the flag — " +
      "and Argv.verbGlobals is exactly what the parser takes"
  ) {
    val io = CliIO.system
    val verbBases = Argv.verbs.flatMap(verb => baseLine(verb).map(verb -> _).toList)
    assertEquals(verbBases.size, Argv.verbs.size)
    val bases = verbBases ++ formBases
    val failures = for
      (verb, base) <- bases
      (name, tokens) <- globalSpellings
      long = Argv.longName(name)
      // a base that already carries the global (the write base's -f/-o) would only repeat it
      if !base.exists(t => Argv.longName(t.takeWhile(_ != '=')) == long)
      after <- Vector(false, true)
      line = if after then base ++ tokens else tokens ++ base
      ownFlag = after && Argv.verbOwned.get(verb).exists(_.contains(name))
      argv = Argv.hoist(line)
      failure <- (Schema.streamRefusal(verb), long) match
        // a verb that refuses --stream does so before the parser, naming the flag (GH-638)
        case (Some(refusal), "--stream") =>
          Option.unless(refusal.message.contains("--stream"))(s"${line.mkString(" ")}: $refusal")
        case _ =>
          val accepted = ownFlag || Argv.acceptedGlobals(argv).exists(_._2.contains(long))
          Cli.command(io).parse(argv, Map.empty) match
            case Right(_) =>
              Option.unless(accepted)(s"${line.mkString(" ")}: parses, table says refused")
            case Left(help) =>
              val error = Cli.usageError(argv, help.errors, io)
              if accepted then Some(s"${line.mkString(" ")}: refused (${error.message})")
              else
                Option.unless(
                  error.code == ErrorCode.USAGE &&
                    error.message.startsWith(s"$verb ") &&
                    error.message.contains(Argv.flagPair(long)) &&
                    !error.message.contains("Unexpected argument")
                )(s"${line.mkString(" ")}: ${error.message}")
    yield failure
    assertEquals(failures, Vector.empty[String])
  }

  test("GH-766: unacceptedGlobals reads globals as decline does") {
    assertEquals(
      Argv.unacceptedGlobals(List("--backend", "x", "-f", "f.xlsx", "view", "A1", "--no-recalc")),
      Vector("--backend", "--no-recalc")
    )
    assertEquals(Argv.unacceptedGlobals(List("--max-size", "0", "-f", "f.xlsx", "lint")), Vector())
    assertEquals(Argv.unacceptedGlobals(List("--max-size=0", "functions")), Vector("--max-size"))
    // a verb's own flag after it is not the global; before it, it is
    assertEquals(Argv.unacceptedGlobals(List("-f", "f.xlsx", "view", "A1", "--strict")), Vector())
    assertEquals(
      Argv.unacceptedGlobals(List("--strict", "-f", "f.xlsx", "view", "A1")),
      Vector("--strict")
    )
    assertEquals(Argv.unacceptedGlobals(List("new", "o.xlsx", "--backend", "saxstax")), Vector())
    assertEquals(
      Argv.unacceptedGlobals(List("--backend", "saxstax", "new", "o.xlsx")),
      Vector("--backend")
    )
    // a global's value is data; nothing behind `--` counts; an unknown verb has no table
    assertEquals(Argv.unacceptedGlobals(List("-f", "--backend", "names")), Vector())
    assertEquals(Argv.unacceptedGlobals(List("-f", "f.xlsx", "search", "--", "--strict")), Vector())
    assertEquals(Argv.unacceptedGlobals(List("--backend", "x", "viwe")), Vector())
    // the standalone batch forms take only --max-size, --stream and --json; with -f, every global
    assertEquals(
      Argv.unacceptedGlobals(
        List("--no-recalc", "-s", "Data", "--max-size", "0", "batch", "--dry-run", "b.json")
      ),
      Vector("--no-recalc", "--sheet")
    )
    assertEquals(
      Argv.unacceptedGlobals(List("-o", "o.xlsx", "batch", "--schema")),
      Vector("--output")
    )
    assertEquals(
      Argv.unacceptedGlobals(List("-f", "f.xlsx", "--no-recalc", "batch", "--dry-run", "b.json")),
      Vector()
    )
    assertEquals(
      Argv.unacceptedGlobals(List("--no-recalc", "batch", "b.json", "--", "--dry-run")),
      Vector()
    )
    assertEquals(
      Argv.acceptedGlobals(List("--strict", "batch", "--dry-run", "b.json")).map(_._1),
      Some("batch --dry-run")
    )
  }

  test("GH-766: Argv.sheetlessVerbs is exactly the verbs whose globals lack --sheet") {
    assertEquals(
      Argv.verbGlobals.collect { case (verb, globals) if !globals("--sheet") => verb }.toSet,
      Argv.sheetlessVerbs.keySet
    )
  }

  test("GH-766: `--max-size 0` runs lint in every position, and batch --dry-run") {
    val simple = file("simple.xlsx")
    val doc = file("dry-run-766.json")
    for
      _ <- IO.blocking(Files.writeString(Path.of(doc), """[{"op":"put","ref":"A2","value":1}]"""))
      plain <- CliHarness.run("-f", simple, "lint")
      front <- CliHarness.run("--max-size", "0", "-f", simple, "lint")
      middle <- CliHarness.run("-f", simple, "--max-size", "0", "lint")
      behind <- CliHarness.run("-f", simple, "lint", "--max-size", "0")
      positional <- CliHarness.run("--max-size", "0", "lint", simple)
      streamed <- CliHarness.run("-f", simple, "--stream", "lint", "--max-size", "0")
      dryRun <- CliHarness.run("--max-size", "0", "batch", "--dry-run", doc)
      dryRunPlain <- CliHarness.run("batch", "--dry-run", doc)
    yield
      Vector(front, middle, behind, positional, streamed).foreach { run =>
        assertEquals(run.exit, plain.exit, run.stderr)
        assertEquals(run.stdout, plain.stdout, run.stderr)
      }
      assertEquals(plain.exit, 0, plain.stderr)
      assertEquals(dryRun.exit, 0, dryRun.stderr)
      assertEquals(dryRun.stdout, dryRunPlain.stdout)
  }

  test("GH-766 + GH-768: sheets takes --compact-strings; a read names it as a global it refuses") {
    val simple = file("simple.xlsx")
    for
      onlyOther <- CliHarness.run("-f", simple, "sheets", "--no-recalc", "--compact-strings")
      onView <- CliHarness.run("-f", simple, "-s", "Data", "--compact-strings", "view", "A1")
    yield
      assertEquals(
        Argv.unacceptedGlobals(List("-f", "f.xlsx", "--compact-strings", "sheets", "list")),
        Vector()
      )
      assert(
        parses(List("-f", "f.xlsx", "-o", "o.xlsx", "sheets", "hide", "Data", "--compact-strings"))
      )
      assertEquals(onlyOther.exit, 2, onlyOther.stderr)
      assert(
        onlyOther.stderr.startsWith("Error: sheets does not take --no-recalc\n"),
        onlyOther.stderr
      )
      assertEquals(onView.exit, 2, onView.stderr)
      assert(
        onView.stderr.startsWith("Error: view does not take --compact-strings\n  code: USAGE\n"),
        onView.stderr
      )
      assert(
        onView.stderr.contains("hint: drop --compact-strings; --compact-strings drops the"),
        onView.stderr
      )
  }

  test("GH-766: a global the verb does not take is a USAGE error naming the flag") {
    val simple = file("simple.xlsx")
    for
      backend <- CliHarness.run("--backend", "scalaxml", "-f", simple, "-s", "Data", "view", "A1")
      noRecalc <- CliHarness.run("-f", simple, "sheets", "--no-recalc")
      strict <- CliHarness.run("--strict", "-f", simple, "-s", "Data", "view", "A1")
      maxSize <- CliHarness.run("--max-size", "0", "functions")
      fileOnNew <- CliHarness.run("-f", simple, "new", file("never-766.xlsx"))
      two <- CliHarness.run("-f", simple, "--preserve-caches", "lint", "--backend", "saxstax")
      json <- CliHarness.run("--json", "--max-size", "0", "schema")
      dryRun <- CliHarness.run("--no-recalc", "batch", "--dry-run", "b.json", "-s", "Data")
    yield
      def check(run: CliRun, message: String, hint: String): Unit =
        assertEquals(run.exit, 2, run.stderr)
        assertEquals(run.stdout, "")
        assert(run.stderr.startsWith(s"Error: $message\n  code: USAGE\n"), run.stderr)
        assert(run.stderr.contains(s"  hint: $hint"), run.stderr)
        assert(!run.stderr.contains("Unexpected argument"), run.stderr)
      check(backend, "view does not take --backend", "drop --backend; --backend picks a write's")
      check(noRecalc, "sheets does not take --no-recalc", "drop --no-recalc; --no-recalc applies")
      check(strict, "view does not take --strict", "drop --strict; view's own --strict gates")
      check(maxSize, "functions does not take --max-size", "drop --max-size; functions reads no")
      check(fileOnNew, "new does not take -f/--file", "drop -f/--file; new creates the file it")
      check(
        two,
        "lint does not take --preserve-caches, --backend",
        "drop --preserve-caches, --backend; --preserve-caches applies"
      )
      check(
        dryRun,
        "batch --dry-run does not take --no-recalc, -s/--sheet",
        "drop --no-recalc, -s/--sheet; batch --dry-run without -f reads and writes no workbook"
      )
      assert(dryRun.stderr.contains("Run `xl batch --help` for the usage"), dryRun.stderr)
      assert(!Files.exists(Path.of(file("never-766.xlsx"))))
      assertEquals(json.exit, 2, json.stdout)
      val envelope = ujson.read(json.stdout)
      assertEquals(envelope("verb"), ujson.Str("schema"))
      assertEquals(envelope("error")("code"), ujson.Str("USAGE"))
      assertEquals(envelope("error")("message"), ujson.Str("schema does not take --max-size"))
  }

  test("XLSB lint applies the selected input limit in both CLI modes") {
    import com.tjclp.xl.ooxml.TestFixtures
    import com.tjclp.xl.ooxml.xlsb.{Biff12, Biff12Out}
    val input = TestFixtures.copyToTemp("poi-sample.xlsb")
    for
      _ <- IO.blocking {
        scala.util.Using.resource(java.nio.file.FileSystems.newFileSystem(input)) { fs =>
          val path = fs.getPath("/xl/worksheets/sheet1.bin")
          val orig = Files.readAllBytes(path)
          val end = Biff12
            .fold("sheet", orig, 129, 130, 0)((i, r) =>
              Right(if r.kind == 130 then r.frameOffset else i)
            )
            .fold(e => fail(e.message), identity)
          val padding = Biff12Out.encode { w =>
            w.record(35, Biff12Out.encode(_.int(14)))
            w.record(12000, new Array[Byte](1100000)); w.record(36)
          }
          Files.write(path, orig.take(end) ++ padding ++ orig.drop(end))
        }
      }
      limited <- CliHarness.run("--max-size", "1", "-f", input.toString, "lint")
      unlimited <- CliHarness.run("--max-size", "0", "-f", input.toString, "lint")
      stream <- CliHarness.run("--max-size", "0", "--stream", "-f", input.toString, "lint")
    yield
      assert(limited.exit != 0)
      assertEquals(unlimited.exit, 0, unlimited.stderr)
      assertEquals(stream.exit, 0, stream.stderr)
  }
