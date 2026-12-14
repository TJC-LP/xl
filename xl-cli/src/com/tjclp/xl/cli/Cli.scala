package com.tjclp.xl.cli

import cats.effect.{ExitCode, IO}
import cats.implicits.*
import com.monovore.decline.{Command, Opts, Visibility}

import com.tjclp.xl.cli.Main.*
import com.tjclp.xl.cli.contract.{
  Argv,
  CliError,
  Diagnostics,
  ErrorCode,
  ExitCodes,
  Outcome,
  OutputMode,
  Payload,
  Schema
}
import com.tjclp.xl.text.Suggest

/**
 * The `xl` command line as a value.
 *
 * [[program]] is the complete verb tree with every handler wired to a [[CliIO]]; [[run]] is what
 * the binary does with argv: hoist the globals ([[contract.Argv]]), parse, then run the selected
 * handler or render help. Keeping both behind an injectable `CliIO` lets the contract suite
 * (`CliHarness` under xl-cli/test) drive the real parser and the real handlers in-process and pin
 * exit code, stdout and stderr byte for byte.
 *
 * Help and version behaviour replace decline-effect's `CommandIOApp`, whose `run` is final and
 * prints through an ambient console:
 *   - `--help` (top-level or `xl <verb> --help`) is a RESULT: the help text on stdout, exit 0 —
 *     `xl put --help | head` works and an agent capturing stdout sees it (GH-620). Under `--json`
 *     it is the `ok:true` envelope with `data.usage` holding the same text
 *   - an unknown verb is `UNKNOWN_VERB` (exit 2) with the nearest verb names as "did you mean"
 *   - any other parse failure is `USAGE` (exit 2): the first parser error with the verb's `--help`
 *     as the hint — or, when a workbook path was passed positionally (`xl view input.xlsx A1:B4`,
 *     the most frequent agent mistake, GH-619), `did you mean -f <path>?` — then the one-line
 *     [[usage]], never the full subcommand dump (ADR-017 §2.2). With `--json` among the arguments
 *     both render the `ok:false` envelope instead (§2.4), so a program never has to parse help text
 *     out of a failed call
 *   - `--version` / `-v` prints the version on stdout and exits 0; with `--json` it is the
 *     `ok:true` envelope carrying `data.version` (#937)
 *
 * Command errors go to stderr as `Error: <message>` plus a `code:` line ([[contract.Diagnostics]]);
 * stdout is empty on every failure. Under the global `--json` every result — success or failure —
 * is one envelope on stdout ([[contract.Render.json]]). Nothing escapes as a stack trace: a failure
 * no handler classified is rendered by [[run]]'s last-resort handler as `INTERNAL` (exit 3), in the
 * mode the command line asked for.
 */
object Cli:

  val name: String = "xl"

  /** The one-line usage a wrong command line gets; the verbs are listed by `xl --help`. */
  val usage: String = "usage: xl [-f FILE] [-s SHEET] [-o OUT | -i] [--json] <verb> …"

  /** The `--help` header: what the tool is, then the exit-code table every pipeline branches on. */
  val header: String =
    """LLM-friendly Excel operations (stateless)
      |
      |Exit codes:
      |  0  ok
      |  1  completed with findings or a failed gate (diff differs, lint findings, --strict) — never a failure; nothing written
      |  2  usage — the command line is wrong; nothing read, nothing written
      |  3  failed — the operation could not complete; nothing written
      |Results go to stdout; errors (Error: <message>, then code:/hint: lines) and warnings go to stderr.
      |--json wraps every result, success or failure, in one JSON envelope on stdout:
      |  {ok, exitCode, verb, version, data, warnings, error}""".stripMargin

  /** The verb tree. Options and handlers live in [[Main]]; this is the wiring between them. */
  def program(io: CliIO): Opts[IO[ExitCode]] =
    // Workbook-level: only --file (no --sheet). `names` reads workbook.xml alone, so --stream is
    // the same O(1) read (GH-638)
    val workbookSubcmds = namesCmd
    val workbookOpts = (fileOpt, maxSizeOpt, streamOpt, jsonOpt, workbookSubcmds).mapN {
      (file, maxSize, stream, mode, cmd) =>
        Main.run(file, None, None, None, None, maxSize, stream, cmd, io, mode)
    }

    // Sheets command: --file required, --output optional (required for hide/show, not for list)
    // This needs its own opts chain because list doesn't need output but hide/show do
    val sheetsOpts =
      (
        fileOpt,
        outputOpt.orNone,
        inPlaceOpt,
        backendOpt,
        maxSizeOpt,
        streamOpt,
        compactStringsOpt,
        jsonOpt,
        sheetsCmd
      ).mapN { (file, outOpt, inPlace, backend, maxSize, stream, compact, mode, cmd) =>
        runWorkbookCommand(
          outOpt,
          inPlace,
          file,
          None,
          backend,
          maxSize,
          stream,
          cmd,
          WritePolicy(compactStrings = compact),
          io,
          mode
        )
      }

    // Headless commands: --file is optional (for constant formulas like =1+1, =PI())
    // Note: --stream not supported for eval (needs formula analysis)
    // evala requires --file (array formulas need sheet context)
    val headlessOpts =
      (fileOpt.orNone, sheetOpt, maxSizeOpt, jsonOpt, evalCmd orElse evalArrayCmd).mapN {
        (fileOpt, sheet, maxSize, mode, cmd) =>
          fileOpt match
            case None => runHeadless(None, sheet, maxSize, cmd, io, mode)
            case Some(path) =>
              WorkbookPasswords.input(path, io, buildReaderConfig(maxSize))((actual, _) =>
                runHeadless(Some(actual), sheet, maxSize, cmd, io, mode)
              )
      }

    // Sheet-level read-only: --file and --sheet (no --output)
    val sheetReadOnlySubcmds =
      boundsCmd orElse viewCmd orElse cellCmd orElse searchCmd orElse statsCmd orElse filterCmd orElse describeCmd orElse auditCmd orElse depsCmd

    val sheetReadOnlyOpts =
      (fileOpt, sheetOpt, maxSizeOpt, streamOpt, jsonOpt, sheetReadOnlySubcmds).mapN {
        (file, sheet, maxSize, stream, mode, cmd) =>
          Main.run(file, sheet, None, None, None, maxSize, stream, cmd, io, mode)
      }

    // Sheet-level write: --file, --sheet, and --output (required)
    // --stream uses SAX/StAX workbook writes for modifying commands.
    val sheetWriteSubcmds =
      putCmd orElse putfCmd orElse styleCmd orElse rowCmd orElse colCmd orElse groupRowsCmd orElse groupColsCmd orElse ungroupRowsCmd orElse ungroupColsCmd orElse autoFitCmd orElse batchCmd orElse recalcCmd orElse importCmd orElse importMdCmd orElse addSheetCmd orElse removeSheetCmd orElse renameSheetCmd orElse moveSheetCmd orElse copySheetCmd orElse mergeCmd orElse unmergeCmd orElse commentCmd orElse removeCommentCmd orElse clearCmd orElse fillCmd orElse sortCmd orElse freezeCmd orElse unfreezeCmd orElse copyCmd orElse nameCmd orElse insertRowsCmd orElse deleteRowsCmd orElse insertColsCmd orElse deleteColsCmd orElse chartCmd orElse addImageCmd orElse sheetViewCmd orElse tabColorCmd orElse autoFilterCmd orElse pageSetupCmd orElse headerFooterCmd orElse cfCmd

    val sheetWriteOpts =
      (
        fileOpt,
        sheetOpt,
        outputOpt.orNone,
        inPlaceOpt,
        backendOpt,
        maxSizeOpt,
        streamOpt,
        writePolicyOpt,
        jsonOpt,
        sheetWriteSubcmds
      ).mapN { (file, sheet, outOpt, inPlace, backend, maxSize, stream, policy, mode, cmd) =>
        runWorkbookCommand(
          outOpt,
          inPlace,
          file,
          sheet,
          backend,
          maxSize,
          stream,
          cmd,
          policy,
          io,
          mode
        )
      }

    // Standalone: no --file required (creates new files)
    val standaloneOpts = (jsonOpt, newCmd).mapN {
      case (mode, (outPath, sheetName, sheets, backend)) =>
        runStandalone(outPath, sheetName, sheets, backend, io, mode)
    }

    val convertCmd = Opts.subcommand(
      "convert",
      "Convert an Excel workbook and report any feature loss"
    )(
      Opts
        .flag("allow-loss", help = "Allow omitted features and list them in the conversion report")
        .orFalse
    )
    val conversionOpts =
      (fileOpt, outputOpt.orNone, inPlaceOpt, maxSizeOpt, streamOpt, jsonOpt, convertCmd).mapN {
        (source, dest, inPlace, maxSize, stream, mode, allowLoss) =>
          Main.runConversion(source, dest, inPlace, maxSize, stream, allowLoss, io, mode)
      }

    // Diff: compares -f against -g (two inputs, no output); custom exit codes
    val diffOpts = (fileOpt, sheetOpt, maxSizeOpt, jsonOpt, diffCmd).mapN {
      (file, sheet, maxSize, mode, cmd) =>
        cmd match
          case CliCommand.Diff(file2, format, formulasOnly, cellsOnly) =>
            WorkbookPasswords.input(file, io, buildReaderConfig(maxSize)) { (left, _) =>
              WorkbookPasswords.input(file2, io, buildReaderConfig(maxSize)) { (right, _) =>
                runDiff(
                  left,
                  right,
                  sheet,
                  maxSize,
                  CliCommand.diffFormat(format, mode),
                  formulasOnly,
                  cellsOnly,
                  io,
                  mode
                )
              }
            }
          case other => internal("diff", s"Unexpected diff command: $other", io, mode)
    }

    // Lint: raw-zip structural validation (GH-397, no output file); custom exit codes.
    // The file arrives via -f or positionally (GH-422); exactly one form must be used. --stream
    // SAX-scans the sheet parts instead of parsing them (the same findings, GH-638). --strict is
    // the global flag (Argv hoists it in front of the verb): hygiene findings fail the gate too.
    // XLSB streams BIFF12 records under the selected reader limits.
    val lintOpts =
      (fileOpt.orNone, maxSizeOpt, streamOpt, strictGlobalOpt, jsonOpt, lintCmd).mapN {
        case (flagFile, maxSize, stream, strict, mode, (cmd, positional)) =>
          cmd match
            case CliCommand.Lint(format) =>
              resolveLintFile(flagFile, positional) match
                case Right(file) =>
                  runLint(
                    file,
                    CliCommand.lintFormat(format, mode),
                    io,
                    mode,
                    stream,
                    strict,
                    buildReaderConfig(maxSize)
                  )
                case Left(msg) =>
                  emit(Outcome.failed("lint", CliError.usage(msg, None)), mode, io)
            case other => internal("lint", s"Unexpected lint command: $other", io, mode)
      }

    // Query: one cell across workbooks (--dir folders or one -f workbook). Not --stream: the
    // engine picks the reader per workbook
    val queryOpts = (fileOpt.orNone, sheetOpt, maxSizeOpt, jsonOpt, queryCmd).mapN {
      (file, sheet, maxSize, mode, args) =>
        com.tjclp.xl.cli.commands.QueryCommands.run(args, file, sheet, maxSize, io, mode)
    }

    // Info commands: no file required
    val infoOpts = (jsonOpt, functionsCmd).mapN((mode, _) => runInfo(io, mode))
    val rasterOpts = (jsonOpt, rasterizersCmd).mapN((mode, _) => runRasterizers(io, mode))

    // Standalone batch forms — `--dry-run <source>` validates, `--schema` prints the document's
    // JSON Schema — need no --file or --output. Same shape as the other standalone runners: a bad
    // source (invalid JSON, missing file) is a diagnostic on stderr with the code's exit, never an
    // escaped exception (which IOApp would print as a trace with exit 1).
    // (--stream and --max-size are accepted and change nothing: a dry run reads no workbook, and
    // the document it validates is the one the streaming batch applies — GH-766)
    val batchDryRunOpts =
      (
        streamOpt,
        maxSizeOpt,
        jsonOpt,
        Opts.subcommand("batch", batchHelp)(batchStandaloneArgs)
      ).mapN { (_, _, mode, form) =>
        batchStandaloneOutcome(form, io, mode).flatMap(emit(_, mode, io))
      }

    // The contract itself (ADR-017 §2.13): `xl schema [--json]`, no file required
    val contractOpts = schemaOpts(io)

    rasterOpts orElse infoOpts orElse contractOpts orElse standaloneOpts orElse conversionOpts orElse diffOpts orElse lintOpts orElse queryOpts orElse headlessOpts orElse sheetsOpts orElse workbookOpts orElse sheetReadOnlyOpts orElse batchDryRunOpts orElse sheetWriteOpts

  /** The parser the binary runs: the program plus `--version`, under decline's `--help`. */
  def command(io: CliIO): Command[IO[ExitCode]] =
    Command(name, header, helpFlag = true)(versionFlag(io) orElse program(io))

  /**
   * argv to exit code (see the object doc): hoist the globals in front of the verb, refuse an
   * unknown verb with a suggestion, then parse and run the handler or render help. A usage failure
   * with `--json` among the arguments is the envelope (exit 2) rather than text: the parser never
   * reached a handler that could have seen the flag, so the flag is read here
   * ([[contract.Argv.wantsJson]] — a `--json` that is the value of `-o` is a file name, not the
   * flag, exactly as decline will read it).
   *
   * The last-resort handler is the contract's floor: whatever a handler lets escape (the staging
   * and commit steps run outside the handlers' own `attempt`) is still one diagnostic — or one
   * envelope — with the code [[contract.CliError.fromThrowable]] assigns, never a stack trace. Its
   * floor has a floor: cats-effect never delivers a fatal error (an `OutOfMemoryError` above all)
   * to this handler — it halts the runtime — so the in-memory load catches that one inside its own
   * thunk and re-raises it typed ([[MemoryGuard]], GH-636); every other `Error` stays fatal.
   */
  def run(args: List[String], io: CliIO): IO[ExitCode] =
    val hoisted = Argv.hoist(args)
    // --help answers for the verb whatever --stream would have said (GH-638): the flag is dropped
    // so a parser that never takes it still renders its help
    val argv = if hoisted.contains("--help") then hoisted.filterNot(_ == "--stream") else hoisted
    val mode = if Argv.wantsJson(argv) then OutputMode.Json else OutputMode.Text
    // `verb` is Argv.verbOf(argv); parseLine handles `--help` (GH-620), usageError names the
    // mistake (GH-619, GH-667, GH-676, GH-681, GH-766)
    def parse(verb: Option[String]): IO[ExitCode] =
      IO(parseLine(argv, io))
        .flatMap {
          case Right(handler) => handler
          case Left(help) if help.errors.nonEmpty =>
            usageFailure(verb.getOrElse(""), usageError(argv, help.errors, io), mode, io)
          case Left(help) => showHelp(verb.getOrElse(""), help.toString, mode, io)
        }
        .handleErrorWith { escaped =>
          emit(Outcome.failed(verb.getOrElse(""), CliError.fromThrowable(escaped)), mode, io)
        }
    Argv.verbOf(argv) match
      case Some(word) if !Argv.verbs.contains(word) =>
        // A verb's own option before the verb leaves its value where the verb should be
        val before = argv
          .lift(argv.indexOf(word) - 1)
          .filter(f => f.startsWith("--") && !Argv.globals.contains(f))
        val error = CliError(
          ErrorCode.UNKNOWN_VERB,
          s"unknown verb '$word'",
          hint = Some(before.fold("run `xl --help` for the list of verbs") {
            case "--dir" => "--dir is an option of query: xl query \"<question>\" --dir <folder>"
            case f => s"$f is an option of a verb: put it after the verb"
          }),
          candidates = Suggest.closest(word, Argv.verbs)
        )
        usageFailure("", error, mode, io)
      // GH-638: a verb that refuses --stream is refused here, before the parser and before any
      // read, from the table `xl schema` publishes (a verb's own flags — describe --full, sheets
      // --stats, view --eval — are refused by their handlers once parsed)
      case Some(word) if Argv.wantsStream(argv) =>
        Schema.streamRefusal(word) match
          case Some(error) => emit(Outcome.failed(word, error), mode, io)
          case None => parse(Some(word))
      case verb => parse(verb)

  /**
   * decline's parse of one (hoisted) command line. GH-620: `--help` anywhere before `--` is a
   * request for the verb's help, whatever else rides along: decline refuses `--help` behind an
   * option or positional it did not expect (`--json --help`, `-f a.xlsx --help`, `view A1:B2
   * --help`), so the candidates of [[Argv.helpCandidates]] are tried in order and the first clean
   * help wins.
   */
  private def parseLine(line: List[String], io: CliIO) =
    val attempt = (args: List[String]) => command(io).parse(args, sys.env)
    if line.takeWhile(_ != "--").contains("--help") then
      val attempts = Argv.helpCandidates(line).map(attempt)
      attempts
        .collectFirst { case left @ Left(help) if help.errors.isEmpty => left }
        .getOrElse(attempts.headOption.getOrElse(attempt(line)))
    else attempt(line)

  /**
   * The USAGE error for a hoisted command line decline refused with `errors`. Parses only; runs no
   * handler, so the contract suite checks it over every verb and global (ArgvSpec).
   *
   * A global the verb cannot take is the one mistake decline cannot name: its first error is the
   * verb, not the flag (GH-667, GH-676, GH-766 — [[Argv.misuses]]). It is reported when the line
   * without it parses; otherwise another mistake rides along (`view --bogus -o x`) and decline's
   * error for the repaired line names that one first (GH-681).
   */
  private[cli] def usageError(argv: List[String], errors: List[String], io: CliIO): CliError =
    val verb = Argv.verbOf(argv)
    // decline's first error, with the -f hint when a workbook path sat in a positional slot
    // (GH-619)
    def declineUsage(line: List[String], lineErrors: List[String]): CliError =
      val hint = Argv.misplacedFile(line, lineErrors) match
        case Some(path) =>
          s"did you mean -f $path? xl takes the file as -f/--file; " +
            "the positional argument is the range or verb argument"
        case None => s"run `xl ${verb.fold("")(_ + " ")}--help` for the usage"
      CliError.usage(
        lineErrors.headOption.fold("invalid command line") { first =>
          if verb.isEmpty then compact(first) else first
        },
        Some(hint)
      )
    val misuses = Argv.misuses(argv)
    (misuses.headOption, misuses.lastOption) match
      case (Some(first), Some(last)) =>
        val repairedErrors = (last.repaired :: last.fallback.toList).map { line =>
          parseLine(line, io).fold(_.errors, _ => Nil)
        }
        repairedErrors match
          case firstErrors :: _ if repairedErrors.forall(_.nonEmpty) =>
            declineUsage(last.repaired, firstErrors)
          case _ => CliError.usage(first.message, Some(first.hint))
      case _ => declineUsage(argv, errors)

  /**
   * decline's first error, minus the one dump it embeds: with no verb at all it lists every
   * subcommand inside "Missing expected command (a or b or …)!", which is the help, not an error.
   * Applied only when no verb was given: a verb missing its sub-verb (`name`, `cf`) keeps decline's
   * own short list (`Missing expected command (add or rm)!`).
   */
  private def compact(error: String): String =
    if error.startsWith("Missing expected command") then "Missing expected command: no verb given"
    else error

  /**
   * A wrong command line (exit 2): under `--json` the `ok:false` envelope; in text mode the
   * diagnostics block — `Error:` first on stderr, as on every failure — then the one-line
   * [[usage]], nothing on stdout.
   */
  private def usageFailure(
    verb: String,
    error: CliError,
    mode: OutputMode,
    io: CliIO
  ): IO[ExitCode] =
    mode match
      case OutputMode.Json => emit(Outcome.failed(verb, error), mode, io)
      case OutputMode.Text =>
        io.err(s"${Diagnostics.render(error)}\n$usage").as(error.exitCode)

  /**
   * `--help` as a result (GH-620): the text on stdout in text mode; under `--json` the `ok:true`
   * envelope whose `data.usage` is that text, so a program asks for and reads a verb's usage the
   * way it reads every other result.
   */
  private def showHelp(verb: String, text: String, mode: OutputMode, io: CliIO): IO[ExitCode] =
    mode match
      case OutputMode.Json =>
        emit(Outcome.ok(verb, Payload.Json(ujson.Obj("usage" -> ujson.Str(text)))), mode, io)
      case OutputMode.Text => io.out(text).as(ExitCodes.ok)

  /** A dispatch arm the parser cannot reach: a defect, reported like any other failure (exit 3). */
  private def internal(verb: String, message: String, io: CliIO, mode: OutputMode): IO[ExitCode] =
    emit(Outcome.failed(verb, CliError(ErrorCode.INTERNAL, message)), mode, io)

  /**
   * The flag decline-effect's `CommandIOApp` added: `--version`/`-v`, partially visible. Plain, it
   * prints the bare version; with `--json` (#937) it is the `ok:true` envelope whose `data.version`
   * is that version, under the verb `"version"` (#952: not the `""` of a top-level `--help`).
   */
  private def versionFlag(io: CliIO): Opts[IO[ExitCode]] =
    val flag = Opts.flag(
      long = "version",
      short = "v",
      help = "Print the version number and exit.",
      visibility = Visibility.Partial
    )
    (flag, jsonOpt).mapN { (_, mode) =>
      mode match
        case OutputMode.Json =>
          val data = ujson.Obj("version" -> ujson.Str(BuildInfo.version))
          emit(Outcome.ok("version", Payload.Json(data)), mode, io)
        case OutputMode.Text => io.out(BuildInfo.version).as(ExitCode.Success)
    }
