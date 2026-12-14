package com.tjclp.xl.cli.commands

import java.nio.file.{Files, Path}

import cats.effect.{ExitCode, IO}
import cats.syntax.all.*

import com.tjclp.xl.addressing.CellRange
import com.tjclp.xl.cli.{CliIO, Main, MemoryGuard}
import com.tjclp.xl.cli.contract.{CliError, Outcome, OutputMode, Payload, Warning, WarningCode}
import com.tjclp.xl.cli.query.{CellQuery, QueryRender, QueryRequest, ReturnField}

/** The verb's own arguments, as the parser hands them over. */
final case class QueryArgs(
  question: String,
  dirs: List[Path],
  range: Option[String],
  headerRow: Option[Int],
  returns: Option[String],
  candidates: Option[Int],
  maxWorkbooks: Option[Int]
) derives CanEqual

/**
 * `xl query "<question>" (--dir <folder>… | -f <workbook>)`: find the one cell that answers a
 * question across workbooks ([[CellQuery]]). Exit 0 for every result — an answer, an ambiguous
 * list, or nothing found; 2 for a wrong command line; 3 when the `-f` workbook cannot be read.
 */
object QueryCommands:

  private val verb = "query"

  private def usage(message: String): CliError =
    CliError.usage(message, Some("run `xl query --help` for the usage"))

  /** The request a command line describes, or the usage error. */
  def request(
    args: QueryArgs,
    file: Option[Path],
    sheet: Option[String]
  ): Either[CliError, (QueryRequest, Set[ReturnField])] =
    for
      _ <- Either.cond(
        file.isDefined || args.dirs.nonEmpty,
        (),
        usage("query needs --dir <folder> (repeatable) or -f <workbook>")
      )
      _ <- Either.cond(
        file.isEmpty || args.dirs.isEmpty,
        (),
        usage("query takes --dir or -f, not both")
      )
      _ <- Either.cond(args.question.trim.nonEmpty, (), usage("query needs a question"))
      range <- args.range.traverse(r => CellRange.parse(r).leftMap(e => usage(s"--range: $e")))
      _ <- args.headerRow
        .filter(_ < 1)
        .fold(Right(()))(n => Left(usage(s"--header-row must be 1 or more, got $n")))
      fields <- args.returns.fold(Right(ReturnField.all))(spec =>
        ReturnField
          .parse(spec)
          .leftMap(bad =>
            usage(s"--return: unknown field '$bad' (value, formula, labels, precedents)")
          )
      )
      _ <- args.candidates
        .filter(_ < 1)
        .fold(Right(()))(n => Left(usage(s"--candidates must be 1 or more, got $n")))
      _ <- args.maxWorkbooks
        .filter(_ < 1)
        .fold(Right(()))(n => Left(usage(s"--max-workbooks must be 1 or more, got $n")))
    yield
      val req = QueryRequest(
        text = args.question,
        roots = args.dirs.toVector,
        file = file,
        sheet = sheet,
        range = range,
        headerRow = args.headerRow,
        maxWorkbooks = args.maxWorkbooks.getOrElse(12),
        maxCandidates = args.candidates.getOrElse(5),
        runnersUp = args.candidates.isDefined,
        withPrecedents = fields(ReturnField.Precedents)
      )
      (req, fields)

  def run(
    args: QueryArgs,
    file: Option[Path],
    sheet: Option[String],
    maxSize: Option[Long],
    io: CliIO,
    mode: OutputMode
  ): IO[ExitCode] =
    val checked = IO
      .blocking(args.dirs.find(d => !Files.isDirectory(d)))
      .map(_.fold(request(args, file, sheet))(d => Left(usage(s"--dir $d is not a directory"))))
    checked.flatMap {
      case Left(error) => Main.emit(Outcome.failed(verb, error), mode, io)
      case Right((req, fields)) =>
        val config = Main.buildReaderConfig(maxSize)
        IO.ref(Vector.empty[Warning])
          .flatMap { warnings =>
            val excel = MemoryGuard.excel(
              handler = w => warnings.update(_ :+ Warning(WarningCode.READER_WARNING, w.toString)),
              warn = w => warnings.update(_ :+ w),
              streamLimits = config
            )
            CellQuery.run(req, excel, config).attempt.flatMap { attempt =>
              warnings.get.map { readerWarnings =>
                attempt match
                  case Left(e) => Outcome.failed(verb, CliError.fromThrowable(e), readerWarnings)
                  case Right(result) =>
                    val payload = mode match
                      case OutputMode.Json => Payload.Json(QueryRender.json(result, fields))
                      case OutputMode.Text => Payload.text(QueryRender.text(result))
                    val skipped = result.warnings.map(Warning(WarningCode.READER_WARNING, _))
                    val truncated = result.truncatedSheets.map(s =>
                      Warning(
                        WarningCode.TRUNCATED,
                        s"$s: searched the first ${CellQuery.maxRows} rows and as many columns as fit in ${CellQuery.maxCells} cells"
                      )
                    )
                    val unsearched = Option.when(result.unsearched > 0)(
                      Warning(
                        WarningCode.TRUNCATED,
                        s"${result.unsearched} matching workbooks not searched (--max-workbooks ${req.maxWorkbooks})"
                      )
                    )
                    Outcome.ok(
                      verb,
                      payload,
                      readerWarnings ++ skipped ++ truncated ++ unsearched.toList
                    )
              }
            }
          }
          .flatMap(Main.emit(_, mode, io))
    }
