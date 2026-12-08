package com.tjclp.xl.cli.query

import java.nio.charset.StandardCharsets
import java.nio.file.{Files, Path, Paths}

import cats.effect.{ExitCode, IO, IOApp}
import cats.syntax.all.*

import com.tjclp.xl.cli.contract.Golden
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig

/**
 * The 20-question eval of `xl query` (`xl-cli/test/resources/query/questions.json`): every question
 * runs through [[CellQuery.run]] over the fixture folder, re-reading its workbooks, and is scored
 * the way the file's `scoring` block says.
 */
object QueryEval:

  val questionsFile: Path = Golden.repoRoot.resolve("xl-cli/test/resources/query/questions.json")

  final case class Outcome(
    id: String,
    question: String,
    expected: String,
    got: String,
    correct: Boolean,
    status: String,
    score: Option[Double],
    ms: Long
  )

  final case class Report(outcomes: Vector[Outcome], wallMs: Long):
    def score: Int = outcomes.count(_.correct)
    def total: Int = outcomes.size

    def table: String =
      val header =
        "| id | ok | status | got | score | ms |\n|----|----|--------|-----|-------|----|"
      val rows = outcomes.map { o =>
        val s = o.score.fold("")(v => f"$v%.2f")
        s"| ${o.id} | ${if o.correct then "yes" else "NO"} | ${o.status} | ${o.got} | $s | ${o.ms} |"
      }
      (header +: rows :+ s"\n$score/$total correct in $wallMs ms").mkString("\n")

    def json: ujson.Obj =
      ujson.Obj(
        "score" -> score,
        "total" -> total,
        "wall_ms" -> wallMs.toDouble,
        "per_question" -> ujson.Arr.from(outcomes.map { o =>
          ujson.Obj(
            "id" -> o.id,
            "question" -> o.question,
            "expected" -> o.expected,
            "got" -> o.got,
            "correct" -> o.correct,
            "ms" -> o.ms.toDouble
          )
        })
      )

  def questions: IO[Vector[ujson.Value]] =
    IO.blocking(Files.readString(questionsFile, StandardCharsets.UTF_8))
      .map(text => ujson.read(text)("questions").arr.toVector)

  private def fileName(path: String): String =
    Option(Paths.get(path).getFileName).fold(path)(_.toString)

  private def describe(q: ujson.Value): String =
    q("expect").str match
      case "answer" =>
        s"ok ${q("file").str} ${q("sheet").str}!${q("cell").str} = ${q("value").num}"
      case "ambiguous" =>
        val cells =
          q("mustInclude").arr.map(m => s"${m("file").str} ${m("sheet").str}!${m("cell").str}")
        s"ambiguous (${q.obj.get("reason").fold("")(_.str)}) incl. ${cells.mkString("; ")}"
      case other => other

  private def describe(r: QueryResult): String =
    def cell(a: AnswerCell): String =
      val c = a.candidate
      s"${fileName(c.file)} ${c.qualified} = ${c.record.formatted}"
    r.status match
      case QueryStatus.Ok => s"ok ${r.answer.fold("")(cell)}"
      case QueryStatus.Ambiguous =>
        s"ambiguous (${r.reason.fold("")(_.name)}): ${r.candidates.map(cell).mkString("; ")}"
      case QueryStatus.NotFound => s"not_found (${r.reason.fold("")(_.name)})"

  private def closeTo(expected: Double, got: BigDecimal): Boolean =
    val g = got.toDouble
    math.abs(g - expected) <= 1e-6 * math.max(1.0, math.abs(expected))

  private def sameCell(c: Candidate, file: String, sheet: String, cell: String): Boolean =
    fileName(c.file) == file && c.sheet.value == sheet && c.ref.toA1 == cell

  /** Whether `r` answers question `q` as the scoring rules say. */
  def correct(q: ujson.Value, r: QueryResult): Boolean =
    q("expect").str match
      case "answer" =>
        r.status == QueryStatus.Ok && r.answer.exists { a =>
          val c = a.candidate
          val valueOk = c.record.value match
            case com.tjclp.xl.cells.CellValue.Number(n) => closeTo(q("value").num, n)
            case _ => false
          val formulaOk =
            q.obj.get("formula").forall(f => c.record.formula.map(_.text).contains(f.str))
          val precedentsOk = q.obj.get("precedents").forall { ps =>
            val want = ps.arr.map(p => (p("sheet").str, p("cell").str)).toSet
            val got = a.precedents
              .getOrElse(Vector.empty)
              .flatMap(p => p.cell.map(rec => (p.sheet.value, rec.ref.toA1)).toList)
            got.toSet == want
          }
          sameCell(c, q("file").str, q("sheet").str, q("cell").str) && valueOk && formulaOk &&
          precedentsOk
        }
      case "ambiguous" =>
        r.status == QueryStatus.Ambiguous && r.answer.isEmpty &&
        q("mustInclude").arr.forall { m =>
          r.candidates.exists(a =>
            sameCell(a.candidate, m("file").str, m("sheet").str, m("cell").str)
          )
        }
      case _ => r.status == QueryStatus.NotFound && r.answer.isEmpty

  /** Run every question over `dir` (fixtures already written there). */
  def run(dir: Path): IO[Report] =
    val excel = ExcelIO.instance[IO]
    questions.flatMap { qs =>
      IO.monotonic.flatMap { start =>
        qs.traverse { q =>
          val text = q("question").str
          IO.monotonic.flatMap { t0 =>
            CellQuery
              .run(QueryRequest(text, Vector(dir)), excel, ReaderConfig.default)
              .flatMap { r =>
                IO.monotonic.map { t1 =>
                  Outcome(
                    id = q("id").str,
                    question = text,
                    expected = describe(q),
                    got = describe(r),
                    correct = correct(q, r),
                    status = r.status.name,
                    score = r.answer.orElse(r.candidates.headOption).map(_.candidate.score),
                    ms = (t1 - t0).toMillis
                  )
                }
              }
          }
        }.flatMap(outcomes => IO.monotonic.map(end => Report(outcomes, (end - start).toMillis)))
      }
    }

/**
 * `./mill xl-cli.test.runMain com.tjclp.xl.cli.query.QueryEvalMain <fixture dir> [results.json]`:
 * writes the fixtures (not timed), runs the eval with the clock, prints the table and exits 1 under
 * 18 correct, over 30 s in total or over 5 s for one question.
 */
object QueryEvalMain extends IOApp:
  def run(args: List[String]): IO[ExitCode] =
    val dir = Paths.get(args.headOption.getOrElse("xl-query-fixtures")).toAbsolutePath
    val out = args.lift(1).map(Paths.get(_))
    for
      _ <- QueryFixtures.writeAll(dir)
      report <- QueryEval.run(dir)
      _ <- IO.println(report.table)
      _ <- out.traverse_(p =>
        IO.blocking(Files.writeString(p, ujson.write(report.json, indent = 2) + "\n"))
      )
      slow = report.outcomes.exists(_.ms > 5000) || report.wallMs > 30000
    yield if report.score >= 18 && !slow then ExitCode.Success else ExitCode.Error
