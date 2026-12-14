package com.tjclp.xl.cli.query

import java.nio.charset.StandardCharsets
import java.nio.file.{Files, Path, Paths}

import cats.effect.{ExitCode, IO, IOApp}
import cats.syntax.all.*

import com.tjclp.xl.cli.contract.Golden
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig

/**
 * The evals of `xl query`: the 20 questions over the 30 books (`questions.json`) and the layout
 * questions over the layout fixtures (`questions-layouts.json`, which also holds unscored
 * `probes`). Every question runs through [[CellQuery.run]] over its fixture folder, re-reading the
 * workbooks, and is scored the way the file's `scoring` block says.
 */
object QueryEval:

  val questionsFile: Path = Golden.repoRoot.resolve("xl-cli/test/resources/query/questions.json")

  val layoutQuestionsFile: Path =
    Golden.repoRoot.resolve("xl-cli/test/resources/query/questions-layouts.json")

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

  /** `outcomes` are scored; `probes` only need no wrong `ok` answer. */
  final case class Report(
    outcomes: Vector[Outcome],
    wallMs: Long,
    probes: Vector[Outcome] = Vector.empty
  ):
    def score: Int = outcomes.count(_.correct)
    def total: Int = outcomes.size

    /** Scored questions and probes answered `ok` with the wrong cell. */
    def wrongOk: Vector[Outcome] =
      (outcomes ++ probes).filter(o => o.status == QueryStatus.Ok.name && !o.correct)

    def table: String =
      val header =
        "| id | ok | status | got | score | ms |\n|----|----|--------|-----|-------|----|"
      val rows = outcomes.map { o =>
        val s = o.score.fold("")(v => f"$v%.2f")
        s"| ${o.id} | ${if o.correct then "yes" else "NO"} | ${o.status} | ${o.got} | $s | ${o.ms} |"
      }
      val probeLine = Option.when(probes.nonEmpty)(
        s"probes: ${probes.count(_.correct)}/${probes.size} as expected" +
          probes.filterNot(_.correct).map(o => s"\n  ${o.id}: ${o.got}").mkString
      )
      (header +: rows :+ s"\n$score/$total correct in $wallMs ms").mkString("\n") +
        probeLine.fold("")("\n" + _)

    def json: ujson.Obj =
      ujson.Obj(
        "score" -> score,
        "total" -> total,
        "wall_ms" -> wallMs.toDouble,
        "wrong_ok" -> wrongOk.size,
        "per_question" -> ujson.Arr.from(outcomes.map(outcomeJson)),
        "probes" -> ujson.Arr.from(probes.map(outcomeJson))
      )

  private def outcomeJson(o: Outcome): ujson.Obj =
    ujson.Obj(
      "id" -> o.id,
      "question" -> o.question,
      "expected" -> o.expected,
      "got" -> o.got,
      "correct" -> o.correct,
      "ms" -> o.ms.toDouble
    )

  /** The `questions` and the `probes` (empty when absent) of a questions file. */
  def questions(file: Path = questionsFile): IO[(Vector[ujson.Value], Vector[ujson.Value])] =
    IO.blocking(Files.readString(file, StandardCharsets.UTF_8)).map { text =>
      val json = ujson.read(text)
      (
        json("questions").arr.toVector,
        json.obj.get("probes").fold(Vector.empty[ujson.Value])(_.arr.toVector)
      )
    }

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
          val alsoAtOk =
            q.obj.get("alsoAt").forall(_.arr.forall(w => a.ranked.alsoAt.contains(w.str)))
          sameCell(c, q("file").str, q("sheet").str, q("cell").str) && valueOk && formulaOk &&
          precedentsOk && alsoAtOk
        }
      case "ambiguous" =>
        r.status == QueryStatus.Ambiguous && r.answer.isEmpty &&
        q("mustInclude").arr.forall { m =>
          r.candidates.exists(a =>
            sameCell(a.candidate, m("file").str, m("sheet").str, m("cell").str)
          )
        }
      case _ => r.status == QueryStatus.NotFound && r.answer.isEmpty

  /**
   * Run every question (then every probe) of `file` over `dir` (fixtures already written there).
   */
  def run(dir: Path, file: Path = questionsFile): IO[Report] =
    val excel = ExcelIO.instance[IO]
    def ask(q: ujson.Value): IO[Outcome] =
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
    questions(file).flatMap { (qs, ps) =>
      IO.monotonic.flatMap { start =>
        qs.traverse(ask).flatMap { outcomes =>
          IO.monotonic.flatMap { end =>
            ps.traverse(ask).map(probes => Report(outcomes, (end - start).toMillis, probes))
          }
        }
      }
    }

/**
 * `./mill xl-cli.test.runMain com.tjclp.xl.cli.query.QueryEvalMain <fixture dir> [results.json]`:
 * writes the 30 books to `<fixture dir>` and the layout fixtures to `<fixture dir>-layouts` (not
 * timed), runs both evals with the clock, prints the tables and exits 1 under 18 of the 20 or 13 of
 * the 15 layout questions, on any wrong `ok` answer of the layout questions or probes, over 30 s in
 * total for one eval or over 5 s for one question.
 */
object QueryEvalMain extends IOApp:
  def run(args: List[String]): IO[ExitCode] =
    val dir = Paths.get(args.headOption.getOrElse("xl-query-fixtures")).toAbsolutePath
    val layoutDir = dir.resolveSibling(s"${dir.getFileName}-layouts")
    val out = args.lift(1).map(Paths.get(_))
    def slow(r: QueryEval.Report): Boolean =
      (r.outcomes ++ r.probes).exists(_.ms > 5000) || r.wallMs > 30000
    for
      _ <- QueryFixtures.writeAll(dir)
      _ <- QueryFixtures.writeLayouts(layoutDir)
      report <- QueryEval.run(dir)
      _ <- IO.println(report.table)
      layouts <- QueryEval.run(layoutDir, QueryEval.layoutQuestionsFile)
      _ <- IO.println("\nlayouts:\n" + layouts.table)
      _ <- out.traverse_(p =>
        IO.blocking(
          Files.writeString(
            p,
            ujson.write(ujson.Obj("eval" -> report.json, "layouts" -> layouts.json), indent = 2) +
              "\n"
          )
        )
      )
    yield
      val pass = report.score >= 18 && layouts.score >= 13 && layouts.wrongOk.isEmpty &&
        !slow(report) && !slow(layouts)
      if pass then ExitCode.Success else ExitCode.Error
