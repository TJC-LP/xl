package com.tjclp.xl.cli.query

import java.nio.file.Path

import cats.effect.IO
import cats.syntax.all.*

import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cli.MemoryGuard
import com.tjclp.xl.cli.read.{Capability, CellRecord, SheetSource}
import com.tjclp.xl.formula.graph.{DependencyGraph, QualifiedGraph}
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.workbooks.Workbook

/** What to ask and where: `roots` are folders for the locator; `file` searches one workbook. */
final case class QueryRequest(
  text: String,
  roots: Vector[Path],
  file: Option[Path] = None,
  sheet: Option[String] = None,
  range: Option[CellRange] = None,
  headerRow: Option[Int] = None,
  maxWorkbooks: Int = 12,
  maxCandidates: Int = 5,
  runnersUp: Boolean = false,
  withPrecedents: Boolean = true
) derives CanEqual

/**
 * What a formula reads, one step back: a cell (with its value and formula) or a range as one entry.
 */
final case class Precedent(ref: String, sheet: SheetName, cell: Option[CellRecord]) derives CanEqual

/** A ranked cell with its precedents (`None`: unknown, as for a streamed workbook). */
final case class AnswerCell(ranked: Ranked, precedents: Option[Vector[Precedent]]) derives CanEqual:
  def candidate: Candidate = ranked.candidate

/** The locator's pick as the result reports it. */
final case class WorkbookPick(
  file: String,
  score: Double,
  matched: Vector[String],
  searched: Boolean
) derives CanEqual

/** `unsearched`: workbooks that matched but were left out by `maxWorkbooks`. */
final case class QueryResult(
  parsed: ParsedQuery,
  status: QueryStatus,
  reason: Option[QueryReason],
  answer: Option[AnswerCell],
  candidates: Vector[AnswerCell],
  workbooks: Vector[WorkbookPick],
  truncatedSheets: Vector[String],
  warnings: Vector[String],
  elapsedMs: Long,
  unsearched: Int = 0
) derives CanEqual

/**
 * The library entry point: locate candidate workbooks, then search their cells. [[search]] alone is
 * the seam a real document index plugs into: it takes the workbooks directly.
 */
object CellQuery:

  /** Worksheet XML above this is read by streaming (no merges, hidden lines or precedents). */
  val streamingThreshold: Long = 8L * 1024 * 1024

  /** Rows and columns of a sheet's used range that are searched. */
  val maxRows: Int = 5000
  val maxCols: Int = 200

  /**
   * Run a request. A workbook under `roots` that cannot be read is skipped with a warning; an
   * unreadable `file` fails the IO.
   */
  def run(request: QueryRequest, excel: ExcelIO[IO], config: ReaderConfig): IO[QueryResult] =
    IO.monotonic.flatMap { start =>
      IO.ref(Vector.empty[String]).flatMap { warnings =>
        val warn = (w: String) => warnings.update(_ :+ w)
        val located: IO[(ParsedQuery, Located)] = request.file match
          case Some(f) =>
            val vocabulary = QueryText.fileTokens(f.getFileName.toString).toSet
            IO.pure(
              QueryText.parse(request.text, vocabulary) -> Located(
                Vector(WorkbookCandidate(f, 1.0, Vector.empty)),
                0
              )
            )
          case None =>
            FolderLocator
              .load(request.roots, excel, request.maxWorkbooks)
              .flatMap(locate(request.text, _))
        located.flatMap { (parsed, loc) =>
          val picks = loc.picks
          val found =
            if picks.isEmpty then
              IO.pure(
                QueryResult(
                  parsed,
                  QueryStatus.NotFound,
                  Some(QueryReason.NoWorkbook),
                  None,
                  Vector.empty,
                  Vector.empty,
                  Vector.empty,
                  Vector.empty,
                  0L
                )
              )
            else search(parsed, picks, request, excel, config, warn, loc.unsearched)
          (found, warnings.get, IO.monotonic).mapN { (result, ws, end) =>
            result.copy(warnings = ws ++ result.warnings, elapsedMs = (end - start).toMillis)
          }
        }
      }
    }

  /**
   * Parse and locate. A sheet hint that names no sheet of the located workbooks is dropped and the
   * question parsed and located again with its words as ordinary text (`revenue in Q3 for Acme`).
   */
  def locate(text: String, locator: WorkbookLocator): IO[(ParsedQuery, Located)] =
    val hinted = QueryText.parse(text, locator.vocabulary)
    locator.locate(hinted).flatMap { located =>
      hinted.sheetHint match
        case Some(h) if !located.picks.exists(_.sheets.exists(hintMatches(h, _))) =>
          val plain = QueryText.parse(text, locator.vocabulary, allowHint = false)
          locator.locate(plain).map(plain -> _)
        case _ => IO.pure(hinted -> located)
    }

  /** A workbook opened for searching: in memory (with the workbook) or streamed. */
  final private case class Opened(
    pick: WorkbookCandidate,
    source: SheetSource,
    workbook: Option[Workbook],
    sheets: Vector[SheetName]
  ):
    def file: String = pick.path.toString

  private def open(pick: WorkbookCandidate, excel: ExcelIO[IO], config: ReaderConfig): IO[Opened] =
    MemoryGuard
      .footprint(pick.path)
      .flatMap { fp =>
        if fp.sheetBytes <= streamingThreshold then
          excel.readWith(pick.path, config).map(wb => (SheetSource.inMemory(wb), Some(wb)))
        else SheetSource.streaming(pick.path, excel, config).map(_ -> None)
      }
      .flatMap((source, wb) => source.sheets.map(Opened(pick, source, wb, _)))

  /** Whether a sheet hint names the sheet: its tokens are a subset of the sheet name's. */
  def hintMatches(hint: String, sheet: String): Boolean =
    val wanted = Labels.tokens(hint)
    wanted.nonEmpty && wanted.forall(Labels.tokens(sheet).contains)

  /**
   * Step 2 alone: search the given workbooks for `parsed`. `unsearched` counts workbooks that
   * matched but are not in `picks`; while it is above zero no single answer is returned (the best
   * cells come back as a ranked list).
   */
  def search(
    parsed: ParsedQuery,
    picks: Vector[WorkbookCandidate],
    request: QueryRequest,
    excel: ExcelIO[IO],
    config: ReaderConfig,
    warn: String => IO[Unit] = _ => IO.unit,
    unsearched: Int = 0
  ): IO[QueryResult] =
    picks
      .traverse { pick =>
        open(pick, excel, config).attempt.flatMap {
          case Right(opened) => IO.pure(Some(opened))
          case Left(e) if request.file.isEmpty =>
            warn(
              s"${pick.path}: skipped, cannot be read (${Option(e.getMessage).getOrElse(e.toString)})"
            )
              .as(None)
          case Left(e) => IO.raiseError(e)
        }
      }
      .flatMap { openedAll =>
        val opened = openedAll.flatten
        // A sheet hint that names a sheet somewhere is a hard filter; otherwise its words are text
        val hinted =
          parsed.sheetHint.filter(h => opened.exists(_.sheets.exists(s => hintMatches(h, s.value))))
        val query =
          if parsed.sheetHint.isDefined && hinted.isEmpty then
            val vocabulary = parsed.entity.toSet ++
              picks.flatMap(p => QueryText.fileTokens(p.path.getFileName.toString))
            QueryText.parse(parsed.text, vocabulary, allowHint = false)
          else parsed
        def wanted(sheet: SheetName): Boolean =
          request.sheet
            .forall(_.equalsIgnoreCase(sheet.value)) && hinted.forall(hintMatches(_, sheet.value))
        val entityWarning = Option.when(
          request.file.isDefined && query.entity.nonEmpty && !query.entity.exists { w =>
            picks.exists(p => QueryText.fileTokens(p.path.getFileName.toString).contains(w)) ||
            opened.exists(_.sheets.exists(s => QueryText.fileTokens(s.value).contains(w)))
          }
        )(
          s"'${query.entity.mkString(" ")}' matches neither the file name nor a sheet name of the workbook"
        )
        opened
          .traverse(o => searchWorkbook(o, query, request, wanted))
          .map { perBook =>
            val candidates = perBook.flatMap(_._1)
            val truncated = perBook.flatMap(_._2)
            val ranked =
              Ranking.rank(
                candidates,
                request.maxCandidates,
                request.runnersUp || unsearched > 0,
                foldAcrossFiles = query.entity.nonEmpty
              )
            // With matching workbooks left unopened the best cell is a guess (list it instead) and
            // no match is not known
            val ranking =
              if unsearched > 0 && ranked.status == QueryStatus.Ok then
                Ranking(
                  QueryStatus.Ambiguous,
                  Some(QueryReason.Unsearched),
                  None,
                  (ranked.answer.toList.toVector ++ ranked.candidates).take(request.maxCandidates)
                )
              else if unsearched > 0 && ranked.reason
                  .exists(r => r == QueryReason.NoLabel || r == QueryReason.CloseScores)
              then ranked.copy(reason = Some(QueryReason.Unsearched))
              else ranked
            val byFile = opened.map(o => o.file -> o).toMap
            // The graph is built only for workbooks that contribute a listed formula cell
            val graphs: Map[String, (Workbook, QualifiedGraph)] =
              (ranking.answer.toList.toVector ++ ranking.candidates)
                .map(_.candidate)
                .filter(_.record.formula.isDefined)
                .map(_.file)
                .distinct
                .flatMap(f =>
                  byFile.get(f).flatMap(_.workbook).map(wb => f -> (wb, QualifiedGraph.of(wb)))
                )
                .toMap
            def withPrecedents(r: Ranked): AnswerCell =
              val c = r.candidate
              val precedents =
                if !request.withPrecedents then None
                else if c.record.formula.isEmpty then Some(Vector.empty)
                else
                  graphs
                    .get(c.file)
                    .map((wb, graph) =>
                      precedentsOf(wb, graph, DependencyGraph.QualifiedRef(c.sheet, c.ref))
                    )
              AnswerCell(r, precedents)
            QueryResult(
              parsed = query,
              status = ranking.status,
              reason = ranking.reason,
              answer = ranking.answer.map(withPrecedents),
              candidates = ranking.candidates.map(withPrecedents),
              workbooks = picks.map(p =>
                WorkbookPick(p.path.toString, p.score, p.matched, opened.exists(_.pick == p))
              ),
              truncatedSheets = truncated,
              warnings = entityWarning.toList.toVector,
              elapsedMs = 0L,
              unsearched = unsearched
            )
          }
      }

  /** Candidates of one workbook, and the sheets whose used range was clipped. */
  private def searchWorkbook(
    o: Opened,
    query: ParsedQuery,
    request: QueryRequest,
    wanted: SheetName => Boolean
  ): IO[(Vector[Candidate], Vector[String])] =
    val fileName = o.pick.path.getFileName.toString
    val fileTokens = Labels.tokens(QueryText.fileTokens(fileName).mkString(" "))
    o.sheets.zipWithIndex
      .filter((s, _) => wanted(s))
      .traverse { (sheet, index) =>
        o.source.usedRange(sheet).flatMap {
          case None => IO.pure((Vector.empty[Candidate], Vector.empty[String]))
          case Some(used) =>
            val clipped = CellRange(
              used.start,
              ARef.from0(
                math.min(used.end.col.index0, used.start.col.index0 + maxCols - 1),
                math.min(used.end.row.index0, used.start.row.index0 + maxRows - 1)
              )
            )
            val ctx = SheetContext(
              file = o.file,
              sheet = sheet,
              sheetIndex = index,
              sheetTokens = Labels.tokens(sheet.value),
              fileTokens = fileTokens,
              mergesKnown = o.source.capabilities.contains(Capability.Merges),
              hiddenKnown = o.source.capabilities.contains(Capability.Hidden)
            )
            o.source.grid(sheet, clipped).map { grid =>
              val found =
                GridSearch.search(grid, query, ctx, SearchLimits(request.range, request.headerRow))
              val cut = Option.when(clipped != used)(s"${o.file}:${sheet.value}").toList.toVector
              (found, cut)
            }
        }
      }
      .map(rs => (rs.flatMap(_._1), rs.flatMap(_._2)))

  private def precedentsOf(
    wb: Workbook,
    graph: QualifiedGraph,
    at: DependencyGraph.QualifiedRef
  ): Vector[Precedent] =
    graph.declaredPrecedentsOf(at).take(10).map {
      case QualifiedGraph.Node.Cell(q) =>
        val record = wb.sheets
          .find(_.name == q.sheet)
          .map(s => CellRecord.project(q.sheet, q.ref, s.cells.get(q.ref), _ => None, None, None))
        Precedent(q.toString, q.sheet, record)
      case QualifiedGraph.Node.Range(r) => Precedent(r.toString, r.sheet, None)
    }
