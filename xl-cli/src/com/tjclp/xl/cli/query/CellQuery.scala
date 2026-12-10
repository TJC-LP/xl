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

  /**
   * What of a sheet's used range is searched: its first `maxRows` rows and, within a budget of
   * `maxCells` cells, as many columns as fit (never fewer than `minCols`).
   */
  val maxRows: Int = 5000
  val maxCells: Int = 1500000
  val minCols: Int = 200

  /** Links followed from a link cell to the cell it reads from. */
  val MaxLinkHops: Int = 8

  /** The part of `used` that is searched (all of it unless the sheet is over the budget). */
  def clip(used: CellRange): CellRange =
    val rows = math.min(used.height, maxRows)
    val cols = math.min(used.width, math.max(minCols, maxCells / math.max(rows, 1)))
    CellRange(
      used.start,
      ARef.from0(used.start.col.index0 + cols - 1, used.start.row.index0 + rows - 1)
    )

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
                foldAcrossFiles = query.entity.nonEmpty,
                unitNamed = Ranking.namesMoneyOrPercent(query)
              )
            // With matching workbooks left unopened the best cell is a guess (list it instead) and
            // no match is not known
            val capped =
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
            // A link answers with the cell it reads from, unless the request pins a place
            val pinned = request.sheet.isDefined || request.range.isDefined || hinted.isDefined
            val ranking = if pinned then capped else atOrigins(capped)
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
            val clipped = clip(used)
            val ctx = SheetContext(
              file = o.file,
              sheet = sheet,
              sheetIndex = index,
              sheetTokens = Labels.tokens(sheet.value),
              fileTokens = fileTokens,
              mergesKnown = o.source.capabilities.contains(Capability.Merges),
              hiddenKnown = o.source.capabilities.contains(Capability.Hidden)
            )
            o.source.grid(sheet, clipped).flatMap { grid =>
              val found =
                GridSearch.search(grid, query, ctx, SearchLimits(request.range, request.headerRow))
              val cut = Option.when(clipped != used)(s"${o.file}:${sheet.value}").toList.toVector
              found
                .traverse(c =>
                  if o.workbook.isEmpty then IO.pure(c)
                  else originOf(o, c).map(or => c.copy(origin = or))
                )
                .map(_ -> cut)
            }
        }
      }
      .map(rs => (rs.flatMap(_._1), rs.flatMap(_._2)))

  /**
   * Each ranked link reported at the cell it reads from: that cell's sheet, address, value and
   * formula, `matchedAt` naming the link (whose labels matched), the link and the links between in
   * `alsoAt`. Entries that become the same cell are listed once.
   */
  private def atOrigins(r: Ranking): Ranking =
    def moved(x: Ranked): Ranked = x.candidate.origin.fold(x) { o =>
      val c = x.candidate
      val at = c.copy(
        sheet = o.sheet,
        sheetIndex = o.sheetIndex,
        ref = o.ref,
        record = o.record,
        origin = None,
        matchedAt = Some(c.qualified)
      )
      Ranked(at, ((c.qualified +: o.via) ++ x.alsoAt).filterNot(_ == at.qualified).distinct)
    }
    def key(x: Ranked) = (x.candidate.file, x.candidate.sheet, x.candidate.ref)
    val answer = r.answer.map(moved)
    val listed = r.candidates
      .map(moved)
      .foldLeft(Vector.empty[Ranked]) { (acc, x) =>
        acc.indexWhere(key(_) == key(x)) match
          case -1 => acc :+ x
          case i => acc.updated(i, acc(i).copy(alsoAt = (acc(i).alsoAt ++ x.alsoAt).distinct))
      }
      .filterNot(x => answer.exists(key(_) == key(x)))
    r.copy(answer = answer, candidates = listed)

  /**
   * The cell a link candidate reads from: its bare reference followed through further bare
   * references (at most [[MaxLinkHops]], no cycle) to the first cell that is not one. Kept only
   * when that cell is on another sheet than the link, is not empty and holds the link's value (a
   * stale cache, an external or broken reference keeps the link as it is).
   */
  private def originOf(o: Opened, c: Candidate): IO[Option[LinkOrigin]] =
    def recordAt(sheet: SheetName, ref: ARef): IO[Option[CellRecord]] =
      if !o.sheets.contains(sheet) then IO.pure(None)
      else o.source.grid(sheet, CellRange(ref, ref)).map(_.at(ref.row.index0, ref.col.index0))
    def follow(
      at: (SheetName, ARef),
      via: Vector[(SheetName, ARef)]
    ): IO[Option[LinkOrigin]] =
      val (sheet, ref) = at
      recordAt(sheet, ref).flatMap {
        case None => IO.pure(None)
        case Some(r) =>
          r.formula.flatMap(f => Ranking.bareTarget(f.text, sheet)) match
            case Some(next) =>
              val seen = next == (c.sheet -> c.ref) || via.contains(next) || next == at
              if seen || via.size + 1 >= MaxLinkHops then IO.pure(None)
              else follow(next, via :+ at)
            case None =>
              IO.pure(
                Option.when(
                  sheet != c.sheet && !r.isEmpty && Ranking.sameValue(r.value, c.record.value)
                )(
                  LinkOrigin(
                    sheet,
                    o.sheets.indexOf(sheet),
                    ref,
                    r,
                    via.map((s, a) => s"${SheetName.quoteForFormula(s.value)}!${a.toA1}")
                  )
                )
              )
      }
    Ranking.bareReference(c).fold(IO.pure(Option.empty[LinkOrigin]))(follow(_, Vector.empty))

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
