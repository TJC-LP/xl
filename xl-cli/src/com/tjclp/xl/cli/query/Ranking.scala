package com.tjclp.xl.cli.query

import java.nio.file.Paths

import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.CellValue

enum QueryStatus derives CanEqual:
  case Ok, Ambiguous, NotFound

  def name: String = this match
    case Ok => "ok"
    case Ambiguous => "ambiguous"
    case NotFound => "not_found"

/**
 * Why a result is not a single answer: `period`, `close_scores`, `unsearched` (matching workbooks
 * were left out by the cap), `no_workbook`, `no_label`.
 */
enum QueryReason derives CanEqual:
  case Period, CloseScores, Unsearched, NoWorkbook, NoLabel

  def name: String = this match
    case Period => "period"
    case CloseScores => "close_scores"
    case Unsearched => "unsearched"
    case NoWorkbook => "no_workbook"
    case NoLabel => "no_label"

/** A ranked cell with the other places holding the same fact. */
final case class Ranked(candidate: Candidate, alsoAt: Vector[String]) derives CanEqual

final case class Ranking(
  status: QueryStatus,
  reason: Option[QueryReason],
  answer: Option[Ranked],
  candidates: Vector[Ranked]
) derives CanEqual

/**
 * Candidates from every searched workbook to one answer, or to a short ranked list when the engine
 * would have to guess. Pure.
 */
object Ranking:

  /** Candidates below this score are not answers. */
  val Min: Double = 0.50

  /** Candidates within this of the best are tied with it. */
  val Margin: Double = 0.10

  private def order(c: Candidate) = (-c.score, c.position)

  private val sameSheetRef = "^\\$?([A-Za-z]{1,3})\\$?(\\d+)$".r
  private val qualifiedRef = "^('(?:[^']|'')+'|[^'!()+]+)!\\$?([A-Za-z]{1,3})\\$?(\\d+)$".r
  private val wrapped = "^\\((.*)\\)$".r

  /**
   * The cell a formula that is nothing but a reference points at: `='P&L'!E42` → (P&L, E42); also
   * `=+Summary!$D$5` and `=(D5)`. `sheet` is the sheet the formula sits on.
   */
  def bareTarget(formula: String, sheet: SheetName): Option[(SheetName, ARef)] =
    @scala.annotation.tailrec
    def strip(t: String): String = t.trim match
      case wrapped(inner) => strip(inner)
      case other => other
    strip(formula.trim.stripPrefix("=").trim.stripPrefix("+")) match
      case qualifiedRef(name, column, row) =>
        val unquoted =
          if name.startsWith("'") then name.drop(1).dropRight(1).replace("''", "'") else name
        ARef.parse(s"$column$row").toOption.map(SheetName.unsafe(unquoted.trim) -> _)
      case sameSheetRef(column, row) => ARef.parse(s"$column$row").toOption.map(sheet -> _)
      case _ => None

  /** [[bareTarget]] of a candidate's formula. */
  def bareReference(c: Candidate): Option[(SheetName, ARef)] =
    c.record.formula.flatMap(f => bareTarget(f.text, c.sheet))

  private def fileName(file: String): String =
    Option(Paths.get(file).getFileName).fold(file)(_.toString)

  /**
   * Equal values in one workbook, in copies of it (same file name) or, with `acrossFiles` (the
   * workbooks were picked for one company), in any searched workbook: one fact.
   */
  private def sameFact(a: Candidate, b: Candidate, acrossFiles: Boolean): Boolean =
    (acrossFiles || a.file == b.file || fileName(a.file) == fileName(b.file)) && sameValue(a, b)

  /** The same cell of two copies of one workbook: same sheet, cell, row label and value. */
  private def isCopy(a: Candidate, b: Candidate): Boolean =
    a.sheet == b.sheet && a.ref == b.ref && a.rowLabel.map(_.text) == b.rowLabel.map(_.text) &&
      sameValue(a, b)

  private def sameValue(a: Candidate, b: Candidate): Boolean =
    sameValue(a.record.value, b.record.value)

  /** Equal values (numbers within a relative 1e-9). */
  def sameValue(a: CellValue, b: CellValue): Boolean =
    (a, b) match
      case (CellValue.Number(x), CellValue.Number(y)) =>
        x == y || (x - y).abs <= (x.abs.max(y.abs) * BigDecimal("1e-9"))
      case (x, y) => x == y

  private val moneyOrPercent = "[$%]".r

  /** A label's text with `$` and `%` made one mark, lowercased and trimmed. */
  private def unitBlind(text: String): String =
    moneyOrPercent.replaceAllIn(text.trim.toLowerCase(java.util.Locale.ROOT), "\u0000")

  private def labelTexts(c: Candidate): Vector[String] =
    c.rowLabel.map(_.text).toList.toVector ++
      c.columnLabel.toList.toVector.flatMap(l => l.text +: l.parents.map(_.text))

  /**
   * Two cells of one sheet whose labels differ only by `$` against `%` (`$ Change vs. / LY` and
   * `% Change vs. / LY`, `Material Margin $` and `Material Margin %`): a question that names
   * neither cannot pick one.
   */
  def unitTwins(a: Candidate, b: Candidate): Boolean =
    a.file == b.file && a.sheet == b.sheet && a.ref != b.ref && {
      val (ta, tb) = (labelTexts(a), labelTexts(b))
      ta != tb && ta.map(unitBlind) == tb.map(unitBlind)
    }

  /** Whether a question names a money amount or a percent (`$`, `dollars`, `%`, `percent`). */
  def namesMoneyOrPercent(q: ParsedQuery): Boolean =
    q.text.contains('$') || q.terms.contains("%") ||
      "(?i)\\bdollars?\\b".r.findFirstIn(q.text).isDefined

  /**
   * Rank `all`. `maxCandidates` caps the list; `runnersUp` asks for that list beside an `ok` answer
   * too; `foldAcrossFiles` lets equal values in different workbooks count as one fact; `unitNamed`
   * says the question names `$` or `%` (without it a `$`/`%` twin of the best cell makes the result
   * a list).
   */
  def rank(
    all: Vector[Candidate],
    maxCandidates: Int,
    runnersUp: Boolean,
    foldAcrossFiles: Boolean = false,
    unitNamed: Boolean = true
  ): Ranking =
    // Near matches (a weak word left unmatched) count only when no cell matches every word
    val full = all.filter(c => c.full && c.score >= Min)
    val pool = (if full.nonEmpty then full else all.filter(_.score >= Min)).sortBy(order)
    pool.headOption match
      case None => Ranking(QueryStatus.NotFound, Some(QueryReason.NoLabel), None, Vector.empty)
      case Some(best) =>
        // An open period counts only on cells whose labels (before the period discount) match
        // about as well as the best: a weaker row over several years leaves an exact one alone
        def labelScore(c: Candidate): Double = c.labelScore.getOrElse(c.score)
        val bestLabel = pool.map(labelScore).maxOption.getOrElse(best.score)
        val underPeriods = pool
          .filter(c => c.underspecified && labelScore(c) >= bestLabel - Margin)
          .flatMap(_.period.map(_.resolved))
          .distinct
        val periodAmbiguous = underPeriods.size >= 2
        val band = pool.takeWhile(_.score >= best.score - Margin)

        // Link collapse: a banded cell that only points at another banded cell (directly or at
        // the end of a chain of links) is that cell
        val linkTarget: Map[Candidate, Candidate] = band.flatMap { c =>
          val targets = bareReference(c).toList ++ c.origin.map(o => (o.sheet, o.ref)).toList
          band
            .find(o =>
              o != c && o.file == c.file && targets.exists((s, r) => o.sheet == s && o.ref == r)
            )
            .map(c -> _)
        }.toMap
        val origins = band.filterNot(linkTarget.contains)

        // Agreeing duplicates: one fact, kept at the best cell (a formula before a constant)
        val keep = origins
          .sortBy(c => (-c.score, if c.record.formula.isDefined then 0 else 1, c.position))
          .foldLeft(Vector.empty[(Candidate, Vector[Candidate])]) { (groups, c) =>
            groups.indexWhere((head, _) => sameFact(head, c, foldAcrossFiles)) match
              case -1 => groups :+ (c -> Vector.empty)
              case i => groups.updated(i, groups(i)._1 -> (groups(i)._2 :+ c))
          }
        def alsoAt(c: Candidate, dupes: Vector[Candidate]): Vector[String] =
          (linkTarget.collect { case (from, to) if to == c => from }.toVector ++ dupes)
            .sortBy(_.position)
            .map(o => if o.file == c.file then o.qualified else s"${o.file}:${o.qualified}")
        val folded: Set[Candidate] = linkTarget.keySet ++ keep.flatMap(_._2)
        val ranked = keep.map((c, dupes) => Ranked(c, alsoAt(c, dupes)))

        /** Best of each file first, then of each (file, period) group, then the rest by score. */
        def listed(exclude: Set[Candidate]): Vector[Ranked] =
          val rest = pool.filterNot(c => folded.contains(c) || exclude.contains(c))
          def bestOf[K](in: Vector[Candidate], key: Candidate => K): Vector[Candidate] =
            in.groupBy(key).values.flatMap(_.sortBy(order).headOption).toVector.sortBy(order)
          val perFile = bestOf(rest, _.file)
          val perPeriod =
            bestOf(rest.filterNot(perFile.contains), c => (c.file, c.period.map(_.resolved)))
          val ordered =
            perFile ++ perPeriod ++ rest.filterNot(c =>
              perFile.contains(c) || perPeriod.contains(c)
            )
          // Copies of one workbook are listed once
          val copies = ordered
            .foldLeft(Vector.empty[(Candidate, Vector[Candidate])]) { (groups, c) =>
              groups.indexWhere((head, _) => isCopy(head, c)) match
                case -1 => groups :+ (c -> Vector.empty)
                case i => groups.updated(i, groups(i)._1 -> (groups(i)._2 :+ c))
            }
          copies.take(maxCandidates).map { (c, dupes) =>
            ranked
              .find(_.candidate == c)
              .fold(Ranked(c, alsoAt(c, dupes)))(r =>
                if dupes.isEmpty then r
                else r.copy(alsoAt = (r.alsoAt ++ alsoAt(c, dupes)).distinct)
              )
          }

        if periodAmbiguous then
          Ranking(QueryStatus.Ambiguous, Some(QueryReason.Period), None, listed(Set.empty))
        else
          // A `$`/`%` twin of the only answer, when the question names neither: both, as a list
          val twin = ranked match
            case Vector(only) if !unitNamed =>
              pool.find(c => !folded.contains(c) && unitTwins(only.candidate, c))
            case _ => None
          ranked match
            case Vector(only) if twin.isDefined =>
              val list = listed(Set.empty)
              val withTwin =
                if list.exists(r => twin.contains(r.candidate)) then list
                else
                  (list.take(1) ++ twin.map(Ranked(_, Vector.empty)).toList.toVector ++ list.drop(
                    1
                  ))
                    .take(math.max(maxCandidates, 2))
              Ranking(QueryStatus.Ambiguous, Some(QueryReason.CloseScores), None, withTwin)
            case Vector(only) =>
              val others = if runnersUp then listed(Set(only.candidate)) else Vector.empty
              Ranking(QueryStatus.Ok, None, Some(only), others)
            case _ =>
              Ranking(QueryStatus.Ambiguous, Some(QueryReason.CloseScores), None, listed(Set.empty))
