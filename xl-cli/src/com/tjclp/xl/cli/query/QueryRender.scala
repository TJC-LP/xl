package com.tjclp.xl.cli.query

import java.nio.file.Paths

/** The fields `--return` can keep on each cell (`file`, `sheet`, `cell`, `score` always stay). */
enum ReturnField derives CanEqual:
  case Value, Formula, Labels, Precedents

object ReturnField:
  val all: Set[ReturnField] = ReturnField.values.toSet

  /** `value,formula,labels,precedents` to the set, or the first unknown name. */
  def parse(spec: String): Either[String, Set[ReturnField]] =
    spec.split(',').toVector.map(_.trim.toLowerCase).filter(_.nonEmpty).traverseNames

  extension (names: Vector[String])
    private def traverseNames: Either[String, Set[ReturnField]] =
      names.foldLeft[Either[String, Set[ReturnField]]](Right(Set.empty)) { (acc, n) =>
        acc.flatMap { set =>
          n match
            case "value" => Right(set + Value)
            case "formula" => Right(set + Formula)
            case "labels" => Right(set + Labels)
            case "precedents" => Right(set + Precedents)
            case other => Left(other)
        }
      }

/** A [[QueryResult]] as the `--json` data object and as text. Pure. */
object QueryRender:

  private def round(score: Double): Double = math.round(score * 1000).toDouble / 1000

  private def str(s: Option[String]): ujson.Value = s.fold[ujson.Value](ujson.Null)(ujson.Str.apply)

  private def label(l: LabelRef): ujson.Value = ujson.Obj("text" -> l.text, "cell" -> l.cell)

  private def precedent(p: Precedent): ujson.Value = p.cell match
    case None => ujson.Obj("ref" -> p.ref, "kind" -> "range")
    case Some(r) =>
      ujson.Obj(
        "ref" -> p.ref,
        "kind" -> "cell",
        "sheet" -> p.sheet.value,
        "cell" -> r.ref.toA1,
        "value" -> ujson.read(r.rawJson),
        "formula" -> str(r.formula.map(_.text))
      )

  def cellJson(a: AnswerCell, fields: Set[ReturnField]): ujson.Obj =
    val c = a.candidate
    val r = c.record
    val base = Vector[(String, ujson.Value)](
      "file" -> c.file,
      "sheet" -> c.sheet.value,
      "cell" -> c.ref.toA1,
      "ref" -> c.qualified
    )
    val value = Option
      .when(fields(ReturnField.Value))(
        Vector[(String, ujson.Value)](
          "value" -> ujson.read(r.rawJson),
          "formatted" -> r.formatted,
          "kind" -> (if r.formula.isDefined then "formula" else r.kind.name)
        )
      )
      .toList
      .flatten
    val formula =
      Option.when(fields(ReturnField.Formula))("formula" -> str(r.formula.map(_.text))).toList
    val labels = Option
      .when(fields(ReturnField.Labels))(
        Vector[(String, ujson.Value)](
          "rowLabel" -> c.rowLabel.fold[ujson.Value](ujson.Null)(label),
          "columnLabel" -> c.columnLabel.fold[ujson.Value](ujson.Null)(cl =>
            ujson.Obj(
              "text" -> cl.text,
              "cell" -> cl.cell,
              "period" -> str(cl.period),
              "parents" -> ujson.Arr.from(cl.parents.map(label))
            )
          ),
          "period" -> str(c.period.filter(_.hasTime).map(_.show)),
          "unit" -> str(c.unit),
          "sheetUnit" -> str(c.sheetUnit)
        )
      )
      .toList
      .flatten
    val tail = Vector[(String, ujson.Value)](
      "score" -> round(c.score),
      "unmatched" -> ujson.Arr.from(c.unmatched.map(ujson.Str(_))),
      "matchedAt" -> str(c.matchedAt),
      "source" -> str(c.origin.map(_.qualified)),
      "hidden" -> c.hidden.fold[ujson.Value](ujson.Null)(ujson.Bool(_)),
      "alsoAt" -> ujson.Arr.from(a.ranked.alsoAt.map(ujson.Str(_)))
    )
    val precedents = Option
      .when(fields(ReturnField.Precedents))(
        "precedents" -> a.precedents.fold[ujson.Value](ujson.Null)(ps =>
          ujson.Arr.from(ps.map(precedent))
        )
      )
      .toList
    ujson.Obj.from(base ++ value ++ formula ++ labels ++ tail ++ precedents)

  /** The `data` object of the `--json` envelope (and of the library result). */
  def json(result: QueryResult, fields: Set[ReturnField] = ReturnField.all): ujson.Obj =
    val p = result.parsed
    ujson.Obj(
      "query" -> p.text,
      "parsed" -> ujson.Obj(
        "terms" -> ujson.Arr.from(p.terms.map(ujson.Str(_))),
        "period" -> str(p.period.map(_.show)),
        "entity" -> ujson.Arr.from(p.entity.map(ujson.Str(_))),
        "sheet" -> str(p.sheetHint)
      ),
      "status" -> result.status.name,
      "reason" -> str(result.reason.map(_.name)),
      "answer" -> result.answer.fold[ujson.Value](ujson.Null)(cellJson(_, fields)),
      "candidates" -> ujson.Arr.from(result.candidates.map(cellJson(_, fields))),
      "workbooks" -> ujson.Arr.from(result.workbooks.map { w =>
        ujson.Obj(
          "file" -> w.file,
          "score" -> round(w.score),
          "matched" -> ujson.Arr.from(w.matched.map(ujson.Str(_))),
          "searched" -> w.searched
        )
      }),
      "unsearchedWorkbooks" -> result.unsearched.toDouble,
      "truncatedSheets" -> ujson.Arr.from(result.truncatedSheets.map(ujson.Str(_))),
      "elapsedMs" -> result.elapsedMs.toDouble
    )

  private def fileName(file: String): String =
    Option(Paths.get(file).getFileName).fold(file)(_.toString)

  /** `/models/acme.xlsx:'P&L'!E10` → `acme.xlsx:'P&L'!E10` (a sheet name never holds `:`). */
  private def shortRef(ref: String): String = ref.lastIndexOf(':') match
    case -1 => ref
    case i => s"${fileName(ref.substring(0, i))}:${ref.substring(i + 1)}"

  private def labelsLine(c: Candidate): String =
    val row = c.rowLabel.map(l => s"row: ${l.text} (${l.cell})")
    val column = c.columnLabel.map { cl =>
      val stack = (cl.text +: cl.parents.map(_.text)).mkString(" / ")
      s"column: $stack (${cl.cell})"
    }
    val unit = c.unit.map(u => s"unit: $u").orElse(c.sheetUnit.map(u => s"sheet unit: $u"))
    val at = c.matchedAt.map(m => s"labels at: $m")
    val missing = Option.when(c.unmatched.nonEmpty)(s"unmatched: ${c.unmatched.mkString(", ")}")
    (row.toList ++ column.toList ++ at.toList ++ unit.toList ++ missing.toList :+
      f"score ${c.score}%.2f").mkString("   ")

  /** Places the text `also at` line names; the rest are counted (`--json` lists them all). */
  val AlsoAtShown: Int = 5

  private def cellLines(a: AnswerCell, indent: String): Vector[String] =
    val c = a.candidate
    val r = c.record
    val head = s"${c.qualified} = ${r.formatted}    ${fileName(c.file)}"
    val formula = r.formula.map(f => s"${indent}formula: ${f.text}").toList ++
      c.origin.map(o => s"${indent}source: ${o.qualified} = ${o.record.formatted}").toList
    val also = Option.when(a.ranked.alsoAt.nonEmpty) {
      val (shown, rest) = a.ranked.alsoAt.splitAt(AlsoAtShown)
      val more = Option.when(rest.nonEmpty)(s" and ${rest.size} more").getOrElse("")
      s"${indent}also at: ${shown.map(shortRef).mkString(", ")}$more"
    }
    val precedents = a.precedents
      .filter(_.nonEmpty)
      .map(ps => s"${indent}reads: ${ps.map(_.ref).mkString(", ")}")
    Vector(head) ++ formula ++ Vector(indent + labelsLine(c)) ++ also.toList ++ precedents.toList

  /** Text mode: the answer the way a person reads it, or the ranked candidates. */
  def text(result: QueryResult): String =
    val unsearched = Option.when(result.unsearched > 0)(
      s"searched ${result.workbooks.size} workbooks; ${result.unsearched} more match and were not " +
        "opened (name the company or raise --max-workbooks)"
    )
    (body(result) +: unsearched.toList.toVector).mkString("\n")

  private def body(result: QueryResult): String =
    result.status match
      case QueryStatus.Ok =>
        val answer = result.answer.toList.toVector.flatMap(cellLines(_, ""))
        val others =
          if result.candidates.isEmpty then Vector.empty
          else
            "" +: "runners-up:" +: result.candidates.zipWithIndex.flatMap((a, i) => numbered(a, i))
        (answer ++ others).mkString("\n")
      case QueryStatus.Ambiguous =>
        val reason = result.reason.fold("")(r => s" (${r.name})")
        val why = result.reason match
          case Some(QueryReason.Period) => "the question names no year and several periods match"
          case Some(QueryReason.Unsearched) =>
            "best cells so far; not every matching workbook was searched"
          case _
              if result.candidates.sizeIs == 1 && result.candidates.exists(
                _.ranked.alsoAt.nonEmpty
              ) =>
            "the same cell matches in several workbooks (name the company)"
          case _ => "several cells match about equally well"
        (s"ambiguous$reason: $why" +: result.candidates.zipWithIndex.flatMap((a, i) =>
          numbered(a, i)
        ))
          .mkString("\n")
      case QueryStatus.NotFound =>
        result.reason match
          case Some(QueryReason.NoWorkbook) =>
            s"not found (no_workbook): no workbook matches ${subject(result)}"
          case Some(QueryReason.Unsearched) =>
            s"not found (unsearched): no cell of the searched workbooks matches ${subject(result)}"
          case _ => s"not found (no_label): no cell matches ${subject(result)}"

  private def subject(result: QueryResult): String =
    val entity = result.parsed.entity
    if entity.nonEmpty && result.status == QueryStatus.NotFound &&
      result.reason.contains(QueryReason.NoWorkbook)
    then entity.mkString(" ")
    else s"\"${result.parsed.text}\""

  private def numbered(a: AnswerCell, i: Int): Vector[String] =
    val lines = cellLines(a, "   ")
    lines.headOption.map(h => s"${i + 1}. $h").toList.toVector ++ lines.drop(1)
