package com.tjclp.xl.cli.contract

import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.cli.read.{CellKind, CellRecord, FormulaInfo}
import com.tjclp.xl.formula.eval.{CellEvalError, RecalcResult}
import com.tjclp.xl.sheets.Sheet

/**
 * A staged put or putf. Only the runner knows the destination and whether the move succeeded. Keep
 * direct targets only, in input order, including cells written back unchanged. A spill contributes
 * its anchor, never the dependent cells the refresh touched.
 */
private[cli] final case class WriteReport(
  text: String,
  changes: Vector[WriteReport.Change],
  changeCount: Long,
  recalc: Option[WriteReport.Recalc]
):
  def payload: Payload =
    Payload.Text(
      text,
      None,
      false,
      Vector(
        "changes" -> ujson.Arr.from(changes.map(_.json)),
        "changeCount" -> ujson.Num(changeCount.toDouble),
        "changesTruncated" -> ujson.Bool(changes.size.toLong < changeCount),
        "recalc" -> recalc.fold[ujson.Value](ujson.Null)(_.json)
      )
    )

private[cli] object WriteReport:
  private val PreviewLimit = 10

  final case class Change(sheet: SheetName, target: ARef, before: CellValue, after: CellValue):
    def json: ujson.Value =
      ujson.Obj(
        "sheet" -> sheet.value,
        "target" -> target.toA1,
        "before" -> content(before),
        "after" -> content(after)
      )

  // Keep the stored formula even when cached. CellRecord.raw gives numbers as exact decimal
  // strings, avoiding a round trip through ujson's Double representation.
  private def content(value: CellValue): ujson.Value = value match
    case CellValue.Empty => ujson.Null
    case _ =>
      val raw = value match
        case CellValue.Formula(expr, cached, kind) => FormulaInfo(expr, kind, cached.isDefined).text
        case other => CellRecord.raw(other)
      ujson.Obj("type" -> CellKind.of(value).name, "value" -> raw)

  /** Only failures to evaluate. A successfully calculated Excel error value is a cell value. */
  final case class Recalc(errors: Vector[CellEvalError], errorCount: Int):
    def json: ujson.Value =
      ujson.Obj(
        "errors" -> ujson.Arr.from(errors.map { e =>
          ujson.Obj("sheet" -> e.sheet.value, "ref" -> e.ref.toA1, "message" -> e.error.message)
        }),
        "errorCount" -> errorCount,
        "errorsTruncated" -> (errors.size < errorCount)
      )

  def recalculation(result: RecalcResult): Recalc =
    Recalc(result.errors.take(PreviewLimit), result.errors.size)

  def capture(
    text: String,
    before: Sheet,
    after: Sheet,
    targets: Either[ARef, CellRange],
    recalc: Option[RecalcResult]
  ): WriteReport =
    def cell(sheet: Sheet, ref: ARef): CellValue =
      sheet.cells.get(ref).fold[CellValue](CellValue.Empty)(_.value)
    val range = targets.fold(ref => CellRange(ref, ref), identity)
    val changes = range.cellsRowMajor
      .take(PreviewLimit)
      .map { ref =>
        Change(before.name, ref, cell(before, ref), cell(after, ref))
      }
      .toVector
    WriteReport(text, changes, range.cellCount, recalc.map(recalculation))
