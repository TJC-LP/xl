package com.tjclp.xl.cli.commands

import java.nio.file.Path

import cats.effect.IO
import cats.implicits.*
import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row, SheetName}
import com.tjclp.xl.cells.{ArrayMode, CellValue, FormulaKind}
import com.tjclp.xl.error.{XLError, XLException}
import com.tjclp.xl.cli.helpers.{
  AppearanceOps,
  BatchParser,
  CfRuleParser,
  ColumnAutoFit,
  CopyOps,
  FormulaEcho,
  GroupingOps,
  InsertFormatting,
  Resolve,
  SheetResolver,
  StyleBuilder,
  ValueParser
}
import com.tjclp.xl.cli.output.{Convergence, Format}
import com.tjclp.xl.cli.{InsertFormat, MemoryGuard}
import com.tjclp.xl.cli.contract.{
  CliError,
  CliException,
  Diagnostics,
  IntersectionHit,
  Location,
  OffGridHit,
  Warning,
  WarningCode,
  WriteReport
}
import com.tjclp.xl.formula.parser.ParseError
import com.tjclp.xl.formula.{
  Clock,
  DependencyGraph,
  FormulaParser,
  FormulaPrinter,
  FormulaShifter,
  ParseError,
  SheetEvaluator,
  TExpr
}
import com.tjclp.xl.formula.eval.DependentRecalculation
import com.tjclp.xl.formula.eval.EvalFormulaSupport
import com.tjclp.xl.formula.eval.{
  DynamicArrayAuthoring,
  ImplicitIntersection,
  StructuralCachePolicy,
  StructuralEditor
}
import com.tjclp.xl.formula.graph.{MetadataChanges, NameChanges}
import com.tjclp.xl.formula.printer.FormulaOps
import com.tjclp.xl.formatted.Formatted
import com.tjclp.xl.styles.numfmt.NumFmt
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.ops.{Edit, OffGridRef}
import com.tjclp.xl.sheets.{styleSyntax, SheetEdits}
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.ooxml.XlsxWriter
import com.tjclp.xl.ooxml.writer.WriterConfig
import com.tjclp.xl.cli.{
  CliIO,
  FillDirection,
  SortDirection,
  SortKey,
  SortMode,
  StrictFailure,
  WritePolicy
}

/**
 * Write command handlers.
 *
 * Commands that modify workbook data: put, putf, style, row, col, batch.
 *
 * All write commands accept a `stream` parameter:
 *   - false (default): Use standard writer (O(n) memory)
 *   - true: Use the lower-allocation SAX/StAX workbook writer
 */
object WriteCommands:

  // --- Typed failures (ADR-017 §2.3): every refusal names its code ------------------------------

  /** A wrong flag or argument combination: `USAGE` (exit 2). */
  private def usage(message: String): CliException = CliException(CliError.usage(message, None))

  /** A domain error as raised, with its own code. */
  private def domain(error: XLError): CliException =
    CliException(CliError.fromXLError(error, None))

  /**
   * A ref of the wrong shape (a range where one cell is needed, a bad column): `INVALID_REFERENCE`.
   */
  private def invalidRef(reason: String): CliException = CliException(
    Resolve.invalidReference(reason)
  )

  /** Too many or too few values for the target: `VALUE_COUNT_MISMATCH`, with today's text. */
  private def countMismatch(
    expected: Long,
    actual: Int,
    context: String,
    message: String
  ): CliException =
    CliException(
      CliError
        .fromXLError(XLError.ValueCountMismatch(expected, actual, context), None)
        .copy(message = message)
    )

  /**
   * A formula that does not parse: `FORMULA_ERROR` (with the evaluator's hint) — a heading line,
   * then the formula, a caret under the offending position and the reason. GH-681: the formula
   * block starts its own line because the renderer prefixes the first line with `Error: `, which
   * would put the caret that many columns left of the character it names. The formula is capped at
   * 80 characters ([[FormulaEcho]], GH-681).
   */
  private[cli] def formulaError(
    error: ParseError,
    fullFormula: String,
    prefix: String = ""
  ): CliException =
    CliException(
      CliError
        .fromXLError(ParseError.toXLError(error, fullFormula), None)
        .copy(message = unparseableFormula(error, fullFormula, prefix))
    )

  /**
   * GH-430, #1103: text putf never writes (a data-table record's display text, a CELL Excel will
   * not load), as the typed error the verb raises. Every putf path asks it, `--stream` included
   * (#1142).
   */
  private[cli] def unwritableFormula(formula: String): Option[CliException] =
    ValueParser.unwritableFormulaError(formula).map { msg =>
      CliException(
        CliError.fromXLError(XLError.FormulaError(formula, msg), None).copy(message = msg)
      )
    }

  /** The heading line and the caret block of a formula that does not parse (GH-681). */
  private[cli] def unparseableFormula(
    error: ParseError,
    fullFormula: String,
    prefix: String
  ): String =
    val heading = error match
      case ParseError.FormulaTooLong(length, max) =>
        val inputLength = CellValue.canonicalFormulaText(fullFormula).length
        if inputLength > max then "the formula does not parse"
        else
          s"stored formula exceeds the $max-character limit " +
            s"(input: $inputLength characters; stored: $length characters after storage-prefix expansion)"
      case _ => "the formula does not parse"
    s"$prefix$heading\n${FormulaEcho.diagnostic(error, fullFormula)}"

  /**
   * Write workbook using the standard or SAX/StAX backend based on mode.
   *
   * When stream=true, uses writeWorkbookStream. Styles and workbook metadata are preserved in both
   * modes.
   */
  private def writeWorkbook(
    wb: Workbook,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean
  ): IO[XlsxWriter.WriteReport] =
    // GH-636: the one guarded write, so serialisation exhausting the heap is RESOURCE_LIMIT;
    // GH-714: it hands back the writer's report, which the callers that warn read
    MemoryGuard.writeReporting(wb, outputPath, config, stream)

  /**
   * GH-468: the targeted dependent refresh every single-target write ends with — suppressed
   * entirely by `--no-recalc`, which leaves every cached value in the file exactly as it was.
   */
  private[cli] def writeAfterRefresh(
    wb0: Workbook,
    sheetName: SheetName,
    modifiedRefs0: Set[ARef],
    message: String,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean,
    policy: WritePolicy,
    warn: Warning => IO[Unit],
    offGrid: Vector[OffGridHit] = Vector.empty,
    advisories: Workbook => Vector[Warning] = _ => Vector.empty,
    clock: Option[Clock] = None,
    widen: Boolean = false,
    original: Workbook
  ): IO[String] =
    writeAfterRefreshResult(
      wb0,
      sheetName,
      modifiedRefs0,
      message,
      outputPath,
      config,
      stream,
      policy,
      warn,
      offGrid,
      advisories,
      clock,
      widen,
      original
    ).map(_.text)

  /** Kept only until the caller projects the requested cells from the final workbook. */
  private final case class StagedWrite(
    text: String,
    workbook: Workbook,
    recalc: Option[RecalcResult]
  ):
    def report(before: Sheet, targets: Either[ARef, CellRange]): IO[WriteReport] =
      IO.fromEither(workbook(before.name).left.map(XLException(_))).map { after =>
        WriteReport.capture(text, before, after, targets, recalc)
      }

  private def writeAfterRefreshResult(
    wb0: Workbook,
    sheetName: SheetName,
    modifiedRefs0: Set[ARef],
    message: String,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean,
    policy: WritePolicy,
    warn: Warning => IO[Unit],
    offGrid: Vector[OffGridHit] = Vector.empty,
    advisories: Workbook => Vector[Warning] = _ => Vector.empty,
    clock: Option[Clock] = None,
    widen: Boolean = false,
    original: Workbook
  ): IO[StagedWrite] =
    // #1146: a write that leaves a cell exactly as it was (value and style) is no edit to it: it is
    // not refused, and neither seeds nor pins the refresh, so an array's other cell written back
    // takes its anchor's new element. Only an .xlsb output pays for the comparison.
    val modifiedRefs =
      if !isXlsb(outputPath) then modifiedRefs0
      else
        // what a formula can see of a cell: its value and, through CELL, its format (#1001's
        // MetadataChanges reads the same); a style id may differ across a round trip
        def seen(sheet: Option[Sheet], r: ARef) = sheet.flatMap(s =>
          s.cells
            .get(r)
            .map(c => (c.value, com.tjclp.xl.formula.functions.CellMetadata.formatInfo(s, r)))
        )
        val (before, after) = (original(sheetName).toOption, wb0(sheetName).toOption)
        // a formula written with no cached value is always an edit: it must be computed (#891),
        // as WorkbookEvaluator.isUncachedEvaluable has it
        def uncached(r: ARef) = after.flatMap(_.cells.get(r)).map(_.value).exists {
          case CellValue.Formula(_, None, _: FormulaKind.DataTable) => false
          case CellValue.Formula(_, None, _) => true
          case _ => false
        }
        modifiedRefs0.filter(r => uncached(r) || seen(before, r) != seen(after, r))
    refuseXlsbArrayEdit(wb0(_).toOption, outputPath, Map(sheetName -> modifiedRefs)) *>
      writeRefreshed(
        wb0,
        sheetName,
        modifiedRefs,
        message,
        outputPath,
        config,
        stream,
        policy,
        warn,
        offGrid,
        advisories,
        clock,
        widen
      )

  private def writeRefreshed(
    wb0: Workbook,
    sheetName: SheetName,
    modifiedRefs0: Set[ARef],
    message: String,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean,
    policy: WritePolicy,
    warn: Warning => IO[Unit],
    offGrid: Vector[OffGridHit],
    advisories: Workbook => Vector[Warning],
    clock: Option[Clock],
    widen: Boolean
  ): IO[StagedWrite] =
    val calculation: IO[Option[RecalcResult]] =
      if policy.noRecalc then IO.pure(None)
      else
        // GH-636: the recalculation builds the graph and every result at once — under the guard
        MemoryGuard.blocking(outputPath, "recalc") {
          // GH-935 review 3: a dynamic array a merge truncated on this sheet spills again once
          // nothing blocks it (after an unmerge, a styles clear), its new cells joining the seeds
          val (respilled, respillSeeds) =
            DynamicArrayAuthoring.respillOnSheet(wb0, sheetName, clock.getOrElse(Clock.system))
          val wb = respilled
          val modifiedRefs = modifiedRefs0 ++ respillSeeds
          val result =
            if wb.metadata.calcPr.exists(_.iterativeCalculation) then
              val (full, cone) =
                recalcWithCone(
                  wb,
                  Map(sheetName -> modifiedRefs),
                  clock.getOrElse(Clock.system),
                  pinned = Map(sheetName -> modifiedRefs0)
                )
              val written = applyConeCaches(wb, full.workbook, cone)
              scopeToCone(full, cone, written).copy(workbook = written)
            else
              DependentRecalculation.recalculateAfterEdit(
                wb,
                sheetName,
                modifiedRefs,
                clock.getOrElse(Clock.system)
              )
          Some(result)
        }
    calculation.flatMap { result =>
      // GH-869: put/putf widen a never-sized column a formatted number would overflow, as Excel's
      // entry does — measured after the refresh, so a formula counts by the value it displays
      val recalculated = result.fold(wb0)(_.workbook)
      val widening: IO[(Workbook, Vector[(SheetName, Column, Double)], Option[RecalcResult])] =
        if widen then
          val (widenedWb, columns) =
            ColumnAutoFit.widenForWrites(recalculated, modifiedRefs0.map(sheetName -> _))
          // #1001: a CELL("width") reading a widened column was cached before it was widened
          if columns.nonEmpty && !policy.noRecalc then
            refreshMetadataReaders(
              recalculated,
              widenedWb,
              outputPath,
              clock.getOrElse(Clock.system)
            ).map((refreshed, second) => (refreshed, columns, second))
          else IO.pure((widenedWb, columns, None))
        else IO.pure((recalculated, Vector.empty, None))
      widening.flatMap { (finalWb, widened, second) =>
        val widenedLine = ColumnAutoFit.widenedNote(widened)
        // the widening's own refresh gates `--strict` too, when it left errors
        val gated = second.filter(_.errors.nonEmpty).orElse(result)
        writeWorkbook(finalWb, outputPath, config, stream).flatMap { report =>
          val note = result match
            case None => noRecalcSuffix(policy)
            case Some(r)
                if r.errors.isEmpty && r.converged && r.evaluated.values.forall(_.isEmpty) =>
              ""
            case Some(r) => "\n" + formatRecalcSummary(r)
          advisoriesAfterWrite(outputPath)(advisories(finalWb))
            .map(_ ++ downgradeWarning(report))
            .flatMap { extra =>
              strictGate(
                policy,
                s"$message$widenedLine$note\n${Format.saveSuffix(outputPath, stream)}",
                gated,
                Vector.empty,
                warn,
                offGrid,
                extra
              ).map(text => StagedWrite(text, finalWb, gated))
            }
        }
      }
    }

  /**
   * #1001: `edited` with the CELL formulas that read what it changed against `before` recalculated
   * (cone caches only), for the widening a write applies after its own refresh.
   */
  private def refreshMetadataReaders(
    before: Workbook,
    edited: Workbook,
    outputPath: Path,
    clock: Clock
  ): IO[(Workbook, Option[RecalcResult])] =
    if MetadataChanges.readers(before, edited).isEmpty then IO.pure((edited, None))
    else
      // GH-636: a whole-book recalculation runs under the guard
      MemoryGuard
        .blocking(outputPath, "recalc")(scopedRecalc(before, edited, clock))
        .map((written, result) => (written, Some(result)))

  /** Note appended to a write's message when `--no-recalc` suppressed its dependent refresh. */
  private def noRecalcSuffix(policy: WritePolicy): String =
    if policy.noRecalc then s"\n$noRecalcNote" else ""

  /**
   * GH-714: what a plain (non-array) write of `targets` does to the dynamic arrays on `sheet`, as
   * Excel 365 does it ([[DynamicArrayAuthoring.releaseForWrite]]): writing over an anchor clears
   * the rest of its spill first, and writing into a spill whose anchor stays is refused as the
   * `#SPILL!` it would cause (`FORMULA_ERROR`, nothing written). Returns the released book and
   * sheet and the cells cleared, which join the write's dependent-refresh seeds.
   */
  private[cli] def releaseSpills(
    wb: Workbook,
    sheet: Sheet,
    targets: Set[ARef]
  ): IO[(Workbook, Sheet, Set[ARef])] =
    IO.fromEither(
      DynamicArrayAuthoring
        .releaseForWrite(sheet, targets)
        .map((released, cleared) => (wb.put(released), released, cleared))
        .left
        .map(spill => CliException(CliError.fromSpillBlocked(spill)))
    )

  /**
   * Validate that the count of values/formulas matches the cell count in a range.
   *
   * Returns None if valid, else a `VALUE_COUNT_MISMATCH` with an actionable message.
   */
  private def validateCountMatch(
    command: String,
    range: CellRange,
    cellCount: Long,
    providedCount: Int,
    itemType: String
  ): Option[CliException] =
    if cellCount == providedCount.toLong then None
    else
      val suggestion =
        if providedCount == 1 then
          s"Hint: Use 1 $itemType for fill pattern: `$command ${range.toA1} <$itemType>`"
        else if providedCount.toLong < cellCount then
          s"Hint: Provide exactly $cellCount ${itemType}s to match range size."
        else s"Hint: Range has $cellCount cells but you provided $providedCount ${itemType}s."

      Some(
        countMismatch(
          cellCount,
          providedCount,
          range.toA1,
          s"Range ${range.toA1} has $cellCount cells but $providedCount ${itemType}s provided. " +
            suggestion
        )
      )

  /**
   * Write value(s) to cell(s).
   *
   * Supports three modes:
   *   1. Single cell: put A1 100
   *   2. Fill pattern: put A1:A10 100 (all cells get same value — literal, even if it contains
   *      commas)
   *   3. Batch values: put A1:A3 1 2 3 (values map 1:1, row-major)
   *
   * When `csvSplit` is true and Mode 2 input contains commas, the value is split on commas and
   * distributed across the range (requires exact count match). This is opt-in to avoid regressing
   * legitimate fills like `put A1:B1 "Smith, John"`.
   *
   * @param csvSplit
   *   Enable CSV auto-split in Mode 2 (fill pattern with comma-containing value)
   * @param stream
   *   If true, uses the SAX/StAX workbook writer
   */
  def put(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    refStr: String,
    values: List[String],
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    csvSplit: Boolean = false,
    detect: Boolean = true,
    policy: WritePolicy = WritePolicy.default,
    warn: Warning => IO[Unit] = _ => IO.unit
  ): IO[String] =
    putReport(
      wb,
      sheetOpt,
      refStr,
      values,
      outputPath,
      config,
      stream,
      csvSplit,
      detect,
      policy,
      warn
    ).map(_.text)

  private[cli] def putReport(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    refStr: String,
    values: List[String],
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean,
    csvSplit: Boolean,
    detect: Boolean,
    policy: WritePolicy,
    warn: Warning => IO[Unit]
  ): IO[WriteReport] =
    for
      resolved <- SheetResolver.resolveRef(wb, sheetOpt, refStr, "put")
      (targetSheet, refOrRange) = resolved

      // Determine mode based on ref type and value count
      result <- (refOrRange, values) match
        case (Left(ref), List(singleValue)) =>
          // Mode 1: Single cell (--csv is meaningless here)
          if csvSplit then
            IO.raiseError(usage(s"--csv requires a range target; ${ref.toA1} is a single cell."))
          else
            putSingleCell(
              wb,
              targetSheet,
              ref,
              singleValue,
              outputPath,
              config,
              stream,
              detect,
              policy,
              warn
            )

        case (Right(range), List(singleValue)) =>
          // Mode 2: Fill pattern (opt-in CSV split with --csv)
          if csvSplit then
            putCsvSplit(
              wb,
              targetSheet,
              range,
              singleValue,
              outputPath,
              config,
              stream,
              detect,
              policy,
              warn
            )
          else
            putFillPatternLiteral(
              wb,
              targetSheet,
              range,
              singleValue,
              outputPath,
              config,
              stream,
              detect,
              policy,
              warn
            )

        case (Right(range), multipleValues @ (_ :: _ :: _)) =>
          // Mode 3: Batch values (validate count matches) - 2+ values
          putBatchValues(
            wb,
            targetSheet,
            range,
            multipleValues,
            outputPath,
            config,
            stream,
            detect,
            policy,
            warn
          )

        case (Left(ref), multipleValues @ (_ :: _)) =>
          IO.raiseError(
            countMismatch(
              1,
              multipleValues.length,
              ref.toA1,
              s"Cannot put ${multipleValues.length} values to single cell ${ref.toA1}. " +
                "Use a range (e.g., A1:A3) for batch operations."
            )
          )

        case (_, Nil) =>
          IO.raiseError(usage("No values provided for put command"))
      report <- result.report(targetSheet, refOrRange)
    yield report

  /** Mode 1: Put single value to single cell */
  private def putSingleCell(
    wb: Workbook,
    sheet: Sheet,
    ref: com.tjclp.xl.addressing.ARef,
    valueStr: String,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean,
    detect: Boolean,
    policy: WritePolicy,
    warn: Warning => IO[Unit]
  ): IO[StagedWrite] =
    val formatted = ValueParser.parsePutValue(valueStr, detect)
    releaseSpills(wb, sheet, Set(ref)).flatMap { (released, sheet, cleared) =>
      writeAfterRefreshResult(
        released.put(putFormatted(sheet, ref, formatted)),
        sheet.name,
        cleared + ref,
        Format.putSuccess(ref, formatted.value),
        outputPath,
        config,
        stream,
        policy,
        warn,
        widen = true,
        original = wb
      )
    }

  /** Apply a detected number format without creating a redundant General style. */
  private def putFormatted(sheet: Sheet, ref: ARef, formatted: Formatted): Sheet =
    if formatted.numFmt == NumFmt.General then sheet.put(ref, formatted.value)
    else sheet.put(ref, formatted)

  /** Mode 2 with --csv: split a comma-separated value across the range. Requires exact count. */
  private def putCsvSplit(
    wb: Workbook,
    sheet: Sheet,
    range: CellRange,
    valueStr: String,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean,
    detect: Boolean,
    policy: WritePolicy,
    warn: Warning => IO[Unit]
  ): IO[StagedWrite] =
    val parts = valueStr.split(",", -1).map(_.trim).toList
    val cellCount = range.cellCount
    if parts.length.toLong != cellCount then
      IO.raiseError(
        countMismatch(
          cellCount,
          parts.length,
          range.toA1,
          s"--csv: value split into ${parts.length} element(s) but range ${range.toA1} has $cellCount cell(s). " +
            "Adjust the range size or value count to match."
        )
      )
    else putBatchValues(wb, sheet, range, parts, outputPath, config, stream, detect, policy, warn)

  /** Fill all cells in range with the same literal value (no CSV splitting) */
  private def putFillPatternLiteral(
    wb: Workbook,
    sheet: Sheet,
    range: CellRange,
    valueStr: String,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean,
    detect: Boolean,
    policy: WritePolicy,
    warn: Warning => IO[Unit]
  ): IO[StagedWrite] =
    val formatted = ValueParser.parsePutValue(valueStr, detect)
    val cellCount = range.cellCount
    val modifiedRefs = range.cells.toSet
    releaseSpills(wb, sheet, modifiedRefs).flatMap { (released, sheet, cleared) =>
      val updatedSheet = range.cells.foldLeft(sheet)((s, ref) => putFormatted(s, ref, formatted))
      writeAfterRefreshResult(
        released.put(updatedSheet),
        sheet.name,
        modifiedRefs ++ cleared,
        s"Filled $cellCount cells in ${range.toA1} with value ${formatted.value}",
        outputPath,
        config,
        stream,
        policy,
        warn,
        widen = true,
        original = wb
      )
    }

  /** Mode 3: Put different values to each cell (row-major order) */
  private def putBatchValues(
    wb: Workbook,
    sheet: Sheet,
    range: CellRange,
    values: List[String],
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean,
    detect: Boolean,
    policy: WritePolicy,
    warn: Warning => IO[Unit]
  ): IO[StagedWrite] =
    val cellCount = range.cellCount
    validateCountMatch("put", range, cellCount, values.length, "value") match
      case Some(error) => IO.raiseError(error)
      case None =>
        val updates = range.cellsRowMajor
          .zip(values.iterator)
          .map { (ref, valueStr) =>
            (ref, ValueParser.parsePutValue(valueStr, detect))
          }
          .toVector
        val modifiedRefs = updates.map(_._1).toSet
        releaseSpills(wb, sheet, modifiedRefs).flatMap { (released, sheet, cleared) =>
          writeAfterRefreshResult(
            released.put(sheet.put(updates*)),
            sheet.name,
            modifiedRefs ++ cleared,
            s"Put ${values.length} values to ${range.toA1} (row-major)",
            outputPath,
            config,
            stream,
            policy,
            warn,
            widen = true,
            original = wb
          )
        }

  /**
   * Write formula to cell(s).
   *
   * @param stream
   *   If true, uses the SAX/StAX workbook writer
   */
  def putFormula(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    refStr: String,
    formulas: List[String],
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    policy: WritePolicy = WritePolicy.default,
    warn: Warning => IO[Unit] = _ => IO.unit,
    array: Boolean = false
  ): IO[String] =
    putFormulaReport(
      wb,
      sheetOpt,
      refStr,
      formulas,
      outputPath,
      config,
      stream,
      policy,
      warn,
      array
    ).map(_.text)

  private[cli] def putFormulaReport(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    refStr: String,
    formulas: List[String],
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean,
    policy: WritePolicy,
    warn: Warning => IO[Unit],
    array: Boolean
  ): IO[WriteReport] =
    // GH-936: each sheet qualifier is stored as the tab's own name, as Excel stores an entered
    // formula (`=sheet1!A1` becomes `=Sheet1!A1`); a drag shifts the respelled text
    val tabs = wb.sheets.map(_.name)
    putFormulaAuthored(
      wb,
      sheetOpt,
      refStr,
      formulas.map(FormulaOps.canonicalSheets(_, tabs)),
      outputPath,
      config,
      stream,
      policy,
      warn,
      array
    )

  private def putFormulaAuthored(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    refStr: String,
    formulas: List[String],
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean,
    policy: WritePolicy,
    warn: Warning => IO[Unit],
    array: Boolean
  ): IO[WriteReport] =
    for
      // GH-430: TABLE(...) is a data-table record's display text, not a writable formula;
      // #1103: a CELL with no cell reference is a file Excel will not open
      _ <- formulas.flatMap(unwritableFormula).headOption.fold(IO.unit)(IO.raiseError)
      resolved <- SheetResolver.resolveRef(wb, sheetOpt, refStr, "putf")
      (targetSheet, refOrRange) = resolved

      // Determine mode based on ref type and formula count
      result <- (refOrRange, formulas) match
        // GH-714: one dynamic-array anchor; its spill extent comes from evaluation
        case (Left(ref), List(singleFormula)) if array =>
          putfDynamicArray(
            wb,
            targetSheet,
            ref,
            singleFormula,
            outputPath,
            config,
            stream,
            policy,
            warn
          )

        case (_, _ :: _) if array =>
          IO.raiseError(
            usage("--array anchors at one cell; the spill extent comes from evaluation")
          )

        case (Left(ref), List(singleFormula)) =>
          // Mode 1: Single cell
          putfSingleCell(
            wb,
            targetSheet,
            ref,
            singleFormula,
            outputPath,
            config,
            stream,
            policy,
            warn
          )

        case (Right(range), List(singleFormula)) =>
          // Mode 2: Formula dragging (existing behavior with $ anchors)
          putfFormulaDragging(
            wb,
            targetSheet,
            range,
            singleFormula,
            outputPath,
            config,
            stream,
            policy,
            warn
          )

        case (Right(range), multipleFormulas @ (_ :: _ :: _)) =>
          // Mode 3: Batch formulas (no dragging, apply as-is) - 2+ formulas
          putfBatchFormulas(
            wb,
            targetSheet,
            range,
            multipleFormulas,
            outputPath,
            config,
            stream,
            policy,
            warn
          )

        case (Left(ref), multipleFormulas @ (_ :: _)) =>
          IO.raiseError(
            countMismatch(
              1,
              multipleFormulas.length,
              ref.toA1,
              s"Cannot put ${multipleFormulas.length} formulas to single cell ${ref.toA1}. " +
                "Use a range (e.g., B1:B3) for batch formula operations."
            )
          )

        case (_, Nil) =>
          IO.raiseError(usage("No formulas provided for putf command"))
      report <- result.report(targetSheet, refOrRange)
    yield report

  /** Mode 1: Put single formula to single cell */
  private def putfSingleCell(
    wb: Workbook,
    sheet: Sheet,
    ref: com.tjclp.xl.addressing.ARef,
    formulaStr: String,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean,
    policy: WritePolicy,
    warn: Warning => IO[Unit]
  ): IO[StagedWrite] =
    val formula = CellValue.canonicalFormulaText(formulaStr)
    val fullFormula = s"=$formula"
    for
      parsedExpr <- IO.fromEither(
        ValueParser.parseAuthoredFormula(fullFormula).left.map(formulaError(_, fullFormula))
      )
      released <- releaseSpills(wb, sheet, Set(ref))
      (releasedWb, releasedSheet, cleared) = released
      clock <- commandClock
      cachedValue =
        if policy.noRecalc then
          // evaluated as the plain cell it becomes: at its position (a legacy formula)
          SheetEvaluator
            .evaluateFormula(releasedSheet)(
              fullFormula,
              clock = clock,
              workbook = Some(releasedWb),
              currentCell = Some(ref)
            )
            .toOption
        else None
      sheetWithFormula = releasedSheet.put(ref, CellValue.Formula(formula, cachedValue))
      // Auto-apply date format if formula involves date functions
      finalSheet =
        if TExpr.containsDateFunction(parsedExpr) then
          val numFmt =
            if TExpr.containsTimeFunction(parsedExpr) then NumFmt.DateTime else NumFmt.Date
          val existingStyle = sheetWithFormula.cells
            .get(ref)
            .flatMap(_.styleId)
            .flatMap(sheetWithFormula.styleRegistry.get)
            .getOrElse(CellStyle.default)
          val mergedStyle = existingStyle.withNumFmt(numFmt)
          styleSyntax.withRangeStyle(sheetWithFormula)(CellRange(ref, ref), mergedStyle)
        else sheetWithFormula
      result <- writeAfterRefreshResult(
        releasedWb.put(finalSheet),
        sheet.name,
        cleared + ref,
        Format.putSuccess(ref, CellValue.Formula(formula)),
        outputPath,
        config,
        stream,
        policy,
        warn,
        advisories = intersectionAdvisory(Vector(sheet.name -> ref), clock = clock),
        clock = Some(clock),
        widen = true,
        original = wb
      )
    yield result

  /**
   * GH-714: `putf --array` — store the formula as Excel 365 stores a typed one: a dynamic-array
   * anchor at `ref` whose spill extent and values come from evaluating it as an array now
   * ([[DynamicArrayAuthoring]]). The evaluation runs under `--no-recalc` too (it defines the
   * extent); `--no-recalc` still suppresses the dependent refresh. A spill Excel would block is
   * refused as `FORMULA_ERROR`, writing nothing.
   */
  private def putfDynamicArray(
    wb: Workbook,
    sheet: Sheet,
    ref: ARef,
    formulaStr: String,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean,
    policy: WritePolicy,
    warn: Warning => IO[Unit]
  ): IO[StagedWrite] =
    val formula = CellValue.canonicalFormulaText(formulaStr)
    val fullFormula = s"=$formula"
    for
      _ <- IO.fromEither(
        ValueParser
          .storedFormulaLengthError(fullFormula)
          .toLeft(())
          .left
          .map(formulaError(_, fullFormula))
      )
      // one reading: the spill and the dependent refresh see the same NOW()
      clock <- commandClock
      authored <- IO.fromEither(
        DynamicArrayAuthoring
          .author(wb, sheet, ref, formula, clock)
          .left
          .map {
            // the parse failure keeps the putf caret diagnostic (parsed again only to report it)
            case refusal @ DynamicArrayAuthoring.Refusal.Invalid(_) =>
              FormulaParser
                .parse(fullFormula)
                .fold(
                  formulaError(_, fullFormula),
                  _ => CliException(CliError.fromSpillRefusal(refusal))
                )
            case refusal => CliException(CliError.fromSpillRefusal(refusal))
          }
      )
      // Auto-apply a date format over the spill when the formula involves date functions; the
      // expression is the one authoring parsed
      finalSheet =
        if TExpr.containsDateFunction(authored.expr) then
          val numFmt =
            if TExpr.containsTimeFunction(authored.expr) then NumFmt.DateTime else NumFmt.Date
          authored.withNumFmt(numFmt).sheet
        else authored.sheet
      // an uncached record has no extent yet: its spill is sized when it first evaluates
      spills =
        if authored.cached then s"spills ${authored.extent.toA1}"
        else
          val reason = authored.failure.fold("")(e => s" (${e.message})")
          s"uncached: it could not be evaluated$reason, so its spill is not sized yet"
      result <- writeAfterRefreshResult(
        wb.put(finalSheet),
        sheet.name,
        authored.touched,
        s"Put dynamic array $fullFormula at ${ref.toA1} ($spills)",
        outputPath,
        config,
        stream,
        policy,
        warn,
        clock = Some(clock),
        widen = true,
        original = wb
      )
    yield result

  /**
   * GH-714: the `IMPLICIT_INTERSECTION` advisory for the plain formulas a putf wrote, evaluated on
   * the final workbook (both evaluations share one clock reading). Only formulas with an array
   * source in a value position are evaluated, at most [[ImplicitIntersection.DefaultBudget]] of
   * them; `known` cells (a drag's copies of a source that may diverge) are candidates without a
   * parse. `clock` is the command's one reading ([[commandClock]]), so both evaluations, and the
   * write's own refresh, see the same `NOW()`. Informational: never gates.
   */
  private[cli] def intersectionAdvisory(
    targets: Iterable[(SheetName, ARef)],
    known: ((SheetName, ARef)) => Boolean = _ => false,
    clock: Clock
  ): Workbook => Vector[Warning] = finalWb =>
    val report = ImplicitIntersection.check(finalWb, targets, clock, known = known)
    IntersectionHit.warning(report).orElse(IntersectionHit.sampledNote(report)).toList.toVector

  /**
   * GH-714: the informational advisories a write ends with (`IMPLICIT_INTERSECTION` evaluates up to
   * its budget of cells twice), computed after the output is staged. They never gate, so they can
   * never sink the write: the computation runs under the memory guard, and any failure — an
   * exhausted heap (`RESOURCE_LIMIT`), a stack overflow, any other error — degrades to no advisory,
   * so the exit code and the staged file are exactly what they would have been without it.
   */
  private[cli] def advisoriesAfterWrite(outputPath: Path)(
    compute: => Vector[Warning]
  ): IO[Vector[Warning]] =
    MemoryGuard
      .blocking(outputPath, "check") {
        try compute
        catch case _: StackOverflowError => Vector.empty
      }
      .handleError(_ => Vector.empty)

  /**
   * GH-714: `DYNAMIC_ARRAY_DOWNGRADED` when the write just made could not keep its dynamic arrays'
   * `cm` marker — read off the writer's own report (the source metadata part does not parse).
   */
  private[cli] def downgradeWarning(report: XlsxWriter.WriteReport): Vector[Warning] =
    report.cellMetadataDowngrade
      .map { path =>
        Warning(
          WarningCode.DYNAMIC_ARRAY_DOWNGRADED,
          s"the workbook's cell-metadata part '$path' is not readable XML, so xl cannot extend it: " +
            "the dynamic arrays on the rewritten sheets were saved without their dynamic-array " +
            "marker, and Excel opens them as legacy array formulas ({=...}); the part was kept as " +
            "it was (repair or remove it in Excel, then write again)"
        )
      }
      .toList
      .toVector

  /**
   * GH-714: `SPILL_CELLS_SKIPPED` for the live spills a contents clear left in place (their anchors
   * stayed): one warning per command naming the ranges kept and each spill's anchor; None when
   * there were none.
   */
  private[cli] def spillsKeptWarning(
    kept: Vector[(SheetName, DynamicArrayAuthoring.KeptSpill)]
  ): Option[Warning] =
    Option.when(kept.nonEmpty) {
      val shown = kept.take(10).map { (sheet, k) =>
        def a1(r: CellRange) = if r.start == r.end then r.start.toA1 else r.toA1
        val ranges = k.kept.map(r => s"${sheet.value}!${a1(r)}").mkString(", ")
        s"$ranges (the spill of =${k.formula} at ${sheet.value}!${k.anchor.toA1})"
      }
      val more = if kept.size > 10 then s", ... (+${kept.size - 10} more)" else ""
      Warning(
        WarningCode.SPILL_CELLS_SKIPPED,
        s"left ${shown.mkString("; ")}$more as they were: Excel keeps a dynamic array's spill " +
          "while its anchor stays, so the clear skipped those cells and cleared the rest " +
          "(clearing the anchor removes its whole spill)"
      )
    }

  /** One reading of the system clock, taken in IO: a command's single notion of now. */
  private[cli] val commandClock: IO[Clock] =
    IO(java.time.LocalDateTime.now()).map(now => Clock.fixed(now.toLocalDate, now))

  /** Mode 2: Formula dragging with anchor-aware shifting (existing behavior) */
  private def putfFormulaDragging(
    wb: Workbook,
    sheet: Sheet,
    range: CellRange,
    formulaStr: String,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean,
    policy: WritePolicy,
    warn: Warning => IO[Unit]
  ): IO[StagedWrite] =
    val formula = CellValue.canonicalFormulaText(formulaStr)
    val fullFormula = s"=$formula"
    for
      parsedExpr <- IO.fromEither(
        ValueParser.parseAuthoredFormula(fullFormula).left.map(formulaError(_, fullFormula))
      )
      modifiedRefs = range.cells.toSet
      released <- releaseSpills(wb, sheet, modifiedRefs)
      (releasedWb, releasedSheet, cleared) = released
      // Apply formula with Excel-style dragging (existing logic)
      (updatedSheet, offGrid) =
        putfDraggingLogic(releasedSheet, releasedWb, range, formula, parsedExpr, policy.noRecalc)
      cellCount = range.cellCount
      targets = dragTargets(sheet.name, range, parsedExpr)
      // a copy whose shift voided a reference may have lost its array source: parsed again
      voided = offGrid.map(_.cell).toSet
      known = (key: (SheetName, ARef)) =>
        key._1 == sheet.name && range.contains(key._2) && !voided.contains(key._2)
      clock <- commandClock
      result <- writeAfterRefreshResult(
        releasedWb.put(updatedSheet),
        sheet.name,
        modifiedRefs ++ cleared,
        s"Applied formula to $cellCount cells in ${range.toA1} (with anchor-aware dragging)",
        outputPath,
        config,
        stream,
        policy,
        warn,
        OffGridHit.of(sheet.name, offGrid),
        intersectionAdvisory(targets, known, clock),
        clock = Some(clock),
        widen = true,
        original = wb
      )
    yield result

  /**
   * GH-714: the cells of a drag the `IMPLICIT_INTERSECTION` check must look at. A drag shifts
   * references but keeps the formula's shape — a reference stays a reference of its kind or becomes
   * `#REF!` — so a source that cannot diverge ([[ImplicitIntersection.mayDiverge]]) has no dragged
   * copy that can: one test of the source instead of a parse per target cell.
   */
  private[cli] def dragTargets(
    sheet: SheetName,
    range: CellRange,
    source: TExpr[?]
  ): Iterable[(SheetName, ARef)] =
    // a lazy view: the check expands it only as far as its budget
    if ImplicitIntersection.mayDiverge(source) then
      Vector(range).view.flatMap(r => r.cellsRowMajor.map(sheet -> _))
    else Vector.empty

  /** Mode 3: Batch formulas (no dragging, apply as-is) */
  private def putfBatchFormulas(
    wb: Workbook,
    sheet: Sheet,
    range: CellRange,
    formulas: List[String],
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean,
    policy: WritePolicy,
    warn: Warning => IO[Unit]
  ): IO[StagedWrite] =
    val cellCount = range.cellCount
    validateCountMatch("putf", range, cellCount, formulas.length, "formula") match
      case Some(error) => IO.raiseError(error)
      case None =>
        for
          // Parse every formula first (using iterator to avoid toList): a malformed one reports
          // before a spill refusal, as in the other putf modes
          parsed <- range.cellsRowMajor.zip(formulas.iterator).toList.traverse {
            (ref, formulaStr) =>
              val formula = CellValue.canonicalFormulaText(formulaStr)
              val fullFormula = s"=$formula"
              IO.fromEither(
                ValueParser
                  .parseAuthoredFormula(fullFormula)
                  .left
                  .map(formulaError(_, fullFormula, s"Formula for ${ref.toA1}: "))
              ).as((ref, formula))
          }
          released <- releaseSpills(wb, sheet, range.cells.toSet)
          (releasedWb, releasedSheet, cleared) = released
          clock <- commandClock
          updates = parsed.map { (ref, formula) =>
            val cachedValue =
              if policy.noRecalc then
                SheetEvaluator
                  .evaluateFormula(releasedSheet)(
                    s"=$formula",
                    clock = clock,
                    workbook = Some(releasedWb),
                    currentCell = Some(ref)
                  )
                  .toOption
              else None
            (ref, CellValue.Formula(formula, cachedValue))
          }
          modifiedRefs = updates.map(_._1).toSet
          updatedSheet = releasedSheet.put(updates*)
          result <- writeAfterRefreshResult(
            releasedWb.put(updatedSheet),
            sheet.name,
            modifiedRefs ++ cleared,
            s"Put ${formulas.length} formulas to ${range.toA1} (explicit, no dragging)",
            outputPath,
            config,
            stream,
            policy,
            warn,
            advisories =
              intersectionAdvisory(updates.map((r, _) => sheet.name -> r).toVector, clock = clock),
            clock = Some(clock),
            widen = true,
            original = wb
          )
        yield result

  /**
   * Helper: Apply formula dragging logic (extracted from original putFormula). GH-628: also reports
   * every target cell whose shifted formula gained a `#REF!` for a reference that left the grid —
   * the shifter says which, so a `#REF!` the author typed is never mistaken for one.
   */
  private def putfDraggingLogic(
    sheet: Sheet,
    wb: Workbook,
    range: CellRange,
    formula: String,
    parsedExpr: TExpr[?],
    cacheFormulas: Boolean
  ): (Sheet, Vector[OffGridRef]) =
    val startRef = range.start
    val startCol = Column.index0(startRef.col)
    val startRow = Row.index0(startRef.row)
    val cells = range.cells.toList
    // Apply formula with shifting (existing logic)
    val (sheetWithFormulas, offGrid) =
      cells.foldLeft((sheet, Vector.empty[OffGridRef])) { case ((s, hits), targetRef) =>
        val colDelta = Column.index0(targetRef.col) - startCol
        val rowDelta = Row.index0(targetRef.row) - startRow
        val shifted = FormulaShifter.shiftReporting(parsedExpr, colDelta, rowDelta)
        val shiftedFormula = FormulaPrinter.printFileForm(shifted.expr)
        val fullShiftedFormula = s"=$shiftedFormula"
        val cachedValue =
          if cacheFormulas then
            SheetEvaluator
              .evaluateFormula(s)(
                fullShiftedFormula,
                workbook = Some(wb),
                currentCell = Some(targetRef)
              )
              .toOption
          else None
        val recorded =
          if shifted.anyVoided then hits :+ OffGridRef(targetRef, shifted.voided) else hits
        (s.put(targetRef, CellValue.Formula(shiftedFormula, cachedValue)), recorded)
      }
    // Auto-apply date format if needed
    val styled =
      if TExpr.containsDateFunction(parsedExpr) then
        val numFmt =
          if TExpr.containsTimeFunction(parsedExpr) then NumFmt.DateTime else NumFmt.Date
        cells.foldLeft(sheetWithFormulas) { (s, cellRef) =>
          val existingStyle = s.cells
            .get(cellRef)
            .flatMap(_.styleId)
            .flatMap(s.styleRegistry.get)
            .getOrElse(CellStyle.default)
          val mergedStyle = existingStyle.withNumFmt(numFmt)
          styleSyntax.withRangeStyle(s)(CellRange(cellRef, cellRef), mergedStyle)
        }
      else sheetWithFormulas
    (styled, offGrid)

  /**
   * Apply styling to cells.
   *
   * By default, merges specified style properties with existing cell styles. Use replace=true to
   * replace the entire style instead of merging.
   *
   * @param stream
   *   If true, uses the SAX/StAX workbook writer
   */
  def style(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    rangeStr: String,
    bold: Boolean,
    italic: Boolean,
    underline: Boolean,
    bg: Option[String],
    fg: Option[String],
    fontSize: Option[Double],
    fontName: Option[String],
    align: Option[String],
    valign: Option[String],
    wrap: Boolean,
    numFormat: Option[String],
    border: Option[String],
    borderTop: Option[String],
    borderRight: Option[String],
    borderBottom: Option[String],
    borderLeft: Option[String],
    borderColor: Option[String],
    replace: Boolean,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    policy: WritePolicy = WritePolicy.default,
    warn: Warning => IO[Unit] = _ => IO.unit
  ): IO[String] =
    for
      resolved <- SheetResolver.resolveRef(wb, sheetOpt, rangeStr, "style")
      (targetSheet, refOrRange) = resolved
      range = refOrRange match
        case Right(r) => r
        case Left(ref) => CellRange(ref, ref)
      // GH-475: a fat-fingered semantic name (`--format curency`) still ships as a custom code,
      // but never in silence.
      _ <- StyleBuilder.warnNumFmt(numFormat)
      newStyle <- StyleBuilder.buildCellStyle(
        bold,
        italic,
        underline,
        bg,
        fg,
        fontSize,
        fontName,
        align,
        valign,
        wrap,
        numFormat,
        border,
        borderTop,
        borderRight,
        borderBottom,
        borderLeft,
        borderColor
      )
      // Replace or merge into each cell; a whole row or column sets its default style (GH-1000)
      updatedSheet = StyleBuilder.styleRange(targetSheet, range, newStyle, replace)
      updatedWb = wb.put(updatedSheet)
      appliedList = StyleBuilder.buildStyleDescription(
        bold,
        italic,
        underline,
        bg,
        fg,
        fontSize,
        fontName,
        align,
        valign,
        wrap,
        numFormat,
        border
      )
      modeLabel = if replace then " (replace)" else " (additive)"
      result <- writeAfterMetadataEdit(wb, updatedWb, outputPath, config, stream, policy, warn)(
        refresh =>
          s"Styled: ${range.toA1}$modeLabel\nApplied: ${appliedList.mkString(", ")}\n$refresh${Format.saveSuffix(outputPath, stream)}"
      )
    yield result

  /**
   * Set row properties (height, hide/show).
   *
   * @param stream
   *   If true, uses the SAX/StAX workbook writer
   */
  def row(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    rowNum: Int,
    height: Option[Double],
    hide: Boolean,
    show: Boolean,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    policy: WritePolicy = WritePolicy.default,
    warn: Warning => IO[Unit] = _ => IO.unit
  ): IO[String] =
    SheetResolver.requireSheet(wb, sheetOpt, "row").flatMap { sheet =>
      val rowRef = Row.from1(rowNum)
      // GH-617: the same guard Edit.validate applies — a height Excel repairs is refused typed
      val guarded = height.fold[XLResult[Unit]](Right(()))(SheetEdits.validateRowHeight("row", _))
      IO.fromEither(guarded.left.map(domain)) *> IO.defer {
        val currentProps = sheet.getRowProperties(rowRef)
        val newProps = currentProps.copy(
          height = height.orElse(currentProps.height),
          hidden = if hide then true else if show then false else currentProps.hidden
        )
        val updatedSheet = sheet.setRowProperties(rowRef, newProps)
        val updatedWb = wb.put(updatedSheet)
        val changes = List(
          height.map(h => s"height=$h"),
          if hide then Some("hidden=true") else None,
          if show then Some("hidden=false") else None
        ).flatten
        writeAfterMetadataEdit(wb, updatedWb, outputPath, config, stream, policy, warn)(refresh =>
          s"Row $rowNum: ${changes.mkString(", ")}\n$refresh${Format.saveSuffix(outputPath, stream)}"
        )
      }
    }

  /**
   * Set column properties (width, hide/show, auto-fit). Supports single columns (A) or ranges
   * (A:F).
   *
   * @param stream
   *   If true, uses the SAX/StAX workbook writer
   */
  def col(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    colStr: String,
    width: Option[Double],
    hide: Boolean,
    show: Boolean,
    autoFit: Boolean,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    policy: WritePolicy = WritePolicy.default,
    warn: Warning => IO[Unit] = _ => IO.unit
  ): IO[String] =
    SheetResolver.requireSheet(wb, sheetOpt, "col").flatMap { sheet =>
      // GH-617: the same guard Edit.validate applies — a width Excel repairs is refused typed
      val guarded = width.fold[XLResult[Unit]](Right(()))(SheetEdits.validateColumnWidth("col", _))
      // Try parsing as column range (A:F) first, then single column (A)
      (guarded.left.map(domain), parseColumnSpec(colStr)) match
        case (Left(err), _) => IO.raiseError(err)
        case (_, Left(err)) => IO.raiseError(invalidRef(err))
        case (Right(_), Right(columns)) =>
          // GH-613: widths are measured on the sheet with its uncached formulas evaluated
          val measured =
            if autoFit then ColumnAutoFit.withEvaluatedCaches(sheet, wb, columns) else sheet
          val (updatedSheet, results) = columns.foldLeft((sheet, List.empty[String])) {
            case ((s, msgs), colRef) =>
              val currentProps = s.getColumnProperties(colRef)
              val effectiveWidth: Option[Double] =
                if autoFit then Some(calculateAutoFitWidth(measured, colRef))
                else width
              // a width given here (or auto-fitted) is set on purpose: entry never changes it
              val newProps = effectiveWidth
                .fold(currentProps)(currentProps.withWidth)
                .copy(hidden = if hide then true else if show then false else currentProps.hidden)
              val newSheet = s.setColumnProperties(colRef, newProps)
              val changes = List(
                effectiveWidth.map(w => f"$w%.2f${if autoFit then " (auto)" else ""}"),
                if hide then Some("hide") else None,
                if show then Some("show") else None
              ).flatten
              val msg = s"${colRef.toLetter}: ${changes.mkString(", ")}"
              (newSheet, msgs :+ msg)
          }
          val updatedWb = wb.put(updatedSheet)
          writeAfterMetadataEdit(wb, updatedWb, outputPath, config, stream, policy, warn) {
            refresh =>
              results match
                case single :: Nil =>
                  s"Column $single\n$refresh${Format.saveSuffix(outputPath, stream)}"
                case multiple =>
                  s"Columns:\n${multiple.map("  " + _).mkString("\n")}\n$refresh${Format.saveSuffix(outputPath, stream)}"
          }
    }

  // ===== Row/column outline grouping (GH-421) =====

  /** Human-readable suffix for group messages. */
  private def groupSuffix(level: Int, collapsed: Boolean): String =
    s" at outline level $level${if collapsed then " (collapsed)" else ""}"

  /** Group rows into a collapsible outline (e.g., 10:20). */
  def groupRows(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    rows: String,
    level: Int,
    collapsed: Boolean,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    policy: WritePolicy = WritePolicy.default,
    warn: Warning => IO[Unit] = _ => IO.unit
  ): IO[String] =
    applySheetUpdate(wb, sheetOpt, "group-rows", outputPath, config, stream, policy, warn)(
      GroupingOps.groupRows(_, rows, level, collapsed)
    )(sheet => s"Grouped rows $rows${groupSuffix(level, collapsed)} on '${sheet.name.value}'")

  /** Group columns into a collapsible outline (e.g., E:H). */
  def groupCols(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    cols: String,
    level: Int,
    collapsed: Boolean,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    policy: WritePolicy = WritePolicy.default,
    warn: Warning => IO[Unit] = _ => IO.unit
  ): IO[String] =
    applySheetUpdate(wb, sheetOpt, "group-cols", outputPath, config, stream, policy, warn)(
      GroupingOps.groupCols(_, cols, level, collapsed)
    )(sheet => s"Grouped columns $cols${groupSuffix(level, collapsed)} on '${sheet.name.value}'")

  /** Remove outline grouping from rows (hidden members stay hidden; use `row <n> --show`). */
  def ungroupRows(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    rows: String,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    policy: WritePolicy = WritePolicy.default,
    warn: Warning => IO[Unit] = _ => IO.unit
  ): IO[String] =
    applySheetUpdate(wb, sheetOpt, "ungroup-rows", outputPath, config, stream, policy, warn)(
      GroupingOps.ungroupRows(_, rows)
    )(sheet => s"Ungrouped rows $rows on '${sheet.name.value}'")

  /** Remove outline grouping from columns (hidden members stay hidden; use `col --show`). */
  def ungroupCols(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    cols: String,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    policy: WritePolicy = WritePolicy.default,
    warn: Warning => IO[Unit] = _ => IO.unit
  ): IO[String] =
    applySheetUpdate(wb, sheetOpt, "ungroup-cols", outputPath, config, stream, policy, warn)(
      GroupingOps.ungroupCols(_, cols)
    )(sheet => s"Ungrouped columns $cols on '${sheet.name.value}'")

  /**
   * Auto-fit all columns (or specified range) based on content.
   *
   * @param stream
   *   If true, uses the SAX/StAX workbook writer
   */
  def autoFit(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    columnsOpt: Option[String],
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    policy: WritePolicy = WritePolicy.default,
    warn: Warning => IO[Unit] = _ => IO.unit
  ): IO[String] =
    SheetResolver.requireSheet(wb, sheetOpt, "autofit").flatMap { sheet =>
      // Determine columns to auto-fit
      val columnsResult: Either[String, List[Column]] = columnsOpt match
        case Some(spec) => parseColumnSpec(spec)
        case None =>
          // Auto-fit all used columns
          sheet.usedRange match
            case Some(range) =>
              val cols = (range.colStart.index0 to range.colEnd.index0).map(Column.from0).toList
              Right(cols)
            case None => Right(List.empty) // Empty sheet

      columnsResult match
        case Left(err) => IO.raiseError(invalidRef(err))
        case Right(columns) if columns.isEmpty =>
          IO.pure(s"No columns to auto-fit (empty sheet)\n${Format.saveSuffix(outputPath, stream)}")
        case Right(columns) =>
          // GH-613: widths are measured on the sheet with its uncached formulas evaluated
          val measured = ColumnAutoFit.withEvaluatedCaches(sheet, wb, columns)
          val (updatedSheet, widths) = columns.foldLeft((sheet, List.empty[(Column, Double)])) {
            case ((s, ws), colRef) =>
              val w = calculateAutoFitWidth(measured, colRef)
              val currentProps = s.getColumnProperties(colRef)
              val newProps = currentProps.withWidth(w)
              (s.setColumnProperties(colRef, newProps), ws :+ (colRef, w))
          }
          val updatedWb = wb.put(updatedSheet)
          val summary = widths.map { case (c, w) => f"${c.toLetter}: $w%.2f" }.mkString(", ")
          writeAfterMetadataEdit(wb, updatedWb, outputPath, config, stream, policy, warn)(refresh =>
            s"Auto-fit ${columns.size} column(s): $summary\n$refresh${Format.saveSuffix(outputPath, stream)}"
          )
    }

  /** Parse column spec: single column (A) or range (A:F) */
  private def parseColumnSpec(spec: String): Either[String, List[Column]] =
    if spec.contains(':') then
      // Column range like A:F
      CellRange.parse(spec).map { range =>
        (range.colStart.index0 to range.colEnd.index0).map(Column.from0).toList
      }
    else
      // Single column
      Column.fromLetter(spec).map(c => List(c))

  /**
   * Calculate optimal column width based on cell content. Returns width in Excel character units.
   *
   * Measures formatted display text with AWT font metrics (respecting each cell's font family,
   * size, and bold), with a char-count heuristic fallback when fonts are unavailable. See
   * [[com.tjclp.xl.cli.helpers.ColumnAutoFit]] (GH-156).
   */
  private def calculateAutoFitWidth(sheet: Sheet, col: Column): Double =
    ColumnAutoFit.calculateWidth(sheet, col)

  /**
   * Whether a batch op can change a cell's value or formula, requiring recalculation before write
   * (GH-352).
   *
   * Rule: recalculate whenever any op writes, clears, or copies cell content (a merge clears the
   * cells it hides, and an unmerge may re-spill a blocked dynamic array, GH-935) — such an op can
   * invalidate cached formula values anywhere in the workbook (cross-sheet dependents included),
   * and `BatchParser` stores batch formulas uncached (`Formula(expr, None)`). Ops that only touch
   * presentation or non-formula metadata (styles, comments, widths, visibility, freeze panes, sheet
   * management, hyperlinks) leave every existing cached value correct — `rename-sheet` (GH-559)
   * rewrites referencing formulas and names without changing a value — so a batch made exclusively
   * of them skips the recalculation and preserves the input's caches as-is. Defined-name edits are
   * checked separately in `batch`: they invalidate readers without writing any cell content.
   *
   * The match is deliberately exhaustive (no wildcard): a future `BatchOp` must be consciously
   * classified here or the match fails loudly — in practice as a MatchError in the batch specs (the
   * compiler does not always prove exhaustivity through these type-test alternatives) — where a
   * silent `false` default would skip the recalculation for a new cell-mutating op and reintroduce
   * GH-352.
   */
  private[cli] def isCellMutating(op: BatchParser.BatchOp): Boolean =
    op match
      case _: BatchParser.BatchOp.Put | _: BatchParser.BatchOp.PutFormula |
          _: BatchParser.BatchOp.PutFormulaDragging | _: BatchParser.BatchOp.PutFormulas |
          _: BatchParser.BatchOp.PutValues | _: BatchParser.BatchOp.CopyRange =>
        true
      // GH-935: a merge clears every cell it hides but the upper-left one, as Excel does; an
      // unmerge can re-spill a dynamic array the merge had blocked
      case _: BatchParser.BatchOp.Merge | _: BatchParser.BatchOp.Unmerge => true
      // A styles-only or comments-only clear leaves every cell value intact — mirror
      // BatchParser.applyClear's clearContents condition so those take the no-recalc path.
      case c: BatchParser.BatchOp.Clear => c.all || (!c.styles && !c.comments)
      case _: BatchParser.BatchOp.Style | _: BatchParser.BatchOp.ColWidth |
          _: BatchParser.BatchOp.RowHeight | _: BatchParser.BatchOp.AddComment |
          _: BatchParser.BatchOp.RemoveComment | _: BatchParser.BatchOp.ColHide |
          _: BatchParser.BatchOp.ColShow | _: BatchParser.BatchOp.RowHide |
          _: BatchParser.BatchOp.RowShow | _: BatchParser.BatchOp.AutoFit |
          _: BatchParser.BatchOp.AddSheet | _: BatchParser.BatchOp.RenameSheet |
          _: BatchParser.BatchOp.DefineName | _: BatchParser.BatchOp.RemoveName |
          _: BatchParser.BatchOp.Freeze | BatchParser.BatchOp.Unfreeze |
          _: BatchParser.BatchOp.Hyperlink | _: BatchParser.BatchOp.AddChart |
          _: BatchParser.BatchOp.SetSheetView | _: BatchParser.BatchOp.SetTabColor |
          _: BatchParser.BatchOp.SetAutoFilter | _: BatchParser.BatchOp.GroupRows |
          _: BatchParser.BatchOp.GroupCols | _: BatchParser.BatchOp.UngroupRows |
          _: BatchParser.BatchOp.UngroupCols | _: BatchParser.BatchOp.SetPageSetup |
          _: BatchParser.BatchOp.SetHeaderFooter | _: BatchParser.BatchOp.AddConditionalFormat =>
        false

  // ===== Cache-preserving recalculation (GH-468) + strict exit codes (GH-496) =====

  /**
   * Summary line for a NON-structural write whose trailing recalculation `--no-recalc` suppressed.
   *
   * Unconditional on this path because it is unconditionally true: put/putf/fill/copy/batch change
   * cell contents without moving or rewriting any formula, so skipping the recalculation leaves
   * every cached value in the file byte-identical, and the file needs no marker. The structural
   * verbs cannot claim that — see `StructuralCaches.note` and [[writeStructural]] (GH-509).
   */
  private val noRecalcNote: String =
    "Recalculation skipped (--no-recalc): every existing cached value preserved"

  /**
   * GH-453/GH-481: recalculate honoring the FILE's declared calculation settings, like Excel
   * opening the book — `<calcPr iterate="1"/>` turns on bounded iterative evaluation of declared
   * cycles. Every CLI verb that recalculates goes through here, so an iterate-declared circular
   * book fixpoints under `batch` and the structural verbs exactly as it does under `recalc`.
   */
  private final case class RecalcRun(
    result: RecalcResult,
    advisory: Option[String],
    tables: Option[DataTableSeedReport] = None
  )

  /** The iterative settings the file declares, if it declares any. */
  private def declaredIterative(wb: Workbook): Option[IterativeCalc] =
    wb.metadata.calcPr.filter(_.iterativeCalculation).map(IterativeCalc.fromCalcPr)

  /**
   * `seedTables` (`recalc --tables`) also seeds every data table of the recalculated book, off the
   * recalculation's own graph (#891: one graph and one parse of each formula for both steps).
   */
  private def recalcHonoringCalcPr(
    wb: Workbook,
    parallel: Option[Int] = None,
    clock: Clock = Clock.system,
    seedTables: Boolean = false
  ): RecalcRun =
    val iterative = declaredIterative(wb)
    val advisory = iterative.flatMap(_ =>
      parallel.map(_ =>
        "NOTE: --parallel ignored — the book declares iterative calculation " +
          "(<calcPr iterate=\"1\"/>), which fixpoints sequentially"
      )
    )
    if seedTables then
      val (result, report) =
        WorkbookEvaluator.recalculateThenSeedTables(wb, clock, iterative, parallel.getOrElse(1))
      RecalcRun(result, advisory, Some(report))
    else
      iterative match
        case Some(calc) => RecalcRun(wb.recalculate(clock, calc), advisory)
        case None =>
          RecalcRun(
            parallel.fold(wb.recalculate(clock))(n => wb.recalculateParallel(clock, n)),
            advisory
          )

  /**
   * Cells whose value (or formula TEXT — a structural edit rewrites references) differs between two
   * states of the same workbook. Sheets that did not exist before are dirty in full.
   */
  private def changedRefs(before: Workbook, after: Workbook): Map[SheetName, Set[ARef]] =
    diffRefs(before, after, None)

  /**
   * #949: the cells an edit wrote, which keep their values through the recalculation: as
   * [[changedRefs]], but a renamed sheet is compared with its old self ([[oldSelf]]), so a rename
   * does not pin every cell on it.
   */
  private def writtenRefs(
    before: Workbook,
    after: Workbook,
    origins: Map[String, Option[String]]
  ): Map[SheetName, Set[ARef]] =
    diffRefs(before, after, Some(origins))

  /**
   * #949: a sheet of `after` as it was in `before`. `origins` ([[sheetOrigins]]) wins: a name a
   * batch renamed to or added names that sheet's origin (`None` for a new one), even when an old
   * sheet had the same name. Any other sheet is its namesake; with no origins known, a sheet
   * renamed in place (its old name gone, at the same position) is matched by position.
   */
  private def oldSelf(
    before: Workbook,
    after: Workbook,
    origins: Map[String, Option[String]]
  ): (Sheet, Int) => Option[Sheet] =
    val previous = before.sheets.map(s => s.name -> s).toMap
    val current = after.sheets.iterator.map(_.name).toSet
    def named(name: String) = before.sheets.find(_.name.value.equalsIgnoreCase(name))
    (sheet, index) =>
      origins.get(sheetKey(sheet.name.value)) match
        case Some(origin) => origin.flatMap(named)
        case None =>
          previous.get(sheet.name).orElse {
            if origins.nonEmpty then None
            else before.sheets.lift(index).filterNot(s => current.contains(s.name))
          }

  private def sheetKey(name: String): String = name.toLowerCase(java.util.Locale.ROOT)

  /**
   * #949: where each sheet a batch renamed or added came from, by its name now (lower-cased): the
   * name it had before the batch, or `None` for a sheet the batch added. Sheet names are
   * case-insensitive, as in Excel.
   */
  private def sheetOrigins(ops: Vector[BatchParser.BatchOp]): Map[String, Option[String]] =
    ops.foldLeft(Map.empty[String, Option[String]]) {
      case (m, BatchParser.BatchOp.RenameSheet(from, to)) =>
        val key = sheetKey(from)
        (m - key) + (sheetKey(to) -> m.getOrElse(key, Some(from)))
      case (m, BatchParser.BatchOp.AddSheet(name, _)) => m + (sheetKey(name) -> None)
      case (m, _) => m
    }

  private def diffRefs(
    before: Workbook,
    after: Workbook,
    origins: Option[Map[String, Option[String]]]
  ): Map[SheetName, Set[ARef]] =
    val previous = before.sheets.map(s => s.name -> s).toMap
    val matched = origins.map(oldSelf(before, after, _))
    after.sheets.iterator.zipWithIndex
      .map { (sheet, index) =>
        val old = matched.fold(previous.get(sheet.name))(_(sheet, index))
        old match
          case None => sheet.name -> sheet.cells.refs.toSet
          case Some(old) =>
            val refs = (old.cells.refs.toSet ++ sheet.cells.refs.toSet).filter { r =>
              old.cells.get(r).map(_.value) != sheet.cells.get(r).map(_.value)
            }
            sheet.name -> refs
      }
      .filter(_._2.nonEmpty)
      .toMap

  /**
   * A whole-book recalculation of `wb` honoring its `<calcPr>` (as [[recalcHonoringCalcPr]]) with
   * the dirty dependency cone of an edit to `seeds` on it, from one recalculation graph (#891: the
   * two used to build one each).
   *
   * The cone is `DependentRecalculation.editCone`, the same cone
   * `DependentRecalculation.recalculateAfterEdit` evaluates, grouped by sheet: the changed cells
   * themselves plus every transitive dependent, workbook-wide (cross-sheet dependents included).
   * Dynamic-reference cells (INDIRECT / OFFSET) on every sheet join unconditionally and drag their
   * own dependents in — the static graph cannot see what text they resolve to, so any edit may
   * affect them. Formulas the parser rejects join only when their TEXT names a dirty cell (GH-606,
   * `ReferenceScan`); one the scanner cannot bound is always dirty, as before.
   */
  private def recalcWithCone(
    wb: Workbook,
    seeds: Map[SheetName, Set[ARef]],
    clock: Clock,
    pinned: Map[SheetName, Set[ARef]] = Map.empty
  ): (RecalcResult, Map[SheetName, Set[ARef]]) =
    import DependencyGraph.QualifiedRef
    def qualified(refs: Map[SheetName, Set[ARef]]): Set[QualifiedRef] =
      refs.iterator.flatMap((name, rs) => rs.iterator.map(QualifiedRef(name, _))).toSet
    // #949: a legacy array member the edit wrote keeps the written value (`pinned`)
    val (result, cone) = WorkbookEvaluator.recalculateWithEditCone(
      wb,
      clock,
      declaredIterative(wb),
      qualified(seeds),
      qualified(pinned)
    )
    (result, cone.groupMap(_.sheet)(_.ref))

  /**
   * Carry the recalculated caches of the cone — and only those — back onto the edited workbook.
   *
   * A cell outside the cone keeps the value it had, byte for byte: whatever engine authored its
   * cache stays the author (GH-468). A sheet with no cone change is not `put` back at all, so the
   * surgical writer's ModificationTracker still sees it as untouched and preserves its worksheet
   * XML verbatim (pivot tables, slicers and other unparsed parts ride along).
   */
  private def applyConeCaches(
    edited: Workbook,
    recalculated: Workbook,
    cone: Map[SheetName, Set[ARef]]
  ): Workbook =
    val fresh = recalculated.sheets.map(s => s.name -> s).toMap
    edited.sheets.foldLeft(edited) { (acc, sheet) =>
      fresh.get(sheet.name) match
        case None => acc
        case Some(freshSheet) =>
          val (updated, changed) =
            cone.getOrElse(sheet.name, Set.empty[ARef]).foldLeft((sheet, false)) {
              case ((s, dirty), r) =>
                freshSheet.cells.get(r).map(_.value) match
                  case Some(v) if !s.cells.get(r).map(_.value).contains(v) => (s.put(r, v), true)
                  case _ => (s, dirty)
            }
          if changed then acc.put(updated) else acc
    }

  /**
   * What a `--no-recalc` structural write leaves in the file (GH-509): `preserved` formula cells
   * still carry their pre-edit `<v>` — the edit provably could not have changed them — and
   * `withdrawn` had one and lost it: the edit rewrote their text, moved them, or removed or moved
   * something they read (transitively, across sheets), or the static graph cannot say what they
   * read (a dynamic reference, a GH-507 blind name). Those are written without a `<v>`.
   */
  private final case class StructuralCaches(preserved: Int, withdrawn: Int):
    /**
     * The `--no-recalc` summary line for the structural verbs. The marker clause is unconditional:
     * every such write sets `fullCalcOnLoad`. It promises what Excel promises for the flag —
     * ordinary formulas recompute on open; data-table interiors do not under
     * `calcMode="autoNoTable"` — so it says "full recalculation", not "every number is fresh".
     */
    def note: String =
      val fate =
        if withdrawn == 0 then "none withdrawn"
        else s"$withdrawn withdrawn (the edit could have changed them; written without <v>)"
      s"Recalculation skipped (--no-recalc): $preserved cached value(s) preserved, $fate; " +
        "workbook marked for full recalculation on load (fullCalcOnLoad)"

  /**
   * The cells a DELETE removes from the edited sheet — `at0`-based, `count` wide on the edited
   * axis; an insert removes none. A formula that leaves the file with its row is not a withdrawn
   * cache.
   */
  private final case class RemovedBand(sheet: SheetName, isRow: Boolean, at0: Int, count: Int):
    def removes(sheetName: SheetName, ref: ARef): Boolean =
      sheetName == sheet && {
        val index = if isRow then ref.row.index0 else ref.col.index0
        index >= at0 && index < at0 + count
      }

  /**
   * GH-509: the `--no-recalc` tally, without a second dependency graph.
   *
   * A formula cell keeps or loses its `<v>` wherever it lands (a data-table record rides its cache
   * under every policy), so the withdrawn count is the number of cached formula cells the pre-edit
   * book had, minus those a delete band removed outright — a cell that leaves the file with its row
   * is not a withdrawal — minus the cached formula cells the written book has. `preserved` counts
   * the written book directly. Data-table records are left out of the difference (an orphaned
   * record can degrade to a constant, GH-435, which is not a withdrawal) and counted only as
   * preserved.
   */
  private def tallyStructuralCaches(
    before: Workbook,
    edited: Workbook,
    removed: Option[RemovedBand]
  ): StructuralCaches =
    def cachedCells(wb: Workbook, keep: (SheetName, ARef) => Boolean): Int =
      wb.sheets.iterator.map { sheet =>
        sheet.cells.iterator.count { case cell @ Cell(ref, _, _, _) =>
          cell.value match
            case CellValue.Formula(_, Some(_), _: FormulaKind.DataTable) => false
            case CellValue.Formula(_, Some(_), _) => keep(sheet.name, ref)
            case _ => false
        }
      }.sum
    val preserved = edited.sheets.iterator.map { sheet =>
      sheet.cells.iterator.count { case cell =>
        cell.value match
          case CellValue.Formula(_, Some(_), _) => true
          case _ => false
      }
    }.sum
    val cachedBefore = cachedCells(before, (name, ref) => !removed.exists(_.removes(name, ref)))
    val cachedAfter = cachedCells(edited, (_, _) => true)
    StructuralCaches(preserved, cachedBefore - cachedAfter)

  /**
   * Scope a whole-book recalculation to the cone that is written back.
   *
   * Computed values and the convergence verdict come from the cone alone. A failure is kept when
   * its cell is in the cone — every formula the edit authored or dirtied, so the #572 guarantee
   * holds: an authored formula that does not parse or evaluate is reported and fails `--strict` —
   * or when the WRITTEN workbook leaves the cell without a cache, which is exactly what the
   * diagnostic claims (the book carries a formula xl cannot compute and nothing gave it a value). A
   * failure on a cell outside the cone whose cache the written workbook kept is dropped (GH-606):
   * `applyConeCaches` never applied that failure, the cache — Excel's, usually — is untouched, and
   * "could not be evaluated and left uncached" would be false. This is what keeps a batch `put` on
   * a formula-free cover sheet from listing the 273 unparseable formulas of a model whose caches it
   * preserved, and makes the batch and structural verbs report the same cells the targeted `put`
   * path does for a kept cache.
   */
  private def scopeToCone(
    result: RecalcResult,
    cone: Map[SheetName, Set[ARef]],
    written: Workbook
  ): RecalcResult =
    def inCone(sheet: SheetName, ref: ARef): Boolean =
      cone.getOrElse(sheet, Set.empty[ARef]).contains(ref)
    def leftUncached(sheet: SheetName, ref: ARef): Boolean =
      written(sheet).toOption.flatMap(_.cells.get(ref)).map(_.value) match
        case Some(CellValue.Formula(_, None, _)) => true
        case _ => false
    val cycles = result.cycles.filter(_.members.exists(inCone))
    result.copy(
      evaluated = result.evaluated.map { (name, cells) =>
        val scope = cone.getOrElse(name, Set.empty[ARef])
        name -> cells.filter((r, _) => scope.contains(r))
      },
      errors = result.errors.filter(e => inCone(e.sheet, e.ref) || leftUncached(e.sheet, e.ref)),
      converged = cycles.forall(_.converged),
      iterationsUsed = cycles.map(_.rounds).maxOption.getOrElse(0),
      cycles = cycles
    )

  /**
   * GH-468: the trailing recalculation of an edit, scoped to its dirty cone.
   *
   * Ordering and cycle isolation stay whole-book (one topological order over the qualified graph,
   * Excel's own model — a cone cell's precedents are recomputed before it), but only the cone's
   * caches are written back. Failures are reported for the cone and for any cell the written book
   * leaves uncached; a failure on a kept cache outside the cone is not (see [[scopeToCone]]).
   * Returns the workbook to write and the result for the summary.
   *
   * Known limitations: the evaluation itself is still whole-book, so the SAVING is fidelity, not
   * time; a cone cell recomputes off freshly evaluated precedents rather than off any preserved
   * cache of theirs (scoping the evaluation itself needs a cone-aware entry point in xl-evaluator);
   * and volatile functions (TODAY/NOW/RAND) are not always-dirty the way dynamic references are —
   * outside the cone they keep the generation the file already carried. `xl recalc` remains the
   * verb that refreshes an entire book on purpose.
   */
  private def scopedRecalc(
    before: Workbook,
    editedRaw: Workbook,
    clock: Clock = Clock.system,
    pinWrites: Boolean = false,
    origins: Map[String, Option[String]] = Map.empty
  ): (Workbook, RecalcResult) =
    // GH-935 review 3: a dynamic array a merge truncated spills again once nothing blocks it (an
    // unmerge, a styles clear); its new cells are changes like any other
    val edited = DynamicArrayAuthoring.respillTruncated(editedRaw, clock)._1
    val changed = changedRefs(before, edited)
    // A name's binding can change while every cell retains its text and cache. Seed its readers
    // explicitly before closing the cell graph, including readers of removed names and aliases.
    // #1001: so do the CELL formulas whose style or width an edit changed under their feet
    val nameReaders =
      (NameChanges.readers(before, edited) ++ MetadataChanges.readers(before, edited))
        .groupMap(_.sheet)(_.ref)
    val seeds = (changed.keySet ++ nameReaders.keySet).iterator.map { sheet =>
      sheet -> (changed.getOrElse(sheet, Set.empty) ++ nameReaders.getOrElse(sheet, Set.empty))
    }.toMap
    // #949: cells a content edit wrote keep their values; a structural edit moves cells, writes none
    val (result, cone) =
      recalcWithCone(
        edited,
        seeds,
        clock,
        if pinWrites then writtenRefs(before, edited, origins) else Map.empty
      )
    val written = applyConeCaches(edited, result.workbook, cone)
    (written, scopeToCone(result, cone, written))

  /**
   * Whether an edit changed the defined-name table — the reason a name edit recalculates. As a set:
   * `withDefinedName` re-appends a replaced entry, and a binding restated verbatim moves in the
   * table without changing what any reader sees.
   */
  private[cli] def changesNames(before: Workbook, edited: Workbook): Boolean =
    before.metadata.definedNames.toSet != edited.metadata.definedNames.toSet

  /**
   * The trailing refresh of a non-structural edit that may have changed what formulas read — cell
   * contents, or the defined-name table (`mutating` says so) — shared by `batch` and the `name
   * add|rm` verbs (#659 review: the verbs and their twins `define-name`/`remove-name` must leave
   * the same caches). Returns the workbook to write, the result for [[strictGate]], and the summary
   * line: the recalculation summary; the `--no-recalc` note when a refresh was suppressed; none
   * when nothing changed.
   */
  private def refreshDependents(
    before: Workbook,
    edited: Workbook,
    mutating: Boolean,
    outputPath: Path,
    policy: WritePolicy,
    clock: Clock = Clock.system,
    origins: Map[String, Option[String]] = Map.empty
  ): IO[(Workbook, Option[RecalcResult], Option[String])] =
    // #949: only an .xlsb output diffs the book for the refusal (under --no-recalc too), inside the
    // memory guard; a renamed sheet's arrays are found on its old self
    val xlsbGuard =
      if !isXlsb(outputPath) then IO.unit
      else
        MemoryGuard
          .blocking(outputPath, "recalc") {
            val old = oldSelf(before, edited, origins)
            val oldByName =
              edited.sheets.zipWithIndex.flatMap((s, i) => old(s, i).map(s.name -> _)).toMap
            (oldByName, writtenRefs(before, edited, origins))
          }
          .flatMap((oldByName, targets) => refuseXlsbArrayEdit(oldByName.get, outputPath, targets))
    xlsbGuard *> {
      if mutating && !policy.noRecalc then
        MemoryGuard
          .blocking(outputPath, "recalc")(
            scopedRecalc(before, edited, clock, pinWrites = true, origins = origins)
          )
          .map { (written, result) =>
            (written, Some(result), Some(formatRecalcSummary(result)))
          }
      else IO.pure((edited, None, Option.when(mutating)(noRecalcNote)))
    }

  /**
   * #949: an .xlsb array's other cells are formula records of the array, so a value written into
   * one is refused as it always was ("edit XLSB formula group"): Excel would recompute it away. The
   * writer saves only the values recalculation gives them.
   */
  private def isXlsb(outputPath: Path): Boolean =
    outputPath.getFileName.toString.toLowerCase(java.util.Locale.ROOT).endsWith(".xlsb")

  private def refuseXlsbArrayEdit(
    sheetBefore: SheetName => Option[Sheet],
    outputPath: Path,
    targets: Map[SheetName, Set[ARef]]
  ): IO[Unit] =
    val xlsb = isXlsb(outputPath)
    // One scan per edited sheet, and only for an .xlsb output.
    def arrays(sheet: SheetName): Vector[(ARef, CellRange)] =
      sheetBefore(sheet).fold(Vector.empty)(
        _.cells.iterator
          .map(c => c.ref -> c.value)
          .collect {
            case (
                  at,
                  CellValue.Formula(_, _, FormulaKind.ArrayFormula(range, _, _, ArrayMode.Legacy))
                ) =>
              at -> range
          }
          .toVector
      )
    val hit = xlsb && targets.exists { (sheet, refs) =>
      val ranges = if refs.isEmpty then Vector.empty else arrays(sheet)
      ranges.nonEmpty && refs.exists(ref =>
        ranges.exists((anchor, range) => anchor != ref && range.contains(ref))
      )
    }
    if hit then
      IO.raiseError(
        XLException(
          XLError.UnsupportedCapability(
            "edit XLSB formula group",
            "shared, array or data-table range",
            "replace the formula group as a unit"
          )
        )
      )
    else IO.unit

  /**
   * #1001: the write tail of a verb that changes only styles or column properties: the CELL
   * formulas reading what it changed ([[MetadataChanges]]) are recalculated with their dependents,
   * as `batch` does, so the file's cached values agree with what `--eval` computes. Returns the
   * summary line of that refresh (with its newline) to `message`, empty when no formula reads the
   * change.
   */
  private def writeAfterMetadataEdit(
    before: Workbook,
    edited: Workbook,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean,
    policy: WritePolicy,
    warn: Warning => IO[Unit]
  )(message: String => String): IO[String] =
    refreshDependents(
      before,
      edited,
      MetadataChanges.readers(before, edited).nonEmpty,
      outputPath,
      policy
    ).flatMap { (written, result, line) =>
      writeWorkbook(written, outputPath, config, stream).flatMap { _ =>
        // `--strict` gates on what the refresh left, as every other recalculating write does
        strictGate(policy, message(line.fold("")(_ + "\n")), result, Vector.empty, warn)
      }
    }

  /**
   * GH-462 / #659 review: the write tail of `name add` and `name rm`, the same as the batch
   * `define-name` / `remove-name` tail — when the edit changed the defined-name table, its readers
   * (through aliases, named ranges, local shadows and cross-sheet references) are recalculated and
   * the summary carries the same `Recalculated N formula(s)` line the batch op prints; under
   * `--no-recalc` every cache is kept and the note says so; `--strict` gates on the same reasons.
   * `message` is the verb's own first line.
   */
  def writeAfterNameEdit(
    before: Workbook,
    edited: Workbook,
    message: String,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean,
    policy: WritePolicy,
    warn: Warning => IO[Unit]
  ): IO[String] =
    refreshDependents(before, edited, changesNames(before, edited), outputPath, policy).flatMap {
      (finalWb, recalcOpt, refreshLine) =>
        writeWorkbook(finalWb, outputPath, config, stream).flatMap { _ =>
          val recalcLine = refreshLine.fold("")(line => s"$line\n")
          val rendered = s"$message\n$recalcLine${Format.saveSuffix(outputPath, stream)}"
          strictGate(policy, rendered, recalcOpt, Vector.empty, warn)
        }
    }

  /**
   * GH-935: the write tail of an edit that may change cells on several sheets at once — a merge
   * whose cut rewrites formulas on other sheets and in names: every cell whose value or formula
   * text changed, on any sheet, seeds the dependent refresh (the batch's scoped refresh), so a
   * reader rewritten to `#REF!` elsewhere is recalculated too. `--no-recalc` keeps every cache.
   */
  def writeAfterContentEdit(
    before: Workbook,
    edited: Workbook,
    message: String,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean,
    policy: WritePolicy,
    warn: Warning => IO[Unit]
  ): IO[String] =
    refreshDependents(before, edited, mutating = true, outputPath, policy).flatMap {
      (finalWb, recalcOpt, refreshLine) =>
        writeWorkbook(finalWb, outputPath, config, stream).flatMap { _ =>
          val recalcLine = refreshLine.fold("")(line => s"$line\n")
          val rendered = s"$message\n$recalcLine${Format.saveSuffix(outputPath, stream)}"
          strictGate(policy, rendered, recalcOpt, Vector.empty, warn)
        }
    }

  /**
   * GH-496: the `--strict` gate. The verb has already written its output path — in the CLI always a
   * staging file; this only decides the outcome, and the runner publishes the staged file only on
   * exit 0 (#677).
   *
   * Advisory by default (the summary is returned as-is, exit 0). Under `--strict` a recalculation
   * that reported formula errors, left a cyclic component unconverged (exhausted its budget or
   * stalled, GH-537), or produced data-table seed warnings raises [[StrictFailure]] — the runner
   * prints the same summary plus the reason and exits 1. The iterative reason is
   * `RecalcResult.unconvergedVerdict`, the very text the summary's WARNING carries, so the two
   * lines never disagree. Excel error VALUES (#DIV/0!, #N/A) are data conditions, not failures, and
   * never gate.
   */
  private def strictGate(
    policy: WritePolicy,
    summary: String,
    recalc: Option[RecalcResult],
    warnings: Vector[SeedTableWarning],
    warn: Warning => IO[Unit],
    offGrid: Vector[OffGridHit] = Vector.empty,
    extraWarnings: Vector[Warning] = Vector.empty
  ): IO[String] =
    val recalcReasons = recalc.toList.flatMap { r =>
      List(
        Option.when(r.errors.nonEmpty)(s"${r.errors.size} formula evaluation error(s)"),
        r.unconvergedVerdict.map(verdict => s"iterative calculation $verdict")
      ).flatten
    }
    // GH-628: a #REF! written for a reference dragged off the grid is a successful evaluation of
    // an error VALUE, so no recalculation error reports it — the shifter's report does
    val reasons = recalcReasons ++
      Option.when(warnings.nonEmpty)(s"${warnings.size} data-table seeding warning(s)").toList ++
      OffGridHit.strictReason(offGrid).toList
    // GH-714: informational advisories (IMPLICIT_INTERSECTION) are emitted on both paths and are
    // never a reason — `--strict` does not gate on them
    if policy.strict && reasons.nonEmpty then
      extraWarnings.traverse_(warn) *>
        IO.raiseError(
          new StrictFailure(
            s"$summary\nSTRICT FAILURE (--strict): ${reasons.mkString("; ")}",
            recalc.toList.toVector.map(r => "recalc" -> WriteReport.recalculation(r).json)
          )
        )
    else
      // Advisory: the summary names the failing cells; the warning is the machine-readable flag
      // (`RECALC_ERRORS` on stderr, or in `warnings[]` under --json) that some formulas were left
      // uncached; `OFF_GRID_REF` lists the cells a drag wrote #REF! into
      val advisory = recalc.filter(_.errors.nonEmpty).map { r =>
        val count = r.errors.size
        Warning(
          WarningCode.RECALC_ERRORS,
          s"$count formula${if count == 1 then "" else "s"} could not be evaluated and " +
            "left uncached (see the recalculation summary; --strict makes this exit 1)"
        )
      }
      // #950: a cycle that ran out of rounds (or stalled) is one NOT_CONVERGED warning on every
      // verb that recalculates — put, putf, batch and the rest as well as recalc (#933) — in the
      // words `view --eval` uses (#917); under --strict it is the gate's reason above instead
      val convergence = recalc.flatMap(r => notConvergedWarning(r.unconverged))
      (convergence.toList ++ OffGridHit.warning(offGrid).toList ++ advisory ++ extraWarnings)
        .traverse_(warn)
        .as(summary)

  /**
   * One-line recalculation summary: formula count plus the first few failing refs (GH-352). Formula
   * errors are data conditions — they are reported, never thrown. GH-344: formulas that COMPUTE an
   * Excel error value (#DIV/0!, ...) evaluate cleanly and cache; their count appears as a
   * parenthetical (only when > 0), separate from could-not-evaluate host failures. GH-454/GH-537:
   * the iterative verdict (converged / exhausted / stalled) rides along.
   *
   * This IS `RecalcResult.summary` (ADR-017 §2.8 promises scripts and the CLI report the same
   * line); the text lives in xl-evaluator so the two can never drift.
   */
  private def formatRecalcSummary(result: RecalcResult): String = result.summary

  /**
   * Apply multiple operations atomically (JSON from stdin or file).
   *
   * Ends with one recalculation when an op mutates cell content or defined names, so batch putf
   * carries cached values (`<v>`) exactly like single-op putf. Formula errors do not abort the
   * write: the workbook is written regardless and errors surface in the summary.
   *
   * GH-468: that recalculation is scoped to the edit's dirty dependency cone — a cached value no op
   * can have invalidated is never rewritten, so a book whose caches come from another engine
   * survives an unrelated batch edit intact. `--no-recalc` skips it entirely. GH-481: it honors the
   * file's declared `calcPr`, so an iterate-declared circular book fixpoints instead of reporting
   * circular errors (and the convergence line appears in the batch summary).
   *
   * @param stream
   *   If true, uses the SAX/StAX workbook writer
   * @param stdin
   *   Where `source == "-"` reads from (the CLI passes its `CliIO.stdin`)
   * @param warn
   *   The run's warning sink (ADR-017 §2.3): the parse warnings — unknown properties, dropped
   *   format hints — go through it, so text mode prints `Warning[CODE]: …` on stderr and `--json`
   *   carries them in the envelope's `warnings[]`. The default prints to the system stderr.
   */
  def batch(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    source: String,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    policy: WritePolicy = WritePolicy.default,
    stdin: IO[String] = CliIO.system.stdin,
    warn: Warning => IO[Unit] = Diagnostics.warn(_, CliIO.system),
    announceSheet: IO[Unit] = IO.unit
  ): IO[String] =
    BatchParser.readBatchInput(source, stdin).flatMap { input =>
      BatchParser.parseBatchOperations(input).flatMap { result =>
        // #952: SHEET_AUTOSELECTED only when some op lands on the default sheet
        val announced = announceSheet.whenA(BatchParser.usesDefaultSheet(result.scoped))
        // GH-714: one reading for the whole batch — an `"array": true` spill of a volatile
        // formula, the dependent refresh and the IMPLICIT_INTERSECTION check see one instant
        (announced *> result.warnings.traverse_(warn) *> commandClock).flatMap { clock =>
          BatchParser
            .applyScopedReporting(wb, sheetOpt, result.scoped, !policy.noRecalc, clock = clock)
            .flatMap { (updatedWb, offGrid, kept) =>
              val nameEdit = result.ops.exists {
                case _: BatchParser.BatchOp.DefineName | _: BatchParser.BatchOp.RemoveName => true
                case _ => false
              } && changesNames(wb, updatedWb)
              // GH-935 review 3: a batch that removed a merge (a styles clear) can unblock a dynamic
              // array the merge truncated; the refresh re-spills it
              // #1145: each sheet is compared with its old self, through the batch's renames
              val origins = sheetOrigins(result.scoped.map(_.op))
              val oldOf = oldSelf(wb, updatedWb, origins)
              val unmerged = updatedWb.sheets.zipWithIndex.exists { (after, index) =>
                oldOf(after, index)
                  .exists(before => !before.mergedRanges.subsetOf(after.mergedRanges))
              }
              // #1001: a style or width op changes no value, yet CELL formulas may read it
              val mutating =
                result.scoped.map(_.op).exists(isCellMutating) || nameEdit || unmerged ||
                  MetadataChanges.readers(wb, updatedWb).nonEmpty
              refreshDependents(wb, updatedWb, mutating, outputPath, policy, clock, origins)
                .flatMap { (refreshedWb, recalcOpt, refreshLine) =>
                  // GH-869: widen the never-sized columns a put/putf number would overflow
                  val written0 = BatchParser
                    .putTargets(refreshedWb, sheetOpt, result.scoped)
                    .flatMap((name, r) => r.cells.map(name -> _))
                  val (widenedWb, widened) = ColumnAutoFit.widenForWrites(refreshedWb, written0)
                  // #1001: a CELL("width") reading a widened column was cached before the widening
                  val widening: IO[(Workbook, Option[RecalcResult])] =
                    if widened.nonEmpty && !policy.noRecalc then
                      refreshMetadataReaders(refreshedWb, widenedWb, outputPath, clock)
                    else IO.pure((widenedWb, None))
                  widening.flatMap { (finalWb, second) =>
                    val widenedLine = ColumnAutoFit.widenedNote(widened)
                    // the widening's own refresh gates `--strict` too, when it left errors
                    val gated = second.filter(_.errors.nonEmpty).orElse(recalcOpt)
                    writeWorkbook(finalWb, outputPath, config, stream).flatMap { written =>
                      val ops = result.ops
                      val summary = BatchParser.formatScopedSummary(result.scoped)
                      val recalcLine = refreshLine.fold("")(line => s"$line\n")
                      val rendered =
                        s"Applied ${ops.size} operations:\n$summary$widenedLine\n$recalcLine${Format.saveSuffix(outputPath, stream)}"
                      // GH-714: the batch's plain putf cells, checked once on the final workbook;
                      // the written areas are expanded lazily, only as far as the check's budget
                      advisoriesAfterWrite(outputPath) {
                        val areas = BatchParser.putfTargets(finalWb, sheetOpt, result.scoped)
                        val targets =
                          areas.view.flatMap((name, r) => r.cellsRowMajor.map(name -> _))
                        val known =
                          BatchParser.putfKnownCandidates(finalWb, sheetOpt, result.scoped)
                        intersectionAdvisory(targets, known, clock)(finalWb)
                      }.map(
                        _ ++ spillsKeptWarning(kept).toList.toVector ++ downgradeWarning(written)
                      ).flatMap { extra =>
                        strictGate(policy, rendered, gated, Vector.empty, warn, offGrid, extra)
                      }
                    }
                  }
                }
            }
        }
      }
    }

  /**
   * Recalculate every formula in the workbook and cache the results (GH-352).
   *
   * Formula errors (circular references, bad refs) are data conditions, not tool failures: failing
   * cells are left uncached — exactly as Excel leaves them — the workbook is still written, and the
   * errors are reported in the summary. Callers exit 0 unless `--strict` is set (GH-496), which
   * promotes errors, non-convergence and seed warnings to exit 1 — the staged file is written
   * either way; the runner withholds it on a gate failure (#677).
   *
   * @param stream
   *   If true, uses the SAX/StAX workbook writer
   * @param seedTables
   *   GH-442: also replay every data table's what-if substitution and refresh its interior caches.
   *   Off by default — a data-table record's cache is its only truthful value and xl never
   *   evaluates `TABLE(...)` implicitly (GH-353/GH-430). Seeding runs AFTER the recalculation so
   *   each table substitutes into freshly computed precedents; formulas that READ a seeded interior
   *   are not re-evaluated in the same pass.
   *
   * GH-453: the CLI honors the FILE's declared calculation settings, like Excel opening the book —
   * `<calcPr iterate="1"/>` turns on bounded iterative evaluation of declared cycles (the
   * library-level `recalculate()` default stays opt-in). Tables that depend on a cycle seed
   * per-axis fixpoints; without the declaration they are left unseeded with a WARNING line in the
   * summary (exit stays 0 — warnings are data conditions, not tool failures).
   */
  def recalc(
    wb: Workbook,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    seedTables: Boolean = false,
    policy: WritePolicy = WritePolicy.default,
    parallel: Option[Int] = None,
    warn: Warning => IO[Unit] = _ => IO.unit
  ): IO[String] =
    recalcReport(wb, outputPath, config, stream, seedTables, policy, parallel, warn).map(_._1)

  /**
   * [[recalc]] with the typed facts its `--json` payload adds after `{text, saved, written}`:
   * `unconvergedCycles` (#933), each iterative cycle that exhausted its rounds or stalled as
   * `{cells, verdict, rounds, maxChange, stalled}` (raised as one `NOT_CONVERGED` warning too,
   * unless `--strict` makes it the gate's reason), `errorValuedCycles` (#678), each converged cycle
   * that settled on an Excel error, as its member refs, and `errorCells` (#692), the first
   * `RecalcResult.MaxNamedErrorCells` (10) error-valued cells (the text names the first
   * `MaxSummaryErrorCells`, 3) — `{ref, error, reason}`, `reason` null when the evaluator gave none
   * — both always present, `[]` when there is none. A `--strict` failure carries the same facts.
   */
  def recalcReport(
    wb: Workbook,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean,
    seedTables: Boolean,
    policy: WritePolicy,
    parallel: Option[Int],
    warn: Warning => IO[Unit]
  ): IO[(String, Vector[(String, ujson.Value)])] =
    // Keep the expensive pure recalculation inside the returned IO. In particular, constructing an
    // IO value must not print the iterative fallback advisory or start consuming CPU. Under the
    // memory guard (GH-636): a heap the whole-book recalculation exhausts is RESOURCE_LIMIT.
    MemoryGuard
      .blocking(outputPath, "recalc")(
        // GH-935 review 3: a dynamic array a merge truncated spills again once nothing blocks it
        recalcHonoringCalcPr(
          DynamicArrayAuthoring.respillTruncated(wb, Clock.system)._1,
          parallel,
          seedTables = seedTables
        )
      )
      .flatMap { run =>
        val result = run.result
        val prepared: IO[(Workbook, Vector[SeedTableWarning])] =
          IO.pure(run.tables.fold((result.workbook, Vector.empty))(t => (t.workbook, t.warnings)))
        prepared.flatMap { case (workbook, warnings) =>
          writeWorkbook(workbook, outputPath, config, stream).flatMap { _ =>
            val tableNote = if seedTables then "\nData table cache evaluation completed" else ""
            val advisory = run.advisory.fold("")(note => s"\n$note")
            val warningLines = warnings.map(w => s"\n${renderSeedWarning(w)}").mkString
            val rendered =
              s"${formatRecalcSummary(result)}$tableNote$advisory$warningLines\n${Format.saveSuffix(outputPath, stream)}"
            val facts = recalcFacts(result)
            // #962: informational on both paths — never a --strict reason. #933: the gate raises
            // the NOT_CONVERGED warning (or, under --strict, makes it its reason)
            val addins =
              addinCacheWarning(SheetEvaluator.addinCachedCells(workbook)).traverse_(warn)
            addins *> strictGate(policy, rendered, Some(result), warnings, warn)
              .adaptError { case strict: StrictFailure =>
                new StrictFailure(strict.summary, strict.facts ++ facts)
              }
              .map(_ -> facts)
          }
        }
      }

  /**
   * #933: the `NOT_CONVERGED` warning of a recalculation whose iterative cycles did not all
   * converge, located at the first such cycle's first member; `None` when every cycle converged.
   */
  private def notConvergedWarning(unconverged: Vector[SccReport]): Option[Warning] =
    Convergence.message(unconverged).map { message =>
      val location = unconverged.headOption
        .flatMap(_.members.headOption)
        .map((sheet, ref) => Location(None, Some(sheet.value), Some(ref.toA1), None))
      Warning(WarningCode.NOT_CONVERGED, message, location)
    }

  /**
   * #962: the `ADDIN_CACHE_KEPT` warning naming the add-in formulas a recalculation kept at their
   * saved values (the first [[MaxAddinCellsNamed]], then a count of the rest), located at the
   * first; `None` when there is none.
   */
  private[cli] def addinCacheWarning(
    cells: Vector[DependencyGraph.QualifiedRef]
  ): Option[Warning] =
    cells.headOption.map { first =>
      val count = cells.size
      val named = cells.take(MaxAddinCellsNamed).mkString(", ")
      val more =
        if count > MaxAddinCellsNamed then s" and ${count - MaxAddinCellsNamed} more" else ""
      Warning(
        WarningCode.ADDIN_CACHE_KEPT,
        s"$count formula${
            if count == 1 then "" else "s"
          } calling a function xl cannot run (an add-in or an unknown function) " +
          s"kept ${
              if count == 1 then "its" else "their"
            } saved value${if count == 1 then "" else "s"}" +
          s" (xl cannot run that function; cells that read ${
              if count == 1 then "it" else "them"
            } " +
          s"recalculated from ${if count == 1 then "that value" else "those values"}): $named$more",
        Some(Location(None, Some(first.sheet.value), Some(first.ref.toA1), None))
      )
    }

  /** #962: how many add-in cells the `ADDIN_CACHE_KEPT` warning names before counting the rest. */
  private val MaxAddinCellsNamed = 10

  private def recalcFacts(result: RecalcResult): Vector[(String, ujson.Value)] =
    Vector(
      // #933: every cycle that exhausted its rounds or stalled, as `audit --json` lists them
      "unconvergedCycles" -> Convergence.json(result.unconverged),
      "errorValuedCycles" -> ujson.Arr.from(result.errorValuedCycles.map { scc =>
        ujson.Arr.from(
          scc.members.map((sheet, ref) =>
            ujson.Str(DependencyGraph.QualifiedRef(sheet, ref).toString)
          )
        )
      }),
      "errorCells" -> ujson.Arr.from(result.errorCells.map { cell =>
        ujson.Obj(
          "ref" -> ujson.Str(DependencyGraph.QualifiedRef(cell.sheet, cell.ref).toString),
          "error" -> ujson.Str(cell.error.toExcel),
          "reason" -> cell.reason.fold[ujson.Value](ujson.Null)(ujson.Str(_))
        )
      })
    )

  /** GH-453: one summary line per seeding warning (reported, never thrown — exit stays 0). */
  private def renderSeedWarning(warning: SeedTableWarning): String = warning match
    case SeedTableWarning.CircularNotIterated(sheet, ref, cycle) =>
      s"WARNING: data table ${ref.toA1} on '${sheet.value}' depends on a circular reference " +
        s"(${cycle.mkString(", ")}) but iterative calculation is not declared " +
        "(<calcPr iterate=\"1\"/>) — left unseeded"
    case SeedTableWarning.NotConverged(sheet, ref, combinations, maxIter) =>
      s"WARNING: data table ${ref.toA1} on '${sheet.value}': $combinations axis combination(s) " +
        s"did not converge within $maxIter round(s); last-round values seeded"
    case SeedTableWarning.Skipped(sheet, ref, cells, reason) =>
      s"WARNING: data table ${ref.toA1} on '${sheet.value}': $cells interior cell(s) left " +
        s"unseeded — $reason"
    case SeedTableWarning.ConeUnresolved(sheet, ref, cells, refs) =>
      s"WARNING: data table ${ref.toA1} on '${sheet.value}': seeded, but $cells precedent cell(s) " +
        s"in the what-if cone could not be re-derived (${refs.mkString(", ")}) — the grid may not " +
        "reflect the substitution"
    case SeedTableWarning.ErrorGuardFired(sheet, ref, cells, guard) =>
      s"WARNING: data table ${ref.toA1} on '${sheet.value}': $cells interior cell(s) seeded the " +
        s"ERROR ARM of the source formula's guard ($guard) — verify the grid is not a fallback"

  /**
   * Fill cells with source value/formula (Excel Ctrl+D/Ctrl+R).
   *
   * Fill direction controls how source cells map to target cells:
   *   - Down: Source row is repeated down (A1 → A1:A10, or A1:E1 → A1:E10)
   *   - Right: Source column is repeated right (A1 → A1:J1, or A1:A5 → A1:J5)
   *
   * Formulas are shifted relative to the source position using Excel's anchor rules.
   *
   * @param stream
   *   If true, uses the SAX/StAX workbook writer
   */
  def fill(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    sourceStr: String,
    targetStr: String,
    direction: FillDirection,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    policy: WritePolicy = WritePolicy.default,
    warn: Warning => IO[Unit] = _ => IO.unit
  ): IO[String] =
    for
      // Resolve source and target
      sourceResolved <- SheetResolver.resolveRef(wb, sheetOpt, sourceStr, "fill")
      targetResolved <- SheetResolver.resolveRef(wb, sheetOpt, targetStr, "fill")
      (targetSheet, _) = targetResolved

      // Convert source to range (single cell becomes 1x1 range)
      sourceRange = sourceResolved._2 match
        case Left(ref) => CellRange(ref, ref)
        case Right(range) => range

      // Target must be a range
      targetRange <- targetResolved._2 match
        case Right(range) => IO.pure(range)
        case Left(ref) =>
          IO.raiseError(
            invalidRef(s"Fill target must be a range, not a single cell: ${ref.toA1}")
          )

      // The fill semantics live in Sheet.fill (ADR-017 §2.12, W2.1); the direction rule's refusal
      // keeps its INVALID_REFERENCE code and text
      // GH-628: the fill reports every target cell a displacement wrote #REF! into
      (filled, offGrid) <- IO.fromEither(
        targetSheet
          .fillReporting(sourceRange, targetRange, fillDir(direction))(using EvalFormulaSupport)
          .left
          .map {
            case XLError.InvalidReference(reason) => invalidRef(reason)
            case other => domain(other)
          }
      )
      // GH-714: the fill onto the target's dynamic arrays, by the put/putf rule — checked on the
      // sheet before the fill, released after it (the fill reads what a release would clear)
      written <- IO.fromEither(
        SheetEdits
          .fillTargets(targetSheet, sourceRange, targetRange, fillDir(direction))
          .left
          .map(domain)
      )
      released <- releaseSpills(wb, targetSheet, written)
      release = released._3 -- written
      filledSheet = DynamicArrayAuthoring.clearValues(filled, release)
      // A --no-recalc write leaves every other cache alone but still caches what it wrote
      updatedSheet =
        if policy.noRecalc then cacheFilledFormulas(filledSheet, wb, targetRange) else filledSheet
      modifiedRefs = targetRange.cells.toSet ++ release
      dirLabel = if direction == FillDirection.Right then "right" else "down"
      overlap = filledSpillsWarning(sourceResolved._1, sourceRange, targetRange, direction)
      result <- writeAfterRefresh(
        wb.put(updatedSheet),
        targetSheet.name,
        modifiedRefs,
        s"Filled ${targetRange.toA1} from ${sourceRange.toA1} ($dirLabel)",
        outputPath,
        config,
        stream,
        policy,
        warn,
        OffGridHit.of(targetSheet.name, offGrid),
        advisories = _ => overlap.toList.toVector,
        original = wb
      )
    yield result

  /**
   * GH-714: `FILLED_SPILLS_OVERLAP` when the fill source holds a dynamic-array anchor whose last
   * spill (its cached extent) runs more than one cell along the fill direction and the target
   * places two or more copies along it: each copy is an anchor one cell from the next, so in Excel
   * their spills block each other. The first such anchor is named; None when there is none.
   */
  private[cli] def filledSpillsWarning(
    sheet: Sheet,
    source: CellRange,
    target: CellRange,
    direction: FillDirection
  ): Option[Warning] =
    val down = direction == FillDirection.Down
    def along(r: CellRange): Int = if down then r.height else r.width
    Option
      .when(along(target) >= 2)(
        source.cellsRowMajor
          .flatMap { at =>
            sheet.cells.get(at).map(_.value) match
              case Some(CellValue.Formula(text, _, arr: FormulaKind.ArrayFormula))
                  if arr.isDynamicArray && arr.ref.start == at && along(arr.ref) > 1 =>
                Some((at, text, arr.ref))
              case _ => None
          }
          .nextOption()
      )
      .flatten
      .map { (at, text, extent) =>
        val unit = if down then "rows" else "columns"
        Warning(
          WarningCode.FILLED_SPILLS_OVERLAP,
          s"${sheet.name.value}!${at.toA1}: the dynamic array =$text last spilled ${extent.toA1} " +
            s"(${along(extent)} $unit); filled ${if down then "down" else "right"} over " +
            s"${target.toA1}, each copy is its own anchor one cell from the next, so in Excel " +
            "their spills overlap and every copy but the last shows #SPILL! (xl writes each " +
            "copy's top-left value and does not re-spill, #737)"
        )
      }

  /** The CLI's fill direction as the algebra's. */
  private def fillDir(direction: FillDirection): Edit.FillDir = direction match
    case FillDirection.Down => Edit.FillDir.Down
    case FillDirection.Right => Edit.FillDir.Right

  /**
   * `--no-recalc` (GH-468) leaves every cache in the book as it was but still caches the formulas
   * the fill wrote: each uncached plain or array formula in the target is evaluated in row-major
   * order against the filled sheet, so a filled cell sees the filled cells before it. A cell
   * evaluates at its position and by its record kind, so a filled single-cell array formula caches
   * the array value and stays an array formula.
   */
  private def cacheFilledFormulas(filled: Sheet, wb: Workbook, target: CellRange): Sheet =
    target.cellsRowMajor.foldLeft(filled) { (s, ref) =>
      s.cells.get(ref).map(_.value) match
        case Some(
              formula @ CellValue.Formula(
                _,
                None,
                _: (FormulaKind.Normal | FormulaKind.ArrayFormula)
              )
            ) =>
          val cached = SheetEvaluator.evaluateCell(s)(ref, workbook = Some(wb.put(s))).toOption
          s.put(ref, formula.copy(cachedValue = cached))
        case _ => s
    }

  /**
   * Sort rows in a range by specified column(s).
   *
   * Sorts rows in-place while preserving:
   *   - Cell styles (styles move with their rows)
   *   - Comments (move with cells)
   *   - Formulas (relative references adjusted to match new row position)
   *
   * Note: Only cells within the specified range columns are moved. Cells outside the range (e.g.,
   * column C when sorting A:B) are not affected. This matches Excel's behavior for range-based
   * sorting.
   *
   * @param sortKeys
   *   Sort criteria (column, direction, mode) - at least one required
   * @param hasHeader
   *   If true, first row is excluded from sort
   * @param stream
   *   If true, uses the SAX/StAX workbook writer
   */
  def sort(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    rangeStr: String,
    sortKeys: List[SortKey],
    hasHeader: Boolean,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false
  ): IO[String] =
    for
      resolved <- SheetResolver.resolveRef(wb, sheetOpt, rangeStr, "sort")
      (targetSheet, refOrRange) = resolved

      // Sort requires a range, not single cell
      range <- refOrRange match
        case Right(r) => IO.pure(r)
        case Left(ref) =>
          IO.raiseError(invalidRef(s"sort requires a range, not single cell: ${ref.toA1}"))

      keys <- sortKeySpecs(range, sortKeys)
      // The sort semantics live in Sheet.sort (ADR-017 §2.12, W2.1)
      sortedSheet <- IO.fromEither(
        targetSheet.sort(range, keys, hasHeader)(using EvalFormulaSupport).left.map {
          case XLError.InvalidReference(reason) => invalidRef(reason)
          case other => domain(other)
        }
      )
      updatedWb = wb.put(sortedSheet)
      _ <- writeWorkbook(updatedWb, outputPath, config, stream)

      // Build result message
      keyDesc = sortKeys
        .map(k =>
          s"${k.column} ${if k.direction == SortDirection.Descending then "desc" else "asc"}"
        )
        .mkString(", ")
      headerNote = if hasHeader then " (header row preserved)" else ""
    yield s"Sorted ${range.toA1} by $keyDesc$headerNote\n${Format.saveSuffix(outputPath, stream)}"

  /**
   * Freeze panes at the given cell reference.
   *
   * Rows above and columns to the left of the reference are locked in place when scrolling.
   *
   * @param stream
   *   If true, uses the SAX/StAX workbook writer
   */
  def freeze(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    refStr: String,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false
  ): IO[String] =
    for
      resolved <- SheetResolver.resolveRef(wb, sheetOpt, refStr, "freeze")
      (sheet, refOrRange) = resolved
      ref <- refOrRange match
        case Left(r) => IO.pure(r)
        case Right(range) =>
          IO.raiseError(
            invalidRef(s"freeze expects a single cell reference, got range: ${range.toA1}")
          )
      updatedSheet = sheet.freezeAt(ref)
      updatedWb = wb.put(updatedSheet)
      _ <- writeWorkbook(updatedWb, outputPath, config, stream)
    yield s"Froze panes at ${ref.toA1} on sheet '${sheet.name.value}'\n${Format.saveSuffix(outputPath, stream)}"

  /**
   * Remove freeze panes from the sheet.
   *
   * @param stream
   *   If true, uses the SAX/StAX workbook writer
   */
  def unfreeze(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false
  ): IO[String] =
    for
      sheet <- SheetResolver.requireSheet(wb, sheetOpt, "unfreeze")
      updatedSheet = sheet.unfreeze
      updatedWb = wb.put(updatedSheet)
      _ <- writeWorkbook(updatedWb, outputPath, config, stream)
    yield s"Removed freeze panes from sheet '${sheet.name.value}'\n${Format.saveSuffix(outputPath, stream)}"

  // ===== Sheet appearance & print setup (GH-358) =====

  /**
   * Shared shape of the appearance (GH-358) and grouping (GH-421) handlers: requireSheet → pure
   * applier → write.
   */
  private def applySheetUpdate(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    context: String,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean,
    policy: WritePolicy = WritePolicy.default,
    warn: Warning => IO[Unit] = _ => IO.unit
  )(f: Sheet => XLResult[Sheet])(message: Sheet => String): IO[String] =
    for
      sheet <- SheetResolver.requireSheet(wb, sheetOpt, context)
      // GH-617: the applier's own typed error (INVALID_ARGUMENT for a value or flag the grammar
      // refuses) reaches the envelope as is — never re-wrapped as OTHER
      updatedSheet <- IO.fromEither(f(sheet).left.map(domain))
      // #1001: a collapsed group hides columns, which CELL("width") reads
      result <- writeAfterMetadataEdit(
        wb,
        wb.put(updatedSheet),
        outputPath,
        config,
        stream,
        policy,
        warn
      )(refresh => s"${message(sheet)}\n$refresh${Format.saveSuffix(outputPath, stream)}")
    yield result

  /**
   * Set sheet view options: gridline visibility, zoom scale (10-400), tab selection. Unspecified
   * options preserve the sheet's current view settings.
   */
  def sheetView(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    gridlines: Option[Boolean],
    zoom: Option[Int],
    tabSelected: Option[Boolean],
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false
  ): IO[String] =
    applySheetUpdate(wb, sheetOpt, "sheet-view", outputPath, config, stream)(
      AppearanceOps.applySheetView(_, gridlines, zoom, tabSelected)
    ) { sheet =>
      val desc = AppearanceOps.describe(
        "gridlines" -> gridlines.map(g => if g then "on" else "off"),
        "zoom" -> zoom.map(_.toString),
        "tab-selected" -> tabSelected.map(t => if t then "on" else "off")
      )
      s"Set sheet view on '${sheet.name.value}': $desc"
    }

  /**
   * Set or clear the sheet tab color (GH-358). `--clear` removes the modeled color only — a
   * tabColor preserved from the source XML survives (preserve-if-None write semantics).
   */
  def tabColor(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    colorStr: Option[String],
    clear: Boolean,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false
  ): IO[String] =
    applySheetUpdate(wb, sheetOpt, "tab-color", outputPath, config, stream)(
      AppearanceOps.applyTabColor(_, colorStr, clear)
    ) { sheet =>
      colorStr match
        case Some(c) => s"Set tab color on '${sheet.name.value}': $c"
        case None =>
          s"Cleared tab color on '${sheet.name.value}' " +
            "(a color preserved from the source file is not stripped)"
    }

  /**
   * Set or clear the sheet-level autoFilter (GH-432). A range authors `<autoFilter ref="...">`
   * through the GH-429 tri-state overlay; `--clear` actively strips the element on write — even one
   * preserved from the source XML (removal must not resurrect a stale filter).
   */
  def autoFilter(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    rangeStr: Option[String],
    clear: Boolean,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false
  ): IO[String] =
    for
      resolved <- rangeStr match
        case Some(str) =>
          SheetResolver.resolveRef(wb, sheetOpt, str, "autofilter").map {
            case (sheet, Right(range)) => (sheet, Some(range))
            case (sheet, Left(ref)) => (sheet, Some(CellRange(ref, ref)))
          }
        case None =>
          SheetResolver.requireSheet(wb, sheetOpt, "autofilter").map(s => (s, None))
      (sheet, rangeOpt) = resolved
      updatedSheet <- IO.fromEither(
        AppearanceOps.applyAutoFilter(sheet, rangeOpt, clear).left.map(domain)
      )
      placed = wb.put(updatedSheet)
      updated = rangeOpt.fold(placed)(AppearanceOps.syncFilterDatabase(placed, sheet.name, _))
      _ <- writeWorkbook(updated, outputPath, config, stream)
      message = rangeOpt match
        case Some(r) => s"Set autoFilter on '${sheet.name.value}' to ${r.toA1}"
        case None => s"Removed autoFilter from sheet '${sheet.name.value}'"
    yield s"$message\n${Format.saveSuffix(outputPath, stream)}"

  /**
   * Set print page setup: orientation, scale, fit-to-width/height, and the tri-state fitToPage
   * flag. Unspecified options preserve the sheet's current page setup.
   */
  def pageSetup(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    orientation: Option[String],
    scale: Option[Int],
    fitToWidth: Option[Int],
    fitToHeight: Option[Int],
    fitToPage: Option[Boolean],
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false
  ): IO[String] =
    applySheetUpdate(wb, sheetOpt, "page-setup", outputPath, config, stream)(
      AppearanceOps.applyPageSetup(_, orientation, scale, fitToWidth, fitToHeight, fitToPage)
    ) { sheet =>
      val desc = AppearanceOps.describe(
        "orientation" -> orientation,
        "scale" -> scale.map(_.toString),
        "fit-to-width" -> fitToWidth.map(_.toString),
        "fit-to-height" -> fitToHeight.map(_.toString),
        "fit-to-page" -> fitToPage.map(f => if f then "on" else "off")
      )
      s"Set page setup on '${sheet.name.value}': $desc"
    }

  /**
   * Set print header/footer text (Excel codes: &L/&C/&R sections, &P page, &N total, &D date, &F
   * file, &A sheet). Even/first text auto-sets the corresponding different-* flag.
   */
  def headerFooter(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    oddHeader: Option[String],
    oddFooter: Option[String],
    evenHeader: Option[String],
    evenFooter: Option[String],
    firstHeader: Option[String],
    firstFooter: Option[String],
    differentOddEven: Boolean,
    differentFirst: Boolean,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false
  ): IO[String] =
    applySheetUpdate(wb, sheetOpt, "header-footer", outputPath, config, stream)(
      AppearanceOps.applyHeaderFooter(
        _,
        oddHeader,
        oddFooter,
        evenHeader,
        evenFooter,
        firstHeader,
        firstFooter,
        differentOddEven,
        differentFirst
      )
    ) { sheet =>
      val desc = AppearanceOps.describe(
        "odd-header" -> oddHeader,
        "odd-footer" -> oddFooter,
        "even-header" -> evenHeader,
        "even-footer" -> evenFooter,
        "first-header" -> firstHeader,
        "first-footer" -> firstFooter
      )
      s"Set header/footer on '${sheet.name.value}': $desc"
    }

  // ===== Conditional formatting (GH-324) =====

  /**
   * Add one conditional-formatting rule to a range. The rule string is the `cf add` colon DSL (see
   * [[CfRuleParser]]); the dxf comes from the formatting flags. Priorities are stamped by
   * `Sheet.conditionalFormat` (auto-priority, append order) — never by the CLI.
   */
  def cfAdd(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    rangeStr: String,
    ruleStr: String,
    bold: Boolean,
    italic: Boolean,
    underline: Boolean,
    strike: Boolean,
    bg: Option[String],
    fg: Option[String],
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false
  ): IO[String] =
    for
      resolved <- SheetResolver.resolveRef(wb, sheetOpt, rangeStr, "cf add")
      (sheet, refOrRange) = resolved
      range = refOrRange match
        case Left(ref) => CellRange(ref, ref)
        case Right(r) => r
      // GH-617: a rule or style spec the parser refuses is INVALID_ARGUMENT naming the verb
      dxf <- IO.fromEither(
        CfRuleParser
          .buildDxf(bold, italic, underline, strike, bg, fg)
          .left
          .map(reason => domain(XLError.InvalidArgument("cf add", reason)))
      )
      rule <- IO.fromEither(
        CfRuleParser
          .parse(ruleStr, dxf)
          .left
          .map(reason => domain(XLError.InvalidArgument("cf add", reason)))
      )
      updatedSheet = sheet.conditionalFormat(range, rule)
      priority = updatedSheet.typedConditionalFormats.lastOption
        .flatMap(_.rules.lastOption)
        .flatMap(com.tjclp.xl.cf.CfRule.priorityOf)
      _ <- writeWorkbook(wb.put(updatedSheet), outputPath, config, stream)
    yield
      val priorityNote = priority.fold("")(p => s" (priority $p)")
      s"Added conditional format on '${sheet.name.value}': ${CfRuleParser.describe(rule)} " +
        s"over ${range.toA1}$priorityNote\n${Format.saveSuffix(outputPath, stream)}"

  /** List conditional-formatting rules on the sheet (read-only — no output file needed). */
  def cfList(wb: Workbook, sheetOpt: Option[Sheet]): IO[String] =
    SheetResolver.requireSheet(wb, sheetOpt, "cf list").map { sheet =>
      val blocks = sheet.conditionalFormats
      if blocks.isEmpty then s"No conditional formatting on '${sheet.name.value}'"
      else
        blocks.zipWithIndex
          .map {
            case (com.tjclp.xl.cf.ConditionalFormat.Rules(ranges, rules, _), i) =>
              val header = s"[$i] ${ranges.map(_.toA1).mkString(" ")}"
              val ruleLines = rules.map { r =>
                val priorityNote =
                  com.tjclp.xl.cf.CfRule.priorityOf(r).fold("")(p => s" (priority $p)")
                s"    ${CfRuleParser.describe(r)}$priorityNote"
              }
              (header +: ruleLines).mkString("\n")
            case (com.tjclp.xl.cf.ConditionalFormat.Preserved(_), i) =>
              s"[$i] (preserved block)"
          }
          .mkString("\n")
    }

  // ===== Structural editing: insert/delete rows & columns (GH-128, GH-129) =====
  // Cell shift (xl-core) + formula rewriting across all sheets (StructuralEditor). #REF! on loss.
  // A structural edit invalidates every shifted formula's cache (stale aggregates/ROW() would be
  // silently wrong), so each command ends with a recalculation before writing — the GH-352 batch
  // contract: failing cells stay uncached, the workbook is written regardless. GH-468: that
  // recalculation is scoped to the cone of what the shift actually changed (moved cells and
  // rewritten formula text alike), so caches in untouched regions and on untouched sheets survive;
  // --no-recalc skips it outright.

  private def requirePositive(n: Int, label: String): IO[Unit] =
    if n >= 1 then IO.unit
    else IO.raiseError(usage(s"$label must be >= 1, got $n"))

  private def singleColIndex(col: String): IO[Int] =
    IO.fromEither(
      ARef.parse(col.trim + "1").left.map(e => invalidRef(s"Invalid column '$col': $e"))
    ).map(ref => Column.index0(ref.col))

  /**
   * Resolve a column argument to (0-based start index, count). Accepts a single column ("C", with
   * `fallbackCount` columns) or an inclusive range ("C:E", whose count is derived and overrides the
   * positional count). GH-129.
   */
  private def colSpec(col: String, fallbackCount: Int): IO[(Int, Int)] =
    val trimmed = col.trim
    if trimmed.contains(":") then
      trimmed.split(":", -1).toList match
        case startStr :: endStr :: Nil =>
          for
            startIdx <- singleColIndex(startStr)
            endIdx <- singleColIndex(endStr)
          yield (math.min(startIdx, endIdx), math.abs(endIdx - startIdx) + 1)
        case _ =>
          IO.raiseError(invalidRef(s"Invalid column range '$col' (expected e.g. C:E)"))
    else singleColIndex(trimmed).map(idx => (idx, fallbackCount))

  /**
   * The cache posture the four structural verbs hand `StructuralEditor`: a recalculating write
   * invalidates what it will refresh; `--no-recalc` keeps only the caches the edit provably left
   * unchanged (`PreserveUntouched`, GH-503) and [[writeStructural]] marks the book `fullCalcOnLoad`
   * so Excel recomputes the rest on open.
   *
   * Never `CarryForward` here. GH-509's first cut carried every pre-edit cache under the marker, on
   * the premise that every recalculating reader honors it. Excel does; LibreOffice does not — its
   * shipped default for xlsx is "never recalculate on load", so it displays a carried `<v>` as-is
   * and computes only cells without one (verified: `--no-recalc delete-rows` on A1=5, A2=10,
   * B1=SUM(A1:A2), B2=ROW()*10, C1=B1+B2 displayed 5,15,35 where the truth is 5,5,#REF!; the same
   * file with the two caches withdrawn displays 5,5,#REF!). A withdrawn cache is a blank every
   * reader can fill in; a carried stale one is a wrong number two of the three reader classes show.
   * `CarryForward` stays a library policy for an embedder that controls the reader; the CLI, which
   * cannot know who opens the file, does not offer it.
   */
  private def structuralCachePolicy(policy: WritePolicy): StructuralCachePolicy =
    if policy.noRecalc then StructuralCachePolicy.PreserveUntouched
    else StructuralCachePolicy.Invalidate

  /**
   * Shared tail of the four structural verbs: cone-scoped recalculation — or, under `--no-recalc`,
   * the edit as `StructuralEditor` produced it under `PreserveUntouched`, with the workbook marked
   * `fullCalcOnLoad` — then the write and the `--strict` gate over what the recalculation reported.
   *
   * GH-509: a structural edit rewrites formula text, moves cells and rewrites defined names. The
   * pre-edit dependency graph says which caches the edit could have changed — every formula whose
   * text it rewrote or whose cell it moved, every reader (through a point, a range, a resolvable
   * defined name) of a cell it moved or removed and everything downstream of those across sheets,
   * every dynamic reference, every reader it cannot resolve (GH-507) — and `--no-recalc` writes
   * exactly those without a `<v>` while keeping the rest. Then it sets `<calcPr
   * fullCalcOnLoad="1"/>`: Excel recomputes the whole book on open, so even a cache the graph could
   * not fault is refreshed there; LibreOffice, which ignores the marker at its default settings,
   * computes the uncached cells and displays the kept ones; a cache-only reader (openpyxl
   * `data_only`, `xl view`) sees a blank where the edit reached and never a stale number. The
   * marker is set on EVERY `--no-recalc` structural write, an edit beside the data included — it is
   * a statement about the write, not a count of drops — and it is built on the book's own calcPr so
   * a declared iterate triple, calcMode or calcId survives the overlay. The non-structural verbs
   * never set it: they move nothing, so their blanket claim is true as it stands.
   */
  private def writeStructural(
    before: Workbook,
    edited: Workbook,
    removed: Option[RemovedBand],
    message: String,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean,
    policy: WritePolicy,
    warn: Warning => IO[Unit]
  ): IO[String] =
    val recalculation: IO[Option[(Workbook, RecalcResult)]] =
      if policy.noRecalc then IO.pure(None)
      else MemoryGuard.blocking(outputPath, "recalc")(Some(scopedRecalc(before, edited)))
    recalculation.flatMap { recalcOpt =>
      val (finalWb, recalcLine) = recalcOpt match
        case Some((wb, result)) => (wb, formatRecalcSummary(result))
        case None =>
          val calcPr = edited.metadata.calcPr.getOrElse(CalcPr()).copy(fullCalcOnLoad = Some(true))
          (edited.withCalcPr(calcPr), tallyStructuralCaches(before, edited, removed).note)
      writeWorkbook(finalWb, outputPath, config, stream).flatMap { _ =>
        strictGate(
          policy,
          s"$message\n$recalcLine\n${Format.saveSuffix(outputPath, stream)}",
          recalcOpt.map(_._2),
          Vector.empty,
          warn
        )
      }
    }

  /** Check the formatting bounds before shifting, including empty bands at the grid edge. */
  private def formattedInsert(
    sheet: Sheet,
    isRow: Boolean,
    at: Int,
    count: Int,
    formatFrom: InsertFormat
  )(shift: => XLResult[Workbook]): IO[Workbook] =
    val max = if isRow then Row.MaxIndex0 else Column.MaxIndex0
    if formatFrom == InsertFormat.None then IO.fromEither(shift.left.map(domain))
    else if formatFrom == InsertFormat.Before && at == 0 then
      IO.raiseError(usage("--format-from has no preceding row or column at this position"))
    else if at.toLong + count - 1 > max then
      IO.raiseError(usage("--format-from would extend the inserted band beyond the sheet"))
    else
      // The following neighbor is the original row/column at the cut, before it moves.
      val source = if formatFrom == InsertFormat.Before then at - 1 else at
      MemoryGuard.blocking {
        for
          wb <- shift.left.map(domain)
          moved <- wb(sheet.name).left.map(domain)
          formatted <- InsertFormatting.copyFrom(sheet, moved, isRow, source, at until (at + count))
        yield wb.put(formatted)
      }.rethrow

  def insertRows(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    at: Int,
    count: Int,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    policy: WritePolicy = WritePolicy.default,
    warn: Warning => IO[Unit] = _ => IO.unit,
    formatFrom: InsertFormat = InsertFormat.None
  ): IO[String] =
    for
      sheet <- SheetResolver.requireSheet(wb, sheetOpt, "insert-rows")
      _ <- requirePositive(at, "row number")
      _ <- requirePositive(count, "count")
      edited <- formattedInsert(sheet, isRow = true, at - 1, count, formatFrom) {
        StructuralEditor.insertRowsChecked(
          wb,
          sheet.name,
          at - 1,
          count,
          structuralCachePolicy(policy)
        )
      }
      result <- writeStructural(
        wb,
        edited,
        removed = None,
        s"Inserted $count row(s) before row $at on '${sheet.name.value}'",
        outputPath,
        config,
        stream,
        policy,
        warn
      )
    yield result

  def deleteRows(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    at: Int,
    count: Int,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    policy: WritePolicy = WritePolicy.default,
    warn: Warning => IO[Unit] = _ => IO.unit
  ): IO[String] =
    for
      sheet <- SheetResolver.requireSheet(wb, sheetOpt, "delete-rows")
      _ <- requirePositive(at, "row number")
      _ <- requirePositive(count, "count")
      edited <- IO.fromEither(
        StructuralEditor
          .deleteRowsChecked(wb, sheet.name, at - 1, count, structuralCachePolicy(policy))
          .left
          .map(domain)
      )
      result <- writeStructural(
        wb,
        edited,
        removed = Some(RemovedBand(sheet.name, isRow = true, at - 1, count)),
        s"Deleted $count row(s) from row $at on '${sheet.name.value}'",
        outputPath,
        config,
        stream,
        policy,
        warn
      )
    yield result

  def insertColumns(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    col: String,
    count: Int,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    policy: WritePolicy = WritePolicy.default,
    warn: Warning => IO[Unit] = _ => IO.unit,
    formatFrom: InsertFormat = InsertFormat.None
  ): IO[String] =
    for
      sheet <- SheetResolver.requireSheet(wb, sheetOpt, "insert-cols")
      spec <- colSpec(col, count)
      (at0, n) = spec
      _ <- requirePositive(n, "count")
      edited <- formattedInsert(sheet, isRow = false, at0, n, formatFrom) {
        StructuralEditor.insertColumnsChecked(wb, sheet.name, at0, n, structuralCachePolicy(policy))
      }
      result <- writeStructural(
        wb,
        edited,
        removed = None,
        s"Inserted $n column(s) at column ${col.trim.toUpperCase} on '${sheet.name.value}'",
        outputPath,
        config,
        stream,
        policy,
        warn
      )
    yield result

  def deleteColumns(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    col: String,
    count: Int,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    policy: WritePolicy = WritePolicy.default,
    warn: Warning => IO[Unit] = _ => IO.unit
  ): IO[String] =
    for
      sheet <- SheetResolver.requireSheet(wb, sheetOpt, "delete-cols")
      spec <- colSpec(col, count)
      (at0, n) = spec
      _ <- requirePositive(n, "count")
      edited <- IO.fromEither(
        StructuralEditor
          .deleteColumnsChecked(wb, sheet.name, at0, n, structuralCachePolicy(policy))
          .left
          .map(domain)
      )
      result <- writeStructural(
        wb,
        edited,
        removed = Some(RemovedBand(sheet.name, isRow = false, at0, n)),
        s"Deleted $n column(s) from column ${col.trim.toUpperCase} on '${sheet.name.value}'",
        outputPath,
        config,
        stream,
        policy,
        warn
      )
    yield result

  /**
   * Copy a range of cells to another location with optional formula adjustment.
   *
   * Source can be a single cell (treated as 1x1 range) or a range. If the target is a single cell,
   * it auto-expands to match the source dimensions. Formulas are shifted relative to the
   * displacement unless `valuesOnly` is true. The target may live on a different sheet than the
   * source (via qualified refs like `Sheet2!A1`).
   *
   * Overlapping copies within the same sheet are safe: source cells are snapshotted before any
   * mutation, so `copy A1:A3 A2` produces the expected result regardless of iteration order.
   *
   * @param valuesOnly
   *   If true, formula cells are materialized to their cached/computed value.
   * @param stream
   *   If true, uses the SAX/StAX workbook writer.
   */
  def copyRange(
    wb: Workbook,
    sheetOpt: Option[Sheet],
    sourceStr: String,
    targetStr: String,
    valuesOnly: Boolean,
    outputPath: Path,
    config: WriterConfig,
    stream: Boolean = false,
    policy: WritePolicy = WritePolicy.default,
    warn: Warning => IO[Unit] = _ => IO.unit
  ): IO[String] =
    for
      // Resolve source sheet + ref/range
      sourceResolved <- SheetResolver.resolveRef(wb, sheetOpt, sourceStr, "copy")
      (sourceSheet, sourceRefOrRange) = sourceResolved
      sourceRange = sourceRefOrRange match
        case Left(ref) => CellRange(ref, ref)
        case Right(range) => range

      // Resolve target sheet + ref/range — target sheet may differ from source (qualified refs)
      targetResolved <- SheetResolver.resolveRef(wb, sheetOpt, targetStr, "copy")
      (targetSheet, targetRefOrRange) = targetResolved

      // Auto-expand single-cell target to match source dimensions
      targetRange = targetRefOrRange match
        case Right(range) => range
        case Left(ref) =>
          val srcRows = Row.index0(sourceRange.rowEnd) - Row.index0(sourceRange.rowStart)
          val srcCols = Column.index0(sourceRange.colEnd) - Column.index0(sourceRange.colStart)
          val endRef = ARef.from0(
            Column.index0(ref.col) + srcCols,
            Row.index0(ref.row) + srcRows
          )
          CellRange(ref, endRef)

      // Validate dimensions (shared helper keeps CLI + batch error text aligned)
      _ <- IO.fromEither(
        CopyOps.validateDimensions(sourceRange, targetRange).left.map(invalidRef)
      )

      // GH-714: the copy onto the target's dynamic arrays — a copied whole spill must have room,
      // an overwritten anchor's spill is released, a write into a live one refused
      _ <- CopyOps
        .copiedSpillBlocked(sourceSheet, sourceRange, targetSheet, targetRange, valuesOnly)
        .fold(IO.unit)(spill => IO.raiseError(CliException(CliError.fromSpillBlocked(spill))))
      release <- IO.fromEither(
        CopyOps
          .releasedBy(sourceSheet, sourceRange, targetSheet, targetRange)
          .left
          .map(spill => CliException(CliError.fromSpillBlocked(spill)))
      )

      // Delegate to shared helper (Sheet.copyRange plus the CLI's cache/recalc phases); GH-628:
      // it reports every target cell the displacement wrote #REF! into
      (copiedWb, offGrid) <- IO.fromEither(
        CopyOps
          .copyRangeReporting(
            wb,
            sourceSheet,
            sourceRange,
            targetSheet,
            targetRange,
            valuesOnly,
            recalcDependents = false,
            cacheCopiedFormulas = policy.noRecalc,
            release = release
          )
          .left
          .map(domain)
      )
      modifiedRefs = CopyOps.writtenCells(sourceSheet, sourceRange, targetRange) ++ release

      crossSheetLabel =
        if sourceSheet.name != targetSheet.name then
          s" (${sourceSheet.name.value} → ${targetSheet.name.value})"
        else ""
      modeLabel = if valuesOnly then " (values only)" else " (with formula adjustment)"
      result <- writeAfterRefresh(
        copiedWb,
        targetSheet.name,
        modifiedRefs,
        s"Copied ${sourceRange.toA1} to ${targetRange.toA1}$crossSheetLabel$modeLabel",
        outputPath,
        config,
        stream,
        policy,
        warn,
        offGrid,
        original = wb
      )
    yield result

  /**
   * The sort keys as the algebra's, each column validated to lie inside the range — keeping the
   * CLI's messages (`Invalid column: x`, `Sort column X is outside range A1:B4`).
   */
  private def sortKeySpecs(range: CellRange, keys: List[SortKey]): IO[Vector[Edit.SortKeySpec]] =
    val rangeColStart = Column.index0(range.colStart)
    val rangeColEnd = Column.index0(range.colEnd)
    keys.toVector.traverse { key =>
      Column.fromLetter(key.column) match
        case Left(_) => IO.raiseError(invalidRef(s"Invalid column: ${key.column}"))
        case Right(col) =>
          val colIdx = Column.index0(col)
          if colIdx < rangeColStart || colIdx > rangeColEnd then
            IO.raiseError(invalidRef(s"Sort column ${key.column} is outside range ${range.toA1}"))
          else
            IO.pure(
              Edit.SortKeySpec(
                col,
                if key.direction == SortDirection.Descending then Edit.SortDir.Descending
                else Edit.SortDir.Ascending,
                if key.mode == SortMode.Numeric then Edit.SortMode.Numeric
                else Edit.SortMode.Alphanumeric
              )
            )
    }
