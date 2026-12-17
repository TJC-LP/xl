package com.tjclp.xl.cli.commands

import java.nio.charset.StandardCharsets
import java.nio.file.Path
import java.util.zip.ZipFile

import cats.effect.{IO, Resource}
import cats.syntax.all.*
import com.tjclp.xl.api.Workbook
import com.tjclp.xl.addressing.{ARef, CellRange, Column, RefType, Row, SheetName}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.XLError
import com.tjclp.xl.formula.{FormulaParser, FormulaPrinter, FormulaShifter, TExpr}
import com.tjclp.xl.formula.eval.SheetEvaluator
import com.tjclp.xl.formula.functions.ArgValue
import com.tjclp.xl.formula.graph.{DependencyGraph, ValueDependencies}
import com.tjclp.xl.formula.printer.FormulaOps
import com.tjclp.xl.io.{WorkbookFile, XlsbStreamEdits}
import com.tjclp.xl.io.streaming.{StreamingTransform, StylePatcher, ZipTransformer}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.style.WorkbookStyles
import com.tjclp.xl.formula.eval.DynamicArrayAuthoring.Spill
import com.tjclp.xl.ooxml.{XlsxReader, XmlSecurity}
import com.tjclp.xl.ooxml.metadata.{LightMetadata, WorkbookMetadataReader}
import com.tjclp.xl.ooxml.writer.WriterConfig
import com.tjclp.xl.ops.OffGridRef
import com.tjclp.xl.sheets.{ColumnProperties, RowProperties, Sheet, SheetEdits}
import com.tjclp.xl.styles.units.StyleId
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.numfmt.NumFmt
import com.tjclp.xl.workbooks.WorkbookMetadata
import com.tjclp.xl.cli.CliIO
import com.tjclp.xl.cli.batch.{FormatHint, OpRegistry, ScopedOp}
import com.tjclp.xl.cli.contract.{
  CliError,
  CliException,
  Diagnostics,
  ErrorCode,
  Location,
  OffGridHit,
  Warning
}
import com.tjclp.xl.cli.MemoryGuard
import com.tjclp.xl.cli.helpers.{BatchParser, Resolve, StreamingSpills, StyleBuilder, ValueParser}
import org.xml.sax.{Attributes, SAXException}
import org.xml.sax.helpers.DefaultHandler
import scala.collection.mutable
import scala.xml.Elem

/**
 * Streaming write command handlers: the SAX/StAX workbook write (in-memory workbook → the
 * lower-allocation full OOXML writer) and the ZIP-transforming edits. The one end-to-end streaming
 * write, the CSV import into a new workbook, lives in [[ImportCommands]].
 */
object StreamingWriteCommands:

  private enum StyleChanges:
    case Xml(updated: Option[String])
    case Binary(added: Vector[(Option[Int], CellStyle)])

  private def readResult[A](r: com.tjclp.xl.error.XLResult[A]): A =
    r.fold(e => throw CliException(CliError.fromXLError(e, None)), identity)

  private def sameDialect(sourceIsBinary: Boolean, output: Path): IO[Unit] =
    val name = output.getFileName.toString.toLowerCase(java.util.Locale.ROOT)
    val different =
      if sourceIsBinary then name.endsWith(".xlsx") || name.endsWith(".xlsm")
      else name.endsWith(".xlsb")
    if different then
      IO.raiseError(
        CliException(
          CliError(
            ErrorCode.UNSUPPORTED_IN_STREAM,
            "this streaming edit preserves the source package format",
            hint = Some("omit --stream for an XLSB/XML conversion")
          )
        )
      )
    else IO.unit

  private def transform(
    source: Path,
    output: Path,
    sheet: String,
    cells: Map[ARef, StreamingTransform.CellPatch],
    metadata: StreamingTransform.WorksheetMetadata,
    styles: StyleChanges,
    config: ReaderConfig
  ): IO[ZipTransformer.TransformResult] =
    sameDialect(
      styles match { case StyleChanges.Binary(_) => true; case _ => false },
      output
    ) *> (styles match
      case StyleChanges.Xml(xml) =>
        ZipTransformer.transformWithMetadata[IO](source, output, sheet, cells, metadata, xml)
      case StyleChanges.Binary(added) =>
        for
          dir <- IO.fromEither(MemoryGuard.spill.leftMap(CliException(_)))
          _ <- IO
            .blocking(
              XlsbStreamEdits(
                source,
                output,
                Vector(XlsbStreamEdits.SheetPatch(sheet, cells, metadata)),
                added,
                config,
                dir
              )
            )
            .flatMap(r =>
              IO.fromEither(r.leftMap(e => CliException(CliError.fromXLError(e, None))))
            )
        yield ZipTransformer.TransformResult(cells.size.toLong, added.size))

  private def spills(
    source: Path,
    sheet: String,
    targets: Vector[CellRange],
    binary: Boolean,
    config: ReaderConfig
  ): Vector[Spill] =
    if binary then
      readResult(
        XlsbStreamEdits.dynamicSpills(source, sheet, targets, config, MemoryGuard.writer.spillDir)
      ).map((anchor, extent, text) => Spill(anchor, text, extent))
    else StreamingSpills.read(source, sheet, targets)

  /**
   * Hybrid streaming workbook write.
   *
   * Takes an in-memory workbook and writes it using the SAX/StAX OOXML backend. Styles and workbook
   * metadata are preserved via the full writer pipeline.
   *
   * Best for: Modified workbooks that need the full OOXML feature set with lower writer allocation.
   *
   * @param wb
   *   Workbook to write (already in memory)
   * @param outputPath
   *   Output file path
   * @param config
   *   Writer configuration
   * @return
   *   Unit on success
   */
  def writeWorkbookStreaming(
    wb: Workbook,
    outputPath: Path,
    config: WriterConfig = WriterConfig.default
  ): IO[Unit] =
    MemoryGuard.writer.writeWorkbookStream(wb, outputPath, config)

  /**
   * Hybrid streaming workbook write with success message.
   *
   * Same as writeWorkbookStreaming but returns a formatted success message.
   *
   * @param wb
   *   Workbook to write
   * @param outputPath
   *   Output file path
   * @param config
   *   Writer configuration
   * @param operation
   *   Description of the operation (e.g., "put A1 = Hello")
   * @return
   *   Formatted success message
   */
  def writeWorkbookStreamingWithMessage(
    wb: Workbook,
    outputPath: Path,
    config: WriterConfig,
    operation: String
  ): IO[String] =
    writeWorkbookStreaming(wb, outputPath, config).map { _ =>
      s"$operation\nSaved (streaming): $outputPath"
    }

  /**
   * Streaming put: write values to cells with O(1) memory.
   *
   * Uses SAX→StAX transform pipeline to modify only target cells.
   *
   * @param sourcePath
   *   Input XLSX file
   * @param outputPath
   *   Output XLSX file
   * @param sheetNameOpt
   *   Sheet name (required for multi-sheet files)
   * @param refStr
   *   Cell reference or range
   * @param values
   *   Values to write (single value for fill, multiple for batch)
   * @return
   *   Result message
   */
  def put(
    sourcePath: Path,
    outputPath: Path,
    sheetNameOpt: Option[String],
    refStr: String,
    values: List[String],
    detect: Boolean = true,
    config: ReaderConfig = ReaderConfig.default
  ): IO[String] =
    for
      // Parse the reference (single cell or range, optionally sheet-qualified)
      (qualified, refOrRange) <- parseTarget(refStr, "reference")

      // THE sheet rule over workbook.xml: qualifier > -s > the only sheet > SHEET_REQUIRED
      worksheetPath <- resolveSheetPath(
        sourcePath,
        sheetNameOpt,
        qualified,
        unqualifiedContext("put", refStr, refOrRange),
        config
      )

      // Build value map based on mode
      parsedValues <- (refOrRange, values) match
        case (Left(ref), List(singleValue)) =>
          // Single cell
          IO.pure(Vector(ref -> ValueParser.parsePutValue(singleValue, detect)))

        case (Right(range), List(singleValue)) =>
          // Fill pattern: all cells get same value
          val value = ValueParser.parsePutValue(singleValue, detect)
          IO.pure(range.cells.map(ref => ref -> value).toVector)

        case (Right(range), multipleValues) if multipleValues.length == range.cellCount.toInt =>
          // Batch values: exact count match
          val pairs = range.cellsRowMajor
            .zip(multipleValues.iterator)
            .map { (ref, v) =>
              ref -> ValueParser.parsePutValue(v, detect)
            }
            .toVector
          IO.pure(pairs)

        case (Right(range), multipleValues) =>
          IO.raiseError(
            new Exception(
              s"Range ${range.toA1} has ${range.cellCount} cells but ${multipleValues.length} values provided"
            )
          )

        case (Left(ref), multipleValues) =>
          IO.raiseError(
            new Exception(
              s"Cannot put ${multipleValues.length} values to single cell ${ref.toA1}"
            )
          )

      // Detected formats are Inferred hints: they apply onto General cells only (Sheet.put's rule)
      batchOps = parsedValues.zipWithIndex.map { case ((ref, formatted), i) =>
        val format = Option.when(formatted.numFmt != NumFmt.General)(formatted.numFmt)
        ScopedOp(BatchParser.BatchOp.Put(ref.toA1, formatted.value, format), None, i + 1)
      }
      patches <- buildStreamingBatchPatches(
        sourcePath,
        worksheetPath,
        batchOps,
        batchErrors = false,
        config = config
      )
      (cellPatches, updatedStylesXml, worksheetMetadata, _, _, _) = patches

      // Execute streaming transform, including any detected number formats.
      result <- transform(
        sourcePath,
        outputPath,
        worksheetPath,
        cellPatches,
        worksheetMetadata,
        updatedStylesXml,
        config
      )
    yield
      val desc = refOrRange match
        case Left(ref) => s"Put ${values.headOption.getOrElse("")} → ${ref.toA1}"
        case Right(range) if values.length == 1 =>
          s"Filled ${range.toA1} with ${values.headOption.getOrElse("")}"
        case Right(range) => s"Put ${values.length} values to ${range.toA1}"
      s"$desc (streaming)\nCells modified: ${result.cellCount}\nSaved (streaming): $outputPath"

  /**
   * GH-663: the `putf` verb's parser gate under `--stream` — the canonical (bare) formula text when
   * it parses, else the same `FORMULA_ERROR` (exit 3, caret diagnostic, `xl eval` hint) the
   * in-memory verb raises, so a `<f>` the parser rejects is never patched into the sheet (PR #679
   * review: this arm was the one xl writer without the gate). `prefix` heads the diagnostic as the
   * in-memory verb's does: `Formula for B3: ` when several formulas go to a range.
   */
  private def parsedFormulaText(text: String, prefix: String = ""): IO[String] =
    parsedFormula(text, prefix).map(_._1)

  /** [[parsedFormulaText]] with the parsed expression a drag shifts. */
  private def parsedFormula(text: String, prefix: String = ""): IO[(String, TExpr[?])] =
    val formula = CellValue.canonicalFormulaText(text)
    val fullFormula = s"=$formula"
    // GH-430, #1142: the text the in-memory verb refuses before it parses
    WriteCommands.unwritableFormula(text) match
      case Some(refusal) => IO.raiseError(refusal)
      case None =>
        ValueParser.storedFormulaLengthError(formula) match
          case Some(error) => IO.raiseError(WriteCommands.formulaError(error, fullFormula, prefix))
          case None => parsedFormulaWithinLimit(formula, fullFormula, prefix)

  private def parsedFormulaWithinLimit(
    formula: String,
    fullFormula: String,
    prefix: String
  ): IO[(String, TExpr[?])] =
    FormulaParser.parse(fullFormula) match
      case Right(expr) => IO.pure(formula -> expr)
      case Left(e) => IO.raiseError(WriteCommands.formulaError(e, fullFormula, prefix))

  /**
   * Streaming putf: write formulas to cells with O(1) memory.
   *
   * Uses SAX→StAX transform pipeline to modify only target cells. One formula over a range is
   * dragged from the range's top-left cell, as the in-memory verb does (GH-789); the formula is not
   * evaluated, so no cached value and no automatic date format is written.
   *
   * @param sourcePath
   *   Input XLSX file
   * @param outputPath
   *   Output XLSX file
   * @param sheetNameOpt
   *   Sheet name (required for multi-sheet files)
   * @param refStr
   *   Cell reference or range
   * @param formulas
   *   Formulas to write (single for drag, multiple for batch)
   * @param warn
   *   The run's warning sink, for a drag that pushed a reference off the grid (GH-628)
   * @return
   *   Result message
   */
  def putFormula(
    sourcePath: Path,
    outputPath: Path,
    sheetNameOpt: Option[String],
    refStr: String,
    formulas: List[String],
    warn: Warning => IO[Unit] = Diagnostics.warn(_, CliIO.system),
    config: ReaderConfig = ReaderConfig.default
  ): IO[String] =
    import com.tjclp.xl.addressing.ARef
    import com.tjclp.xl.cells.CellValue

    for
      // Parse the reference (single cell or range, optionally sheet-qualified)
      (qualified, refOrRange) <- parseTarget(refStr, "reference")

      // THE sheet rule over workbook.xml: qualifier > -s > the only sheet > SHEET_REQUIRED
      meta <- readMeta(sourcePath, config)
      (sheetName, worksheetPath) <- resolveSheetTargetIn(
        sourcePath,
        meta,
        sheetNameOpt,
        qualified,
        unqualifiedContext("putf", refStr, refOrRange),
        config
      )
      // GH-936: each sheet qualifier stored as the tab's own name, as the in-memory verb does
      tabs = meta.sheets.map(_.name)
      authored = formulas.map(FormulaOps.canonicalSheets(_, tabs))

      // Build formula map — every formula through the verb's parser gate first (GH-663: the
      // in-memory verb and every batch shape refuse an unparseable formula; this arm did not)
      built <- (refOrRange, authored) match
        case (Left(ref), List(singleFormula)) =>
          parsedFormulaText(singleFormula).map(formula =>
            Map(ref -> CellValue.Formula(formula, None)) -> Vector.empty[OffGridRef]
          )

        case (Right(range), List(singleFormula)) =>
          // GH-789: dragged from the range's top-left cell, as the in-memory verb and the batch
          // `putf … from` stream arm do
          parsedFormula(singleFormula).map((_, expr) => draggedFormulas(range, expr))

        case (Right(range), multipleFormulas) if multipleFormulas.length == range.cellCount.toInt =>
          // Batch formulas
          range.cellsRowMajor
            .zip(multipleFormulas.iterator)
            .toList
            .traverse { (ref, text) =>
              parsedFormulaText(text, s"Formula for ${ref.toA1}: ")
                .map(formula => ref -> CellValue.Formula(formula, None))
            }
            .map(_.toMap -> Vector.empty[OffGridRef])

        case (Right(range), multipleFormulas) =>
          IO.raiseError(
            new Exception(
              s"Range ${range.toA1} has ${range.cellCount} cells but ${multipleFormulas.length} formulas provided"
            )
          )

        case (Left(ref), multipleFormulas) =>
          IO.raiseError(
            new Exception(
              s"Cannot put ${multipleFormulas.length} formulas to single cell ${ref.toA1}"
            )
          )

      (valueMap, offGrid) = built
      // Validate the whole write before opening output; the range may overwrite its own anchor.
      writeAreas = refOrRange.fold(r => Vector(CellRange(r, r)), r => Vector(r))
      binary <- IO.blocking(WorkbookFile.binary(sourcePath, config))
      cleared <- IO.blocking {
        StreamingSpills
          .release(spills(sourcePath, worksheetPath, writeAreas, binary, config), writeAreas)
          .fold(spill => throw CliException(CliError.fromSpillBlocked(spill)), identity)
      }
      // GH-628: a drag that wrote #REF! for an off-grid reference is reported, not silent
      _ <- OffGridHit
        .warning(offGrid.map(OffGridHit(sheetName, _)), OffGridHit.streamingHint)
        .traverse_(warn)
      // GH-1002: a formula written where no cell was takes its row's or column's style
      patches <- IO.blocking {
        withInheritedAxisStyles(
          sourcePath,
          worksheetPath,
          valueMap.map((ref, value) => ref -> StreamingTransform.CellPatch.SetValue(value)),
          binary,
          config
        )
      }
      result <- transform(
        sourcePath,
        outputPath,
        worksheetPath,
        patches,
        StreamingTransform.WorksheetMetadata(clearContents = cleared.map(_.extent)),
        if binary then StyleChanges.Binary(Vector.empty) else StyleChanges.Xml(None),
        config
      )
    yield
      val desc = refOrRange match
        case Left(ref) => s"Put formula → ${ref.toA1} (streaming)"
        case Right(range) if formulas.length == 1 =>
          s"Applied formula to ${range.cellCount} cells in ${range.toA1} (streaming, with anchor-aware dragging)"
        case Right(range) =>
          s"Put ${formulas.length} formulas to ${range.toA1} (streaming, explicit, no dragging)"
      s"$desc\nCells modified: ${result.cellCount}\nSaved (streaming): $outputPath"

  /**
   * One formula dragged over `range` from its top-left cell (the in-memory `putf` rule), with the
   * cells whose shift pushed a reference off the grid (GH-628).
   */
  private def draggedFormulas(
    range: CellRange,
    expr: TExpr[?]
  ): (Map[ARef, CellValue], Vector[OffGridRef]) =
    val startCol = Column.index0(range.start.col)
    val startRow = Row.index0(range.start.row)
    range.cells.foldLeft((Map.empty[ARef, CellValue], Vector.empty[OffGridRef])) {
      case ((cells, hits), ref) =>
        val shifted = FormulaShifter.shiftReporting(
          expr,
          Column.index0(ref.col) - startCol,
          Row.index0(ref.row) - startRow
        )
        val formula = CellValue.Formula(FormulaPrinter.printFileForm(shifted.expr), None)
        val recorded = if shifted.anyVoided then hits :+ OffGridRef(ref, shifted.voided) else hits
        (cells.updated(ref, formula), recorded)
    }

  /**
   * Streaming style: apply styling with O(1) memory.
   *
   * Uses SAX→StAX transform pipeline to modify only target cells.
   */
  def style(
    sourcePath: Path,
    outputPath: Path,
    sheetNameOpt: Option[String],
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
    config: ReaderConfig = ReaderConfig.default,
    indent: Option[Int] = None
  ): IO[String] =
    for
      // Parse the range (optionally sheet-qualified; a single cell is a 1x1 range)
      (qualified, target) <- parseTarget(rangeStr, "range")
      range = target.fold(ref => CellRange(ref, ref), identity)

      // THE sheet rule over workbook.xml: qualifier > -s > the only sheet > SHEET_REQUIRED
      worksheetPath <- resolveSheetPath(
        sourcePath,
        sheetNameOpt,
        qualified,
        unqualifiedContext("style", rangeStr, target),
        config
      )

      // GH-475: same typo signal as the in-memory style command
      _ <- StyleBuilder.warnNumFmt(numFormat)

      // Build style
      cellStyle <- StyleBuilder.buildCellStyle(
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
        borderColor,
        indent
      )

      // Execute streaming transform
      binary <- IO.blocking(WorkbookFile.binary(sourcePath, config))
      result <-
        if binary then
          val props = BatchParser.StyleProps(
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
            borderColor,
            replace,
            indent
          )
          buildStreamingBatchPatches(
            sourcePath,
            worksheetPath,
            Vector(ScopedOp(BatchParser.BatchOp.Style(range.toA1, props), None, 1)),
            batchErrors = false,
            config = config
          )
            .flatMap((cells, changes, metadata, _, _, _) =>
              transform(sourcePath, outputPath, worksheetPath, cells, metadata, changes, config)
            )
        else
          sameDialect(false, outputPath) *> ZipTransformer.transformStyle[IO](
            sourcePath,
            outputPath,
            worksheetPath,
            range,
            cellStyle,
            replace,
            clearIndent = indent.contains(0)
          )

      // Build result message
      modeLabel = if replace then "(replace, streaming)" else "(additive, streaming)"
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
        border,
        indent
      )
    yield s"Styled: ${range.toA1} $modeLabel\n" +
      s"Applied: ${appliedList.mkString(", ")}\n" +
      s"Cells modified: ${result.cellCount}\n" +
      s"Styles added: ${result.stylesAdded}\n" +
      s"Saved (streaming): $outputPath"

  /**
   * Streaming batch: apply batch operations with O(1) worksheet memory.
   *
   * Uses SAX→StAX transform pipeline with worksheet metadata injection for:
   *   - Cell patches (put, putf, style)
   *   - Column widths (colwidth) → `<cols>` element
   *   - Merged cells (merge, unmerge) → `<mergeCells>` element
   *   - Row properties (rowheight) → row attributes
   *
   * @param sourcePath
   *   Input XLSX file
   * @param outputPath
   *   Output XLSX file
   * @param sheetNameOpt
   *   Sheet name (required for multi-sheet files)
   * @param batchSource
   *   JSON file path or "-" for stdin
   * @param stdin
   *   Where `batchSource == "-"` reads from (the CLI passes its `CliIO.stdin`)
   * @param warn
   *   The run's warning sink (ADR-017 §2.3) for the parse warnings, as on the in-memory path
   * @return
   *   Result message with operation count
   */
  def batch(
    sourcePath: Path,
    outputPath: Path,
    sheetNameOpt: Option[String],
    batchSource: String,
    stdin: IO[String] = CliIO.system.stdin,
    warn: Warning => IO[Unit] = Diagnostics.warn(_, CliIO.system),
    config: ReaderConfig = ReaderConfig.default,
    noRecalc: Boolean = false,
    announceSheet: IO[Unit] = IO.unit
  ): IO[String] =
    for
      // Parse first: the refusals below come before the worksheet is even resolved
      input <- BatchParser.readBatchInput(batchSource, stdin)
      parseResult <- BatchParser.parseBatchOperations(input)
      // #952: SHEET_AUTOSELECTED only when some op lands on the default sheet
      _ <- announceSheet.whenA(BatchParser.usesDefaultSheet(parseResult.scoped))
      _ <- parseResult.warnings.traverse_(warn)
      scoped = parseResult.scoped

      // ADR-017 invariant 2: refuse by index what this writer cannot apply, before any byte is
      // read beyond workbook.xml or written
      _ <- refuseNonStreamable(scoped)
      _ <- refuseStreamRefusedFields(scoped)

      // Resolve the one worksheet this batch streams (workbook.xml only), then refuse by index
      // every op that would land anywhere else
      meta <- readMeta(sourcePath, config)
      (sheetName, worksheetPath) <- resolveBatchSheet(
        sourcePath,
        meta,
        sheetNameOpt,
        scoped,
        config
      )
      _ <- refuseOtherSheets(scoped, meta.sheets.map(_.name), sheetName)

      // A ref qualified with the streamed sheet is honoured as its bare form; GH-936: authored
      // formulas spell each sheet qualifier as the tab's own name, as the in-memory batch does
      tabs = meta.sheets.map(_.name)
      ops = scoped.map(s =>
        s.copy(op = BatchParser.canonicalFormulas(OpRegistry.unqualified(s.op), tabs))
      )

      // Separate operations into cell patches vs worksheet metadata
      (cellPatches, stylesXml, worksheetMetadata, summary, offGrid, clearedByMerge) <-
        buildStreamingBatchPatches(sourcePath, worksheetPath, ops, config = config)
      // --no-recalc keeps every cache in memory too, so the stream writes the same output
      _ <- refuseStaleMergeCaches(
        sourcePath,
        meta,
        SheetName.unsafe(sheetName),
        cellPatches,
        clearedByMerge,
        config
      ).unlessA(noRecalc)
      // GH-628: a dragged putf that wrote #REF! for an off-grid reference is reported, not silent
      _ <- OffGridHit
        .warning(offGrid.map(OffGridHit(sheetName, _)), OffGridHit.streamingHint)
        .traverse_(warn)

      // Execute streaming transform with metadata
      result <- transform(
        sourcePath,
        outputPath,
        worksheetPath,
        cellPatches,
        worksheetMetadata,
        stylesXml,
        config
      )
    yield s"Applied ${ops.size} operations (streaming):\n$summary\nCells modified: ${result.cellCount}\nSaved (streaming): $outputPath"

  /**
   * Whether [[buildStreamingBatchPatches]] has an arm for the op. Deliberately exhaustive with no
   * wildcard, like `WriteCommands.isCellMutating`: a new `BatchOp` must be classified here and in
   * `OpRegistry` — `OpRegistrySpec` asserts the two agree — or the match fails loudly. Dragging
   * `putf` IS streamable: the arm shifts exactly like the in-memory path (StreamingWriteSpec).
   */
  private[cli] def isStreamable(op: BatchParser.BatchOp): Boolean =
    op match
      case _: BatchParser.BatchOp.Put | _: BatchParser.BatchOp.PutFormula |
          _: BatchParser.BatchOp.PutFormulaDragging | _: BatchParser.BatchOp.PutFormulas |
          _: BatchParser.BatchOp.PutValues | _: BatchParser.BatchOp.Style |
          _: BatchParser.BatchOp.Merge | _: BatchParser.BatchOp.Unmerge |
          _: BatchParser.BatchOp.ColWidth | _: BatchParser.BatchOp.RowHeight |
          _: BatchParser.BatchOp.ColHide | _: BatchParser.BatchOp.ColShow |
          _: BatchParser.BatchOp.RowHide | _: BatchParser.BatchOp.RowShow =>
        true
      case _: BatchParser.BatchOp.AddComment | _: BatchParser.BatchOp.RemoveComment |
          _: BatchParser.BatchOp.Clear | _: BatchParser.BatchOp.AutoFit |
          _: BatchParser.BatchOp.AddSheet | _: BatchParser.BatchOp.RenameSheet |
          _: BatchParser.BatchOp.DefineName | _: BatchParser.BatchOp.RemoveName |
          _: BatchParser.BatchOp.Freeze | BatchParser.BatchOp.Unfreeze |
          _: BatchParser.BatchOp.CopyRange | _: BatchParser.BatchOp.Hyperlink |
          _: BatchParser.BatchOp.AddChart | _: BatchParser.BatchOp.SetSheetView |
          _: BatchParser.BatchOp.SetTabColor | _: BatchParser.BatchOp.SetAutoFilter |
          _: BatchParser.BatchOp.GroupRows | _: BatchParser.BatchOp.GroupCols |
          _: BatchParser.BatchOp.UngroupRows | _: BatchParser.BatchOp.UngroupCols |
          _: BatchParser.BatchOp.SetPageSetup | _: BatchParser.BatchOp.SetHeaderFooter |
          _: BatchParser.BatchOp.AddConditionalFormat =>
        false

  /**
   * `UNSUPPORTED_IN_STREAM` (exit 2) listing the offending ops as `[index op, …]`, located at the
   * first of them.
   */
  private def refusal(rejects: Vector[ScopedOp], reason: String): CliException =
    val listed = rejects.map(s => s"${s.index} ${OpRegistry.nameOf(s.op)}").mkString(", ")
    CliException(
      CliError(
        ErrorCode.UNSUPPORTED_IN_STREAM,
        s"ops [$listed] $reason; drop --stream to apply them in memory",
        hint = Some("drop --stream to apply them in memory"),
        location = rejects.headOption.map(first => Location.none.copy(opIndex = Some(first.index)))
      )
    )

  /** Raise [[refusal]] when there is anything to refuse. */
  private def refuse(rejects: Vector[ScopedOp], reason: String): IO[Unit] =
    if rejects.isEmpty then IO.unit else IO.raiseError(refusal(rejects, reason))

  /** GH-714: ops setting a field `--stream` refuses (`"array": true` on putf). */
  private def refuseStreamRefusedFields(scoped: Vector[ScopedOp]): IO[Unit] =
    val rejects = scoped.filter(s => OpRegistry.streamRefusedFieldsSet(s.op).nonEmpty)
    val fields = rejects.flatMap(s => OpRegistry.streamRefusedFieldsSet(s.op)).distinct
    refuse(
      rejects,
      s"set ${fields.map(f => s"'$f'").mkString(", ")}, which streaming mode cannot apply"
    )

  /** Ops this writer has no arm for. */
  private def refuseNonStreamable(scoped: Vector[ScopedOp]): IO[Unit] =
    refuse(scoped.filterNot(s => isStreamable(s.op)), "are not supported in streaming mode")

  /**
   * The sheets an op names itself: its `sheet` key and the qualifier of each target ref. The parser
   * has already refused an op whose two disagree, so this has at most one distinct element.
   */
  private def namedSheets(s: ScopedOp): Vector[SheetName] =
    val qualified = OpRegistry.targetRefs(s.op).flatMap(r => OpRegistry.qualifiedSheet(r).toList)
    (s.sheet.toList ++ qualified).toVector.distinct

  /**
   * Ops whose `sheet` key or qualified target ref names a sheet other than the streamed one, each
   * name matched among `names` as the in-memory path matches it (#752: exact, else ignoring case).
   */
  private def refuseOtherSheets(
    scoped: Vector[ScopedOp],
    names: Vector[SheetName],
    streamed: String
  ): IO[Unit] =
    def elsewhere(name: SheetName): Boolean =
      Resolve.resolveAmong(names, name).fold(_ => name.value, _.value) != streamed
    val rejects = scoped.filter(s => namedSheets(s).exists(elsewhere))
    val others = rejects.flatMap(namedSheets).filter(elsewhere).map(_.value).distinct
    refuse(
      rejects,
      s"target ${others.mkString(", ")} rather than the streamed worksheet '$streamed', " +
        "which is not supported in streaming mode"
    )

  /**
   * The one worksheet a streamed batch writes, as `(sheet name, worksheet part path)`, from
   * `workbook.xml` alone and before any byte is written (ADR-017 invariant 2):
   *
   *   - with `-s`: THE sheet rule's step 2 ([[resolveSheetTarget]]); the caller then refuses by
   *     index every op naming another sheet ([[refuseOtherSheets]])
   *   - without `-s`: each op's sheet as the in-memory path resolves it, in document order — its
   *     `sheet` key or qualified target ref, else the only sheet of a single-sheet book — failing
   *     at the first op that cannot be placed exactly as in memory (`BATCH_OP_FAILED` at the op's
   *     index: a sheet that does not exist, or `SHEET_REQUIRED` for an unscoped op on a multi-sheet
   *     book). Ops that all resolve to one sheet stream to it; ops resolving to two or more are
   *     refused by index (`UNSUPPORTED_IN_STREAM`): one streamed batch writes one worksheet.
   */
  private def resolveBatchSheet(
    sourcePath: Path,
    meta: LightMetadata,
    sheetNameOpt: Option[String],
    scoped: Vector[ScopedOp],
    config: ReaderConfig
  ): IO[(String, String)] =
    sheetNameOpt match
      case Some(_) => resolveSheetTargetIn(sourcePath, meta, sheetNameOpt, None, "batch", config)
      case None =>
        for
          resolved <- scoped.traverse(opSheetInMemory(meta, _))
          name <- resolved.distinct match
            case Vector(single) => IO.pure(single)
            case Vector() =>
              // Nothing to place: the verb-level rule, as an empty in-memory batch would see it
              IO.fromEither(Resolve.sheetName(meta, None, None, "batch").left.map(CliException(_)))
            case many =>
              IO.raiseError(
                refusal(
                  scoped,
                  s"target different sheets (${many.map(_.value).mkString(", ")}); a streamed " +
                    "batch writes one worksheet — pass -s to choose it"
                )
              )
          path <- worksheetPath(sourcePath, name.value, config)
        yield (name.value, path)

  /**
   * One op's sheet exactly as [[Resolve.forOp]] resolves it in memory with no batch default: the
   * sheet the op names, else the only sheet; the two failures are the ones `applyScoped` would
   * raise for that op, so the refusal reads the same on both paths.
   */
  private def opSheetInMemory(meta: LightMetadata, s: ScopedOp): IO[SheetName] =
    val names = meta.sheets.map(_.name)
    def failed(cause: CliException): IO[SheetName] = IO.raiseError(BatchParser.opFailed(s, cause))
    namedSheets(s).headOption.orElse(Resolve.only(meta)) match
      case Some(name) =>
        Resolve.resolveAmong(names, name).fold(e => failed(CliException(e)), IO.pure)
      case None =>
        val verb = s"batch ${OpRegistry.nameOf(s.op)}"
        failed(CliException(Resolve.sheetRequired(verb, names.map(_.value))))

  /**
   * Build streaming batch patches from batch operations.
   *
   * Separates operations into:
   *   - Cell patches (SetValue, SetStyle, SetStyleAndValue)
   *   - Worksheet metadata (columns, merges, row properties)
   *   - Updated styles.xml (if style operations present)
   *
   * @return
   *   (cellPatches, updatedStylesXml, worksheetMetadata, summary)
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private def buildStreamingBatchPatches(
    sourcePath: Path,
    worksheetPath: String,
    ops: Vector[ScopedOp],
    batchErrors: Boolean = true,
    config: ReaderConfig = ReaderConfig.default
  ): IO[
    (
      Map[ARef, StreamingTransform.CellPatch],
      StyleChanges,
      StreamingTransform.WorksheetMetadata,
      String,
      Vector[OffGridRef],
      Map[ARef, ScopedOp]
    )
  ] =
    val fileStyles = IO.blocking(WorkbookFile.binary(sourcePath, config)).flatMap {
      case true => MemoryGuard.writer.withStreamLimits(config).loadStyles(sourcePath).map(Some(_))
      case false => IO.pure(None)
    }
    fileStyles.flatMap { binaryStyles =>
      IO.blocking {
        val isBinary = binaryStyles.nonEmpty
        val stylesXml =
          if isBinary then ""
          else
            scala.util.Using.resource(new ZipFile(sourcePath.toFile)) { zip =>
              Option(zip.getEntry("xl/styles.xml")).fold(minimalStylesXml)(entry =>
                scala.util.Using.resource(zip.getInputStream(entry))(in =>
                  new String(in.readAllBytes(), StandardCharsets.UTF_8)
                )
              )
            }
        val plainOps = ops.map(_.op)
        val needsColumnMetadata = plainOps.exists {
          case BatchParser.BatchOp.ColWidth(_, _) | BatchParser.BatchOp.ColHide(_) |
              BatchParser.BatchOp.ColShow(_) =>
            true
          case _ => false
        }
        val targetRows = plainOps.collect {
          case BatchParser.BatchOp.RowHeight(rowNum, _) => Row.from1(rowNum)
          case BatchParser.BatchOp.RowHide(rowNum) => Row.from1(rowNum)
          case BatchParser.BatchOp.RowShow(rowNum) => Row.from1(rowNum)
        }.toSet
        val touchesMerges = plainOps.exists {
          case _: BatchParser.BatchOp.Merge | _: BatchParser.BatchOp.Unmerge => true
          case _ => false
        }
        val allCells = CellRange(ARef.from0(0, 0), ARef.from0(Column.MaxIndex0, Row.MaxIndex0))
        val layout =
          Option.when(isBinary && (needsColumnMetadata || targetRows.nonEmpty || touchesMerges))(
            readResult(
              XlsbStreamEdits.scanLayout(
                sourcePath,
                worksheetPath,
                needsColumnMetadata,
                targetRows,
                if touchesMerges then Vector(allCells) else Vector.empty,
                config
              )
            )
          )
        val existingMetadata =
          if isBinary then
            layout.fold(ExistingWorksheetMetadata(Map.empty, Map.empty))(l =>
              ExistingWorksheetMetadata(l.columns, l.rows)
            )
          else
            readExistingWorksheetMetadata(
              sourcePath,
              worksheetPath,
              needsColumnMetadata,
              targetRows
            )
        // Every cell a formatted write lands on: its existing xf decides the outcome (GH-560), so
        // read those xfs once, without materializing the worksheet.
        val formattedRefs = plainOps.flatMap(formattedTargets).toSet
        val existingStyles =
          if formattedRefs.nonEmpty then
            if isBinary then
              readResult(
                XlsbStreamEdits.scanStyles(sourcePath, worksheetPath, formattedRefs, config)
              )
            else scanExistingStyles(sourcePath, worksheetPath, formattedRefs)
          else Map.empty[ARef, Int]
        // GH-1002: only a value write creates a cell that takes its row's or column's style; a
        // style op on an empty position starts from the default, as the in-memory batch does
        val valueWriteRefs = plainOps
          .filter {
            case _: BatchParser.BatchOp.Style => false
            case _ => true
          }
          .flatMap(formattedTargets)
          .toSet
        val inheritedStyles =
          inheritedAxisStyles(
            sourcePath,
            worksheetPath,
            valueWriteRefs -- existingStyles.keySet,
            isBinary,
            config
          )
        // GH-935: the cells holding content inside each merged range, read once: a merge whose
        // upper-left cell is empty moves the first of them there and rewrites its readers, which a
        // stream cannot do, so that case is refused rather than diverging from the in-memory merge
        val mergeRanges = plainOps.collect { case BatchParser.BatchOp.Merge(r) =>
          parseArea(r)
        }.flatten
        // GH-935 review: the file's merged areas, when the batch merges or unmerges: a new merge
        // absorbs every merge it touches, so no two <mergeCell> entries ever overlap
        val sourceMerges =
          if isBinary then layout.fold(Set.empty[CellRange])(_.merges)
          else if touchesMerges then scanMergedRanges(sourcePath, worksheetPath)
          else Set.empty[CellRange]
        // GH-935 review 2: replay the batch's merges and unmerges first, so every merge's GROWN
        // range is known before the worksheet is read: the cells, arrays and links the decisions
        // below need are scanned over those ranges, not over the requested ones
        def grownOver(merges: Set[CellRange], r: CellRange): CellRange =
          SheetEdits.mergeTarget(com.tjclp.xl.sheets.Sheet("stream").copy(mergedRanges = merges), r)
        val mergeTargets = plainOps
          .foldLeft((sourceMerges, Vector.empty[CellRange])) {
            case ((live, acc), BatchParser.BatchOp.Merge(r)) =>
              parseArea(r).filter(a => a.start != a.end).fold((live, acc)) { requested =>
                val t = grownOver(live, requested)
                (live.filterNot(_.intersects(t)) + t, acc :+ t)
              }
            case ((live, acc), BatchParser.BatchOp.Unmerge(r)) =>
              // GH-935 review 3: an unmerge removes every merged area it touches
              (parseArea(r).fold(live)(u => live.filterNot(_.intersects(u))), acc)
            case (state, _) => state
          }
          ._2
        val mergeContext =
          if mergeTargets.nonEmpty then
            if isBinary then
              readResult(
                XlsbStreamEdits
                  .mergeContext(sourcePath, worksheetPath, mergeTargets ++ mergeRanges, config)
              )
            else scanMergeContext(sourcePath, worksheetPath, mergeTargets ++ mergeRanges)
          else StreamingTransform.MergeContext(Set.empty, Vector.empty, Vector.empty)
        val filledInMerges = mergeContext.filled
        val liveMerges = mutable.Set[CellRange]() ++ sourceMerges

        // Accumulate patches and metadata
        val cellPatches = mutable.Map[ARef, StreamingTransform.CellPatch]()
        val mergeClears = mutable.Map.empty[ARef, ScopedOp]
        val contentAreas = plainOps.flatMap(contentTargets)
        var liveSpills =
          if contentAreas.nonEmpty then
            spills(sourcePath, worksheetPath, contentAreas, isBinary, config)
          else Vector.empty
        val clearedSpills = mutable.ListBuffer[CellRange]()
        val columns = mutable.Map[Column, ColumnProperties]() ++ existingMetadata.columns
        val rowProps = mutable.Map[Row, RowProperties]() ++ existingMetadata.rowProps
        val summaryLines = mutable.ListBuffer[String]()
        // GH-628: the cells a dragged putf wrote #REF! into for an off-grid reference
        val offGrid = mutable.ListBuffer[OffGridRef]()
        val existingStyleCache = mutable.Map[Int, CellStyle]()
        val addedStyleIds = mutable.Map[(Option[Int], String), Int]()
        val appended = mutable.ArrayBuffer.empty[(Option[Int], CellStyle)]
        // The xfs this batch appended, by id: a later op that merges onto a cell an earlier op
        // styled reads the cell's style from here, not from the file
        val addedStyles = mutable.Map[Int, CellStyle]()

        var currentStylesXml = stylesXml
        var stylesModified = false

        /** The file's xf `styleId`, decoded once. */
        def fileStyleById(styleId: Int): CellStyle =
          existingStyleCache.getOrElseUpdate(
            styleId,
            binaryStyles.fold(StylePatcher.getStyle(stylesXml, styleId))(table =>
              Right(table.styleAt(styleId))
            ) match
              case Right(Some(style)) => style
              case Right(None) =>
                throw new Exception(s"Existing style ID $styleId was not found")
              case Left(e) =>
                throw new Exception(s"Failed to read existing style: ${e.message}")
          )

        def existingStyleOf(ref: ARef): (Option[Int], CellStyle) =
          val styleIdOpt = existingStyles.get(ref).orElse(inheritedStyles.get(ref))
          (styleIdOpt, styleIdOpt.map(fileStyleById).getOrElse(CellStyle.default))

        /**
         * The style a cell has at this point of the batch — the xf an earlier op in this batch gave
         * it, else its xf in the file — which is what the in-memory arms see when they read
         * `getCellStyle` after the ops before them have applied.
         */
        def currentStyleOf(ref: ARef): CellStyle = currentStyleIdOf(ref)._2

        /** [[currentStyleOf]] with the xf id it came from, if any. */
        def currentStyleIdOf(ref: ARef): (Option[Int], CellStyle) =
          def byId(id: Int): CellStyle = addedStyles.getOrElse(id, fileStyleById(id))
          cellPatches.get(ref) match
            case Some(StreamingTransform.CellPatch.SetStyle(id)) => (Some(id), byId(id))
            case Some(StreamingTransform.CellPatch.SetStyleAndValue(id, _)) => (Some(id), byId(id))
            case _ => existingStyleOf(ref)

        def registerStyle(cellStyle: CellStyle, base: Option[Int]): Int =
          addedStyleIds.getOrElseUpdate(
            (if isBinary then base else None, cellStyle.canonicalKey),
            if isBinary then
              val st = binaryStyles.getOrElse(WorkbookStyles.default)
              val same = base
                .filter(id => st.styleAt(id).contains(cellStyle))
                .orElse(Option.when(base.isEmpty)(st.cellStyles.indexOf(cellStyle)).filter(_ >= 0))
              same.getOrElse {
                val id = st.cellStyles.size + appended.size
                appended += base -> cellStyle; addedStyles(id) = cellStyle; id
              }
            else
              StylePatcher.addStyle(currentStylesXml, cellStyle) match
                case Right((updatedStyles, addedStyleId)) =>
                  currentStylesXml = updatedStyles
                  stylesModified = true
                  addedStyles(addedStyleId) = cellStyle
                  addedStyleId
                case Left(e) => throw new Exception(s"Failed to add style: ${e.message}")
          )

        /**
         * The xf a formatted write lands on — identical to the in-memory path (ADR-017 invariant 4,
         * GH-560): an Explicit hint replaces the numFmt on the cell's existing style, keeping its
         * font, fill and borders (the `applyNumFmt` path); an Inferred one applies only onto a
         * General cell and otherwise leaves the cell's xf as it is (`Sheet.put`'s merge rule).
         */
        def formattedStyleId(ref: ARef, numFmt: NumFmt, hint: FormatHint): Int =
          val (existingId, existingStyle) = currentStyleIdOf(ref)
          // GH-1002: a new cell's row/column style yields to a typed date, percent or currency. A
          // cell an earlier op of this batch wrote already exists, with the style that op gave it,
          // as it does in memory.
          val inherited =
            !existingStyles.contains(ref) && !cellPatches.contains(ref) &&
              inheritedStyles.contains(ref)
          (hint, existingId) match
            case (FormatHint.Inferred, Some(id))
                if !com.tjclp.xl.ops.FormatHint.inferredApplies(
                  existingStyle.numFmt,
                  numFmt,
                  inherited
                ) =>
              id
            // The clone source must be an xf the file holds: an id this batch appended is not
            // one yet (XLSB's addStyle refuses it), so the base is the file's or the axis's xf
            case _ => registerStyle(existingStyle.withNumFmt(numFmt), existingStyleOf(ref)._1)

        /**
         * An unformatted write: the cell keeps the xf it has at this point of the batch. When an
         * earlier op of this batch styled it, that xf rides along, as `Sheet.put` keeps an existing
         * cell's style in memory; otherwise the file's xf (or, for a new cell, its row's or
         * column's, GH-1002) applies when the patch is written.
         */
        def plainValuePatch(ref: ARef, value: CellValue): StreamingTransform.CellPatch =
          cellPatches.get(ref) match
            case Some(StreamingTransform.CellPatch.SetStyle(id)) =>
              StreamingTransform.CellPatch.SetStyleAndValue(id, value)
            case Some(StreamingTransform.CellPatch.SetStyleAndValue(id, _)) =>
              StreamingTransform.CellPatch.SetStyleAndValue(id, value)
            case _ => StreamingTransform.CellPatch.SetValue(value, preserveStyle = true)

        def applyOp(scoped: ScopedOp): Unit =
          val hint = scoped.hint
          scoped.op match
            case BatchParser.BatchOp.Put(refStr, cellValue, formatOpt) =>
              val ref = ARef.parse(refStr) match
                case Right(r) => r
                case Left(e) => throw new Exception(s"Invalid ref '$refStr': $e")
              formatOpt match
                case Some(numFmt) =>
                  val styleId = formattedStyleId(ref, numFmt, hint)
                  cellPatches(ref) =
                    StreamingTransform.CellPatch.SetStyleAndValue(styleId, cellValue)
                case None =>
                  cellPatches(ref) = plainValuePatch(ref, cellValue)
              summaryLines += s"  PUT $refStr = $cellValue"

            case BatchParser.BatchOp.PutFormula(refStr, formula, formatOpt, _) =>
              val ref = ARef.parse(refStr) match
                case Right(r) => r
                case Left(e) => throw new Exception(s"Invalid ref '$refStr': $e")
              val formulaText = CellValue.canonicalFormulaText(formula)
              val formulaValue = CellValue.Formula(formulaText, None)
              formatOpt match
                case Some(numFmt) =>
                  // GH-356: a putf format is always explicit — replace the numFmt, keep the font
                  val styleId = formattedStyleId(ref, numFmt, FormatHint.Explicit)
                  cellPatches(ref) =
                    StreamingTransform.CellPatch.SetStyleAndValue(styleId, formulaValue)
                case None =>
                  cellPatches(ref) = plainValuePatch(ref, formulaValue)
              summaryLines += s"  PUTF $refStr = $formula"

            case BatchParser.BatchOp.PutFormulaDragging(rangeStr, formula, fromRef, formatOpt) =>
              // Parse formula and apply with shifting (same as non-streaming batch mode)
              val fromARef = ARef.parse(fromRef) match
                case Right(r) => r
                case Left(e) => throw new Exception(s"Invalid 'from' ref '$fromRef': $e")
              val range = CellRange.parse(rangeStr) match
                case Right(r) => r
                case Left(e) => throw new Exception(s"Invalid range '$rangeStr': $e")
              // The TExpr the shift needs (BatchParser.dragExpression: total, typed FORMULA_ERROR)
              val parsedExpr = BatchParser.dragExpression(formula) match
                case Right(expr) => expr
                case Left(err) => throw CliException(CliError.fromXLError(err, None))

              // Apply formula with shifting; GH-356: the explicit format lands on each cell's own xf
              val startCol = Column.index0(fromARef.col)
              val startRow = Row.index0(fromARef.row)

              range.cells.foreach { targetRef =>
                val colDelta = Column.index0(targetRef.col) - startCol
                val rowDelta = Row.index0(targetRef.row) - startRow
                val shifted = FormulaShifter.shiftReporting(parsedExpr, colDelta, rowDelta)
                if shifted.anyVoided then offGrid += OffGridRef(targetRef, shifted.voided)
                val shiftedFormula = FormulaPrinter.printFileForm(shifted.expr)
                val formulaValue = CellValue.Formula(shiftedFormula, None)
                cellPatches(targetRef) = formatOpt match
                  case Some(numFmt) =>
                    val styleId = formattedStyleId(targetRef, numFmt, FormatHint.Explicit)
                    StreamingTransform.CellPatch.SetStyleAndValue(styleId, formulaValue)
                  case None =>
                    plainValuePatch(targetRef, formulaValue)
              }
              summaryLines += s"  PUTF $rangeStr = $formula (from $fromRef, ${range.cells.size} formulas)"

            case BatchParser.BatchOp.PutFormulas(rangeStr, formulas, formatOpt) =>
              val range = CellRange.parse(rangeStr) match
                case Right(r) => r
                case Left(e) => throw new Exception(s"Invalid range '$rangeStr': $e")
              val cells = range.cellsRowMajor.toVector
              if cells.length != formulas.length then
                throw new Exception(
                  s"Range $rangeStr has ${cells.length} cells but ${formulas.length} formulas provided"
                )
              // GH-356: the explicit format lands on each cell's own xf (font kept, numFmt replaced)
              cells.zip(formulas).foreach { case (ref, formula) =>
                val formulaText = CellValue.canonicalFormulaText(formula)
                val formulaValue = CellValue.Formula(formulaText, None)
                cellPatches(ref) = formatOpt match
                  case Some(numFmt) =>
                    val styleId = formattedStyleId(ref, numFmt, FormatHint.Explicit)
                    StreamingTransform.CellPatch.SetStyleAndValue(styleId, formulaValue)
                  case None =>
                    plainValuePatch(ref, formulaValue)
              }
              summaryLines += s"  PUTF $rangeStr = [${formulas.length} formulas]"

            case BatchParser.BatchOp.PutValues(rangeStr, values) =>
              val range = CellRange.parse(rangeStr) match
                case Right(r) => r
                case Left(e) => throw new Exception(s"Invalid range '$rangeStr': $e")
              val cells = range.cellsRowMajor.toVector
              if cells.length != values.length then
                throw new Exception(
                  s"Range $rangeStr has ${cells.length} cells but ${values.length} values provided"
                )
              // The op-level `format` (GH-416) is the Explicit hint for every element; detected
              // formats inside the array are Inferred (GH-560)
              cells.zip(values).foreach { case (ref, pv) =>
                pv.format match
                  case Some(numFmt) =>
                    val styleId = formattedStyleId(ref, numFmt, hint)
                    cellPatches(ref) =
                      StreamingTransform.CellPatch.SetStyleAndValue(styleId, pv.cellValue)
                  case None =>
                    cellPatches(ref) = plainValuePatch(ref, pv.cellValue)
              }
              summaryLines += s"  PUT $rangeStr = [${values.length} values]"

            case BatchParser.BatchOp.Style(rangeStr, props) =>
              val range = CellRange.parse(rangeStr) match
                case Right(r) => r
                case Left(e) => throw new Exception(s"Invalid range '$rangeStr': $e")

              // The op's properties as a style, built as StyleBuilder would
              val overlay = buildCellStyleFromPropsSync(props)

              // `replace`: every cell gets the overlay as its whole xf. Otherwise (the default) the
              // overlay is laid over each cell's CURRENT style — the xf an earlier op in this batch
              // gave it, else its xf in the file — through the very merge the in-memory arm uses, so
              // a `put … "format":"percent"` followed by `style … "bold":true` is bold AND percent
              // on both paths (ADR-017 invariant 2)
              def styleIdFor(ref: ARef): Int =
                if props.replace then registerStyle(overlay, None)
                else
                  registerStyle(
                    StyleBuilder.mergeStyles(
                      currentStyleOf(ref),
                      overlay,
                      clearIndent = props.indent.contains(0)
                    ),
                    existingStyles.get(ref)
                  )

              // Apply to all cells in range, keeping any value an earlier op wrote
              range.cells.foreach { ref =>
                val styleId = styleIdFor(ref)
                cellPatches(ref) = cellPatches.get(ref) match
                  case Some(StreamingTransform.CellPatch.SetValue(value, _)) =>
                    StreamingTransform.CellPatch.SetStyleAndValue(styleId, value)
                  case Some(StreamingTransform.CellPatch.SetStyleAndValue(_, value)) =>
                    StreamingTransform.CellPatch.SetStyleAndValue(styleId, value)
                  case _ =>
                    StreamingTransform.CellPatch.SetStyle(styleId)
              }
              summaryLines += s"  STYLE $rangeStr"

            case BatchParser.BatchOp.Merge(rangeStr)
                if parseArea(rangeStr)
                  .exists(r => r.start == r.end && !liveMerges.exists(_.contains(r.start))) =>
              // GH-935 review 4: a single cell is nothing to merge, as in Excel
              summaryLines += s"  MERGE $rangeStr (a single cell: nothing to merge)"

            case BatchParser.BatchOp.Merge(rangeStr) =>
              val requested = parseArea(rangeStr).getOrElse(
                throw new Exception(s"Invalid range '$rangeStr'")
              )
              // the merge covers the bounding box of every merged area it touches, as in memory
              val range = grownOver(liveMerges.toSet, requested)
              // GH-935: what each cell holds at this point of the batch: an earlier op's value patch
              // decides, else the file (less what an earlier merge or spill release emptied)
              def holdsValue(ref: ARef): Boolean = cellPatches.get(ref) match
                case Some(StreamingTransform.CellPatch.SetValue(v, _)) => v != CellValue.Empty
                case Some(StreamingTransform.CellPatch.SetStyleAndValue(_, v)) =>
                  v != CellValue.Empty
                case _ =>
                  filledInMerges.contains(ref) && !clearedSpills.exists(_.contains(ref))
              val hiddenCells = SheetEdits.hiddenByMerge(range)
              def refuse(why: String): Nothing =
                throw CliException(
                  CliError(
                    ErrorCode.UNSUPPORTED_IN_STREAM,
                    s"merge $rangeStr (merging ${range.toA1}): $why, which streaming mode cannot " +
                      "do; drop --stream to apply it in memory",
                    hint = Some("drop --stream to apply it in memory")
                  )
                )
              // GH-935 review 2: the stream applies a merge only where the in-memory merge would do
              // exactly what it can (clear values); anything else is refused before a byte is written
              mergeContext.arrays.find(_.intersects(range)).foreach { a =>
                refuse(
                  s"it intersects the array formula or data table at ${a.toA1} (Excel refuses a " +
                    "legacy array or data table; a dynamic spill must be released and re-evaluated)"
                )
              }
              val hiddenFilled =
                (filledInMerges.iterator ++ cellPatches.keysIterator)
                  .filter(r => hiddenCells.exists(_.contains(r)))
                  .exists(holdsValue)
              if !holdsValue(range.start) && hiddenFilled then
                refuse(
                  s"the upper-left cell ${range.start.toA1} is empty, so Excel moves the first " +
                    "non-empty cell of the range into it and points its readers there"
                )
              mergeContext.links.find(l => hiddenCells.exists(_.intersects(l))).foreach { l =>
                refuse(
                  s"the cells it hides carry the hyperlink at ${l.toA1}, which must be removed"
                )
              }
              liveMerges.filterInPlace(m => !m.intersects(range))
              liveMerges += range
              // GH-935: the cells the merge hides lose their contents, as Excel's Merge Cells
              // clears them (each keeps its style). GH-935 review 3: the patch map IS the state of
              // every touched cell, so each hidden cell holding a value is set to empty (a file cell
              // by an empty-value patch, a cell only an earlier op created by dropping its patch);
              // a cell already empty is left alone, and a later op's value still replaces the patch.
              (cellPatches.keysIterator ++ filledInMerges.iterator).toVector.distinct
                .filter(r => hiddenCells.exists(_.contains(r)) && holdsValue(r))
                .foreach { ref =>
                  mergeClears.update(ref, scoped)
                  val inFile = filledInMerges.contains(ref)
                  cellPatches.get(ref) match
                    case Some(StreamingTransform.CellPatch.SetStyle(styleId)) =>
                      cellPatches(ref) =
                        StreamingTransform.CellPatch.SetStyleAndValue(styleId, CellValue.Empty)
                    case Some(StreamingTransform.CellPatch.SetStyleAndValue(styleId, _)) =>
                      cellPatches(ref) =
                        if inFile then
                          StreamingTransform.CellPatch.SetStyleAndValue(styleId, CellValue.Empty)
                        else StreamingTransform.CellPatch.SetStyle(styleId)
                    case Some(StreamingTransform.CellPatch.SetValue(_, _)) =>
                      if inFile then
                        cellPatches(ref) = StreamingTransform.CellPatch.SetValue(CellValue.Empty)
                      else cellPatches -= ref
                    case _ =>
                      cellPatches(ref) = StreamingTransform.CellPatch.SetValue(CellValue.Empty)
                }
              val absorbed = if range == requested then "" else s" (merged ${range.toA1})"
              summaryLines += s"  MERGE $rangeStr$absorbed"

            case BatchParser.BatchOp.Unmerge(rangeStr) =>
              val range = parseArea(rangeStr).getOrElse(
                throw new Exception(s"Invalid range '$rangeStr'")
              )
              // GH-935 review 3: every merged area the range touches, as Excel unmerges a selection
              liveMerges.filterInPlace(m => !m.intersects(range))
              summaryLines += s"  UNMERGE $rangeStr"

            case BatchParser.BatchOp.ColWidth(colStr, width) =>
              val col = Column.fromLetter(colStr) match
                case Right(c) => c
                case Left(e) => throw new Exception(s"Invalid column '$colStr': $e")
              columns(col) = columns.getOrElse(col, ColumnProperties()).withWidth(width)
              summaryLines += s"  COLWIDTH $colStr = $width"

            case BatchParser.BatchOp.RowHeight(rowNum, height) =>
              val row = Row.from1(rowNum)
              rowProps(row) = rowProps.getOrElse(row, RowProperties()).copy(height = Some(height))
              summaryLines += s"  ROWHEIGHT $rowNum = $height"

            case BatchParser.BatchOp.ColHide(colStr) =>
              val col = Column.fromLetter(colStr) match
                case Right(c) => c
                case Left(e) => throw new Exception(s"Invalid column '$colStr': $e")
              val existing = columns.getOrElse(col, ColumnProperties())
              columns(col) = existing.copy(hidden = true)
              summaryLines += s"  COL-HIDE $colStr"

            case BatchParser.BatchOp.ColShow(colStr) =>
              val col = Column.fromLetter(colStr) match
                case Right(c) => c
                case Left(e) => throw new Exception(s"Invalid column '$colStr': $e")
              val existing = columns.getOrElse(col, ColumnProperties())
              columns(col) = existing.copy(hidden = false)
              summaryLines += s"  COL-SHOW $colStr"

            case BatchParser.BatchOp.RowHide(rowNum) =>
              val row = Row.from1(rowNum)
              val existing = rowProps.getOrElse(row, RowProperties())
              rowProps(row) = existing.copy(hidden = true)
              summaryLines += s"  ROW-HIDE $rowNum"

            case BatchParser.BatchOp.RowShow(rowNum) =>
              val row = Row.from1(rowNum)
              val existing = rowProps.getOrElse(row, RowProperties())
              rowProps(row) = existing.copy(hidden = false)
              summaryLines += s"  ROW-SHOW $rowNum"

            // Every op `isStreamable` rejects was refused by `batch` before any byte was written
            // (UNSUPPORTED_IN_STREAM, by index). Should a caller ever bypass that guard, the failure
            // stays typed — `BATCH_OP_FAILED` by index carrying this text and hint, never a stack
            // trace.
            case other =>
              throw CliException(
                CliError(
                  ErrorCode.UNSUPPORTED_IN_STREAM,
                  s"op '${OpRegistry.nameOf(other)}' is not supported in streaming mode; " +
                    "drop --stream to apply it in memory",
                  hint = Some("drop --stream to apply it in memory")
                )
              )

        // Every failure while applying an op is `BATCH_OP_FAILED` naming the op's 1-based index and
        // name, with the cause's text as the suffix and `location.opIndex` set — the same rewrap the
        // in-memory path applies (`BatchParser.opFailed`), so an agent reads one shape on both paths
        ops.foreach { scoped =>
          try
            val targets = contentTargets(scoped.op)
            val released = StreamingSpills
              .release(liveSpills, targets)
              .fold(spill => throw CliException(CliError.fromSpillBlocked(spill)), identity)
            clearedSpills ++= released.map(_.extent)
            liveSpills = liveSpills.filterNot(released.contains)
            applyOp(scoped)
          catch
            case scala.util.control.NonFatal(cause) =>
              if batchErrors then throw BatchParser.opFailed(scoped, cause)
              else throw cause
        }

        val worksheetMetadata = StreamingTransform.WorksheetMetadata(
          columns = columns.toMap,
          // the whole merge table when the batch touched it: what is left of the file's plus the
          // new ones; every file merge no longer present is removed
          addMerges = if touchesMerges then liveMerges.toSet else Set.empty,
          removeMerges = if touchesMerges then sourceMerges -- liveMerges else Set.empty,
          rowProps = rowProps.toMap,
          clearContents = clearedSpills.toVector
        )

        val updatedStylesXml = if stylesModified then Some(currentStylesXml) else None

        (
          withInheritedAxisStyles(sourcePath, worksheetPath, cellPatches.toMap, isBinary, config),
          if isBinary then StyleChanges.Binary(appended.toVector)
          else StyleChanges.Xml(updatedStylesXml),
          worksheetMetadata,
          summaryLines.mkString("\n"),
          offGrid.toVector,
          mergeClears.iterator.filter { (ref, _) =>
            filledInMerges.contains(ref) ||
            cellPatches.get(ref).flatMap(writtenValue).exists(_ != CellValue.Empty)
          }.toMap
        )
      }
    }

  /** GH-948: the evaluator's name-chain limit (`NameWalk.MaxDepth`); a longer chain is opaque. */
  private val MaxNameChain = 100

  /**
   * GH-948: whether a worksheet's XML holds a shared formula (`t="shared"`), so a streamed `#REF!`
   * text may be the placeholder for an unresolved shared child rather than a stored `#REF!`. Scans
   * the part's bytes in constant memory; a part it cannot find or read answers true.
   */
  private def sharesFormulas(path: Path, sheet: SheetName, config: ReaderConfig): IO[Boolean] =
    worksheetPath(path, sheet.value, config)
      .flatMap { entry =>
        Resource
          .fromAutoCloseable(IO.blocking(new ZipFile(path.toFile)))
          .use { zip =>
            Option(zip.getEntry(entry)) match
              case None => IO.pure(true)
              case Some(part) =>
                Resource
                  .fromAutoCloseable(IO.blocking(zip.getInputStream(part)))
                  .use(in => IO.blocking(containsSharedAttribute(in)))
          }
      }
      .handleError(_ => true)

  private val SharedValues =
    Vector("\"shared\"", "'shared'").map(_.getBytes(StandardCharsets.US_ASCII))

  /** Whether the stream holds a quoted `shared` attribute value, read in fixed-size chunks. */
  private def containsSharedAttribute(in: java.io.InputStream): Boolean =
    val overlap = SharedValues.map(_.length).max - 1
    val buffer = new Array[Byte](64 * 1024 + overlap)
    def found(limit: Int): Boolean =
      SharedValues.exists { needle =>
        (0 to limit - needle.length).exists { i =>
          needle.indices.forall(j => buffer(i + j) == needle(j))
        }
      }
    @scala.annotation.tailrec
    def scan(kept: Int): Boolean =
      val read = in.read(buffer, kept, buffer.length - kept)
      if read <= 0 then false
      else
        val limit = kept + read
        if found(limit) then true
        else
          val keep = math.min(overlap, limit)
          System.arraycopy(buffer, limit - keep, buffer, 0, keep)
          scan(keep)
    scan(0)

  private def writtenValue(patch: StreamingTransform.CellPatch): Option[CellValue] =
    import StreamingTransform.CellPatch
    patch match
      case CellPatch.SetValue(value, _) => Some(value)
      case CellPatch.SetStyleAndValue(_, value) => Some(value)
      case CellPatch.SetStyle(_) => None

  /**
   * GH-948: a streamed write cannot refresh a formula cache. Scan surviving formulas across all
   * sheets only when a merge cleared a value. Later writes can change the same precedent without
   * refreshing its cache. An opaque reference can reach any cleared cell.
   *
   * GH-1069: a cached formula can read a cleared value through uncached formulas, including
   * formulas written by this batch. First check direct reads and note which sheets have uncached
   * formulas. Only if a bridge reads a cleared value and a cache survives do we make one more pass
   * to index reverse dependencies. No scan under `--no-recalc`. Defined names resolve from the
   * workbook's metadata: a name reads what its definition reads, and only a name that is missing,
   * does not parse, or computes its reference is opaque. A formula whose cache the in-memory
   * recalculation pins (a data table, a cached add-in call, a closed external workbook) keeps the
   * same cache either way, so it is skipped.
   *
   * An XLSB source takes the same check over its binary row stream. Its table parts and shared
   * formulas are not inspected here, so a structured reference into a table and a `#REF!` text both
   * count as opaque there: the binary path refuses at least as often as the XML one, never less.
   */
  @SuppressWarnings(
    Array("org.wartremover.warts.Var")
  ) // local to one IO.defer, one sequential scan
  private def refuseStaleMergeCaches(
    path: Path,
    meta: LightMetadata,
    editedSheet: SheetName,
    patches: Map[ARef, StreamingTransform.CellPatch],
    mergeClears: Map[ARef, ScopedOp],
    config: ReaderConfig
  ): IO[Unit] =
    IO.defer {
      mergeClears.minByOption { (ref, op) => (op.index, ref.row.index0, ref.col.index0) } match
        case None => IO.unit
        case Some(firstClear) =>
          sheetTables(path, meta, config).flatMap { tables =>
            def hits(range: CellRange): Option[(ARef, ScopedOp)] =
              if range.cellCount <= mergeClears.size then
                range.cells.flatMap(ref => mergeClears.get(ref).map(ref -> _)).nextOption()
              else mergeClears.iterator.find((ref, _) => range.contains(ref))

            // A skeleton workbook carries the sheet order, names and tables that resolution needs
            val nameBook = Workbook(
              meta.sheets.map(info =>
                Sheet(info.name).copy(tables = tables.getOrElse(info.name, Map.empty))
              ),
              WorkbookMetadata(definedNames = meta.definedNames)
            )
            val names = ValueDependencies.Names(nameBook)
            val opaqueNames = mutable.HashMap.empty[String, Boolean]

            // Conservative across scopes: opaque when any definition of the name is
            def nameOpaqueFrom(name: String, open: Set[String]): Boolean =
              val key = name.toLowerCase(java.util.Locale.ROOT)
              if open.contains(key) || open.sizeIs >= MaxNameChain then true
              else
                opaqueNames.get(key) match
                  case Some(known) => known
                  case None =>
                    val definitions = meta.definedNames.filter(_.name.equalsIgnoreCase(name))
                    val isOpaque = definitions.isEmpty || definitions.exists { definition =>
                      FormulaParser.parseDefinition(definition.formula).toOption.forall { body =>
                        DependencyGraph.containsOpaqueReference(
                          body,
                          (inner, _) => nameOpaqueFrom(inner, open + key)
                        )
                      }
                    }
                    // Unknown names can be distinct for every uncached formula.
                    if definitions.nonEmpty then opaqueNames.update(key, isOpaque)
                    isOpaque

            val nameOpaque: (String, Option[SheetName]) => Boolean =
              (name, _) => nameOpaqueFrom(name, Set.empty)

            // A dynamic call is opaque only when it can reach the target sheet. OFFSET's window
            // stays on its base's sheet, so a written base elsewhere cannot; a spill read (`x#`)
            // reaches only a spill, and a merge over a spill is refused before this scan. INDIRECT
            // and any other dynamic call can read anywhere.
            def dynamicCallOpaque(home: SheetName, target: SheetName)(
              call: TExpr.Call[?]
            ): Boolean =
              call.spec.name match
                case "ANCHORARRAY" => false
                case "OFFSET" =>
                  val base = call.spec.argSpec.toValues(call.args).headOption.flatMap {
                    case ArgValue.Expr(
                          TExpr.Ref(_, _, _) | TExpr.PolyRef(_, _) | TExpr.RangeRef(_, _)
                        ) =>
                      Some(home)
                    case ArgValue.Expr(TExpr.SheetRef(sheet, _, _, _)) => Some(sheet)
                    case ArgValue.Expr(TExpr.SheetPolyRef(sheet, _, _)) => Some(sheet)
                    case ArgValue.Expr(TExpr.SheetRange(sheet, _, _)) => Some(sheet)
                    case ArgValue.Range(TExpr.RangeLocation.Local(_, _)) => Some(home)
                    case ArgValue.Range(TExpr.RangeLocation.CrossSheet(sheet, _, _)) => Some(sheet)
                    case _ => None
                  }
                  base.forall(_.value.equalsIgnoreCase(target.value))
                case _ => true

            val excel = MemoryGuard.writer.withStreamLimits(config)
            val sheets = meta.sheets.map(_.name)
            val edited = sheets.indexOf(editedSheet)
            val bridges = mutable.BitSet.empty
            var affected = false
            var hasCache = false

            def refuse(sheet: Int, ref: ARef, cleared: ARef, op: ScopedOp, why: String) =
              BatchParser.opFailed(
                op,
                CliException(
                  CliError(
                    ErrorCode.UNSUPPORTED_IN_STREAM,
                    s"${sheets(sheet).value}!${ref.toA1} $why ${cleared.toA1}, which the merge clears; " +
                      "drop --stream to refresh its cache",
                    hint = Some("drop --stream to apply it in memory")
                  )
                )
              )

            // Direct checks only need the edited sheet. During the second pass, a value
            // read on any sheet with a bridge can participate in a chain. Read ranges stay
            // compact (even whole columns) and retain the sheet where each name resolves.
            type ReadRows = SheetName => fs2.Stream[IO, com.tjclp.xl.io.RowData]
            def scan(index: Option[MergeCacheIndex], rows: ReadRows): IO[Unit] =
              val sources = index.fold(Vector(edited))(_ =>
                (bridges.iterator ++ Iterator(edited)).toVector.distinct
              )
              val whole = CellRange(ARef.from0(0, 0), ARef.from0(Column.MaxIndex0, Row.MaxIndex0))

              def visitSheet(home: Int): IO[Unit] =
                val sheet = sheets(home)
                val readers = sources.map { source =>
                  val target = sheets(source)
                  source -> ValueDependencies.Reader(
                    None,
                    Some(target),
                    localReads = home == source,
                    names = Some(names),
                    current = Some(sheet)
                  )
                }

                // A dependent whose shared master comes later has unknown reads. A
                // literal #REF! written in the batch has no such dependency.
                def inspect(ref: ARef, formula: CellValue.Formula, placeholder: Boolean): Unit =
                  val cached = formula.cachedValue.isDefined
                  if !cached then bridges += home
                  else hasCache = true
                  val parsed =
                    if placeholder then None else FormulaParser.parse(formula.expression).toOption
                  readers.foreach { (source, reader) =>
                    val opaque = parsed.forall(
                      DependencyGraph.containsOpaqueReference(
                        _,
                        nameOpaque,
                        dynamicCallOpaque(sheet, sheets(source)),
                        column => names.tableRange(column, sheet).isEmpty
                      )
                    )
                    val ranges =
                      if opaque then Iterator.single(whole)
                      else parsed.iterator.flatMap(reader.readRanges(_, Some(ref)))
                    index match
                      case None =>
                        val hit =
                          if opaque then Some(firstClear) else ranges.flatMap(hits).nextOption()
                        hit.foreach { (cleared, op) =>
                          if cached then
                            throw refuse(
                              home,
                              ref,
                              cleared,
                              op,
                              if opaque then "cannot rule out a read of" else "reads"
                            )
                          else affected = true
                        }
                      case Some(graph) =>
                        ranges.foreach(graph.add(source, _, home, ref, cached))
                  }

                val batchFormulas = IO.blocking {
                  if home == edited then
                    patches.foreach { (ref, patch) =>
                      writtenValue(patch) match
                        case Some(f: CellValue.Formula) => inspect(ref, f, placeholder = false)
                        case _ => ()
                    }
                }
                batchFormulas *> sharesFormulas(path, sheet, config).memoize.flatMap { shared =>
                  // Check shared-formula placeholders lazily and at most once per sheet per pass.
                  rows(sheet).chunks
                    .evalMap { chunk =>
                      val checkShared = chunk.exists(_.cells.valuesIterator.exists {
                        case CellValue.Formula("#REF!", _, _) => true
                        case _ => false
                      })
                      (if checkShared then shared else IO.pure(false)).flatMap { hasShared =>
                        IO.blocking {
                          chunk.foreach { row =>
                            row.cells.foreachEntry {
                              case (col, f: CellValue.Formula) =>
                                val at = ARef.from1(col + 1, row.rowIndex)
                                val replaced =
                                  home == edited && patches.get(at).flatMap(writtenValue).isDefined
                                // A pinned add-in or external cache survives editing. A
                                // cache for a function XL lacks does not (#1125).
                                if !replaced && (SheetEvaluator.pinnedCache(f).isEmpty ||
                                    SheetEvaluator.pinnedUntilEdited(f))
                                then inspect(at, f, hasShared && f.expression == "#REF!")
                              case _ => ()
                            }
                          }
                        }
                      }
                    }
                    .compile
                    .drain
                }

              sheets.indices.toList.traverse_(visitSheet)

            // A formula cache may itself be a shared string. Skipping the table
            // would silently turn such a cached reader into an uncached bridge.
            val input: Resource[IO, ReadRows] =
              Resource.eval(IO.blocking(WorkbookFile.binary(path, config))).flatMap {
                case true => Resource.pure(sheet => excel.readSheetStream(path, sheet.value))
                case false =>
                  excel.xmlStrings(path, config).map { lookup => sheet =>
                    excel.readXmlRows(path, sheet.value, None, lookup)
                  }
              }
            input.use { rows =>
              scan(None, rows).flatMap { _ =>
                if !affected || !hasCache then IO.unit
                else
                  Resource.fromAutoCloseable(IO.blocking(new MergeCacheIndex(excel.spillDir))).use {
                    graph =>
                      scan(Some(graph), rows) *> IO.blocking {
                        mergeClears.iterator.foreach { (cleared, op) =>
                          graph.cachedReader(edited, cleared).foreach { (home, ref) =>
                            throw refuse(home, ref, cleared, op, "may indirectly read")
                          }
                        }
                      }
                  }
              }
            }
          }
    }

  /** Part bodies over this size are not read, so the tables they hold stay unresolved (opaque). */
  private val MaxTablePartBytes = 16 * 1024 * 1024

  /**
   * GH-948: each worksheet's tables, from its relationships and table parts alone. A sheet whose
   * tables cannot be read has none here, so a structured reference to them stays opaque.
   */
  private def sheetTables(
    path: Path,
    meta: LightMetadata,
    config: ReaderConfig
  ): IO[Map[SheetName, Map[String, com.tjclp.xl.tables.TableSpec]]] =
    meta.sheets
      .traverse { info =>
        worksheetPath(path, info.name.value, config).attempt.map(info.name -> _.toOption)
      }
      .flatMap { sheetPaths =>
        Resource
          .fromAutoCloseable(IO.blocking(new ZipFile(path.toFile)))
          .use { zip =>
            IO.blocking {
              def readPart(name: String): Option[String] =
                Option(zip.getEntry(name)).flatMap { entry =>
                  scala.util
                    .Using(zip.getInputStream(entry))(_.readNBytes(MaxTablePartBytes + 1))
                    .toOption
                    .filter(_.length <= MaxTablePartBytes)
                    .map(bytes => new String(bytes, StandardCharsets.UTF_8))
                }
              sheetPaths.iterator.flatMap { (sheet, sheetPath) =>
                sheetPath
                  .flatMap(p => XlsxReader.worksheetTables(p, readPart).toOption)
                  .filter(_.nonEmpty)
                  .map(sheet -> _)
              }.toMap
            }
          }
      }
      .handleError(_ => Map.empty)

  private def contentTargets(op: BatchParser.BatchOp): Vector[CellRange] =
    import BatchParser.BatchOp.*
    op match
      case Put(ref, _, _) => ARef.parse(ref).toOption.map(r => CellRange(r, r)).toList.toVector
      case PutFormula(ref, _, _, _) =>
        ARef.parse(ref).toOption.map(r => CellRange(r, r)).toList.toVector
      case PutValues(range, _) => CellRange.parse(range).toOption.toList.toVector
      case PutFormulas(range, _, _) => CellRange.parse(range).toOption.toList.toVector
      case PutFormulaDragging(range, _, _, _) => CellRange.parse(range).toOption.toList.toVector
      case _ => Vector.empty

  /**
   * The cells whose existing style an op consults: a `put`/`putf` with a format, a dragged or
   * listed formula range with a format, a `values` array with any formatted element, and a merging
   * (non-`replace`) `style`, which lays its properties over each cell's current style. Unparseable
   * refs are left for the arm to report.
   */
  private def formattedTargets(op: BatchParser.BatchOp): Vector[ARef] =
    def cellsOf(rangeStr: String): Vector[ARef] =
      CellRange.parse(rangeStr).toOption.toList.flatMap(_.cells).toVector
    def cellOf(refStr: String): Vector[ARef] = ARef.parse(refStr).toOption.toList.toVector
    op match
      case BatchParser.BatchOp.Put(refStr, _, Some(_)) => cellOf(refStr)
      case BatchParser.BatchOp.PutValues(rangeStr, values) if values.exists(_.format.isDefined) =>
        cellsOf(rangeStr)
      case BatchParser.BatchOp.PutFormula(refStr, _, Some(_), _) => cellOf(refStr)
      case BatchParser.BatchOp.PutFormulaDragging(rangeStr, _, _, Some(_)) => cellsOf(rangeStr)
      case BatchParser.BatchOp.PutFormulas(rangeStr, _, Some(_)) => cellsOf(rangeStr)
      case BatchParser.BatchOp.Style(rangeStr, props) if !props.replace => cellsOf(rangeStr)
      case _ => Vector.empty

  /** GH-935 review: the merged areas the source worksheet declares. */
  private def scanMergedRanges(sourcePath: Path, worksheetPath: String): Set[CellRange] =
    val normalizedPath =
      val trimmed = worksheetPath.stripPrefix("/")
      if trimmed.startsWith("xl/") then trimmed else s"xl/$trimmed"
    val zipFile = new ZipFile(sourcePath.toFile)
    try
      Option(zipFile.getEntry(normalizedPath)) match
        case Some(entry) => StreamingTransform.scanMergedRanges(zipFile.getInputStream(entry))
        case None => throw new Exception(s"Worksheet not found: $normalizedPath")
    finally zipFile.close()

  /** A range or a single cell (a 1x1 range), as the merge and unmerge ops accept them. */
  private def parseArea(s: String): Option[CellRange] =
    CellRange.parse(s).toOption.orElse(ARef.parse(s).toOption.map(r => CellRange(r, r)))

  /** GH-935 review 2: [[StreamingTransform.MergeContext]] of the source worksheet. */
  private def scanMergeContext(
    sourcePath: Path,
    worksheetPath: String,
    ranges: Vector[CellRange]
  ): StreamingTransform.MergeContext =
    val normalizedPath =
      val trimmed = worksheetPath.stripPrefix("/")
      if trimmed.startsWith("xl/") then trimmed else s"xl/$trimmed"
    val zipFile = new ZipFile(sourcePath.toFile)
    try
      Option(zipFile.getEntry(normalizedPath)) match
        case Some(entry) =>
          StreamingTransform.scanMergeContext(zipFile.getInputStream(entry), ranges)
        case None => throw new Exception(s"Worksheet not found: $normalizedPath")
    finally zipFile.close()

  /**
   * GH-1002: the default xf of the row (else the column) of each of `refs`, which the caller has
   * found hold no cell: the style a cell newly written there takes, as `Sheet.put` gives it in
   * memory. Positions in an unstyled row and column are left out. Reads the column table and the
   * target rows' headers in one pass, from the XML worksheet or the XLSB row stream.
   */
  private def inheritedAxisStyles(
    sourcePath: Path,
    worksheetPath: String,
    refs: Set[ARef],
    binary: Boolean,
    config: ReaderConfig
  ): Map[ARef, Int] =
    if refs.isEmpty then Map.empty
    else
      val meta =
        if binary then
          val layout = readResult(
            XlsbStreamEdits.scanLayout(
              sourcePath,
              worksheetPath,
              true,
              refs.map(_.row),
              config = config
            )
          )
          ExistingWorksheetMetadata(layout.columns, layout.rows)
        else
          val normalizedPath =
            val trimmed = worksheetPath.stripPrefix("/")
            if trimmed.startsWith("xl/") then trimmed else s"xl/$trimmed"
          readExistingWorksheetMetadata(
            sourcePath,
            normalizedPath,
            needsColumns = true,
            targetRows = refs.map(_.row)
          )
      refs.iterator.flatMap { ref =>
        meta.rowProps
          .get(ref.row)
          .flatMap(_.styleId)
          .orElse(meta.columns.get(ref.col).flatMap(_.styleId))
          .map(_.value)
          .filter(_ > 0)
          .map(ref -> _)
      }.toMap

  /**
   * GH-1002: `patches` with each plain value write onto a position that holds no cell given its
   * row's or column's default xf, so a value streamed into a formatted row or column shows that
   * format, as it does in memory and in Excel. A write onto an existing cell keeps that cell's own
   * xf, and an empty value (a clear) creates nothing.
   */
  private def withInheritedAxisStyles(
    sourcePath: Path,
    worksheetPath: String,
    patches: Map[ARef, StreamingTransform.CellPatch],
    binary: Boolean,
    config: ReaderConfig
  ): Map[ARef, StreamingTransform.CellPatch] =
    val candidates = patches.collect {
      case (ref, StreamingTransform.CellPatch.SetValue(v, _)) if v != CellValue.Empty => ref
    }.toSet
    if candidates.isEmpty then patches
    else
      val present =
        if binary then
          readResult(
            XlsbStreamEdits.scanStyles(sourcePath, worksheetPath, candidates, config)
          ).keySet
        else scanExistingStyles(sourcePath, worksheetPath, candidates).keySet
      val inherited =
        inheritedAxisStyles(sourcePath, worksheetPath, candidates -- present, binary, config)
      if inherited.isEmpty then patches
      else
        patches.map {
          case (ref, StreamingTransform.CellPatch.SetValue(v, _)) if inherited.contains(ref) =>
            ref -> StreamingTransform.CellPatch.SetStyleAndValue(inherited(ref), v)
          case other => other
        }

  /** Read style IDs for selected cells without materializing the worksheet. */
  private def scanExistingStyles(
    sourcePath: Path,
    worksheetPath: String,
    refs: Set[ARef]
  ): Map[ARef, Int] =
    val normalizedPath =
      val trimmed = worksheetPath.stripPrefix("/")
      if trimmed.startsWith("xl/") then trimmed else s"xl/$trimmed"
    val zipFile = new ZipFile(sourcePath.toFile)
    try
      Option(zipFile.getEntry(normalizedPath)) match
        case Some(entry) =>
          StreamingTransform.scanExistingStyles(zipFile.getInputStream(entry), refs)
        case None => throw new Exception(s"Worksheet not found: $normalizedPath")
    finally zipFile.close()

  private final case class ExistingWorksheetMetadata(
    columns: Map[Column, ColumnProperties],
    rowProps: Map[Row, RowProperties]
  )

  private final class StopWorksheetScan extends SAXException("stop worksheet scan")

  @SuppressWarnings(Array("org.wartremover.warts.Null"))
  private def readExistingWorksheetMetadata(
    sourcePath: Path,
    worksheetPath: String,
    needsColumns: Boolean,
    targetRows: Set[Row]
  ): ExistingWorksheetMetadata =
    if !needsColumns && targetRows.isEmpty then ExistingWorksheetMetadata(Map.empty, Map.empty)
    else
      val parsedColumns = mutable.Map.empty[Column, ColumnProperties]
      val parsedRows = mutable.Map.empty[Row, RowProperties]
      val pendingRows = mutable.Set.empty[Int] ++ targetRows.map(_.index1)
      // Rows ascend in worksheet XML, so once a row passes the highest target no target is left.
      // Computed once: folding the pending set per row is O(file rows x target rows), which
      // stalls appends of many new rows below a large sheet.
      val maxTargetRow = pendingRows.maxOption.getOrElse(Int.MinValue)

      val zipFile = new ZipFile(sourcePath.toFile)
      try
        val worksheetEntry = zipFile.getEntry(worksheetPath)
        if worksheetEntry == null then
          throw new Exception(s"Worksheet not found while loading metadata: $worksheetPath")

        // GH-350/GH-457: build from the shared hardened factory (doctype-strip + lifted JAXP
        // entity-size limits) instead of re-inlining the XXE posture per-site.
        val parser = XmlSecurity.secureSaxParserFactory().newSAXParser()

        val inputStream =
          XmlSecurity.stripLeadingDoctypeStream(zipFile.getInputStream(worksheetEntry))
        try
          val handler = new DefaultHandler:
            override def startElement(
              uri: String,
              localName: String,
              qName: String,
              attributes: Attributes
            ): Unit =
              val name = if localName.nonEmpty then localName else qName

              if needsColumns && name == "col" then
                parseColumnPropertiesFromAttributes(attributes).foreach {
                  case (minCol, maxCol, props) =>
                    (minCol to maxCol).foreach { index1 =>
                      parsedColumns(Column.from1(index1)) = props
                    }
                }

              if pendingRows.nonEmpty && name == "row" then
                Option(attributes.getValue("r")).flatMap(_.toIntOption).filter(_ > 0).foreach {
                  rowIndex =>
                    if pendingRows.contains(rowIndex) then
                      parsedRows(Row.from1(rowIndex)) = parseRowPropertiesFromAttributes(attributes)
                      pendingRows -= rowIndex
                      if pendingRows.isEmpty then throw new StopWorksheetScan
                    else if rowIndex > maxTargetRow then throw new StopWorksheetScan
                }

              if name == "sheetData" && needsColumns && pendingRows.isEmpty then
                // Column definitions are fully parsed before sheetData.
                throw new StopWorksheetScan

          try parser.parse(inputStream, handler)
          catch case _: StopWorksheetScan => ()
        finally inputStream.close()

        ExistingWorksheetMetadata(parsedColumns.toMap, parsedRows.toMap)
      finally zipFile.close()

  private def parseColumnPropertiesFromAttributes(
    attributes: Attributes
  ): Option[(Int, Int, ColumnProperties)] =
    for
      minCol <- Option(attributes.getValue("min")).flatMap(_.toIntOption).filter(_ > 0)
      maxCol <- Option(attributes.getValue("max")).flatMap(_.toIntOption).filter(_ >= minCol)
    yield
      val width = Option(attributes.getValue("width")).flatMap(_.toDoubleOption)
      val styleId = Option(attributes.getValue("style")).flatMap(_.toIntOption).map(StyleId.apply)
      val outlineLevel =
        Option(attributes.getValue("outlineLevel")).flatMap(_.toIntOption).filter(_ > 0)
      val props = ColumnProperties(
        width = width,
        hidden = isXmlTrue(attributes.getValue("hidden")),
        styleId = styleId,
        outlineLevel = outlineLevel,
        collapsed = isXmlTrue(attributes.getValue("collapsed")),
        // #869 review: a width without customWidth was not set manually (an entry widening)
        customWidth = width.isEmpty || isXmlTrue(attributes.getValue("customWidth"))
      )
      (minCol, maxCol, props)

  private def parseRowPropertiesFromAttributes(attributes: Attributes): RowProperties =
    RowProperties(
      height = Option(attributes.getValue("ht")).flatMap(_.toDoubleOption),
      hidden = isXmlTrue(attributes.getValue("hidden")),
      styleId = Option(attributes.getValue("s")).flatMap(_.toIntOption).map(StyleId.apply),
      outlineLevel =
        Option(attributes.getValue("outlineLevel")).flatMap(_.toIntOption).filter(_ > 0),
      collapsed = isXmlTrue(attributes.getValue("collapsed"))
    )

  private def isXmlTrue(value: String): Boolean =
    Option(value).exists(v => v == "1" || v.equalsIgnoreCase("true"))

  /**
   * Build CellStyle from batch StyleProps (synchronous version for use inside IO.delay).
   *
   * Uses the same approach as StyleBuilder but without IO wrapping.
   */
  private def buildCellStyleFromPropsSync(props: BatchParser.StyleProps): CellStyle =
    import scala.util.chaining.*
    import com.tjclp.xl.cli.ColorParser
    import com.tjclp.xl.styles.alignment.{Align, HAlign, VAlign}
    import com.tjclp.xl.styles.border.{Border, BorderSide, BorderStyle}
    import com.tjclp.xl.styles.fill.Fill
    import com.tjclp.xl.styles.font.{Font, Underline}
    import com.tjclp.xl.styles.numfmt.NumFmt

    // Parse colors
    val bgColor = props.bg.flatMap(s => ColorParser.parse(s).toOption)
    val fgColor = props.fg.flatMap(s => ColorParser.parse(s).toOption)
    val bdrColor = props.borderColor.flatMap(s => ColorParser.parse(s).toOption)

    // Parse alignments
    val hAlign = props.align.flatMap(parseHAlignSync)
    val vAlign = props.valign.flatMap(parseVAlignSync)

    // Parse border styles
    val bdrStyle = props.border.flatMap(parseBorderStyleSync)
    val bdrTopStyle = props.borderTop.flatMap(parseBorderStyleSync)
    val bdrRightStyle = props.borderRight.flatMap(parseBorderStyleSync)
    val bdrBottomStyle = props.borderBottom.flatMap(parseBorderStyleSync)
    val bdrLeftStyle = props.borderLeft.flatMap(parseBorderStyleSync)

    // Parse number format
    val nFmt = props.numFormat.flatMap(parseNumFmtSync)

    // Build font
    val font = Font.default
      .withBold(props.bold)
      .withItalic(props.italic)
      .withUnderline(if props.underline then Underline.Single else Underline.None)
      .pipe(f => fgColor.fold(f)(c => f.withColor(c)))
      .pipe(f => props.fontSize.fold(f)(s => f.withSize(s)))
      .pipe(f => props.fontName.fold(f)(n => f.withName(n)))

    // Build fill
    val fill = bgColor.map(Fill.Solid.apply).getOrElse(Fill.None)

    // Build border
    val cellBorder =
      buildBorderSync(bdrStyle, bdrTopStyle, bdrRightStyle, bdrBottomStyle, bdrLeftStyle, bdrColor)

    // Build alignment
    val alignment = Align.default
      .pipe(a => hAlign.fold(a)(h => a.withHAlign(h)))
      .pipe(a => vAlign.fold(a)(v => a.withVAlign(v)))
      .pipe(a => if props.wrap then a.withWrap() else a)
      .pipe(a => props.indent.fold(a)(a.withIndent))

    CellStyle(
      font = font,
      fill = fill,
      border = cellBorder,
      numFmt = nFmt.getOrElse(NumFmt.General),
      align = alignment
    )

  private def buildBorderSync(
    allSides: Option[com.tjclp.xl.styles.border.BorderStyle],
    top: Option[com.tjclp.xl.styles.border.BorderStyle],
    right: Option[com.tjclp.xl.styles.border.BorderStyle],
    bottom: Option[com.tjclp.xl.styles.border.BorderStyle],
    left: Option[com.tjclp.xl.styles.border.BorderStyle],
    color: Option[com.tjclp.xl.styles.color.Color]
  ): com.tjclp.xl.styles.border.Border =
    import com.tjclp.xl.styles.border.{Border, BorderSide, BorderStyle}
    val base = allSides.getOrElse(BorderStyle.None)
    val topSide = BorderSide(top.getOrElse(base), color)
    val rightSide = BorderSide(right.getOrElse(base), color)
    val bottomSide = BorderSide(bottom.getOrElse(base), color)
    val leftSide = BorderSide(left.getOrElse(base), color)
    if topSide.style == BorderStyle.None && rightSide.style == BorderStyle.None &&
      bottomSide.style == BorderStyle.None && leftSide.style == BorderStyle.None
    then Border.none
    else Border(left = leftSide, right = rightSide, top = topSide, bottom = bottomSide)

  private def parseHAlignSync(s: String): Option[com.tjclp.xl.styles.alignment.HAlign] =
    import com.tjclp.xl.styles.alignment.HAlign
    s.toLowerCase match
      case "left" => Some(HAlign.Left)
      case "center" => Some(HAlign.Center)
      case "right" => Some(HAlign.Right)
      case "justify" => Some(HAlign.Justify)
      case "general" => Some(HAlign.General)
      case _ => None

  private def parseVAlignSync(s: String): Option[com.tjclp.xl.styles.alignment.VAlign] =
    import com.tjclp.xl.styles.alignment.VAlign
    s.toLowerCase match
      case "top" => Some(VAlign.Top)
      case "middle" | "center" => Some(VAlign.Middle)
      case "bottom" => Some(VAlign.Bottom)
      case _ => None

  private def parseBorderStyleSync(s: String): Option[com.tjclp.xl.styles.border.BorderStyle] =
    import com.tjclp.xl.styles.border.BorderStyle
    s.toLowerCase match
      case "none" => Some(BorderStyle.None)
      case "thin" => Some(BorderStyle.Thin)
      case "medium" => Some(BorderStyle.Medium)
      case "thick" => Some(BorderStyle.Thick)
      case "dashed" => Some(BorderStyle.Dashed)
      case "dotted" => Some(BorderStyle.Dotted)
      case "double" => Some(BorderStyle.Double)
      case _ => None

  /**
   * GH-475: streaming numFmt resolution is the SAME function as the in-memory path.
   *
   * This used to be a hand-copied subset ending in `case _ => None`, so a style op carrying a
   * custom code (or any name outside the six it knew) reported success and left the cell General.
   */
  private def parseNumFmtSync(s: String): Option[com.tjclp.xl.styles.numfmt.NumFmt] =
    StyleBuilder.parseNumFmt(s).toOption

  /** Minimal styles.xml for files that don't have one. */
  private val minimalStylesXml: String =
    """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      |<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
      |<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
      |<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
      |<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
      |<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
      |<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
      |</styleSheet>""".stripMargin.replaceAll("\n", "")

  /**
   * A target ref as its optional sheet qualifier and its cell or range; `label` names it in the
   * error (`Invalid reference: …`, `Invalid range: …`).
   */
  private def parseTarget(
    refStr: String,
    label: String
  ): IO[(Option[SheetName], Either[ARef, CellRange])] =
    IO.fromEither(
      RefType
        .parse(refStr)
        .left
        .map(_ => new Exception(s"Invalid $label: $refStr"))
        .map {
          case RefType.Cell(ref) => (None, Left(ref))
          case RefType.Range(range) => (None, Right(range))
          case RefType.QualifiedCell(sheet, ref) => (Some(sheet), Left(ref))
          case RefType.QualifiedRange(sheet, range) => (Some(sheet), Right(range))
        }
    )

  /** The `SHEET_REQUIRED` context for an unqualified target, worded as the in-memory twin's. */
  private def unqualifiedContext(
    verb: String,
    refStr: String,
    target: Either[ARef, CellRange]
  ): String =
    target.fold(
      _ => s"$verb with unqualified ref '$refStr'",
      _ => s"$verb with unqualified range '$refStr'"
    )

  private val relsNamespace =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

  private def resolveSheetPath(
    sourcePath: Path,
    sheetNameOpt: Option[String],
    qualified: Option[SheetName],
    verb: String,
    config: ReaderConfig
  ): IO[String] =
    resolveSheetTarget(sourcePath, sheetNameOpt, qualified, verb, config).map(_._2)

  /**
   * The streamed worksheet as `(sheet name, worksheet part path)`: the name by THE sheet rule over
   * `workbook.xml` ([[Resolve.sheetName]], ADR-017 §2.5 — the ref's qualifier, else `-s`, else the
   * only sheet of a single-sheet book, else `SHEET_REQUIRED`), the part path from
   * `workbook.xml.rels` ([[worksheetPath]]). Lightweight: reads those two parts and each
   * worksheet's opening `<dimension>` only, never cell data.
   */
  private def resolveSheetTarget(
    sourcePath: Path,
    sheetNameOpt: Option[String],
    qualified: Option[SheetName],
    verb: String,
    config: ReaderConfig
  ): IO[(String, String)] =
    readMeta(sourcePath, config).flatMap(
      resolveSheetTargetIn(sourcePath, _, sheetNameOpt, qualified, verb, config)
    )

  /** [[resolveSheetTarget]] over metadata the caller already read. */
  private def resolveSheetTargetIn(
    sourcePath: Path,
    meta: LightMetadata,
    sheetNameOpt: Option[String],
    qualified: Option[SheetName],
    verb: String,
    config: ReaderConfig
  ): IO[(String, String)] =
    for
      name <- IO.fromEither(
        Resolve.sheetName(meta, sheetNameOpt, qualified, verb).left.map(CliException(_))
      )
      path <- worksheetPath(sourcePath, name.value, config)
    yield (name.value, path)

  /**
   * `workbook.xml` (and each sheet's `<dimension>`) as [[LightMetadata]]; unreadable is `IO_READ`.
   */
  private def readMeta(sourcePath: Path, config: ReaderConfig): IO[LightMetadata] =
    MemoryGuard.writer.withStreamLimits(config).readMetadata(sourcePath).adaptError {
      case e: com.tjclp.xl.error.XLException => readFailure(sourcePath, e.error)
    }

  /** An unreadable input is `IO_READ` (exit 3), as on every other verb. */
  private def readFailure(sourcePath: Path, err: XLError): CliException =
    CliException(
      CliError(
        ErrorCode.IO_READ,
        err.message,
        location = Some(Location.file(sourcePath.toString)),
        cause = Some(err)
      )
    )

  /**
   * The worksheet part path of the named sheet: its `<sheet r:id>` in workbook.xml resolved through
   * workbook.xml.rels, with the `sheet<sheetId>.xml` convention as the fallback.
   */
  private def worksheetPath(sourcePath: Path, sheetName: String, config: ReaderConfig): IO[String] =
    IO.blocking(WorkbookFile.binary(sourcePath, config)).flatMap {
      case true => IO.pure(sheetName)
      case false => xmlWorksheetPath(sourcePath, sheetName)
    }
  private def xmlWorksheetPath(sourcePath: Path, sheetName: String): IO[String] =
    IO.delay {
      val zipFile = new ZipFile(sourcePath.toFile)
      try
        val wbEntry = zipFile.getEntry("xl/workbook.xml")
        if wbEntry == null then throw new Exception("Invalid XLSX: missing xl/workbook.xml")

        val content =
          new String(zipFile.getInputStream(wbEntry).readAllBytes(), StandardCharsets.UTF_8)
        XmlSecurity.parseSafe(content, "xl/workbook.xml") match
          case Left(err) =>
            throw new Exception(s"Failed to parse workbook.xml: ${err.message}")
          case Right(wbXml) =>
            val sheets = (wbXml \\ "sheet").collect { case elem: Elem => elem }.toSeq
            val targetSheet = sheets
              .find(sheetElem => (sheetElem \ "@name").text == sheetName)
              .getOrElse(throw new Exception(s"Worksheet not found in workbook.xml: $sheetName"))

            val sheetIdStr = targetSheet \@ "sheetId"
            val sheetId = sheetIdStr.toIntOption.getOrElse {
              throw new Exception(s"Invalid sheetId: $sheetIdStr")
            }
            val rId = targetSheet.attribute(relsNamespace, "id").map(_.text).getOrElse("")

            val relsEntry = Option(zipFile.getEntry("xl/_rels/workbook.xml.rels"))
            val relsMap = relsEntry match
              case None => Map.empty[String, String]
              case Some(entry) =>
                val relsXml =
                  new String(zipFile.getInputStream(entry).readAllBytes(), StandardCharsets.UTF_8)
                XmlSecurity.parseSafe(relsXml, "xl/workbook.xml.rels") match
                  case Left(_) => Map.empty[String, String]
                  case Right(relsElem) =>
                    (relsElem \\ "Relationship").collect { case elem: Elem =>
                      val id = elem \@ "Id"
                      val target = elem \@ "Target"
                      id -> target
                    }.toMap

            val targetPath = relsMap.getOrElse(rId, s"xl/worksheets/sheet$sheetId.xml")
            val normalizedPath =
              val trimmed = if targetPath.startsWith("/") then targetPath.drop(1) else targetPath
              if trimmed.startsWith("xl/") then trimmed else s"xl/$trimmed"

            if zipFile.getEntry(normalizedPath) == null then
              throw new Exception(s"Worksheet not found: $normalizedPath")

            normalizedPath
      finally zipFile.close()
    }
