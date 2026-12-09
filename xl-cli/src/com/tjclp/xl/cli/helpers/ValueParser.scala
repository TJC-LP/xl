package com.tjclp.xl.cli.helpers

import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.cli.read.CellRecord
import com.tjclp.xl.formula.{FormulaParser, ParseError, TExpr}
import com.tjclp.xl.formatted.{Formatted, FormattedParsers}
import com.tjclp.xl.styles.numfmt.NumFmt

/**
 * Value parsing utilities for CLI commands.
 *
 * Provides helpers for parsing string inputs to CellValue and formatting CellValue for display.
 */
object ValueParser:

  private def textValue(s: String): CellValue =
    val text = if s.startsWith("\"") && s.endsWith("\"") then s.drop(1).dropRight(1) else s
    CellValue.Text(text)

  /**
   * Parse a positional `put` value using the same detection as batch `put`.
   *
   * Detection is total: malformed lookalikes remain text. When disabled, the input is always text.
   */
  def parsePutValue(s: String, detect: Boolean): Formatted =
    if detect then
      FormattedParsers.detect(s) match
        case Formatted(CellValue.Text(_), numFmt) => Formatted(textValue(s), numFmt)
        case formatted => formatted
    else Formatted(textValue(s), NumFmt.General)

  /**
   * Parse a string into a CellValue.
   *
   * Attempts to parse as:
   *   1. Number (BigDecimal)
   *   2. Boolean (true/false, case-insensitive)
   *   3. Text (with optional quote stripping)
   *
   * @param s
   *   String to parse
   * @return
   *   Parsed CellValue
   */
  def parseValue(s: String): CellValue =
    scala.util.Try(BigDecimal(s)).toOption.map(CellValue.Number.apply).getOrElse {
      s.toLowerCase match
        case "true" => CellValue.Bool(true)
        case "false" => CellValue.Bool(false)
        case _ => textValue(s)
    }

  /**
   * GH-430: `TABLE(...)` is the derived display text of a `<f t="dataTable">` record, not a real
   * Excel function — writing it as a plain formula would be a #NAME? error on open. Returns the
   * rejection message for a top-level TABLE( expression (case-insensitive, leading `=` stripped);
   * None when the formula is writable. The steering points at the GH-419 authoring surface —
   * `sheet.dataTable` in a script; there is no batch op for data tables.
   */
  def dataTableFormulaError(formula: String): Option[String] =
    val stripped = CellValue.canonicalFormulaText(formula)
    Option.when(stripped.toUpperCase.startsWith("TABLE("))(
      s"'$formula' is a data-table record display text, not a writable formula " +
        "(Excel would show #NAME?). Author the table with " +
        "sheet.dataTable(interior, rowInput, colInput) in a script (GH-419)."
    )

  /**
   * #1103: a CELL call whose second argument can never be a reference. Excel shows `#VALUE!` for it
   * when it is typed, but refuses to open a file that stores one (an automation open fails), so
   * putf never writes it.
   */
  def nonReferenceCellError(formula: String): Option[String] =
    com.tjclp.xl.formula.graph.CellCalls
      .nonReferenceArgument(CellValue.canonicalFormulaText(formula))
      .map(call =>
        s"'$call' has no cell reference: Excel refuses to open a workbook that stores " +
          "CELL with a value or an empty argument as its reference. Pass a cell reference " +
          "(for example CELL(\"row\", A1)) or omit the argument."
      )

  /** The text a putf formula is refused for before it is parsed, if any (GH-430, #1103). */
  def unwritableFormulaError(formula: String): Option[String] =
    dataTableFormulaError(formula).orElse(nonReferenceCellError(formula))

  /** GH-693: the writer expands storage prefixes; its actual `<f>` text must fit Excel's limit. */
  def storedFormulaLengthError(formula: String): Option[com.tjclp.xl.formula.ParseError] =
    val canonical = CellValue.canonicalFormulaText(formula)
    val length =
      // An already-oversized input is sufficient to reject; no stored-length claim is needed.
      if canonical.length > 8192 then canonical.length
      else com.tjclp.xl.ooxml.FormulaStorage.toStored(canonical).length
    Option.when(length > 8192)(
      com.tjclp.xl.formula.ParseError.FormulaTooLong(length, 8192)
    )

  /** Validate authored text at the existing per-mode parse gate, preserving error precedence. */
  def parseAuthoredFormula(formula: String): Either[ParseError, TExpr[?]] =
    storedFormulaLengthError(formula) match
      case Some(error) => Left(error)
      case None => FormulaParser.parse(formula)

  /**
   * Format a CellValue for display.
   *
   * @param value
   *   CellValue to format
   * @return
   *   String representation
   */
  def formatCellValue(value: CellValue): String = CellRecord.raw(value)
