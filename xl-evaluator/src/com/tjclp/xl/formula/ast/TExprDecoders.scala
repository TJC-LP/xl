package com.tjclp.xl.formula.ast

import com.tjclp.xl.cells.DateSystem
import com.tjclp.xl.formula.functions.FunctionSpecs
import com.tjclp.xl.formula.eval.EvalError
import com.tjclp.xl.formula.functions.EvalContext

import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.codec.CodecError
import com.tjclp.xl.formula.eval.{ArrayArithmetic, ScalarCoercion}

trait TExprDecoders:

  // #970: each public decoder is a DateAwareDecoder: called directly or handed to TExpr.ref it
  // reads in the 1900 system, and the evaluator applies it in the workbook's own system.
  val decodeNumeric: DateAwareDecoder[BigDecimal] =
    DateAwareDecoder((c, ds) => numericIn(c)(using ds))
  val decodeNumericScalar: DateAwareDecoder[BigDecimal] =
    DateAwareDecoder((c, ds) => numericScalarIn(c)(using ds))
  val decodeAsString: DateAwareDecoder[String] =
    DateAwareDecoder((c, ds) => asStringIn(c)(using ds))
  val decodeAsDate: DateAwareDecoder[java.time.LocalDate] =
    DateAwareDecoder((c, ds) => asDateIn(c)(using ds))
  val decodeAsDateScalar: DateAwareDecoder[java.time.LocalDate] =
    DateAwareDecoder((c, ds) => asDateScalarIn(c)(using ds))
  val decodeAsInt: DateAwareDecoder[Int] = DateAwareDecoder((c, ds) => asIntIn(c)(using ds))
  val decodeBool: DateAwareDecoder[Boolean] = DateAwareDecoder((c, ds) => boolIn(c)(using ds))
  // Decoder functions for cell coercion

  /**
   * Decode cell as numeric value (Double or BigDecimal).
   *
   * Handles Formula cells by extracting the cached numeric value when available. This enables
   * nested formula evaluation where a cell reference points to another formula cell with a cached
   * result.
   *
   * GH-449: DateTime decodes to its Excel serial number — Excel has no separate date type in
   * arithmetic (`=C28-C27` over two date cells is a day count, `=C28+30` is a date offset), and
   * this arm is what closed the last numeric-boundary parity gap: ScalarCoercion.coerceNumeric
   * (literals, call results, LET bindings) and ArrayArithmetic.normalizeForCompare (comparisons)
   * already converted dates to serials while the direct-cell decoder refused them.
   */
  private[formula] def numericIn(cell: Cell)(using DateSystem): Either[CodecError, BigDecimal] =
    // The writer's conversion (OoxmlCell/DirectSaxEmitter serialize DateTime cells with it), so an
    // evaluated serial and a written serial can never disagree. #970: in the book's date system.
    def dateSerial(dt: java.time.LocalDateTime): Either[CodecError, BigDecimal] =
      scala.util.Right(summon[DateSystem].serialNumber(dt))

    cell.value match
      case CellValue.Number(value) => scala.util.Right(value)
      // GH-196: Coerce booleans to numeric (TRUE→1, FALSE→0)
      case CellValue.Bool(true) => scala.util.Right(BigDecimal(1))
      case CellValue.Bool(false) => scala.util.Right(BigDecimal(0))
      case CellValue.DateTime(dt) => dateSerial(dt)
      case CellValue.Formula(_, Some(CellValue.Number(cached)), _) =>
        // Extract cached numeric value from formula cell
        scala.util.Right(cached)
      // GH-196: Handle cached boolean values in formulas
      case CellValue.Formula(_, Some(CellValue.Bool(true)), _) =>
        scala.util.Right(BigDecimal(1))
      case CellValue.Formula(_, Some(CellValue.Bool(false)), _) =>
        scala.util.Right(BigDecimal(0))
      case CellValue.Formula(_, Some(CellValue.DateTime(cached)), _) => dateSerial(cached)
      case other =>
        scala.util.Left(
          CodecError.TypeMismatch(
            expected = "Numeric",
            actual = other
          )
        )

  /**
   * GH-385: numeric decoding for SCALAR reference positions — Excel treats a direct reference to a
   * blank cell as 0 in numeric contexts (=A1+1 with blank A1 is 1, =ABS(A1) is 0), matching
   * ScalarCoercion.coerceNumeric's Empty -> 0 and ArrayArithmetic's Empty -> 0 broadcast rule.
   *
   * A separate decoder rather than an Empty case inside [[decodeNumeric]]: decodeNumeric is also
   * the range-FOLD decoder for the TExpr.Aggregate path (Evaluator) and the XNPV/XIRR/NPV/IRR
   * cashflow collector (FunctionSpecsFinancialCashflow), where Empty must stay a skip — MIN/MEDIAN
   * over a sparse range ignore blanks, and a blank cashflow must not become a period-shifting 0.
   * Error values still refuse via the delegate's catch-all (Empty and Error are distinct
   * constructors, so blank-as-zero can never mask a carried error).
   *
   * #709: numeric text is its number here, as Excel reads it (`=ABS(A1)` over `'5` is 5, like
   * ScalarCoercion.coerceNumeric and the lifted element) — the folds keep skipping it. Other text
   * refuses; the evaluator turns that refusal into `#VALUE!`.
   *
   * For a SINGLE-REFERENCE scalar slot only. Never use it for a range or aggregate fold: Excel's
   * folds skip text that arrives through a reference, so `=SUM(A1)` over the text `'5` is 0, where
   * this decoder reads 5 (the aggregates keep [[decodeNumeric]]; TextScalarSlotSpec pins it).
   */
  private[formula] def numericScalarIn(cell: Cell)(using
    DateSystem
  ): Either[CodecError, BigDecimal] =
    cell.value match
      // the common case first: a number skips the text lookup below (cellText + parse). Not
      // redundant with decodeNumeric's Number arm — it keeps the hot path off numericText.
      case CellValue.Number(n) => scala.util.Right(n)
      case CellValue.Empty => scala.util.Right(BigDecimal(0))
      case other =>
        numericText(other) match
          case Some(n) => scala.util.Right(n)
          case None => numericIn(cell)

  /**
   * #709: the number a text cell (or a formula cached as text) spells, if it spells one; date text
   * is its serial (#953).
   */
  private def numericText(value: CellValue)(using DateSystem): Option[BigDecimal] =
    ScalarCoercion.cellText(value).flatMap(ScalarCoercion.parseValueText)

  /**
   * Decode cell as LocalDate value (extracts date from DateTime).
   *
   * Handles Formula cells by extracting the cached DateTime value when available.
   */
  def decodeDate(cell: Cell): Either[CodecError, java.time.LocalDate] =
    cell.value match
      case CellValue.DateTime(value) => scala.util.Right(value.toLocalDate)
      case CellValue.Formula(_, Some(CellValue.DateTime(cached)), _) =>
        scala.util.Right(cached.toLocalDate)
      case other =>
        scala.util.Left(
          CodecError.TypeMismatch(
            expected = "Date",
            actual = other
          )
        )

  /**
   * Decode cell as Boolean value.
   *
   * Handles Formula cells by extracting the cached Boolean value when available.
   *
   * GH-306: numbers coerce with Excel truthiness (0 = FALSE, non-zero = TRUE) and blanks are FALSE,
   * so `=IF(A1, ...)` over a numeric or empty cell matches Excel — and matches the
   * BindingCoercion.Bool conventions for LET bindings (the LetFunctionSpec parity pin requires the
   * direct and bound forms to agree).
   *
   * GH-344 item 5: exactly the text "TRUE"/"FALSE" (case-insensitive, NO trim) coerces via the
   * shared [[ScalarCoercion.boolTextValue]] table — aligned with ScalarCoercion.coerceBool and
   * ArrayArithmetic.conditionTruthy (the L6 parity law). All other text still refuses (clean
   * per-cell error). #709: rich text, and a formula's cached text, read through
   * ScalarCoercion.cellText like plain text.
   */
  private[formula] def boolIn(cell: Cell)(using DateSystem): Either[CodecError, Boolean] =
    cell.value match
      case CellValue.Bool(value) => scala.util.Right(value)
      case CellValue.Number(n) => scala.util.Right(n.signum != 0)
      // GH-564: dates are numbers in Excel's value model — their serial is zero/non-zero
      case CellValue.DateTime(dt) =>
        scala.util.Right(summon[DateSystem].serial(dt) != 0.0)
      case CellValue.Empty => scala.util.Right(false)
      case CellValue.Formula(_, Some(CellValue.Bool(cached)), _) =>
        scala.util.Right(cached)
      case CellValue.Formula(_, Some(CellValue.Number(cached)), _) =>
        scala.util.Right(cached.signum != 0)
      case CellValue.Formula(_, Some(CellValue.DateTime(cached)), _) =>
        scala.util.Right(summon[DateSystem].serial(cached) != 0.0)
      case other =>
        ScalarCoercion.cellText(other).flatMap(ScalarCoercion.boolTextValue) match
          case Some(b) => scala.util.Right(b)
          case None =>
            scala.util.Left(
              CodecError.TypeMismatch(
                expected = "Boolean",
                actual = other
              )
            )

  /**
   * Decode cell as CellValue (always succeeds).
   *
   * Used for IFERROR/ISERROR which need to preserve the raw cell value.
   */
  def decodeCellValue(cell: Cell): Either[CodecError, CellValue] =
    scala.util.Right(cell.value)

  /**
   * Decode cell for comparison operands (GH-335): extracts cached formula values but PRESERVES
   * emptiness, unlike decodeResolvedValue's Empty -> 0.
   *
   * Excel coerces an empty cell relative to the OTHER comparison operand (0 against numbers, ""
   * against text, FALSE against booleans) — that coercion lives in
   * ArrayArithmetic.compareCellValues and needs to see the Empty. An uncached formula value keeps
   * the decodeResolvedValue zero convention.
   */
  def decodeComparableValue(cell: Cell): Either[CodecError, CellValue] =
    val resolved = cell.value match
      case CellValue.Formula(_, Some(cached), _) => cached
      case CellValue.Formula(_, None, _) => CellValue.Number(BigDecimal(0))
      case other => other
    scala.util.Right(resolved)

  /**
   * Decode cell as resolved CellValue (extracts cached values, converts empty to 0).
   *
   * Used for standalone cell references (e.g., =A1, =Sheet1!B2) where the formula returns the
   * cell's "effective" value:
   *   - Number, Text, Bool, DateTime, RichText -> returned as-is
   *   - Formula -> returns cached value (an error included) if present, or Number(0) if no cache
   *   - Empty -> returns Number(0) (Excel treats empty as 0 in numeric contexts)
   *   - Error -> returns the error
   *
   * This matches Excel semantics for standalone cell references.
   */
  def decodeResolvedValue(cell: Cell): Either[CodecError, CellValue] =
    scala.util.Right(resolvedValue(cell.value))

  /**
   * The table behind [[decodeResolvedValue]], for values that are not in a cell: an array element
   * lifted into a value slot reads exactly as a reference to its cell would.
   */
  private[formula] def resolvedValue(value: CellValue): CellValue =
    value match
      case CellValue.Number(n) => CellValue.Number(n)
      case CellValue.Text(s) => CellValue.Text(s)
      case CellValue.Bool(b) => CellValue.Bool(b)
      case CellValue.DateTime(dt) => CellValue.DateTime(dt)
      case CellValue.RichText(rt) => CellValue.Text(rt.toPlainText)
      case CellValue.Formula(_, cached, _) =>
        cached match
          case Some(CellValue.Number(n)) => CellValue.Number(n)
          case Some(CellValue.Text(s)) => CellValue.Text(s)
          case Some(CellValue.Bool(b)) => CellValue.Bool(b)
          case Some(CellValue.DateTime(dt)) => CellValue.DateTime(dt)
          case Some(CellValue.RichText(rt)) => CellValue.Text(rt.toPlainText)
          // a cached error is that error, as an error cell is (it read as 0 before GH-695)
          case Some(CellValue.Error(err)) => CellValue.Error(err)
          case _ => CellValue.Number(BigDecimal(0))
      case CellValue.Error(err) => CellValue.Error(err)
      case CellValue.Empty => CellValue.Number(BigDecimal(0))

  // ===== Type-Coercing Decoders (Excel-compatible automatic conversion) =====

  /**
   * Decode cell as String with automatic type coercion.
   *
   * Matches Excel semantics:
   *   - Text -> as-is
   *   - Number -> General text (GH-665: 42 -> "42", 2.0 -> "2", 1/3 -> 15 significant digits)
   *   - Boolean -> toString (true -> "TRUE", false -> "FALSE")
   *   - DateTime -> its Excel serial number as text (GH-561: dates are numbers; `">="&A1` with a
   *     date in A1 must read ">=46023", the form COUNTIFS/SUMIFS criteria compare against)
   *   - Formula -> its cached value under these same rules (#671: Excel reads a formula cell's
   *     value, never its text; a cached error refuses, so the caller carries it), "" when uncached
   *     (only a data-table record reaches here uncached — the evaluator computes other formulas
   *     before decoding)
   *   - Empty -> empty string
   */
  private[formula] def asStringIn(cell: Cell)(using DateSystem): Either[CodecError, String] =
    cell.value match
      case CellValue.Empty => scala.util.Right("")
      case CellValue.Text(s) => scala.util.Right(s)
      case CellValue.Number(n) => scala.util.Right(ScalarCoercion.numberText(n))
      case CellValue.Bool(b) => scala.util.Right(if b then "TRUE" else "FALSE")
      case CellValue.DateTime(dt) => scala.util.Right(ScalarCoercion.dateSerialText(dt))
      case CellValue.Formula(_, Some(cached), _) => asStringIn(Cell(cell.ref, cached))
      case CellValue.Formula(_, None, _) => scala.util.Right("")
      case CellValue.RichText(rt) => scala.util.Right(rt.toPlainText)
      case other => scala.util.Left(CodecError.TypeMismatch("String", other))

  /**
   * Decode cell as LocalDate with automatic type coercion.
   *
   * Matches Excel semantics:
   *   - DateTime -> extract date component
   *   - Number -> Excel serial number -> date (GH-385: professional workbooks store dates
   *     exclusively as serials with date numFmts; guarded to 0..MaxExcelDateSerial like
   *     ScalarCoercion.coerceDate, in the book's date system, #970)
   *   - Boolean -> its Excel serial (GH-396: mirrors coerceDate's GH-307 arm — previously the
   *     literal =YEAR(TRUE) coerced while a TRUE cell errored)
   *   - Empty -> 1900-01-01 (GH-396: Excel's blank-as-serial-0 rendering, see
   *     ScalarCoercion.BlankDate for the day-0 caveat)
   *   - Formula -> cached DateTime, serial Number, or Bool, same conversions
   *   - Text -> error (a range fold — NETWORKDAYS/WORKDAY holidays, XIRR/XNPV dates — never reads
   *     text as a date; the single-reference slot uses [[decodeAsDateScalar]])
   */
  private[formula] def asDateIn(cell: Cell)(using
    DateSystem
  ): Either[CodecError, java.time.LocalDate] =
    def boolToDate(b: Boolean): Either[CodecError, java.time.LocalDate] =
      serialToDate(if b then BigDecimal(1) else BigDecimal(0))
        .toRight(CodecError.TypeMismatch("Date", cell.value))

    cell.value match
      case CellValue.DateTime(dt) => scala.util.Right(dt.toLocalDate)
      // Out-of-range serials (negative or beyond 9999-12-31) fold to a clean error, mirroring
      // ScalarCoercion.coerceDate's guard
      case CellValue.Number(serial) =>
        serialToDate(serial).toRight(CodecError.TypeMismatch("Date", cell.value))
      case CellValue.Bool(b) => boolToDate(b)
      case CellValue.Empty => scala.util.Right(ScalarCoercion.blankDate)
      case CellValue.Formula(_, Some(CellValue.DateTime(cached)), _) =>
        scala.util.Right(cached.toLocalDate)
      case CellValue.Formula(_, Some(CellValue.Number(cached)), _) =>
        serialToDate(cached).toRight(CodecError.TypeMismatch("Date", cell.value))
      case CellValue.Formula(_, Some(CellValue.Bool(cached)), _) => boolToDate(cached)
      case other =>
        scala.util.Left(
          CodecError.TypeMismatch(
            expected = "Date",
            actual = other
          )
        )

  /**
   * #709: [[decodeAsDate]] for a single reference in a date slot (YEAR(A1), EDATE(A1, 1)), where
   * numeric text is its serial as ScalarCoercion.coerceDate reads it. Other text refuses, which the
   * evaluator turns into `#VALUE!`. A serial outside the date range — a number, a formula's cached
   * number or numeric text — refuses with ScalarCoercion.DateSerialOutOfRange, which the evaluator
   * turns into the error value ScalarCoercion.dateSerialOutOfRange gives the literal path. The
   * holiday and XIRR/XNPV folds keep the strict decoder.
   *
   * For a SINGLE-REFERENCE scalar slot only: a range fold that takes dates must use
   * [[decodeAsDate]], which never reads text as a date (Excel's NETWORKDAYS holidays do not; the
   * XIRR/XNPV dates range reads date text through DateText first, #956, but not numeric text).
   */
  private[formula] def asDateScalarIn(cell: Cell)(using
    DateSystem
  ): Either[CodecError, java.time.LocalDate] =
    val serial = cell.value match
      case CellValue.Number(n) => Some(n)
      case CellValue.Formula(_, Some(CellValue.Number(n)), _) => Some(n)
      case other => numericText(other)
    serial match
      case Some(n) => serialToDate(n).toRight(ScalarCoercion.DateSerialOutOfRange)
      case None => asDateIn(cell)

  private def serialToDate(serial: BigDecimal)(using DateSystem): Option[java.time.LocalDate] =
    if serial >= 0 && serial <= summon[DateSystem].maxSerial then
      Some(summon[DateSystem].dateTime(serial.toDouble).toLocalDate)
    else None

  /**
   * Decode cell as Int with automatic type coercion.
   *
   * GH-396: mirrors ScalarCoercion.coerceInteger exactly — the direct-cell and Coerced integer
   * boundaries previously diverged (a blank/numeric-text/fractional cell errored where the same
   * value as a literal or call result coerced):
   *   - Number -> truncates toward zero like Excel (LEFT("hello", 2.7) -> "he"); values outside the
   *     Int range refuse with ScalarCoercion.IntOutOfRange (#709: `#VALUE!` at the reference
   *     boundary, sized before truncating, so `1e2147483647` never builds its BigInteger)
   *   - Boolean -> 1 for TRUE, 0 for FALSE
   *   - Text -> numeric text parses ("3" -> 3; "abc" is a clean error — Excel #VALUE!); rich text
   *     reads through its plain text (#709)
   *   - Empty -> 0 (=LEFT("hello", <blank>) is "")
   *   - Formula -> cached value unwraps first, same conversions (it was the only decoder missing
   *     the cached arms)
   */
  private[formula] def asIntIn(cell: Cell)(using DateSystem): Either[CodecError, Int] =
    // #709: magnitude-guarded (ScalarCoercion.truncatedInt); out of the Int range is the
    // IntOutOfRange refusal, which the evaluator reads as the literal path's error value
    def truncateToInt(n: BigDecimal): Either[CodecError, Int] =
      ScalarCoercion.truncatedInt(n).toRight(ScalarCoercion.IntOutOfRange)

    def convert(value: CellValue)(using DateSystem): Either[CodecError, Int] = value match
      case CellValue.Number(n) => truncateToInt(n)
      case CellValue.Bool(b) => scala.util.Right(ArrayArithmetic.boolToNumeric(b).toInt)
      case text @ (CellValue.Text(_) | CellValue.RichText(_)) =>
        ScalarCoercion.cellText(text).flatMap(ScalarCoercion.parseValueText) match
          case Some(n) => truncateToInt(n)
          case None => scala.util.Left(CodecError.TypeMismatch("Int", cell.value))
      case CellValue.Empty => scala.util.Right(0)
      case _ =>
        scala.util.Left(
          CodecError.TypeMismatch(
            expected = "Int",
            actual = cell.value
          )
        )

    cell.value match
      case CellValue.Formula(_, Some(cached), _) => convert(cached)
      case other => convert(other)
