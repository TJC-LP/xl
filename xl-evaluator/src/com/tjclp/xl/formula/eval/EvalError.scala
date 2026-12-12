package com.tjclp.xl.formula.eval

import com.tjclp.xl.formula.ast.TExpr
import com.tjclp.xl.formula.functions.{FunctionSpec, FunctionSpecs}
import com.tjclp.xl.formula.graph.DependencyGraph
import com.tjclp.xl.formula.printer.FormulaPrinter
import com.tjclp.xl.formula.parser.{FormulaParser, ParseError}
import com.tjclp.xl.formula.Clock

import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.cells.CellError
import com.tjclp.xl.error.XLError
import com.tjclp.xl.codec.CodecError

/**
 * Formula evaluation errors with detailed diagnostics.
 *
 * All error types provide enough context to understand what went wrong during formula evaluation
 * and where. These errors are pure data - no exceptions thrown.
 *
 * Design follows ParseError pattern: enum with derives CanEqual, companion object with conversion
 * utilities.
 */
enum EvalError derives CanEqual:
  /**
   * Cell reference could not be resolved.
   *
   * @param ref
   *   The cell reference that failed
   * @param reason
   *   Why the reference failed (e.g., "cell not found", "cell is empty")
   *
   * Example: Formula references A1, but A1 doesn't exist → RefError(A1, "cell not found")
   */
  case RefError(ref: ARef, reason: String)

  /**
   * Cell value could not be decoded to expected type.
   *
   * @param ref
   *   The cell reference with the type mismatch
   * @param codecError
   *   The underlying codec error with details
   *
   * Example: a caller's decoder passed to `TExpr.ref` refuses a boolean in A1 → CodecFailed(A1,
   * TypeMismatch(...)). A refusal over a TEXT cell is not CodecFailed: it is Excel's `#VALUE!`
   * (`ErrorValue`, #709), whichever decoder refused.
   */
  case CodecFailed(ref: ARef, codecError: CodecError)

  /**
   * Division by zero attempted.
   *
   * @param numerator
   *   String representation of numerator expression
   * @param denominator
   *   String representation of denominator expression
   *
   * Example: Formula "=10/0" → DivByZero("10", "0") Example: Formula "=A1/(B1-B1)" →
   * DivByZero("Ref(A1)", "Sub(Ref(B1), Ref(B1))")
   */
  case DivByZero(numerator: String, denominator: String)

  /**
   * Circular reference detected in formula dependencies.
   *
   * @param cycle
   *   The cycle of cell references (A → B → C → A)
   *
   * Example: A1="=B1", B1="=C1", C1="=A1" → CircularRef(List(A1, B1, C1, A1))
   *
   * Note: Detection requires dependency graph analysis (WI-09b). For now, this error type exists
   * but is not yet raised during evaluation.
   */
  case CircularRef(cycle: List[ARef])

  /**
   * Type mismatch in operation.
   *
   * @param operation
   *   The operation that failed (e.g., "Add", "Lt", "And")
   * @param expected
   *   Description of expected type
   * @param actual
   *   Description of actual type received
   *
   * Example: Trying to add boolean to number → TypeMismatch("Add", "BigDecimal", "Boolean")
   */
  case TypeMismatch(operation: String, expected: String, actual: String)

  /**
   * Generic evaluation failure.
   *
   * @param reason
   *   Human-readable error description
   * @param context
   *   Optional context (expression that failed, cell reference, etc.)
   *
   * @param cycle
   *   #751: set when this failure is how a circular reference surfaced ([[EvalError.CycleKind]]),
   *   so callers classify it structurally; the reason text is a diagnostic only and is never
   *   consulted to tell a cycle from another failure
   *
   * Used for errors that don't fit other categories.
   *
   * Example: Unsupported operation, internal error, etc.
   */
  case EvalFailed(
    reason: String,
    context: Option[String] = None,
    cycle: Option[EvalError.CycleKind] = None
  )

  /**
   * GH-344: an Excel error VALUE in flight (#DIV/0!, #N/A, #NUM!, ...).
   *
   * Travels the Left channel — Either short-circuit IS Excel's strict-position absorption — so it
   * stays IFERROR/ISERROR-catchable like every other failure, and promotes to
   * `Right(CellValue.Error(err))` only at CellValue result boundaries (see [[toErrorValue]]).
   * Raised where evaluation encounters a genuine Excel error value: a carried error cell entering a
   * scalar position (comparison, equality, coercion, concatenation), an aggregate consuming an
   * error element, or an op-level domain failure classified at source (SQRT(-1) → #NUM!).
   *
   * @param err
   *   The Excel error code this value carries
   * @param context
   *   Optional position description for diagnostics (e.g. "LET binding 'x'", "SUM: array element")
   */
  case ErrorValue(err: CellError, context: Option[String] = None)

object EvalError:
  /**
   * #751: how a circular reference surfaced as an [[EvalError.EvalFailed]] outside a positioned
   * evaluation. Each kind is set at its one raise site in the evaluator.
   */
  enum CycleKind derives CanEqual:
    /** A cell, or a spill anchor, read again while its own evaluation is in progress (#829). */
    case Reentry

    /** The cross-sheet recursion depth guard: cells reading each other past its limit. */
    case CellDepth

    /** The spill-reference recursion depth guard: spills reading each other past its limit. */
    case SpillDepth

    /** A defined name met again while it is being resolved. */
    case DefinedName

  /**
   * Convert EvalError to XLError for integration with existing error handling.
   *
   * @param error
   *   The evaluation error to convert
   * @param formula
   *   Optional formula string for context (used in error message)
   * @return
   *   XLError with descriptive message
   */
  def toXLError(error: EvalError, formula: Option[String] = None): XLError =
    val message = error match
      case RefError(ref, reason) =>
        s"Cell reference error at ${ref.toA1}: $reason"

      case CodecFailed(ref, codecErr) =>
        val codecMsg = codecErr match
          case CodecError.TypeMismatch(expected, actual) =>
            s"Type mismatch: expected $expected, got $actual"
          case CodecError.ParseError(value, targetType, detail) =>
            s"Parse failed for '$value' as $targetType: $detail"
        s"Failed to decode cell ${ref.toA1}: $codecMsg"

      case DivByZero(num, denom) =>
        s"Division by zero: $num / $denom"

      case CircularRef(cycle) =>
        val refs = cycle.map(_.toA1).mkString(" → ")
        s"Circular reference detected: $refs"

      case TypeMismatch(op, expected, actual) =>
        s"Type mismatch in $op: expected $expected, got $actual"

      case EvalFailed(reason, contextOpt, _) =>
        contextOpt.fold(s"Evaluation failed: $reason")(ctx =>
          s"Evaluation failed: $reason (context: $ctx)"
        )

      case ErrorValue(err, contextOpt) =>
        contextOpt.fold(err.toExcel)(ctx => s"${err.toExcel} ($ctx)")

    formula match
      case Some(f) => XLError.FormulaError(f, message)
      case None => XLError.Other(s"Formula evaluation error: $message")

  /**
   * GH-337: map an evaluation failure to the Excel error VALUE it carries as an array element.
   *
   * Elementwise error carriage (array compare/arithmetic/IF) demotes element-local failures to
   * `CellValue.Error` elements instead of failing the whole formula; this is the single PERMISSIVE
   * EvalError→CellError table for that demotion. `None` marks errors that must stay a fatal `Left`
   * (CircularRef — a structural property of the sheet, not of any one element).
   *
   * GH-344: an [[EvalError.ErrorValue]] demotes to exactly the code it carries, so op-level
   * classifications (pow overflow → #NUM!) keep their code as elements. Distinct judgment from
   * [[toErrorValue]]: this table is permissive (EvalFailed → #VALUE! keeps element carriage total),
   * the boundary table is strict.
   */
  def toCellError(error: EvalError): Option[CellError] = error match
    case ErrorValue(err, _) => Some(err)
    case DivByZero(_, _) => Some(CellError.Div0)
    case RefError(_, _) => Some(CellError.Ref)
    case TypeMismatch(_, _, _) => Some(CellError.Value)
    case CodecFailed(_, _) => Some(CellError.Value)
    case EvalFailed(_, _, _) => Some(CellError.Value)
    case CircularRef(_) => None

  /**
   * GH-344: the STRICT boundary-promotion table — the Excel error VALUE a Left becomes at a
   * CellValue result boundary (evaluateFormula / evaluateCell / evaluateArrayFormula / cross-sheet
   * reads), or None for failures that must stay loud.
   *
   * Only two arms promote: an [[EvalError.ErrorValue]] (an Excel error value already in flight) and
   * [[EvalError.DivByZero]] (every raise site is a genuine Excel #DIV/0!; scalar `=1/0` must agree
   * with the array path's element carriage). Everything else — TypeMismatch, CodecFailed, RefError,
   * EvalFailed, CircularRef — stays a loud Left: infrastructure failures (missing workbook, parse,
   * unknown function, unresolved PolyRef, LET-name, cycles) must never launder into #VALUE! cells.
   */
  def toErrorValue(error: EvalError): Option[CellError] = error match
    case ErrorValue(err, _) => Some(err)
    case DivByZero(_, _) => Some(CellError.Div0)
    case _ => None

  /**
   * #692: the diagnostic an error VALUE was raised with, when it has one — the context of an
   * [[EvalError.ErrorValue]] (a lookup's miss echoing its call) or a division's operands. The
   * recalc summary names an error-valued cell with it; None for the other errors.
   */
  def reason(error: EvalError): Option[String] = error match
    case ErrorValue(_, context) => context
    case DivByZero(num, denom) => Some(s"Division by zero: $num / $denom")
    case _ => None

  /**
   * Create a RefError with standard "cell not found" message.
   */
  def cellNotFound(ref: ARef): EvalError =
    RefError(ref, "cell not found or is empty")

  /**
   * Create a RefError with standard "cell is empty" message.
   */
  def cellEmpty(ref: ARef): EvalError =
    RefError(ref, "cell is empty")

  /**
   * Create a DivByZero error with pretty-printed expressions.
   */
  def divisionByZero(numExpr: String, denomExpr: String): EvalError =
    DivByZero(numExpr, denomExpr)

  /**
   * Create a CodecFailed error from codec error.
   */
  def codecFailed(ref: ARef, err: CodecError): EvalError =
    CodecFailed(ref, err)

  /**
   * Create a generic evaluation failure.
   */
  def failed(reason: String): EvalError =
    EvalFailed(reason, None)

  /**
   * Create a generic evaluation failure with context.
   */
  def failedWithContext(reason: String, context: String): EvalError =
    EvalFailed(reason, Some(context))
