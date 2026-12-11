package com.tjclp.xl.formula.functions

import com.tjclp.xl.formula.ast.{BindingCoercion, ExprValue, RangeForm, TExpr}
import com.tjclp.xl.formula.eval.{
  ArrayResult,
  EvalError,
  EvalPosition,
  Evaluator,
  NameWalk,
  RangeOperand,
  RecalcCounters
}
import com.tjclp.xl.formula.parser.ParseError
import com.tjclp.xl.formula.{Clock, Arity, Rng}

import com.tjclp.xl.{Anchor, CellRange, SheetName}
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.cells.{CellError, CellValue, DateSystem}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook

/**
 * Metadata flags for function behavior that impacts formatting or inference.
 */
final case class FunctionFlags(
  returnsDate: Boolean = false,
  returnsTime: Boolean = false,
  /**
   * True for functions returning `BigDecimal`. Lets coercion code (e.g. `asIntExpr`) wrap any
   * numeric-returning Call in `ToInt` without listing each function by name. Mutually exclusive
   * with `returnsDate` / `returnsTime` — a function returns one type.
   */
  returnsNumeric: Boolean = false,
  /**
   * GH-274: True for functions whose data dependencies are not statically knowable (e.g. INDIRECT,
   * which reads whatever cell its evaluated text names). The static dependency graph sees only the
   * function's *arguments*; cells bearing such calls are deferred to the end of recalculation order
   * (a stable evaluate-last partition) and treated as always-dirty by targeted recalculation
   * (`DependentRecalculation`).
   */
  dynamicDeps: Boolean = false,
  /**
   * GH-588: True for functions whose value can change between two recalculations without any input
   * changing — Excel's volatile marking (TODAY, NOW, RAND, RANDBETWEEN). The flag is the single
   * source of truth: `FunctionRegistry.volatileFunctionNames` lists the flagged specs and
   * `WorkbookAudit.volatile` reports the cells that call one.
   */
  volatile: Boolean = false,
  /**
   * Excel array lifting: whether (and where) the function evaluates once per element when a scalar
   * parameter receives an array — `ABS(C2:C4+D2:D4)` is `{2;2;3}` in an array context. The flag is
   * the single source of truth; the evaluator implements the lift once, at the Call node, over the
   * slots [[ArgSpec.scalarSlots]] offers. Off keeps the typed top-left collapse (GH-302). Lazy
   * control flow may supply [[FunctionSpec.evalArray]] instead of the generic lift.
   */
  lift: ArrayLift = ArrayLift.Off,
  /**
   * GH-712: an expression argument needs reference identity, its position or shape rather than its
   * value (ROW, COLUMN, ROWS, COLUMNS), so a LET binding it reads keeps the reference it denotes.
   */
  requiresReferenceArguments: Boolean = false,
  /**
   * GH-712: the result has one element per row or column of the reference argument (ROW, COLUMN),
   * so SUMPRODUCT's whole-axis trimming (GH-192) reaches that reference as it does a lifted slot,
   * keeping `SUMPRODUCT((A:A>5)*ROW(A:A))` aligned. False for shape readers whose answer is the
   * reference's full extent (ROWS, COLUMNS) and for every other function.
   */
  boundsReferenceAxis: Boolean = false,
  /**
   * GH-711: True for the selectors IF, IFS, CHOOSE and SWITCH, which return the argument they
   * select as it is — the reference itself when the call feeds a reference position
   * (`FunctionSpecsBase.evalSelected`). The flag is the single source of truth for the analyses
   * that see through a selector: SUMPRODUCT's whole-column trimming bounds every range under one
   * (`TExprAnalysis.transformRanges`). `Evaluator.referenceFunctions`, which routes a reference
   * position to the selected reference, lists every flagged spec (a drift law pins it).
   */
  selector: Boolean = false,
  /**
   * GH-935: the parameters Excel types as ARRAYS (SUMPRODUCT's, INDEX's first, ROWS' and COLUMNS'):
   * Excel evaluates an expression there whole in a plain cell too, so it depends on every cell of
   * the ranges it holds. (SUMPRODUCT and INDEX evaluate it as an array; ROWS and COLUMNS through
   * `EvalContext.evalArrayTypedArg`, #940.) Read by the cut rule's dependency gate
   * (`CutReferences`), which decides whether a merge rewrites a formula.
   */
  arrayArguments: ArrayArguments = ArrayArguments.Off
):

  /**
   * GH-712: whether SUMPRODUCT's shared whole-axis extent (GH-192) enters this call's arguments — a
   * lifted call (its lifted slots evaluate element-wise beside the other operands) or one flagged
   * [[boundsReferenceAxis]]. The single rule for both the static trimming (`TExpr.transformRanges`)
   * and the evaluator, which drops the extent at any other call.
   */
  def entersArrayRangeBounds: Boolean = boundsReferenceAxis || lift != ArrayLift.Off

/** Which arguments of a function Excel types as arrays (see [[FunctionFlags.arrayArguments]]). */
enum ArrayArguments derives CanEqual:
  case Off
  case All
  case First

  /** Whether the argument at `position` (0-based) is array-typed. */
  def contains(position: Int): Boolean = this match
    case ArrayArguments.Off => false
    case ArrayArguments.All => true
    case ArrayArguments.First => position == 0

/**
 * Which scalar slots of a function lift over arrays (see [[FunctionFlags.lift]]).
 *
 * `slots` indexes the list [[ArgSpec.scalarSlots]] returns (None = every scalar slot), so IFERROR
 * lifts its value and never replicates its fallback. `rangeRefs = false` is the Analysis ToolPak
 * lineage (EDATE, EOMONTH, WORKDAY, NETWORKDAYS, YEARFRAC, MROUND): an array lifts, but a
 * multi-cell range REFERENCE in a scalar slot is `#VALUE!` — `EOMONTH(A2:A10,0)` is `#VALUE!` in
 * Excel while `EOMONTH(+A2:A10,0)` spills.
 */
enum ArrayLift derives CanEqual:
  case Off
  case On(slots: Option[Set[Int]], rangeRefs: Boolean, constants: Boolean = true)

  /** Whether a plain cell lifts this call over an array constant (see [[keepingConstants]]). */
  def constantsLift: Boolean = this match
    case on: ArrayLift.On => on.constants
    case ArrayLift.Off => true

  /**
   * #1154: in a plain cell this call keeps the first element of an array constant in a lifted slot
   * instead of lifting over it (`SUM(INDEX(B1:B3,{1,3}))` is `B1`, not `B1+B3`, in Excel's legacy
   * evaluation, as are VLOOKUP, HLOOKUP and XLOOKUP; MATCH and XMATCH lift). An array formula lifts
   * as before.
   */
  def keepingConstants: ArrayLift = this match
    case on: ArrayLift.On => on.copy(constants = false)
    case ArrayLift.Off => ArrayLift.Off

object ArrayLift:
  /** Every scalar slot lifts; range references lift like arrays. */
  val all: ArrayLift = On(None, rangeRefs = true)

  /** Only the scalar slots at these positions (indices into [[ArgSpec.scalarSlots]]) lift. */
  def slots(positions: Int*): ArrayLift = On(Some(positions.toSet), rangeRefs = true)

  /** Every scalar slot lifts over arrays; a multi-cell range reference is `#VALUE!`. */
  val arraysOnly: ArrayLift = On(None, rangeRefs = false)

/**
 * How one element of a lifted array is handed to its slot — the conventions a cell reference gets
 * in that slot, so `f(range)[i]` equals `f(cell_i)` (except for numeric text, whose
 * single-reference numeric decoder predates lifting; ArrayLiftingLawsSpec pins it).
 */
enum LiftSlot derives CanEqual:
  /** A typed slot: the element coerces to the target (`Coerced(Lit(element), target)`). */
  case Typed(target: BindingCoercion)

  /** A raw CellValue slot (IS*, IFERROR, lookup values): the element as is — ISBLANK sees Empty. */
  case Cell

  /**
   * An Any-typed value slot (criteria, MATCH/TEXT values): a cell element resolves (blank is 0).
   */
  case Value

final case class ArgPrinter(
  expr: TExpr[?] => String,
  location: TExpr.RangeLocation => String,
  /**
   * GH-484: the argument separator to join rendered args with — the canonical human-facing ", " by
   * default; Excel's bare "," when printing the file form (FormulaPrinter.printFileForm).
   */
  separator: String = ", "
)

final case class EvalContext(
  sheet: Sheet,
  clock: Clock,
  workbook: Option[Workbook],
  evalExpr: [A] => TExpr[A] => Either[EvalError, A],
  /**
   * GH-197: Array-aware expression evaluator. Unlike `evalExpr`, this allows ArrayResult to be
   * returned (doesn't reject arrays). Used by SUMPRODUCT to evaluate array expressions like
   * `(A1:A3>15)*B1:B3`.
   */
  evalArrayExpr: TExpr[Any] => Either[EvalError, Any],
  /** Current cell being evaluated. Used by ROW() and COLUMN() with no arguments. */
  currentCell: Option[ARef] = None,
  /** Recursion depth for cross-sheet formula evaluation. */
  depth: Int = 0,
  /** GH-193: in-scope LET bindings (declared name → evaluated value). */
  bindings: Map[String, Any] = Map.empty,
  /** GH-115: randomness capability for RAND/RANDBETWEEN (Clock pattern). */
  rng: Rng = Rng.system,
  /**
   * GH-346: the pass's memo for recursively evaluated uncached formula cells, so functions that
   * read uncached cells (aggregates, array materialization) evaluate each precedent once per pass
   * instead of once per reference (see Evaluator.EvalMemo).
   */
  memo: Option[Evaluator.EvalMemo] = None,
  /**
   * GH-424: the workbook's saved location, if the embedder knows one (thread it via
   * `Evaluator.instance(workbookPath = ...)`). Read by CELL("filename"); None reproduces Excel's
   * pre-save behavior (empty string).
   */
  workbookPath: Option[String] = None,
  /**
   * One WorkbookEvaluator recalculation generation's single-range aggregate memo. Public/direct
   * evaluation leaves this absent, preserving its one-shot semantics and allocation profile.
   */
  aggregateMemo: Option[Evaluator.AggregateMemo] = None,
  /** GH-715: the placement a positioned evaluation guards, which a fresh memo inherits. */
  private[formula] placementGuard: Option[Evaluator.PlacementGuard] = None,
  /**
   * Excel's operand classes for this call (internal to the evaluator): see
   * [[EvalContext.Operands]].
   */
  private[formula] operands: EvalContext.Operands = EvalContext.Operands.array
):

  /** #970: the date system the workbook's serials are in ([[Evaluator.dateSystem]]). */
  given dateSystem: DateSystem = Evaluator.dateSystem(workbook)

  /**
   * The pass's memo, or a fresh one for a context built outside the evaluator. GH-715: a fresh memo
   * inherits the placement guard, so the guard never depends on a memo having been threaded.
   */
  private[formula] def passMemo: Evaluator.EvalMemo =
    memo.getOrElse(new Evaluator.EvalMemo(placementGuard))

  /** #767: the pass's work counters; disabled outside a measured recalculation. */
  private[formula] def counters: RecalcCounters =
    aggregateMemo.fold(RecalcCounters.disabled)(_.counters)

  /**
   * Whether the formula evaluates as an array (an array formula, `evala`, SUMPRODUCT's arguments)
   * or as a plain cell's legacy formula, where a reference in a value position is implicitly
   * intersected with the formula's cell.
   */
  private[formula] def arrayMode: Boolean = operands.arrayMode

  /**
   * Shared SUMPRODUCT extent, applied after computing a reference so INDEX keeps its origin. It
   * shapes arrays only: callers apply it in array mode, never to a scalar answer.
   */
  private[formula] def boundArrayRange(range: CellRange): CellRange =
    operands.arrayRangeBounds.fold(range)(_(range))

  private[formula] def evalBoundedArrayExpr(
    expr: TExpr[Any],
    bound: CellRange => CellRange
  ): Either[EvalError, Any] =
    operands.boundedArrayArg.fold(evalArrayExpr(expr))(_(expr, bound))

  /**
   * Whether this call's result feeds a reference position, so the value IF, IFS, CHOOSE and SWITCH
   * select is kept as a reference (Excel's IF and CHOOSE return references):
   * `SUM(IF(A1:A10>2,A1:A10,0))` in row 5 sums the whole range.
   */
  private[formula] def selectsReference: Boolean = operands.selectsReference

  /**
   * An argument in Excel's reference operand class (an aggregate's, AND's, OR's, ROWS'): exactly
   * [[evalReference]], in either mode (GH-711: `AND(IF(TRUE,B:B,A:A))` in an array formula ignores
   * B's blanks as `AND(B:B)` does). The name says which position asks.
   */
  private[formula] def evalReferenceArg(expr: TExpr[Any]): Either[EvalError, Any] =
    operands.aggregateArg.fold(evalReference(expr))(_(expr))

  /**
   * #1111: IF, IFS and CHOOSE in an aggregate's argument of a plain cell, over an array constant:
   * the selector reads as an array and the call picks element by element, as Excel's legacy
   * evaluation does (`SUM(CHOOSE({1,2},A1:A3,B1:B3))` is 66).
   */
  private[formula] def liftsConstantSelector: Boolean = operands.liftConstantSelector

  /**
   * #940: an argument Excel types as an ARRAY (ROWS', COLUMNS': `FunctionFlags.arrayArguments`). A
   * reference reads as [[evalReference]] does; an operator expression evaluates whole in either
   * mode, so `ROWS(A1:C1*1)` in a plain cell is 1, not the intersection's `#VALUE!`. A function
   * called inside it is evaluated as the plain cell evaluates it: IF's condition is a value,
   * intersected (as in Excel), and the reference INDEX or OFFSET returns reads whole. Known gap
   * (#940): Excel carries the array context into an array-accepting parameter of the nested call,
   * so `ROWS(SUM(A1:A10*1))` off the range is 1 there and `#VALUE!` here; that needs per-parameter
   * kinds.
   */
  private[formula] def evalArrayTypedArg(expr: TExpr[Any]): Either[EvalError, Any] =
    operands.arrayTypedArg.fold(evalReference(expr))(_(expr))

  /**
   * The reference an expression denotes, in either mode, as a
   * [[com.tjclp.xl.formula.eval.RangeOperand]] — a cell or range, a name or LET name bound to one,
   * the reference IF, IFS, CHOOSE or SWITCH select, the one OFFSET, INDIRECT or INDEX return — for
   * the positions that need the reference itself whatever the formula's mode: a reference-class
   * argument ([[evalReferenceArg]]), the `@` operand, OFFSET's base, the reference a selector
   * returns to a reference position. An expression that denotes no reference evaluates in the
   * formula's mode, its result not collapsed (an array-returning call folds whole): in a plain cell
   * its references are intersected, so `SUM(A1:A10*B1:B10)` in row 5 is A5*B5, as Excel computes a
   * legacy formula, and in array mode it is the array.
   */
  private[formula] def evalReference(expr: TExpr[Any]): Either[EvalError, Any] =
    operands.referenceArg.fold(evalArrayExpr(expr))(_(expr))

  /**
   * The (sheet, range) a range-typed argument slot names — the resolver every function's range slot
   * uses (GH-710), [[Evaluator.resolveRangeSlot]] with this call's LET environment and name trail.
   * A written range or cell and a name bound to one resolve statically
   * ([[Evaluator.resolveRangeLocation]]). A name whose formula computes a reference (OFFSET,
   * INDIRECT, INDEX, IF or CHOOSE over references — a dynamic range) is evaluated for it, and a LET
   * name is the reference it is bound to. The error such a formula evaluates to is the slot's error
   * (`#REF!` for an OFFSET off the grid); a name or LET name holding a value is `#VALUE!`, as in
   * Excel.
   */
  private[formula] def resolveRange(
    location: TExpr.RangeLocation
  ): Either[EvalError, (Sheet, CellRange)] =
    resolveRangeTraced(location).map((target, range, _) => (target, range))

  /**
   * #767: [[resolveRange]], also saying whether the slot resolved statically (a written range or
   * cell, or a name bound to one). Since #744 a pass serves computed ranges from column slices too,
   * so no slice decision reads the flag.
   */
  @SuppressWarnings(Array("org.wartremover.warts.AsInstanceOf"))
  private[formula] def resolveRangeTraced(
    location: TExpr.RangeLocation
  ): Either[EvalError, (Sheet, CellRange, Boolean)] =
    Evaluator.resolveRangeSlotTraced(
      location,
      sheet,
      workbook,
      operands.nameTrail,
      bindings,
      operands.nameReference.getOrElse { (name, scope) =>
        // a context built outside the evaluator: the generic reference path
        val named = scope.fold[TExpr[?]](TExpr.NameRef(name))(TExpr.SheetNameRef(_, name))
        evalReference(named.asInstanceOf[TExpr[Any]])
      },
      aggregateMemo,
      // #723/#863: a computed reference evaluates in the reference class, as the typed Aggregate
      // node's does (Evaluator.computedReference)
      Some(evalReference)
    )

  /**
   * #767: the slot of the pass this call's formula evaluates at, defined only for a top-level
   * evaluation at its own slot (see [[com.tjclp.xl.formula.eval.EvalPosition]]).
   */
  private[formula] def passPosition: EvalPosition = operands.passPosition

object EvalContext:
  /**
   * How a call's arguments evaluate. `arrayMode`: the formula evaluates as an array rather than as
   * a plain cell's legacy formula. `referenceArg`: how an argument evaluates in the reference class
   * (the evaluator sets it for every call; None only for a context built outside the evaluator).
   * `selectsReference`: the call feeds a reference position. `nameTrail`: the defined names being
   * resolved around this call (#691's cycle guard), so a range slot's name walk shares it.
   * `nameReference`: evaluates a defined name for the reference it computes, once the range slot's
   * static walk has found it computed. The evaluator sets it. A hand-built context without it
   * evaluates the name through `evalReference`, which without a `referenceArg` is the array
   * evaluator: a name computing a reference then arrives as its values, and the slot is `#VALUE!`.
   *
   * `arrayRangeBounds`, `boundedArrayArg` — SUMPRODUCT's shared extent, ambient state with a fixed
   * scope. SUMPRODUCT sets it (through `boundedArrayArg`) for each expression argument it
   * evaluates; it then rides along the path its static trimming (`TExpr.transformRanges`) takes —
   * operators, LET scopes and the calls whose flags answer `entersArrayRangeBounds` (lifted calls;
   * ROW, COLUMN) — so a computed whole-column reference there (`INDEX(A:A,0)`,
   * `XLOOKUP(k,ids,B:B)`, `A1:INDEX(A:A,n)`, `ROW(INDEX(A:A,0))`) stops where the argument's
   * written ranges do. These end it: any other call (MAX, SUM, a nested SUMPRODUCT, which sets its
   * own), whose arguments evaluate outside it, as Excel reads them whole (GH-712,
   * `Evaluator.evalCall`); a defined name's own formula; another formula cell read on the way (a
   * precedent, a spill anchor), which evaluates on a fresh evaluator with none; and the end of the
   * top-level evaluation, since every public entry point starts without one. It is read through
   * `boundArrayRange` — by `FunctionSpecsBase.boundedReferenceValues`, only for an axis that runs
   * to the sheet's edge, so a finite reference keeps its declared shape under it, and by ROW and
   * COLUMN for a computed reference.
   *
   * `passPosition` (#767): the slot of the recalculation pass the formula evaluates at, when it is
   * evaluated at its own slot; what lets a criteria call read a
   * [[com.tjclp.xl.formula.eval.ColumnSlice]].
   */
  private[formula] final case class Operands(
    arrayMode: Boolean,
    referenceArg: Option[TExpr[Any] => Either[EvalError, Any]],
    selectsReference: Boolean,
    nameTrail: Evaluator.NameTrail = Evaluator.NameTrail.empty,
    nameReference: Option[(String, Option[SheetName]) => Either[EvalError, Any]] = None,
    arrayRangeBounds: Option[CellRange => CellRange] = None,
    boundedArrayArg: Option[(TExpr[Any], CellRange => CellRange) => Either[EvalError, Any]] = None,
    passPosition: EvalPosition = EvalPosition.None,
    arrayTypedArg: Option[TExpr[Any] => Either[EvalError, Any]] = None,
    /** #1111: this IF, IFS or CHOOSE call reads an array-constant selector as an array. */
    liftConstantSelector: Boolean = false,
    /** #1111: an aggregate-class argument of a plain cell (see [[evalReferenceArg]]). */
    aggregateArg: Option[TExpr[Any] => Either[EvalError, Any]] = None,
    /**
     * #942: these operands for a defined name's body on its defining sheet — reference arguments
     * and names evaluate there, outside the reader's LET scope, as the evaluator evaluates any name
     * body, with the name on [[nameTrail]] so a body that reads the name again is a cycle. The
     * evaluator sets it; a hand-built context keeps its own operands.
     */
    onDefiningSheet: Option[(Sheet, NameWalk.Node) => Operands] = None
  )

  private[formula] object Operands:
    /** Array evaluation: every argument may be an array; references materialize. */
    val array: Operands = Operands(arrayMode = true, referenceArg = None, selectsReference = false)

sealed trait ArgValue
object ArgValue:
  final case class Expr(value: TExpr[?]) extends ArgValue
  final case class Range(value: TExpr.RangeLocation) extends ArgValue

/**
 * Describes how to parse, render, and transform a function's arguments.
 */
trait ArgSpec[A]:
  def describeParts: List[String]
  final def describe: String = describeParts.mkString(", ")

  /**
   * The argument's scalar slots, in declaration order, with the kind each lifts as
   * ([[FunctionFlags.lift]]). Range, variadic-numeric and SUMPRODUCT slots take arrays whole and
   * are never offered. The default offers none — an ArgSpec that does not override it never lifts.
   */
  def scalarSlots(args: A): List[(TExpr[?], LiftSlot)] = Nil

  /**
   * Rebuild `args` with its scalar slots replaced, in [[scalarSlots]] order, consuming the
   * replacements it uses and returning the rest (like [[parse]]). Law:
   * `replaceScalarSlots(a, scalarSlots(a).map(_._1)) == (a, Nil)`.
   */
  def replaceScalarSlots(args: A, replacements: List[TExpr[?]]): (A, List[TExpr[?]]) =
    (args, replacements)

  def parse(
    args: List[TExpr[?]],
    pos: Int,
    fnName: String
  ): Either[ParseError, (A, List[TExpr[?]])]

  def toValues(args: A): List[ArgValue]

  def map(
    args: A
  )(
    mapExpr: TExpr[?] => TExpr[?],
    mapRange: TExpr.RangeLocation => TExpr.RangeLocation
  ): A

  def render(args: A, printer: ArgPrinter): List[String] =
    toValues(args).map {
      case ArgValue.Expr(expr) => printer.expr(expr)
      case ArgValue.Range(location) => printer.location(location)
    }

  /**
   * GH-603: the rendered argument SLOTS in declaration order — `None` for an ABSENT optional
   * argument (fewer arguments than slots, or an empty range slot), `Some("")` for a slot written
   * empty (`TExpr.Missing`), so `PMT(r,n,pv,,1)` and `VLOOKUP(x,rng,2,)` keep their commas.
   * [[render]] drops absent slots; [[FunctionSpec.render]] trims the trailing absent ones.
   */
  def renderSlots(args: A, printer: ArgPrinter): List[Option[String]] =
    render(args, printer).map(Some(_))

trait FunctionSpec[A]:
  type Args
  def name: String
  def arity: Arity
  def argSpec: ArgSpec[Args]
  def eval(args: Args, ctx: EvalContext): Either[EvalError, A]
  def flags: FunctionFlags = FunctionFlags()

  /** GH-754: lazy array control flow may need the complete primary and fallback shapes. */
  private[formula] def evalArray(args: Args, ctx: EvalContext): Option[Either[EvalError, Any]] =
    None

  /** Additional scalar slots whose arrays take SUMPRODUCT's shared whole-axis bounds. */
  private[formula] def arrayBoundSlots: Set[Int] = Set.empty

  /**
   * The reference the call returns, for a function that returns one (OFFSET, INDIRECT, INDEX): a
   * [[com.tjclp.xl.formula.eval.RangeOperand]], unread, or the value the call computes when it
   * names no reference (a `#REF!`). The evaluator asks for it where Excel keeps a function's result
   * a reference: an aggregate's argument, ROWS', the `@` operand, OFFSET's base, a LET binding.
   * None for every other function.
   */
  private[formula] def reference(args: Args, ctx: EvalContext): Option[Either[EvalError, Any]] =
    None

  /**
   * #745: the area the reference this call returns lies in, for the dependency graph (see
   * [[ReferenceOperators.Envelope]]). `of` is the envelope of an operand; `at` is the cell whose
   * formula holds the call, when the graph knows it (#743: INDEX folds a position written with
   * ROW() or COLUMN() relative to it). An `Exact` answer also states that finding the reference
   * reads no cell, so the call's dependency edges become its areas alone. `Unknown` for every
   * function that declares none: a range it ends is a dynamic reference.
   */
  private[formula] def envelope(
    args: Args,
    of: ReferenceOperators.Operand => ReferenceOperators.Envelope,
    at: Option[ARef]
  ): ReferenceOperators.Envelope =
    ReferenceOperators.Envelope.Unknown

  def render(args: Args, printer: ArgPrinter): String =
    s"${name}(${FunctionSpec.joinSlots(argSpec.renderSlots(args, printer), printer.separator)})"

object FunctionSpec:
  /**
   * GH-603: join rendered argument slots. An absent optional argument (`None`) keeps its comma when
   * a later slot is present and is dropped when it trails. A slot the formula wrote EMPTY
   * (`TExpr.Missing`, rendered "") always keeps its comma, trailing or not: `LEFT("abc",)` must
   * re-parse with two arguments and `VLOOKUP(x,rng,2,)` must stay an exact match (GH-654). With the
   * human-facing ", " separator an empty slot contributes a bare "," so the text reads `pv,, 1`
   * rather than `pv, , 1`.
   */
  def joinSlots(slots: List[Option[String]], separator: String): String =
    val trimmed = slots.reverse.dropWhile(_.isEmpty).reverse
    val sb = new StringBuilder
    trimmed.zipWithIndex.foreach { case (slot, i) =>
      val text = slot.getOrElse("")
      if i > 0 then sb.append(if text.isEmpty then separator.trim else separator)
      sb.append(text)
    }
    sb.toString

  final case class Simple[A, A0](
    name: String,
    arity: Arity,
    argSpec: ArgSpec[A0],
    evalFn: (A0, EvalContext) => Either[EvalError, A],
    override val flags: FunctionFlags = FunctionFlags(),
    renderFn: Option[(A0, ArgPrinter) => String] = None
  ) extends FunctionSpec[A]:
    type Args = A0
    def eval(args: A0, ctx: EvalContext): Either[EvalError, A] = evalFn(args, ctx)
    override def render(args: A0, printer: ArgPrinter): String =
      renderFn.map(_(args, printer)).getOrElse(super.render(args, printer))

  def simple[A, A0](
    name: String,
    arity: Arity,
    flags: FunctionFlags = FunctionFlags(),
    renderFn: Option[(A0, ArgPrinter) => String] = None
  )(evalFn: (A0, EvalContext) => Either[EvalError, A])(using
    spec: ArgSpec[A0]
  ): FunctionSpec[A] { type Args = A0 } =
    Simple(name, arity, spec, evalFn, flags, renderFn)

  /** Keep a typed scalar result while allowing explicit, lazy array control flow. */
  private[formula] def arrayAware[A, A0](
    fnName: String,
    fnArity: Arity,
    fnFlags: FunctionFlags,
    boundSlots: Set[Int]
  )(arrayFn: (A0, EvalContext) => Either[EvalError, Any])(
    scalarFn: (A0, EvalContext) => Either[EvalError, A]
  )(using spec: ArgSpec[A0]): FunctionSpec[A] { type Args = A0 } =
    new FunctionSpec[A]:
      type Args = A0
      val name = fnName
      val arity = fnArity
      val argSpec = spec
      override val flags = fnFlags
      override private[formula] val arrayBoundSlots = boundSlots
      def eval(args: A0, ctx: EvalContext): Either[EvalError, A] = scalarFn(args, ctx)
      override private[formula] def evalArray(
        args: A0,
        ctx: EvalContext
      ): Option[Either[EvalError, Any]] = Some(arrayFn(args, ctx))

  /** #745: a [[FunctionSpec.envelope]] hook. */
  private[formula] type EnvelopeFn[A0] =
    (
      A0,
      ReferenceOperators.Operand => ReferenceOperators.Envelope,
      Option[ARef]
    ) => ReferenceOperators.Envelope

  /**
   * A function that returns a reference: [[FunctionSpec.reference]] is `referenceFn`, and
   * [[FunctionSpec.envelope]] is `envelopeFn` when it declares one.
   */
  private[formula] final case class Referencing[A, A0](
    name: String,
    arity: Arity,
    argSpec: ArgSpec[A0],
    referenceFn: (A0, EvalContext) => Either[EvalError, Any],
    evalFn: (A0, EvalContext) => Either[EvalError, A],
    override val flags: FunctionFlags = FunctionFlags(),
    renderFn: Option[(A0, ArgPrinter) => String] = None,
    envelopeFn: Option[EnvelopeFn[A0]] = None
  ) extends FunctionSpec[A]:
    type Args = A0
    def eval(args: A0, ctx: EvalContext): Either[EvalError, A] = evalFn(args, ctx)
    override private[formula] def reference(
      args: A0,
      ctx: EvalContext
    ): Option[Either[EvalError, Any]] =
      import ctx.given
      // #725: an error the call computes instead of a reference (OFFSET off the grid, INDIRECT to
      // a missing sheet, INDEX picking an error element) is the error value, not a 1x1 array of
      // it: ROWS of it is the error, while ROWS of an array holding one keeps the array's shape
      Some(referenceFn(args, ctx).map {
        case ar: ArrayResult if ar.rows == 1 && ar.cols == 1 =>
          ar(0, 0) match
            case error: CellValue.Error => error
            case _ => ar
        case other => other
      })
    override private[formula] def envelope(
      args: A0,
      of: ReferenceOperators.Operand => ReferenceOperators.Envelope,
      at: Option[ARef]
    ): ReferenceOperators.Envelope =
      envelopeFn.fold(ReferenceOperators.Envelope.Unknown)(_(args, of, at))
    override def render(args: A0, printer: ArgPrinter): String =
      renderFn.map(_(args, printer)).getOrElse(super.render(args, printer))

  private[formula] def referencing[A, A0](
    name: String,
    arity: Arity,
    flags: FunctionFlags = FunctionFlags(),
    renderFn: Option[(A0, ArgPrinter) => String] = None,
    envelope: Option[EnvelopeFn[A0]] = None
  )(referenceFn: (A0, EvalContext) => Either[EvalError, Any])(
    evalFn: (A0, EvalContext) => Either[EvalError, A]
  )(using spec: ArgSpec[A0]): FunctionSpec[A] { type Args = A0 } =
    Referencing(name, arity, spec, referenceFn, evalFn, flags, renderFn, envelope)

trait ExprCoercer[A]:
  def label: String
  def coerce(expr: TExpr[?]): TExpr[A]

  /** How an array element enters a slot this coercer typed, when the function lifts. */
  def liftSlot: Option[LiftSlot] = None

object ExprCoercer:
  given numeric: ExprCoercer[BigDecimal] with
    val label = "number"
    def coerce(expr: TExpr[?]): TExpr[BigDecimal] = TExpr.asNumericExpr(expr)
    override def liftSlot: Option[LiftSlot] = Some(LiftSlot.Typed(BindingCoercion.Numeric))

  given boolean: ExprCoercer[Boolean] with
    val label = "boolean"
    def coerce(expr: TExpr[?]): TExpr[Boolean] = TExpr.asBooleanExpr(expr)
    override def liftSlot: Option[LiftSlot] = Some(LiftSlot.Typed(BindingCoercion.Bool))

  given text: ExprCoercer[String] with
    val label = "text"
    def coerce(expr: TExpr[?]): TExpr[String] = TExpr.asStringExpr(expr)
    override def liftSlot: Option[LiftSlot] = Some(LiftSlot.Typed(BindingCoercion.Text))

  given intExpr: ExprCoercer[Int] with
    val label = "integer"
    def coerce(expr: TExpr[?]): TExpr[Int] = TExpr.asIntExpr(expr)
    override def liftSlot: Option[LiftSlot] = Some(LiftSlot.Typed(BindingCoercion.Integer))

  given cellValue: ExprCoercer[CellValue] with
    val label = "cell"
    def coerce(expr: TExpr[?]): TExpr[CellValue] = TExpr.asCellValueExpr(expr)
    override def liftSlot: Option[LiftSlot] = Some(LiftSlot.Cell)

  given dateExpr: ExprCoercer[java.time.LocalDate] with
    val label = "date"
    def coerce(expr: TExpr[?]): TExpr[java.time.LocalDate] = TExpr.asDateExpr(expr)
    override def liftSlot: Option[LiftSlot] = Some(LiftSlot.Typed(BindingCoercion.Date))

@SuppressWarnings(Array("org.wartremover.warts.AsInstanceOf"))
object ArgSpec:
  def expr[A](using coercer: ExprCoercer[A]): ArgSpec[TExpr[A]] =
    new ArgSpec[TExpr[A]]:
      def describeParts: List[String] = List(coercer.label)

      def parse(
        args: List[TExpr[?]],
        pos: Int,
        fnName: String
      ): Either[ParseError, (TExpr[A], List[TExpr[?]])] =
        args match
          case head :: tail => Right((coercer.coerce(head), tail))
          case Nil =>
            Left(ParseError.InvalidArguments(fnName, pos, describe, "0 arguments"))

      def toValues(args: TExpr[A]): List[ArgValue] =
        List(ArgValue.Expr(args))

      override def scalarSlots(args: TExpr[A]): List[(TExpr[?], LiftSlot)] =
        coercer.liftSlot.map(slot => (args, slot)).toList

      // a replacement is the slot's own expression or a lifted element typed for the slot
      // (Coerced to its target, a CellValue literal, a resolved value) — never a mistyped node
      override def replaceScalarSlots(
        args: TExpr[A],
        replacements: List[TExpr[?]]
      ): (TExpr[A], List[TExpr[?]]) =
        (coercer.liftSlot, replacements) match
          case (Some(_), head :: rest) => (head.asInstanceOf[TExpr[A]], rest)
          case _ => (args, replacements)

      def map(
        args: TExpr[A]
      )(
        mapExpr: TExpr[?] => TExpr[?],
        mapRange: TExpr.RangeLocation => TExpr.RangeLocation
      ): TExpr[A] =
        mapExpr(args).asInstanceOf[TExpr[A]]

  /**
   * GH-723: the calls admitted as computed references in range argument slots — every registered
   * reference-computing function ([[ReferenceFunctionNames.computing]], tied to the registry by the
   * drift law) and the `:` operator. It differs from `Evaluator.referenceFunctions` on purpose:
   * selectors and intersections remain outside computed range-slot admission in this bounded
   * contribution. The drift law ties the two sets together.
   */
  private[formula] val computedReferenceCalls: Set[String] =
    ReferenceFunctionNames.computing + ReferenceOperators.RangeName + TableColumnReferences.Name

  /** A call to one of [[computedReferenceCalls]], looking through the parser's coercion wrapper. */
  private object ComputedReferenceCall:
    def unapply(e: TExpr[?]): Option[TExpr.Call[?]] = e match
      case TExpr.Coerced(inner, _) => unapply(inner)
      case call: TExpr.Call[?]
          if computedReferenceCalls.contains(call.spec.name) && referenceResult(call) =>
        Some(call)
      case _ => None

    // A reference-computing spec may also return VALUES: INDEX over arithmetic, a scalar or an
    // array constant is valid on its own, but remains outside reference-only argument support.
    // Inspect only reference-bearing operands, not numeric INDEX/OFFSET arguments.
    private def referenceResult(expr: TExpr[?]): Boolean = expr match
      case TExpr.Coerced(inner, _) => referenceResult(inner)
      case call: TExpr.Call[?] if call.spec.name == "INDEX" =>
        call.spec.argSpec.toValues(call.args).headOption.exists(referenceArgument)
      case call: TExpr.Call[?]
          if ReferenceOperators.isOperatorCall(call) ||
            call.spec.name == ReferenceOperators.RangeName =>
        call.spec.argSpec.toValues(call.args).forall(referenceArgument)
      case _ => true

    private def referenceArgument(arg: ArgValue): Boolean = arg match
      case ArgValue.Range(TExpr.RangeLocation.Computed(expr)) => referenceResult(expr)
      case _: ArgValue.Range => true
      case ArgValue.Expr(expr) =>
        ReferenceOperators.isReferenceShape(expr) && referenceResult(expr)

  given rangeLocation: ArgSpec[TExpr.RangeLocation] with
    def describeParts: List[String] = List("range")

    def parse(
      args: List[TExpr[?]],
      pos: Int,
      fnName: String
    ): Either[ParseError, (TExpr.RangeLocation, List[TExpr[?]])] =
      args match
        case TExpr.RangeRef(range, form) :: tail =>
          Right((TExpr.RangeLocation.Local(range, form), tail))
        case TExpr.SheetRange(sheet, range, form) :: tail =>
          Right((TExpr.RangeLocation.CrossSheet(sheet, range, form), tail))
        // GH-353: external-workbook ranges parse (SUMIF([2]Book1!A1:A9, …)); the location can
        // never resolve at evaluation time, but the cell's Excel-written cache pins its value
        case TExpr.ExternalRange(index, name, range, form) :: tail =>
          Right((TExpr.RangeLocation.External(index, name, range, form), tail))
        // GH-394: defined names are accepted in range-typed argument positions —
        // =VLOOKUP(x, named_table, 2), =SUMIF(rev_range, ">1"), =SUMIF(Model!rev_range, …).
        // The target range resolves at evaluation (EvalContext.resolveRange): a name bound to a
        // range, or computing one (GH-710); a name bound to a value is a clean per-cell error
        // there, never a parse failure.
        case TExpr.NameRef(name) :: tail =>
          Right((TExpr.RangeLocation.Name(name, None), tail))
        case TExpr.SheetNameRef(sheet, name) :: tail =>
          Right((TExpr.RangeLocation.Name(name, Some(sheet)), tail))
        // GH-710: a LET name whose binding is not a literal range — LET(r, dyn, COUNTIF(r, …));
        // the reference it is bound to resolves at evaluation
        case TExpr.BindingRef(name) :: tail =>
          Right((TExpr.RangeLocation.Binding(name), tail))
        // GH-612: SUM(#REF!) / COUNTIF(#REF!, x) — what Excel writes after a delete or an
        // off-grid drag; the slot carries the error and evaluation yields it
        case TExpr.ErrorLit(error, qualifier) :: tail =>
          Right((TExpr.RangeLocation.Error(error, qualifier), tail))
        // GH-631: a single cell where a range is expected — SUMIF(A1:A10, ">0", C1),
        // COUNTIF(A1, "x") — is the 1×1 range it addresses, as Excel reads it; RangeForm.Cell
        // keeps the spelling so it prints back as `C1`
        case TExpr.PolyRef(at, anchor) :: tail =>
          Right((TExpr.RangeLocation.Local(singleCell(at, anchor), RangeForm.Cell), tail))
        case TExpr.Ref(at, anchor, _) :: tail =>
          Right((TExpr.RangeLocation.Local(singleCell(at, anchor), RangeForm.Cell), tail))
        case TExpr.SheetPolyRef(sheet, at, anchor) :: tail =>
          Right(
            (TExpr.RangeLocation.CrossSheet(sheet, singleCell(at, anchor), RangeForm.Cell), tail)
          )
        case TExpr.SheetRef(sheet, at, anchor, _) :: tail =>
          Right(
            (TExpr.RangeLocation.CrossSheet(sheet, singleCell(at, anchor), RangeForm.Cell), tail)
          )
        case TExpr.ExternalRef(index, name, at, anchor) :: tail =>
          Right(
            (
              TExpr.RangeLocation.External(index, name, singleCell(at, anchor), RangeForm.Cell),
              tail
            )
          )
        // GH-723: preserve the reference expression, not its materialized array values.
        case ComputedReferenceCall(call) :: tail =>
          Right((TExpr.RangeLocation.Computed(call), tail))
        case _ =>
          Left(ParseError.InvalidArguments(fnName, pos, describe, s"${args.length} arguments"))

    /** The 1×1 range a cell reference addresses, its anchor on both corners. */
    private def singleCell(at: ARef, anchor: Anchor): CellRange =
      CellRange(at, at, anchor, anchor)

    def toValues(args: TExpr.RangeLocation): List[ArgValue] =
      List(ArgValue.Range(args))

    def map(
      args: TExpr.RangeLocation
    )(
      mapExpr: TExpr[?] => TExpr[?],
      mapRange: TExpr.RangeLocation => TExpr.RangeLocation
    ): TExpr.RangeLocation =
      mapRange(args)

  given option[A](using inner: ArgSpec[A]): ArgSpec[Option[A]] with
    def describeParts: List[String] = List(s"optional ${inner.describe}")

    def parse(
      args: List[TExpr[?]],
      pos: Int,
      fnName: String
    ): Either[ParseError, (Option[A], List[TExpr[?]])] =
      args match
        case Nil => Right((None, Nil))
        // GH-603/GH-654: an EMPTY optional slot is a present blank VALUE where the slot can hold
        // one — Excel's `VLOOKUP(x,rng,2,)` is an exact match (range_lookup FALSE), `MATCH(x,rng,)`
        // exact (match_type 0), `LOG(10,)` has base 0 — and absent where it cannot (a range slot:
        // `SUMIF(rng,crit,)` sums `rng`). The dynamic-array functions that read the empty slot as
        // omitted opt out at evaluation (FunctionSpecsBase.unlessOmitted). Keeping the slot
        // present also keeps the formula's text: the trailing `,)` reprints, so a structural edit
        // can never turn Excel's exact match into an approximate one.
        case TExpr.Missing :: rest =>
          inner.parse(args, pos, fnName) match
            case Right((value, rest2)) => Right((Some(value), rest2))
            case Left(_) => Right((None, rest))
        case _ =>
          inner.parse(args, pos, fnName).map { case (value, rest) => (Some(value), rest) }

    def toValues(args: Option[A]): List[ArgValue] =
      args.toList.flatMap(inner.toValues)

    override def scalarSlots(args: Option[A]): List[(TExpr[?], LiftSlot)] =
      args.toList.flatMap(inner.scalarSlots)

    override def replaceScalarSlots(
      args: Option[A],
      replacements: List[TExpr[?]]
    ): (Option[A], List[TExpr[?]]) =
      args match
        case None => (None, replacements)
        case Some(value) =>
          val (replaced, rest) = inner.replaceScalarSlots(value, replacements)
          (Some(replaced), rest)

    override def renderSlots(args: Option[A], printer: ArgPrinter): List[Option[String]] =
      args match
        // one absent marker per slot the inner spec would render, so the comma count matches
        // whether or not the argument is present (every inner spec is single-slot today)
        case None => List.fill(inner.describeParts.size)(None)
        case Some(value) => inner.renderSlots(value, printer)

    def map(
      args: Option[A]
    )(
      mapExpr: TExpr[?] => TExpr[?],
      mapRange: TExpr.RangeLocation => TExpr.RangeLocation
    ): Option[A] =
      args.map(inner.map(_)(mapExpr, mapRange))

  given list[A](using inner: ArgSpec[A]): ArgSpec[List[A]] with
    def describeParts: List[String] = List(s"${inner.describe}...")

    def parse(
      args: List[TExpr[?]],
      pos: Int,
      fnName: String
    ): Either[ParseError, (List[A], List[TExpr[?]])] =
      @annotation.tailrec
      def loop(
        remaining: List[TExpr[?]],
        acc: List[A]
      ): Either[ParseError, (List[A], List[TExpr[?]])] =
        remaining match
          case Nil => Right((acc.reverse, Nil))
          case _ =>
            inner.parse(remaining, pos, fnName) match
              case Right((value, rest)) => loop(rest, value :: acc)
              case Left(err) => Left(err)
      loop(args, Nil)

    def toValues(args: List[A]): List[ArgValue] =
      args.flatMap(inner.toValues)

    override def scalarSlots(args: List[A]): List[(TExpr[?], LiftSlot)] =
      args.flatMap(inner.scalarSlots)

    override def replaceScalarSlots(
      args: List[A],
      replacements: List[TExpr[?]]
    ): (List[A], List[TExpr[?]]) =
      val (replacedReversed, rest) =
        args.foldLeft((List.empty[A], replacements)) { case ((acc, remaining), value) =>
          val (replaced, next) = inner.replaceScalarSlots(value, remaining)
          (replaced :: acc, next)
        }
      (replacedReversed.reverse, rest)

    override def renderSlots(args: List[A], printer: ArgPrinter): List[Option[String]] =
      args.flatMap(inner.renderSlots(_, printer))

    def map(
      args: List[A]
    )(
      mapExpr: TExpr[?] => TExpr[?],
      mapRange: TExpr.RangeLocation => TExpr.RangeLocation
    ): List[A] =
      args.map(inner.map(_)(mapExpr, mapRange))

  given emptyTuple: ArgSpec[EmptyTuple] with
    def describeParts: List[String] = Nil

    def parse(
      args: List[TExpr[?]],
      pos: Int,
      fnName: String
    ): Either[ParseError, (EmptyTuple, List[TExpr[?]])] =
      Right((EmptyTuple, args))

    def toValues(args: EmptyTuple): List[ArgValue] = Nil

    def map(
      args: EmptyTuple
    )(
      mapExpr: TExpr[?] => TExpr[?],
      mapRange: TExpr.RangeLocation => TExpr.RangeLocation
    ): EmptyTuple =
      args

  given tuple[H, T <: Tuple](using head: ArgSpec[H], tail: ArgSpec[T]): ArgSpec[H *: T] with
    def describeParts: List[String] =
      head.describeParts ++ tail.describeParts

    def parse(
      args: List[TExpr[?]],
      pos: Int,
      fnName: String
    ): Either[ParseError, (H *: T, List[TExpr[?]])] =
      for
        (h, rest) <- head.parse(args, pos, fnName)
        (t, rest2) <- tail.parse(rest, pos, fnName)
      yield (h *: t, rest2)

    def toValues(args: H *: T): List[ArgValue] =
      head.toValues(args.head) ++ tail.toValues(args.tail)

    override def scalarSlots(args: H *: T): List[(TExpr[?], LiftSlot)] =
      head.scalarSlots(args.head) ++ tail.scalarSlots(args.tail)

    override def replaceScalarSlots(
      args: H *: T,
      replacements: List[TExpr[?]]
    ): (H *: T, List[TExpr[?]]) =
      val (h, rest) = head.replaceScalarSlots(args.head, replacements)
      val (t, rest2) = tail.replaceScalarSlots(args.tail, rest)
      (h *: t, rest2)

    override def renderSlots(args: H *: T, printer: ArgPrinter): List[Option[String]] =
      head.renderSlots(args.head, printer) ++ tail.renderSlots(args.tail, printer)

    def map(
      args: H *: T
    )(
      mapExpr: TExpr[?] => TExpr[?],
      mapRange: TExpr.RangeLocation => TExpr.RangeLocation
    ): H *: T =
      head.map(args.head)(mapExpr, mapRange) *: tail
        .map(args.tail)(mapExpr, mapRange)

  /** Variadic numeric arg: either a range location or a numeric expression. */
  type NumericArg = Either[TExpr.RangeLocation, TExpr[BigDecimal]]

  given numericArg: ArgSpec[NumericArg] with
    def describeParts: List[String] = List("number or range")

    def parse(
      args: List[TExpr[?]],
      pos: Int,
      fnName: String
    ): Either[ParseError, (NumericArg, List[TExpr[?]])] =
      args match
        case TExpr.RangeRef(range, form) :: tail =>
          Right((Left(TExpr.RangeLocation.Local(range, form)), tail))
        case TExpr.SheetRange(sheet, range, form) :: tail =>
          Right((Left(TExpr.RangeLocation.CrossSheet(sheet, range, form)), tail))
        // GH-353: external-workbook ranges take the range branch (like the other two shapes)
        case TExpr.ExternalRange(index, name, range, form) :: tail =>
          Right((Left(TExpr.RangeLocation.External(index, name, range, form)), tail))
        // GH-612: an error literal takes the range branch so SUM(#REF!) round-trips to the same
        // AST the shifter writes for an off-grid range
        case TExpr.ErrorLit(error, qualifier) :: tail =>
          Right((Left(TExpr.RangeLocation.Error(error, qualifier)), tail))
        case head :: tail =>
          Right((Right(TExpr.asNumericExpr(head)), tail))
        case Nil =>
          Left(ParseError.InvalidArguments(fnName, pos, describe, "0 arguments"))

    def toValues(args: NumericArg): List[ArgValue] =
      args match
        case Left(loc) => List(ArgValue.Range(loc))
        case Right(expr) => List(ArgValue.Expr(expr))

    def map(
      args: NumericArg
    )(
      mapExpr: TExpr[?] => TExpr[?],
      mapRange: TExpr.RangeLocation => TExpr.RangeLocation
    ): NumericArg =
      args match
        case Left(loc) => Left(mapRange(loc))
        case Right(expr) => Right(mapExpr(expr).asInstanceOf[TExpr[BigDecimal]])

  /**
   * GH-197: SUMPRODUCT arg that accepts either a range location OR an array-producing expression.
   *
   * Unlike NumericArg which coerces to TExpr[BigDecimal], this accepts TExpr[Any] to handle array
   * expressions like `(A1:A5="Yes")*B1:B5` which evaluate to ArrayResult.
   */
  type SumProductArg = Either[TExpr.RangeLocation, TExpr[Any]]

  @SuppressWarnings(Array("org.wartremover.warts.AsInstanceOf"))
  given sumProductArg: ArgSpec[SumProductArg] with
    def describeParts: List[String] = List("array or range")

    def parse(
      args: List[TExpr[?]],
      pos: Int,
      fnName: String
    ): Either[ParseError, (SumProductArg, List[TExpr[?]])] =
      args match
        case TExpr.RangeRef(range, form) :: tail =>
          Right((Left(TExpr.RangeLocation.Local(range, form)), tail))
        case TExpr.SheetRange(sheet, range, form) :: tail =>
          Right((Left(TExpr.RangeLocation.CrossSheet(sheet, range, form)), tail))
        // GH-353: external-workbook ranges take the range branch (like the other two shapes)
        case TExpr.ExternalRange(index, name, range, form) :: tail =>
          Right((Left(TExpr.RangeLocation.External(index, name, range, form)), tail))
        case TExpr.ErrorLit(error, qualifier) :: tail =>
          Right((Left(TExpr.RangeLocation.Error(error, qualifier)), tail))
        case head :: tail =>
          Right((Right(head.asInstanceOf[TExpr[Any]]), tail))
        case Nil =>
          Left(ParseError.InvalidArguments(fnName, pos, describe, "0 arguments"))

    def toValues(args: SumProductArg): List[ArgValue] =
      args match
        case Left(loc) => List(ArgValue.Range(loc))
        case Right(expr) => List(ArgValue.Expr(expr))

    def map(
      args: SumProductArg
    )(
      mapExpr: TExpr[?] => TExpr[?],
      mapRange: TExpr.RangeLocation => TExpr.RangeLocation
    ): SumProductArg =
      args match
        case Left(loc) => Left(mapRange(loc))
        case Right(expr) => Right(mapExpr(expr).asInstanceOf[TExpr[Any]])

  /**
   * #964: a cash-flow argument — IRR's and NPV's values, XIRR's and XNPV's values and dates. Excel
   * takes "an array or a reference" there: a range location as before, or an array constant
   * (`IRR({-100,50})`, or an operation over array constants). Other array-valued expressions stay
   * outside the slot, a parse error as before (per-parameter array typing, #940).
   */
  enum ValuesArg derives CanEqual:
    case Range(location: TExpr.RangeLocation)
    case Constant(expr: TExpr[Any])

  /**
   * #972: one of NPV's value arguments, `NPV(rate, value1, [value2], ...)`: a reference or array as
   * in [[ValuesArg]], or a value or expression written directly (`NPV(0.1,50,60)`, a LET name,
   * `SEQUENCE(3)`): a scalar is counted whatever it is typed as (a number, a logical, numeric text)
   * and refuses when it is not numeric. Only NPV takes the direct form; IRR and the dated functions
   * keep [[ValuesArg]].
   */
  enum NpvValue derives CanEqual:
    case Flows(values: ValuesArg)
    case Direct(expr: TExpr[Any])

  @SuppressWarnings(Array("org.wartremover.warts.AsInstanceOf"))
  given npvValueSpec: ArgSpec[NpvValue] with
    def describeParts: List[String] = List("value")

    def parse(
      args: List[TExpr[?]],
      pos: Int,
      fnName: String
    ): Either[ParseError, (NpvValue, List[TExpr[?]])] =
      cashflowValues.parse(args, pos, fnName) match
        case Right((values, tail)) => Right((NpvValue.Flows(values), tail))
        case Left(error) =>
          args match
            case head :: tail => Right((NpvValue.Direct(head.asInstanceOf[TExpr[Any]]), tail))
            case Nil => Left(error)

    def toValues(args: NpvValue): List[ArgValue] =
      args match
        case NpvValue.Flows(values) => cashflowValues.toValues(values)
        case NpvValue.Direct(expr) => List(ArgValue.Expr(expr))

    def map(
      args: NpvValue
    )(
      mapExpr: TExpr[?] => TExpr[?],
      mapRange: TExpr.RangeLocation => TExpr.RangeLocation
    ): NpvValue =
      args match
        case NpvValue.Flows(values) => NpvValue.Flows(cashflowValues.map(values)(mapExpr, mapRange))
        case NpvValue.Direct(expr) => NpvValue.Direct(mapExpr(expr).asInstanceOf[TExpr[Any]])

  @SuppressWarnings(Array("org.wartremover.warts.AsInstanceOf"))
  given cashflowValues: ArgSpec[ValuesArg] with
    // still described as a range, as INDEX's array slot is a "reference" that also takes an array
    // constant: the slot kind the registry documents and the grammar laws generate from
    def describeParts: List[String] = List("range")

    def parse(
      args: List[TExpr[?]],
      pos: Int,
      fnName: String
    ): Either[ParseError, (ValuesArg, List[TExpr[?]])] =
      rangeLocation.parse(args, pos, fnName) match
        case Right((location, tail)) => Right((ValuesArg.Range(location), tail))
        case Left(_) =>
          args match
            case head :: tail if Evaluator.isArrayConstant(head) =>
              Right((ValuesArg.Constant(head.asInstanceOf[TExpr[Any]]), tail))
            case _ =>
              Left(ParseError.InvalidArguments(fnName, pos, describe, s"${args.length} arguments"))

    def toValues(args: ValuesArg): List[ArgValue] =
      args match
        case ValuesArg.Range(location) => List(ArgValue.Range(location))
        case ValuesArg.Constant(expr) => List(ArgValue.Expr(expr))

    def map(
      args: ValuesArg
    )(
      mapExpr: TExpr[?] => TExpr[?],
      mapRange: TExpr.RangeLocation => TExpr.RangeLocation
    ): ValuesArg =
      args match
        case ValuesArg.Range(location) => ValuesArg.Range(mapRange(location))
        case ValuesArg.Constant(expr) => ValuesArg.Constant(mapExpr(expr).asInstanceOf[TExpr[Any]])
