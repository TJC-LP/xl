package com.tjclp.xl.formula.parser

import com.tjclp.xl.formula.ast.{BinarySpine, TExpr}
import com.tjclp.xl.formula.eval.ArrayResult
import com.tjclp.xl.formula.functions.{ArgValue, ReferenceOperators}

/**
 * GH-1175: the oracle behind the lint's `dv-formula-rejected` rule. Excel refuses reference
 * operators and array constants in data-validation criteria and removes the whole validation when a
 * file carries one. Given a DV `<formula1>`/`<formula2>` text (file form, no leading '='),
 * [[check]] names the first such construct, `None` otherwise. Its type is
 * `WorkbookLint.ValidationFormulaCheck`; the CLI's `lint` and `Excel.lint` pass it.
 *
 * Refused, anywhere in the formula, function arguments included:
 *   - the union operator: `($A$1:$A$3,$B$1:$B$3)`
 *   - the intersection operator: `$A$1:$A$9 $A$3:$B$5`
 *   - the range operator `:` with an operand that is not a cell reference: `$A$1:INDEX(…)`,
 *     `INDEX(…):INDEX(…)`, `$A$1:$A$5:$A$9`
 *   - an array constant: `{"a","b"}`, `SUM({1,2})>0`
 *
 * Accepted: a plain area (`$A$1:$A$9`, `$A:$A`, `Lists!$A$1:$A$5`), a defined name (whatever it
 * holds), OFFSET and INDIRECT, and an inline list (`"a:b,c d"`, a string literal).
 *
 * Only a positive match in the parse tree is a finding. A text the parser refuses, or one that
 * overflows its stack, yields `None`: unparseable text is the `formula-unparseable` rule's class.
 *
 * Excel's Data Validation dialog states the rule: "You may not use reference operators (such as
 * unions, intersections, and ranges) or array constants for Data Validation criteria." Verified in
 * Excel for Mac 16 by opening files whose only validation holds `$T$34:INDEX(…)` or a union (the
 * validation is removed on open) and a plain area, OFFSET or INDIRECT (kept); the other forms were
 * refused when set through Excel's object model.
 */
object ValidationFormula:

  /** The oracle: the refused construct in a validation formula, `None` for every other text. */
  val check: String => Option[String] = text =>
    try
      FormulaParser.parse(s"=$text") match
        case Right(expr) => refused(expr)
        case Left(_) => None
    catch case _: StackOverflowError => None

  private val Union = "the union operator"
  private val Intersection = "the intersection operator"
  private val Range = "the range operator ':' on an operand that is not a cell reference"
  private val ArrayConstant = "an array constant"

  /** The first refused construct in `expr`, in a left-to-right walk. */
  private def refused(expr: TExpr[?]): Option[String] =
    expr match
      case ReferenceOperators.OperatorCall(call) =>
        Some(if call.spec.name == ReferenceOperators.UnionName then Union else Intersection)
      case ReferenceOperators.RangeOperatorCall(_) => Some(Range)
      case TExpr.Lit(_: ArrayResult) => Some(ArrayConstant)
      case call: TExpr.Call[?] =>
        firstOf(call.spec.argSpec.toValues(call.args)) {
          case ArgValue.Expr(e) => refused(e)
          case ArgValue.Range(TExpr.RangeLocation.Computed(e)) => refused(e)
          case ArgValue.Range(_) => None
        }
      case TExpr.Aggregate(_, TExpr.RangeLocation.Computed(e)) => refused(e)
      case chain if BinarySpine.isBinary(chain) =>
        firstOf(BinarySpine.operandList(chain))(refused)
      case TExpr.UnaryPlus(e) => refused(e)
      case TExpr.Percent(e) => refused(e)
      case TExpr.ToInt(e) => refused(e)
      case TExpr.DateToSerial(e) => refused(e)
      case TExpr.DateTimeToSerial(e) => refused(e)
      case TExpr.Coerced(e, _) => refused(e)
      case TExpr.Let(bindings, body) =>
        firstOf(bindings.map(_._2) :+ body)(refused)
      // References, names, literals and errors hold no operator
      case _ => None

  private def firstOf[A](items: List[A])(f: A => Option[String]): Option[String] =
    items.iterator.map(f).collectFirst { case Some(found) => found }
