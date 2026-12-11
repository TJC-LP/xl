package com.tjclp.xl.formula.functions

import com.tjclp.xl.formula.ast.{TExpr, ExprValue, BindingCoercion}
import com.tjclp.xl.formula.eval.{
  EvalError,
  Evaluator,
  ArrayArithmetic,
  ArrayResult,
  ScalarCoercion
}
import com.tjclp.xl.formula.parser.ParseError
import com.tjclp.xl.formula.{Clock, Arity}
import com.tjclp.xl.cells.{CellError, CellValue}

trait FunctionSpecsConditional extends FunctionSpecsBase:

  /**
   * GH-339: demote a whole-result evaluation failure to a 1x1 carried-error element (via the
   * [[EvalError.toCellError]] table) so an error from an entirely-unselected IF/IFS branch no
   * longer poisons the formula — broadcastIf selects it away positionally, and it only surfaces
   * where selected (as an error element, or loudly via a consuming aggregate). Failures with no
   * element form (CircularRef) stay a fatal Left.
   */
  private def carryLeft(result: Either[EvalError, Any]): Either[EvalError, Any] =
    result match
      case Left(e) =>
        EvalError
          .toCellError(e)
          .map(err => ArrayResult.single(CellValue.Error(err)): Any)
          .toRight(e)
      case right => right

  /** GH-711: IF, IFS, SWITCH and CHOOSE return what they select ([[FunctionFlags.selector]]). */
  private val Selects = FunctionFlags(selector = true)

  /** GH-339: evaluate an IF/IFS branch expression, carrying a failure as a 1x1 error element. */
  @SuppressWarnings(Array("org.wartremover.warts.AsInstanceOf"))
  private def evalBranchCarrying(ctx: EvalContext, expr: TExpr[?]): Either[EvalError, Any] =
    // #1111: over an array-constant selector in a plain cell the branches evaluate as the plain
    // cell evaluates them (a reference whole, any other expression intersected)
    if ctx.liftsConstantSelector && !ctx.arrayMode then
      carryLeft(
        ctx.evalReference(expr.asInstanceOf[TExpr[Any]]).flatMap(materializeOperand(ctx, _))
      )
    else carryLeft(evalMaybeArrayArg(ctx, expr))

  /**
   * IF(logical_test, value_if_true, [value_if_false]). #723: without value_if_false a false test is
   * the logical FALSE (`IF(FALSE,5)` is FALSE, `IF({TRUE,FALSE},{1,2})` is {1,FALSE}); an empty one
   * is a blank argument (`IF(FALSE,5,)` is 0).
   */
  val ifFn: FunctionSpec[Any] { type Args = IfArgs } =
    FunctionSpec.simple[Any, IfArgs]("IF", Arity.Range(2, 3), Selects) { (args, ctx) =>
      import ctx.given
      val (condExpr, ifTrueExpr, ifFalseOpt) = args
      // GH-333: evaluate the condition array-aware. A range-shaped condition (the classic
      // MIN(IF(A1:A10>0,…)) CSE idiom) yields an ArrayResult that must broadcast elementwise —
      // collapsing it to a scalar (the old ctx.evalExpr path) delivered a CellValue.Bool into a
      // Boolean position and crashed with a ClassCastException.
      // A failing CONDITION stays fatal (it is not a branch); GH-339 carriage below applies to
      // the two branch expressions only.
      evalCondition(ctx, condExpr).flatMap {
        case condArr: ArrayResult =>
          // CSE semantics: both branches evaluate (they broadcast elementwise against the
          // condition), so branch laziness only applies to the scalar path below. GH-339: a
          // branch that fails wholesale carries as a 1x1 error element instead of aborting.
          for
            ifTrueVal <- evalBranchCarrying(ctx, ifTrueExpr)
            ifFalseVal <- ifFalseOpt.fold[Either[EvalError, Any]](Right(false))(
              evalBranchCarrying(ctx, _)
            )
            result <- ArrayArithmetic.broadcastIf(
              condArr,
              toCellArray(ifTrueVal),
              toCellArray(ifFalseVal)
            )
          yield result
        case scalarCond =>
          // Scalar condition: coerce totally (Excel truthiness) and keep lazy branch selection.
          ScalarCoercion.coerce("IF condition", scalarCond, BindingCoercion.Bool).flatMap {
            case cond: Boolean =>
              if cond then evalSelected(ctx, ifTrueExpr)
              else ifFalseOpt.fold[Either[EvalError, Any]](Right(false))(evalSelected(ctx, _))
            case other =>
              Left(EvalError.TypeMismatch("IF condition", "boolean", other.toString))
          }
      }
    }

  // GH-76 (tier 1): variadic conditional / selection functions. Args are a flat List[TExpr[Any]].

  /** IFS(cond1, val1, cond2, val2, ...) — first TRUE condition's value, else #N/A. */
  val ifs: FunctionSpec[Any] { type Args = List[TExpr[Any]] } =
    FunctionSpec.simple[Any, List[TExpr[Any]]]("IFS", Arity.AtLeast(2), Selects) { (args, ctx) =>
      import ctx.given
      // GH-338: condition slots evaluate array-aware like IF (GH-333). A scalar condition keeps
      // the lazy pair walk; an array condition switches to CSE semantics — its value and the
      // remaining pairs all evaluate, chaining elementwise through broadcastIf with the no-match
      // #N/A as the final fallback: IFS(c1,v1,c2,v2) = if c1 then v1 else (if c2 then v2 else NA).
      // GH-339: under an array condition, the pair's VALUE and the remaining-pairs fallback are
      // branches — their failures carry as 1x1 error elements. The CURRENT pair's condition
      // failure stays fatal (it is not a branch).
      def loop(pairs: List[TExpr[Any]]): Either[EvalError, Any] =
        pairs match
          case cond :: value :: rest =>
            evalCondition(ctx, cond).flatMap {
              case condArr: ArrayResult =>
                for
                  valueVal <- evalBranchCarrying(ctx, value)
                  restVal <- carryLeft(loop(rest).flatMap(materializeOperand(ctx, _)))
                  result <- ArrayArithmetic.broadcastIf(
                    condArr,
                    toCellArray(valueVal),
                    toCellArray(restVal)
                  )
                yield result
              case scalarCond =>
                ScalarCoercion.coerce("IFS condition", scalarCond, BindingCoercion.Bool).flatMap {
                  case condBool: Boolean =>
                    if condBool then evalSelected(ctx, value) else loop(rest)
                  case other =>
                    Left(EvalError.TypeMismatch("IFS condition", "boolean", other.toString))
                }
            }
          case _ => Right(CellValue.Error(CellError.NA))
      loop(args)
    }

  /**
   * SWITCH(expr, case1, val1, ..., [default]) — value for the first matching case, else
   * default/#N/A.
   */
  val switchFn: FunctionSpec[Any] { type Args = List[TExpr[Any]] } =
    FunctionSpec.simple[Any, List[TExpr[Any]]]("SWITCH", Arity.AtLeast(3), Selects) { (args, ctx) =>
      // GH-344: an error VALUE in the target or an evaluated case propagates with its code
      // (`=SWITCH(#N/A-cell, …)` is #N/A, not a silent never-match) — errors are never "equal",
      // so without the pre-check the walk would fall through to the wrong #N/A.
      def carried(value: Any): Option[CellError] =
        ArrayArithmetic.carriedError(ArrayArithmetic.anyToCellValue(value))
      // #1161: a target or case that is an array (an array constant under an aggregate in a plain
      // cell, any array in an array formula) picks element by element, as IFS does over an array
      // condition: each array step evaluates the pair's value and the rest, then broadcasts
      def one(value: Any): Option[CellValue] = value match
        case arr: ArrayResult if arr.rows != 1 || arr.cols != 1 => None
        case arr: ArrayResult => Some(arr(0, 0))
        case scalar => Some(ArrayArithmetic.anyToCellValue(scalar))
      def loop(target: Any, pairs: List[TExpr[Any]]): Either[EvalError, Any] =
        import ctx.given
        pairs match
          case caseExpr :: value :: rest2 =>
            evalCondition(ctx, caseExpr).flatMap { caseVal =>
              (one(target), one(caseVal)) match
                case (Some(tcv), Some(cv)) =>
                  carried(cv) match
                    case Some(err) => Left(EvalError.ErrorValue(err, Some("SWITCH")))
                    case None =>
                      if ArrayArithmetic.operandsEqual(tcv, cv) then evalSelected(ctx, value)
                      else loop(target, rest2)
                case _ =>
                  for
                    valueVal <- evalBranchCarrying(ctx, value)
                    restVal <- carryLeft(loop(target, rest2).flatMap(materializeOperand(ctx, _)))
                    result <- ArrayArithmetic.broadcastSwitch(
                      toCellArray(target),
                      toCellArray(caseVal),
                      toCellArray(valueVal),
                      toCellArray(restVal)
                    )
                  yield result
            }
          case default :: Nil => evalSelected(ctx, default) // trailing default
          case _ => Right(CellValue.Error(CellError.NA))
      args match
        case target :: rest =>
          evalCondition(ctx, target).flatMap { targetVal =>
            one(targetVal).flatMap(carried) match
              case Some(err) => Left(EvalError.ErrorValue(err, Some("SWITCH")))
              case None => loop(targetVal, rest)
          }
        case _ => Right(CellValue.Error(CellError.NA))
    }

  /**
   * CHOOSE(index, val1, val2, ...) — 1-based selection; out-of-range → #VALUE!.
   *
   * #732: in an array formula an index that evaluates to an array
   * (`CHOOSE(ROW(A1:A3),"a","b","c")`, `CHOOSE({1,2},A1:A3,B1:B3)`) picks element by element, as IF
   * does over an array condition: the index and every value broadcast to one shape (an extent of 1
   * repeats, a mismatch is #N/A) and each position takes the value its index names, so the result
   * is {"a";"b";"c"} and a 3×2 array. A plain cell, and a scalar index, select one value lazily as
   * before.
   */
  val choose: FunctionSpec[Any] { type Args = List[TExpr[Any]] } =
    FunctionSpec.simple[Any, List[TExpr[Any]]]("CHOOSE", Arity.AtLeast(2), Selects) { (args, ctx) =>
      import ctx.given
      def select(n: BigDecimal, values: List[TExpr[Any]]): Either[EvalError, Any] =
        values.lift(n.toInt - 1) match
          case Some(v) => evalSelected(ctx, v)
          case None => Right(CellValue.Error(CellError.Value))
      def scalarChoice(idxExpr: TExpr[Any], values: List[TExpr[Any]]): Either[EvalError, Any] =
        ctx.evalExpr(TExpr.asNumericExpr(idxExpr)).flatMap(select(_, values))
      args match
        case idxExpr :: values if ctx.arrayMode || ctx.liftsConstantSelector =>
          evalCondition(ctx, idxExpr).flatMap {
            case idxArr: ArrayResult if idxArr.rows != 1 || idxArr.cols != 1 =>
              values
                .foldLeft[Either[EvalError, Vector[ArrayResult]]](Right(Vector(idxArr))) {
                  case (Left(err), _) => Left(err)
                  case (Right(acc), value) =>
                    evalBranchCarrying(ctx, value).map(v => acc :+ toCellArray(v))
                }
                .flatMap(ArrayArithmetic.broadcastChoose)
            // a 1x1 array or a scalar index selects one value, lazily, from the index already
            // evaluated (a RAND index draws once)
            case single =>
              val index = single match
                case one: ArrayResult => one(0, 0)
                case scalar => scalar
              ScalarCoercion.coerce("CHOOSE index", index, BindingCoercion.Numeric).flatMap {
                case n: BigDecimal => select(n, values)
                case _ => Right(CellValue.Error(CellError.Value))
              }
          }
        case idxExpr :: values => scalarChoice(idxExpr, values)
        case _ => Right(CellValue.Error(CellError.Value))
    }
