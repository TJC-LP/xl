package com.tjclp.xl.formula.graph

import com.tjclp.xl.formula.ast.{BinarySpine, TExpr}
import com.tjclp.xl.formula.functions.{ArgValue, CellMetadata}
import com.tjclp.xl.formula.parser.FormulaParser
import com.tjclp.xl.formula.printer.FormulaPrinter

/**
 * The CELL calls inside a parsed formula (#1001, #1103): the walk [[MetadataChanges]] uses to find
 * readers of cell metadata, and the check the authoring gates use to refuse a CELL Excel cannot
 * load.
 */
private[xl] object CellCalls:

  /** The first CELL call, in evaluation order, that satisfies `p`. */
  def find(expr: TExpr[?])(p: TExpr.Call[?] => Boolean): Option[TExpr.Call[?]] =
    expr match
      case call: TExpr.Call[?] =>
        Option.when(call.spec.name == "CELL" && p(call))(call).orElse {
          call.spec.argSpec
            .toValues(call.args)
            .iterator
            .flatMap {
              case ArgValue.Expr(e) => find(e)(p)
              // SUM(OFFSET(A1, CELL("width", B2), 0)): a range slot computed from a CELL call
              case ArgValue.Range(TExpr.RangeLocation.Computed(e)) => find(e)(p)
              case _ => None
            }
            .nextOption()
        }
      case chain @ (_: TExpr.Add | _: TExpr.Sub | _: TExpr.Mul | _: TExpr.Div | _: TExpr.Pow |
          _: TExpr.Concat | _: TExpr.Eq[?] | _: TExpr.Neq[?] | _: TExpr.Lt[?] | _: TExpr.Lte[?] |
          _: TExpr.Gt[?] | _: TExpr.Gte[?]) =>
        BinarySpine.operandList(chain).iterator.flatMap(find(_)(p)).nextOption()
      case TExpr.ToInt(e) => find(e)(p)
      case TExpr.UnaryPlus(e) => find(e)(p)
      case TExpr.Percent(e) => find(e)(p)
      case TExpr.DateToSerial(e) => find(e)(p)
      case TExpr.DateTimeToSerial(e) => find(e)(p)
      case TExpr.Coerced(inner, _) => find(inner)(p)
      case TExpr.Let(bindings, body) =>
        bindings.iterator.flatMap((_, value) => find(value)(p)).nextOption().orElse(find(body)(p))
      case _ => None

  /** Whether any CELL call satisfies `p`. */
  def exists(expr: TExpr[?])(p: TExpr.Call[?] => Boolean): Boolean = find(expr)(p).isDefined

  /**
   * #1103: the first `CELL(info_type, reference)` of a formula whose second argument can never be a
   * reference (an empty argument, a literal, arithmetic), as written; None when there is none or
   * the text does not parse. Excel evaluates such a call to `#VALUE!` when it is typed, but it
   * refuses to open a file that stores one, so the authoring gates reject the text.
   */
  def nonReferenceArgument(formula: String): Option[String] =
    FormulaParser.parse(formula).toOption.flatMap { expr =>
      find(expr) { call =>
        call.spec.argSpec.toValues(call.args).lift(1) match
          case Some(ArgValue.Expr(e)) => CellMetadata.neverReference(e)
          case _ => false
      }.map(call => FormulaPrinter.print(call, includeEquals = false))
    }
