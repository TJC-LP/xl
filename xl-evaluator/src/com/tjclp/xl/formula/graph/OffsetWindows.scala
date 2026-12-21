package com.tjclp.xl.formula.graph

import scala.collection.immutable.TreeMap

import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.{Cell, CellValue, FormulaKind}
import com.tjclp.xl.formula.ast.TExpr
import com.tjclp.xl.formula.functions.{ArgValue, FunctionSpecs, ReferenceOperators}
import com.tjclp.xl.formula.functions.ReferenceOperators.Envelope
import com.tjclp.xl.sheets.{CellStore, Sheet}
import com.tjclp.xl.workbooks.Workbook

/**
 * #792: the one value window of a literal OFFSET, when it can replace all the reader's edges. Both
 * graph builds and dynamic classification ask the same question of their workbook snapshot. A
 * formula in the window could read back into this reader, even through other cells or on a branch
 * never taken. Keep these on #829's dynamic path, including constants an array or data table
 * produces. A later edit replacing a constant with a formula gets a fresh decision.
 */
private[graph] final class OffsetWindows(workbook: Workbook):
  // A qualifier must resolve unambiguously. Build a target's index only for a candidate window.
  private lazy val targets = workbook.sheets.groupBy(_.name.folded).collect {
    case (key, Vector(sheet)) => key -> Target(sheet)
  }

  def read(expr: TExpr[?], current: SheetName, at: ARef): Option[(SheetName, CellRange)] =
    for
      call <- singleOffset(expr)
      (qualifier, range) <- call.spec.envelope(
        call.args,
        ReferenceOperators.envelope(_, ReferenceOperators.staticShape, Some(at)),
        Some(at)
      ) match
        case Envelope.Exact(Vector(leaf), _) => Some(leaf)
        case _ => None
      source <- targets.get(current.folded)
      if source.plainReader(at)
      target <- targets.get(qualifier.getOrElse(current).folded)
      if target.sheet.name != current || !range.contains(at)
      // Whole axes can be trimmed to the used extent during evaluation.
      if !range.isFullColumn && !range.isFullRow && target.constantsOnly(range)
    yield (target.sheet.name, range)

  /**
   * Only wrappers that add no reads and cannot redirect or resize the reference. An OFFSET in
   * SUMIF's third slot, for example, may read well past its own window. A name, another dynamic
   * function or a volatile sibling must never lose its own scheduling.
   */
  @annotation.tailrec
  private def singleOffset(expr: TExpr[?]): Option[TExpr.Call[?]] = expr match
    case call: TExpr.Call[?] if call.spec eq FunctionSpecs.offset => Some(call)
    case call: TExpr.Call[?] if call.spec eq FunctionSpecs.sum =>
      call.spec.argSpec.toValues(call.args) match
        case List(ArgValue.Expr(e)) => singleOffset(e)
        case List(ArgValue.Range(TExpr.RangeLocation.Computed(e))) => singleOffset(e)
        case _ => None
    case TExpr.Coerced(inner, _) => singleOffset(inner)
    case TExpr.UnaryPlus(inner) => singleOffset(inner)
    case TExpr.Add(x, TExpr.Lit(_)) => singleOffset(x)
    case TExpr.Add(TExpr.Lit(_), x) => singleOffset(x)
    case TExpr.Sub(x, TExpr.Lit(_)) => singleOffset(x)
    case TExpr.Sub(TExpr.Lit(_), x) => singleOffset(x)
    case TExpr.Mul(x, TExpr.Lit(_)) => singleOffset(x)
    case TExpr.Mul(TExpr.Lit(_), x) => singleOffset(x)
    case TExpr.Div(x, TExpr.Lit(_)) => singleOffset(x)
    case TExpr.Div(TExpr.Lit(_), x) => singleOffset(x)
    case _ => None

  private final class Target(val sheet: Sheet):
    def plainReader(at: ARef): Boolean = sheet.cells.valueAt(at) match
      case CellValue.Formula(_, _, FormulaKind.Normal(false, false)) => true
      case _ => false

    // A column of growing windows must not rescan all earlier rows for each reader. CellStore
    // visits unsigned row numbers in order. Ignore negative rows from unchecked shifts so the
    // signed Ints in each column stay sorted for binary search.
    private lazy val formulaRows = TreeMap.from(
      sheet.cells.iterator
        .collect {
          case Cell(ref, _: CellValue.Formula, _, _) if ref.row.index0 >= 0 => ref
        }
        .toVector
        .groupMap(_.col.index0)(_.row.index0)
    )
    private lazy val outputs = sheet.cells.iterator.collect {
      case Cell(_, CellValue.Formula(_, _, a: FormulaKind.ArrayFormula), _, _) => a.ref
      case Cell(_, CellValue.Formula(_, _, t: FormulaKind.DataTable), _, _) => t.ref
    }.toSet

    def constantsOnly(range: CellRange): Boolean =
      !sheet.cells.hasTag(CellStore.FormulaTags) || (
        !outputs.exists(_.intersects(range)) &&
          !formulaRows
            .iteratorFrom(range.colStart.index0)
            .takeWhile(_._1 <= range.colEnd.index0)
            .exists { case (_, rows) =>
              val start = rows.search(range.rowStart.index0).insertionPoint
              rows.lift(start).exists(_ <= range.rowEnd.index0)
            }
      )
