package com.tjclp.xl.formula.graph

import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.{Cell, CellValue, FormulaKind}
import com.tjclp.xl.formula.ast.{BinarySpine, TExpr}
import com.tjclp.xl.formula.eval.SheetEvaluator
import com.tjclp.xl.formula.functions.{ArgValue, CellMetadata}
import com.tjclp.xl.formula.graph.DependencyGraph.QualifiedRef
import com.tjclp.xl.formula.parser.FormulaParser
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook

/**
 * #1001: the formulas whose CELL result an edit changed without changing any cell value: a style
 * change under `CELL("format"|"color"|"parentheses")`, a width or visibility change under
 * `CELL("width")`, a Normal-font change under either.
 *
 * Those arms read the referenced cell's address-only edge ([[ValueDependencies]]), so a restyled or
 * resized cell has no value edge to its reader and `changedRefs` (values only) never seeds it. As
 * [[NameChanges]] does for a changed name, this seeds the readers directly: a reader is a formula
 * with a CELL call whose arm and target are known statically and whose answer differs between the
 * two workbooks, or one whose arm is not a literal (it may read anything).
 *
 * A CELL call whose reference is not a cell reference is the `#VALUE!` of #978 and reads nothing.
 * The answers are compared as CELL computes them ([[CellMetadata]]), so an edit that leaves a
 * result unchanged (a colour, a border) seeds nothing.
 */
private[xl] object MetadataChanges:

  def readers(before: Workbook, after: Workbook): Set[QualifiedRef] =
    // one parse per distinct formula text, and no state beyond this call
    val parsed = scala.collection.mutable.HashMap.empty[String, Option[TExpr[?]]]
    def sheetOf(wb: Workbook, name: SheetName): Option[Sheet] =
      wb.sheets.find(_.name == name).orElse(wb.sheets.find(_.name.folded == name.folded))

    def differs(arm: String, sheet: SheetName, at: ARef): Boolean =
      (sheetOf(before, sheet), sheetOf(after, sheet)) match
        case (Some(old), Some(fresh)) =>
          arm match
            case "width" =>
              CellMetadata.width(old, Some(before), at) !=
                CellMetadata.width(fresh, Some(after), at)
            case other =>
              val was = CellMetadata.formatInfo(old, at)
              val now = CellMetadata.formatInfo(fresh, at)
              other match
                case "color" => was.colored != now.colored
                case "parentheses" => was.parenthesized != now.parenthesized
                case _ => was.formatText != now.formatText
        case _ => true

    // What a formula that may read any arm (a run-time info_type, text the parser rejects) depends
    // on: whether any style, column, row or Normal font differs between the two books at all
    lazy val anyMetadataChange: Boolean =
      before.metadata.defaultFont != after.metadata.defaultFont ||
        before.sheets.size != after.sheets.size ||
        after.sheets.exists { fresh =>
          sheetOf(before, fresh.name).forall { old =>
            old.styleRegistry != fresh.styleRegistry ||
            old.columnProperties != fresh.columnProperties ||
            old.rowProperties != fresh.rowProperties ||
            old.defaultColumnWidth != fresh.defaultColumnWidth ||
            old.baseColumnWidth != fresh.baseColumnWidth ||
            old.cells.refs.exists(r => old.cells.styleAt(r) != fresh.cells.styleAt(r))
          }
        }

    def reference(expr: TExpr[?]): Option[(Option[SheetName], ARef)] = expr match
      case TExpr.PolyRef(ref, _) => Some((None, ref))
      case TExpr.Ref(ref, _, _) => Some((None, ref))
      case TExpr.SheetPolyRef(sheet, ref, _) => Some((Some(sheet), ref))
      case TExpr.SheetRef(sheet, ref, _, _) => Some((Some(sheet), ref))
      case TExpr.RangeRef(range, _) => Some((None, range.start))
      case TExpr.SheetRange(sheet, range, _) => Some((Some(sheet), range.start))
      case _ => None

    // Whether this CELL call, on `home`'s sheet at `at`, reads metadata that differs
    def affected(call: TExpr.Call[?], home: SheetName, at: ARef): Boolean =
      val args = call.spec.argSpec.toValues(call.args)
      val arm = args.headOption match
        case Some(ArgValue.Expr(TExpr.Lit(text: String))) =>
          Some(text.toLowerCase(java.util.Locale.ROOT))
        case _ => None
      arm match
        case Some(known) if !CellMetadata.InfoTypes.contains(known) => false
        case None => anyMetadataChange // an info_type computed at run time may name any arm
        case Some(known) =>
          args.lift(1) match
            case None => differs(known, home, at) // no reference: the formula's own cell
            case Some(ArgValue.Expr(e)) =>
              reference(e).exists((sheet, ref) => differs(known, sheet.getOrElse(home), ref))
            case Some(_) => false

    def exists(expr: TExpr[?])(p: TExpr.Call[?] => Boolean): Boolean =
      expr match
        case call: TExpr.Call[?] =>
          (call.spec.name == "CELL" && p(call)) ||
          call.spec.argSpec.toValues(call.args).exists {
            case ArgValue.Expr(e) => exists(e)(p)
            // SUM(OFFSET(A1, CELL("width", B2), 0)): a range slot computed from a CELL call
            case ArgValue.Range(TExpr.RangeLocation.Computed(e)) => exists(e)(p)
            case _ => false
          }
        case chain @ (_: TExpr.Add | _: TExpr.Sub | _: TExpr.Mul | _: TExpr.Div | _: TExpr.Pow |
            _: TExpr.Concat | _: TExpr.Eq[?] | _: TExpr.Neq[?] | _: TExpr.Lt[?] | _: TExpr.Lte[?] |
            _: TExpr.Gt[?] | _: TExpr.Gte[?]) =>
          BinarySpine.existsOperand(chain)(exists(_)(p))
        case TExpr.ToInt(e) => exists(e)(p)
        case TExpr.UnaryPlus(e) => exists(e)(p)
        case TExpr.Percent(e) => exists(e)(p)
        case TExpr.DateToSerial(e) => exists(e)(p)
        case TExpr.DateTimeToSerial(e) => exists(e)(p)
        case TExpr.Coerced(inner, _) => exists(inner)(p)
        case TExpr.Let(bindings, body) =>
          bindings.exists((_, value) => exists(value)(p)) || exists(body)(p)
        case _ => false

    after.sheets.iterator.flatMap { sheet =>
      sheet.cells.iterator.collect {
        case cell @ Cell(ref, _, _, _) if (cell.value match
              case CellValue.Formula(_, _, _: FormulaKind.DataTable) => false
              case CellValue.Formula(text, _, _) =>
                text.toUpperCase(java.util.Locale.ROOT).contains("CELL(") &&
                SheetEvaluator.pinnedSourceCache(cell.value).isEmpty &&
                (parsed.getOrElseUpdate(text, FormulaParser.parse(text).toOption) match
                    case Some(expr) => exists(expr)(affected(_, sheet.name, ref))
                    case None => anyMetadataChange // text the parser rejects certifies nothing
                )
              case _ => false
            ) =>
          QualifiedRef(sheet.name, ref)
      }
    }.toSet
