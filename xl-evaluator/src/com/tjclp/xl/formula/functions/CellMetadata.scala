package com.tjclp.xl.formula.functions

import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.formula.ast.TExpr
import com.tjclp.xl.sheets.{ColumnUnits, Sheet}
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.font.Font
import com.tjclp.xl.workbooks.Workbook

/**
 * What CELL reads of a cell's formatting and column (#959, #975, #982), shared by the function and
 * by [[com.tjclp.xl.formula.graph.MetadataChanges]], which asks whether an edit changed it.
 */
private[xl] object CellMetadata:

  /** The CELL info types whose answer comes from a style or a column property, not a value. */
  val InfoTypes: Set[String] = Set("width", "format", "color", "parentheses")

  /** An argument whose value is never a reference: literals and operators over values (#978). */
  @annotation.tailrec
  def neverReference(expr: TExpr[?]): Boolean = expr match
    case _: TExpr.Lit[?] | TExpr.Missing => true
    case _: (TExpr.Add | TExpr.Sub | TExpr.Mul | TExpr.Div | TExpr.Pow | TExpr.Concat |
          TExpr.Eq[?] | TExpr.Neq[?] | TExpr.Lt[?] | TExpr.Lte[?] | TExpr.Gt[?] | TExpr.Gte[?] |
          TExpr.Percent) =>
      true
    case TExpr.Coerced(inner, _) => neverReference(inner)
    case TExpr.UnaryPlus(inner) => neverReference(inner)
    case _ => false

  /**
   * #959: CELL("width") — a column's width as Excel reports it, in whole characters of the Normal
   * font's widest digit (#975: the workbook's own Normal font, Calibri 11's 7 px digit when the
   * workbook has none or the host cannot measure it; see [[ColumnUnits]]). A hidden column is 0
   * wide. An unsized column takes the sheet's `defaultColWidth`, else the column Excel draws for
   * its `baseColWidth` characters (8 when absent).
   */
  def width(sheet: Sheet, workbook: Option[Workbook], at: ARef): Int =
    val props = sheet.getColumnProperties(at.col)
    if props.hidden then 0
    else
      val digitPx =
        ColumnUnits.digitPx(workbook.map(_.metadata.defaultFont.getOrElse(Font.default)))
      props.width.orElse(sheet.defaultColumnWidth) match
        case None => ColumnUnits.unsizedCharacters(sheet.baseColumnWidth)
        case Some(stored) => ColumnUnits.characters(stored, digitPx)

  /**
   * #982: the number format of a cell, as CELL("format"), "color" and "parentheses" read it. A
   * position with no cell record shows its row's format, else its column's, as Excel displays it; a
   * record with no style of its own is General whatever its row or column carries (a `<c>` without
   * `s` is xf 0, which is why SheetEdits keeps such a record when a styled row's cell is cleared).
   */
  def formatInfo(sheet: Sheet, at: ARef): CellFormatInfo.Info =
    val styleId = sheet.cells.get(at) match
      case Some(cell) => cell.styleId
      case None =>
        sheet
          .getRowProperties(at.row)
          .styleId
          .orElse(sheet.getColumnProperties(at.col).styleId)
    CellFormatInfo.of(styleId.flatMap(sheet.styleRegistry.get).getOrElse(CellStyle.default))
