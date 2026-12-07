package com.tjclp.xl.formula.functions

import com.tjclp.xl.formula.ast.{TExpr, ExprValue}
import com.tjclp.xl.formula.eval.{
  ArrayArithmetic,
  ArrayResult,
  EvalError,
  EvalResult,
  Evaluator,
  RangeOperand,
  ScalarCoercion
}
import com.tjclp.xl.formula.parser.ParseError
import com.tjclp.xl.formula.printer.FormulaPrinter
import com.tjclp.xl.formula.{Clock, Arity}

import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.{CellError, CellValue, FormulaKind}
import com.tjclp.xl.context.SourceContent
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.styles.CellStyle

trait FunctionSpecsReference extends FunctionSpecsBase:
  // extractARef is inherited from FunctionSpecsBase (shared with OFFSET).

  private def extractCellRange(expr: TExpr[?]): Option[CellRange] = expr match
    case TExpr.RangeRef(range, _) => Some(range)
    case TExpr.SheetRange(_, range, _) => Some(range)
    case _ => None

  /**
   * GH-612: the error an error-literal argument names — `ROW(#REF!)`, `ROWS(#REF!)` are that error,
   * not a host failure. Takes `TExpr[?]` so the `TExpr[Nothing]` case is not judged unreachable
   * against a `TExpr[Any]` argument.
   */
  private def errorLiteral(expr: TExpr[?]): Option[CellError] = expr match
    case TExpr.ErrorLit(error, _) => Some(error)
    case _ => None

  /** The sheet a reference expression is qualified with, if any (CELL reads the qualifier). */
  private def extractSheetName(expr: TExpr[?]): Option[SheetName] = expr match
    case TExpr.SheetPolyRef(sheet, _, _) => Some(sheet)
    case TExpr.SheetRef(sheet, _, _, _) => Some(sheet)
    case TExpr.SheetRange(sheet, _, _) => Some(sheet)
    case _ => None

  @annotation.tailrec
  private def columnToLetter(col: Int, acc: String = ""): String =
    if col < 0 then acc
    else if acc.isEmpty && col <= 25 then ('A' + col).toChar.toString
    else
      val remainder = col % 26
      val quotient = col / 26 - 1
      val letter = ('A' + remainder).toChar
      if quotient < 0 then letter.toString + acc
      else columnToLetter(quotient, letter.toString + acc)

  /**
   * GH-476: HYPERLINK(link_location, [friendly_name]) — absent from the roster, so an ordinary
   * "click through to the source" cell aborted recalc with an UnknownFunction host error.
   *
   * The evaluated VALUE of a HYPERLINK cell is its display text: friendly_name when supplied, the
   * link itself otherwise. The jump target is display-layer metadata, not part of the value plane
   * (xl models real hyperlinks on `Sheet.hyperlinks`).
   */
  val hyperlink: FunctionSpec[String] { type Args = HyperlinkArgs } =
    FunctionSpec.simple[String, HyperlinkArgs]("HYPERLINK", Arity.Range(1, 2)) { (args, ctx) =>
      val (linkExpr, friendlyOpt) = args
      for
        link <- ctx.evalExpr(linkExpr)
        friendly <- friendlyOpt.fold[Either[EvalError, Option[String]]](Right(None))(expr =>
          ctx.evalExpr(expr).map(Some(_))
        )
      yield friendly.getOrElse(link)
    }

  val row: FunctionSpec[BigDecimal] { type Args = Option[AnyExpr] } =
    FunctionSpec.simple[BigDecimal, Option[AnyExpr]](
      "ROW",
      Arity.Range(0, 1),
      flags = FunctionFlags(
        returnsNumeric = true,
        requiresReferenceArguments = true,
        boundsReferenceAxis = true
      )
    ) { (exprOpt, ctx) =>
      exprOpt match
        case Some(expr) => positions("ROW", expr, ctx, alongRows = true)
        case None =>
          // Zero-argument form: ROW() returns row of current cell
          ctx.currentCell match
            case Some(ref) => Right(BigDecimal(ref.row.index0 + 1))
            case None =>
              Left(
                EvalError.EvalFailed(
                  "ROW() with no arguments requires a cell context",
                  Some("ROW()")
                )
              )
    }

  val column: FunctionSpec[BigDecimal] { type Args = Option[AnyExpr] } =
    FunctionSpec.simple[BigDecimal, Option[AnyExpr]](
      "COLUMN",
      Arity.Range(0, 1),
      flags = FunctionFlags(
        returnsNumeric = true,
        requiresReferenceArguments = true,
        boundsReferenceAxis = true
      )
    ) { (exprOpt, ctx) =>
      exprOpt match
        case Some(expr) => positions("COLUMN", expr, ctx, alongRows = false)
        case None =>
          // Zero-argument form: COLUMN() returns column of current cell
          ctx.currentCell match
            case Some(ref) => Right(BigDecimal(ref.col.index0 + 1))
            case None =>
              Left(
                EvalError.EvalFailed(
                  "COLUMN() with no arguments requires a cell context",
                  Some("COLUMN()")
                )
              )
    }

  /**
   * GH-712: ROW's and COLUMN's numbers for a reference — a cell or range, or the reference a name,
   * OFFSET, INDIRECT, INDEX, IF or CHOOSE denotes. A reference spanning several rows (ROW) or
   * columns (COLUMN) is an array in array mode, ROW's a column (`ROW(A1:B3)` is {1;2;3}) and
   * COLUMN's a row, as Excel's; a plain cell keeps its first number, the top-left legacy Excel
   * keeps of an array value (`SUM(ROW(A1:A10))` is 1, never the intersected row). The array leaves
   * through the BigDecimal-typed call as any array-mode result does (the array-mode typing
   * invariant); only the Either container is cast.
   */
  @SuppressWarnings(Array("org.wartremover.warts.AsInstanceOf"))
  private def positions(
    fnName: String,
    expr: AnyExpr,
    ctx: EvalContext,
    alongRows: Boolean
  ): Either[EvalError, BigDecimal] =
    def axis(range: CellRange): (Int, Int) =
      if alongRows then (range.rowStart.index0, range.rowEnd.index0)
      else (range.colStart.index0, range.colEnd.index0)
    def numbers(reference: CellRange): Either[EvalError, Any] =
      // a plain cell's number is the reference's own first row or column: SUMPRODUCT's shared
      // extent only aligns arrays, so it never reaches the scalar answer
      if !ctx.arrayMode then Right(BigDecimal(axis(reference)._1 + 1))
      else
        val range = ctx.boundArrayRange(reference)
        // CellRange.empty (start past end, so no rows or columns): a whole axis SUMPRODUCT
        // constrained to an empty sheet's used area has no numbers
        if range.height <= 0 || range.width <= 0 then Right(ArrayResult.empty)
        else
          val (first, last) = axis(range)
          if first == last then Right(BigDecimal(first + 1))
          else Right(ArrayResult.positions(first + 1, last - first + 1, alongRows))
    def notAReference: EvalError =
      EvalError.EvalFailed(
        s"$fnName requires a cell reference",
        Some(s"$fnName(${FormulaPrinter.print(expr, includeEquals = false)})")
      )
    // GH-612: ROW(#REF!) is #REF!, the error value the argument names
    val result: Either[EvalError, Any] = errorLiteral(expr) match
      case Some(error) => Left(EvalError.ErrorValue(error))
      case None =>
        extractCellRange(expr).orElse(extractARef(expr).map(at => CellRange(at, at))) match
          case Some(range) => numbers(range)
          case None =>
            ctx.evalReference(expr).flatMap {
              case RangeOperand(_, range) => numbers(range)
              // a value is no reference, but the error value an unresolvable INDIRECT or OFFSET
              // computes instead of one is ROW's result (`ROW(INDIRECT("nowhere!!"))` is #REF!)
              case other =>
                val value = other match
                  case array: ArrayResult if !array.isEmpty => array(0, 0)
                  case scalar => scalar
                val error = value match
                  case cell: CellValue => ArrayArithmetic.carriedError(cell)
                  case _ => None
                Left(error.fold(notAReference)(EvalError.ErrorValue(_)))
            }
    result.asInstanceOf[Either[EvalError, BigDecimal]]

  val rows: FunctionSpec[BigDecimal] { type Args = AnyExpr } =
    FunctionSpec.simple[BigDecimal, AnyExpr](
      "ROWS",
      Arity.one,
      flags = FunctionFlags(
        returnsNumeric = true,
        requiresReferenceArguments = true,
        arrayArguments = ArrayArguments.All
      )
    ) { (expr, ctx) =>
      // GH-612: ROWS(#REF!) is #REF!, the error value the argument names
      errorLiteral(expr).map(e => Left(EvalError.ErrorValue(e))).getOrElse {
        extractCellRange(expr) match
          case Some(range) =>
            val rowCount = range.rowEnd.index0 - range.rowStart.index0 + 1
            Right(BigDecimal(rowCount))
          case None =>
            // GH-655: an array-valued argument — a spill reference, a call, range arithmetic —
            // counts the array's rows, as in Excel (ROWS(A1#), ROWS(SEQUENCE(3))); a scalar is 1
            dimensions(ctx, expr).map((rowCount, _) => BigDecimal(rowCount))
      }
    }

  val columns: FunctionSpec[BigDecimal] { type Args = AnyExpr } =
    FunctionSpec.simple[BigDecimal, AnyExpr](
      "COLUMNS",
      Arity.one,
      flags = FunctionFlags(
        returnsNumeric = true,
        requiresReferenceArguments = true,
        arrayArguments = ArrayArguments.All
      )
    ) { (expr, ctx) =>
      errorLiteral(expr).map(e => Left(EvalError.ErrorValue(e))).getOrElse {
        extractCellRange(expr) match
          case Some(range) =>
            val colCount = range.colEnd.index0 - range.colStart.index0 + 1
            Right(BigDecimal(colCount))
          case None =>
            // GH-655: an array-valued argument counts the array's columns, as in Excel; a scalar
            // is 1
            dimensions(ctx, expr).map((_, colCount) => BigDecimal(colCount))
      }
    }

  /**
   * ROWS' and COLUMNS' argument is Excel's reference class: a reference it evaluates to — one IF or
   * CHOOSE select, the one OFFSET, INDIRECT or INDEX return, a name bound to one — is counted
   * without reading it (`ROWS(OFFSET(A:A,0,1))` is 1048576), an array by its shape, a scalar as
   * 1x1. In a plain cell the argument's value positions intersect as everywhere else
   * (`ROWS(IF(A1:A10>2,A1:A10,A1:A3))` in a row where the condition fails is 3).
   *
   * #725: an argument that evaluates to an error value is that error, as in Excel: the `#REF!` an
   * OFFSET off the grid or an INDIRECT to a missing sheet computes instead of a reference
   * (directly, through a name, a LET name or a selector), or `NA()`. A reference to a cell holding
   * an error is still a reference (`ROWS(A6)` is 1), and an array keeps its shape whatever it holds
   * (`ROWS({1,#N/A;2,3})` is 2, `ROWS({#N/A})` 1, through a name or LET name too).
   */
  @SuppressWarnings(Array("org.wartremover.warts.AsInstanceOf"))
  private def dimensions(ctx: EvalContext, expr: TExpr[?]): Either[EvalError, (Int, Int)] =
    ctx.evalReference(expr.asInstanceOf[TExpr[Any]]).flatMap {
      case RangeOperand(_, range) => Right((range.height, range.width))
      case ar: ArrayResult => Right((ar.rows, ar.cols))
      case cell: CellValue =>
        ArrayArithmetic.carriedError(cell).fold(Right((1, 1)))(e => Left(EvalError.ErrorValue(e)))
      case _ => Right((1, 1))
    }

  /**
   * AREAS(reference) — GH-669: the number of areas a reference denotes: 1 for a cell, a range, a
   * name bound to one or a reference a function returns; the count of a union's areas (nested
   * unions flatten, overlaps count: `AREAS(((A1,B1),C1))` is 3); the areas an intersection leaves
   * (`AREAS((A1:A5,C1:C5) A2:C2)` is 2, an empty one `#NULL!`). A value is not a reference —
   * `AREAS(1)` and `AREAS("A1")` are parse errors, as in Excel.
   */
  val areasFn: FunctionSpec[BigDecimal] { type Args = ReferenceOperators.Operand } =
    FunctionSpec.simple[BigDecimal, ReferenceOperators.Operand](
      "AREAS",
      Arity.one,
      flags = FunctionFlags(returnsNumeric = true)
    )((operand, ctx) =>
      ReferenceOperators.areas(operand, ctx).map(found => BigDecimal(found.size))
    )(using
      ReferenceOperators.referenceOperand
    )

  val address: FunctionSpec[String] { type Args = AddressArgs } =
    FunctionSpec.simple[String, AddressArgs]("ADDRESS", Arity.Range(2, 5)) { (args, ctx) =>
      val (rowExpr, colExpr, absNumOpt, a1Opt, sheetOpt) = args
      val absNumExpr = absNumOpt.getOrElse(TExpr.Lit(BigDecimal(1)))
      val a1Expr = a1Opt.getOrElse(TExpr.Lit(true))
      for
        row <- ctx.evalExpr(rowExpr)
        col <- ctx.evalExpr(colExpr)
        absNum <- ctx.evalExpr(absNumExpr)
        a1Style <- ctx.evalExpr(a1Expr)
        sheetName <- sheetOpt match
          case Some(expr) => ctx.evalExpr(expr).map(Some(_))
          case None => Right(None)
      yield
        val rowInt = row.toInt
        val colInt = col.toInt
        val absType = absNum.toInt

        if rowInt < 1 || colInt < 1 then "#VALUE!"
        else if a1Style then
          val colLetter = columnToLetter(colInt - 1)
          val (colPrefix, rowPrefix) = absType match
            case 1 => ("$", "$")
            case 2 => ("", "$")
            case 3 => ("$", "")
            case _ => ("", "")
          val refStr = s"$colPrefix$colLetter$rowPrefix$rowInt"
          sheetName match
            case Some(sn) => s"$sn!$refStr"
            case None => refStr
        else
          val rowPart = absType match
            case 1 | 2 => s"R$rowInt"
            case _ => s"R[$rowInt]"
          val colPart = absType match
            case 1 | 3 => s"C$colInt"
            case _ => s"C[$colInt]"
          val refStr = s"$rowPart$colPart"
          sheetName match
            case Some(sn) => s"$sn!$refStr"
            case None => refStr
    }

  /**
   * #959: the file a workbook was read from, when it was read from a file, without the `.` and `..`
   * segments of the path it was opened by (`./book.xlsx`), as Excel shows it. Lexical only: the
   * recorded path keeps its spelling for IO.
   */
  private def sourcePath(ctx: EvalContext): Option[String] =
    ctx.workbook.flatMap(_.sourceContext).map(_.content.physical).collect {
      case SourceContent.OnDisk(path) => path.normalize.toString
    }

  /**
   * #959: CELL("width") — a column's width as Excel reports it, in whole characters of the default
   * font's widest digit. A stored width (`<col width>`, `<sheetFormatPr defaultColWidth>`) carries
   * 5px of cell padding; ECMA-376 §18.3.1.13 turns it into pixels and back into characters, at the
   * 7px digit of Excel's default Calibri 11, and Excel rounds to the nearest whole character (8.43
   * → 8, 10.71 → 11; observed in Excel for Mac, where 9.33 → 9 and 9.5 → 10). A width in characters
   * is a multiple of 1/7 here, so it never falls exactly on a half. A hidden column is 0 wide. An
   * unsized column takes the sheet's default width, else Excel's stock 8.43 characters.
   */
  private def cellWidth(sheet: Sheet, at: ARef): Int =
    val props = sheet.getColumnProperties(at.col)
    if props.hidden then 0
    else
      props.width.orElse(sheet.defaultColumnWidth) match
        case None => StockColumnCharacters
        case Some(stored) =>
          val pixels = math.floor((256 * stored + math.floor(128.0 / DigitPx)) / 256 * DigitPx)
          math.max(0, math.floor((pixels - PaddingPx) / DigitPx + 0.5)).toInt

  // unreachable: topLeft reports positional's error first when there is no cell
  private val noCell = EvalError.EvalFailed("CELL: no cell to read", None)

  private val DigitPx = 7.0
  private val PaddingPx = 5.0
  private val StockColumnCharacters = 8

  /**
   * #982: the number format of a cell, as CELL("format"), "color" and "parentheses" read it. A
   * position with no cell record shows its row's format, else its column's, as Excel displays it; a
   * record with no style of its own is General whatever its row or column carries (a `<c>` without
   * `s` is xf 0, which is why SheetEdits keeps such a record when a styled row's cell is cleared).
   */
  private def formatInfo(sheet: Sheet, at: ARef): CellFormatInfo.Info =
    val styleId = sheet.cells.get(at) match
      case Some(cell) => cell.styleId
      case None =>
        sheet
          .getRowProperties(at.row)
          .styleId
          .orElse(sheet.getColumnProperties(at.col).styleId)
    CellFormatInfo.of(styleId.flatMap(sheet.styleRegistry.get).getOrElse(CellStyle.default))

  private def flag(on: Boolean): CellValue = CellValue.Number(BigDecimal(if on then 1 else 0))

  /** #959: CELL("type") of a non-blank cell — "l" (label) for text, "v" for any other value. */
  private def cellType(value: ExprValue): String =
    if ScalarCoercion.cellText(toCellValue(value)).isDefined then "l" else "v"

  /**
   * GH-424: CELL(info_type, [reference]) — the info arms the house corpus uses. Every print tab in
   * the exemplar books carries `=CELL("Filename",$B$2)` as its path + tab self-label.
   *
   * Supported arms (case-insensitive like Excel): "filename" (directory + [file] + sheet from the
   * eval context's workbook path, else the file the workbook was read from (#959) — the empty
   * string when neither is known, Excel's pre-save behavior), "address" (absolute A1 form of the
   * reference's top-left cell), "row" and "col" (1-based coordinates), "width" (#959: the top-left
   * cell's column width in whole characters, see [[cellWidth]]), "contents" (#959: the top-left
   * cell's value), "type" (#959: "b" blank, "l" text, "v" anything else) and "format", "color" and
   * "parentheses" (#982: the top-left cell's number format as Excel codes it, see
   * [[CellFormatInfo]]). Every arm but "contents" and "type" reads only the reference's address,
   * sheet, column or number format, never its value
   * ([[com.tjclp.xl.formula.graph.ValueDependencies.cellAddressOnlyInfoTypes]]); omitted, the arms
   * fall back to the current cell (ROW()/COLUMN() convention; "filename" needs only the ambient
   * sheet), except "contents" and "type", which need a reference (#959: Excel reads the selected
   * cell; the current cell would read itself). The arms xl does not model (prefix, protect) and
   * unknown ones are Excel's #VALUE! as a clean per-cell error value, never a throw.
   *
   * Volatile like NOW(): the value derives from the evaluation context (workbook path, position,
   * column width, number format), so full recalculation always recomputes it fresh.
   */
  val cellFn: FunctionSpec[CellValue] { type Args = CellArgs } =
    FunctionSpec.simple[CellValue, CellArgs]("CELL", Arity.Range(1, 2)) { (args, ctx) =>
      val (infoTypeExpr, refOpt) = args
      ctx.evalExpr(infoTypeExpr).flatMap { infoType =>
        // (top-left ARef if the reference or cell context provides one, subject sheet)
        val target: Either[EvalError, (Option[ARef], SheetName)] = refOpt match
          case Some(expr) =>
            extractARef(expr) match
              case Some(aref) =>
                Right((Some(aref), extractSheetName(expr).getOrElse(ctx.sheet.name)))
              case None =>
                Left(
                  EvalError.EvalFailed(
                    "CELL requires a cell reference",
                    Some(s"CELL($infoType, ${FormulaPrinter.print(expr, includeEquals = false)})")
                  )
                )
          case None => Right((ctx.currentCell, ctx.sheet.name))
        def positional(f: ARef => CellValue): Either[EvalError, CellValue] =
          target.flatMap {
            case (Some(aref), _) => Right(f(aref))
            case (None, _) =>
              Left(
                EvalError.EvalFailed(
                  s"CELL(\"$infoType\") with no reference requires a cell context",
                  Some(s"CELL($infoType)")
                )
              )
          }
        // #959: the top-left cell, for the arms that read the cell itself
        def topLeft: Either[EvalError, (ARef, SheetName)] =
          target.flatMap {
            case (Some(aref), sheetName) => Right((aref, sheetName))
            case (None, _) => positional(_ => CellValue.Empty).flatMap(_ => Left(noCell))
          }
        def located: Either[EvalError, (ARef, Sheet)] =
          topLeft.flatMap {
            case (aref, sheetName) if sheetName == ctx.sheet.name => Right((aref, ctx.sheet))
            case (aref, sheetName) =>
              Evaluator
                .resolveRangeLocation(
                  TExpr.RangeLocation.CrossSheet(sheetName, CellRange(aref, aref)),
                  ctx.sheet,
                  ctx.workbook
                )
                .map((sheet, _) => (aref, sheet))
          }
        // read as a plain reference to that one cell reads it
        def topLeftValue: Either[EvalError, ExprValue] =
          topLeft.flatMap { (aref, sheetName) =>
            val qualified = refOpt.exists(extractSheetName(_).isDefined)
            evalValue(
              ctx,
              if qualified then TExpr.SheetPolyRef(sheetName, aref) else TExpr.PolyRef(aref)
            )
          }
        // #959: an arm that reads the value needs a reference. Without one Excel reads the
        // selected cell, which xl has no notion of; the current cell would read itself (circular)
        def readingArm(arm: String): Either[EvalError, Unit] =
          if refOpt.isDefined then Right(())
          else
            Left(
              EvalError.ErrorValue(
                CellError.Value,
                Some(s"CELL(\"$arm\") needs a reference: without one Excel reads the selected cell")
              )
            )
        infoType.toLowerCase(java.util.Locale.ROOT) match
          case "filename" =>
            target.map { case (_, sheetName) =>
              ctx.workbookPath.orElse(sourcePath(ctx)) match
                case None => CellValue.Text("") // Excel: empty until the workbook is saved
                case Some(path) =>
                  // Excel's shape: directory + [file] + sheet, e.g. /models/[lbo.xlsx]DCF
                  val cut = math.max(path.lastIndexOf('/'), path.lastIndexOf('\\')) + 1
                  CellValue.Text(s"${path.take(cut)}[${path.drop(cut)}]${sheetName.value}")
            }
          case "address" =>
            positional(aref =>
              CellValue.Text(s"$$${columnToLetter(aref.col.index0)}$$${aref.row.index0 + 1}")
            )
          case "row" => positional(aref => CellValue.Number(BigDecimal(aref.row.index0 + 1)))
          case "col" => positional(aref => CellValue.Number(BigDecimal(aref.col.index0 + 1)))
          case "width" =>
            located.map((aref, sheet) => CellValue.Number(BigDecimal(cellWidth(sheet, aref))))
          case "format" =>
            located.map((aref, sheet) => CellValue.Text(formatInfo(sheet, aref).formatText))
          case "color" =>
            located.map((aref, sheet) => flag(formatInfo(sheet, aref).colored))
          case "parentheses" =>
            located.map((aref, sheet) => flag(formatInfo(sheet, aref).parenthesized))
          case "contents" =>
            readingArm("contents").flatMap(_ => topLeftValue.map(toCellValue))
          case "type" =>
            // blank is the cell holding nothing, not a formula whose result is empty
            readingArm("type").flatMap(_ => located).flatMap { (aref, sheet) =>
              if sheet(aref).value == CellValue.Empty then Right(CellValue.Text("b"))
              else
                topLeftValue match
                  // an error in the cell is a value: Excel's "v"
                  case Left(EvalError.ErrorValue(_, _)) => Right(CellValue.Text("v"))
                  case other => other.map(value => CellValue.Text(cellType(value)))
            }
          case other =>
            Left(
              EvalError.ErrorValue(
                CellError.Value,
                Some(
                  s"CELL: info_type '$other' is not supported " +
                    "(supported: filename, address, row, col, width, format, color, parentheses, " +
                    "contents, type)"
                )
              )
            )
      }
    }

  // ===== GH-604: SINGLE — the implicit-intersection operator `@` =====

  /** A defined-name argument, as the range location it may denote. */
  private def nameLocation(expr: TExpr[?]): Option[TExpr.RangeLocation] = expr match
    case TExpr.NameRef(name) => Some(TExpr.RangeLocation.Name(name, None))
    case TExpr.SheetNameRef(sheet, name) => Some(TExpr.RangeLocation.Name(name, Some(sheet)))
    case _ => None

  /**
   * Shapes that print as one primary — everything the `@` operand slot re-parses unparenthesized.
   */
  private def isPrimaryShape(expr: TExpr[?]): Boolean = expr match
    // GH-669: an intersection spells a space, so `@(A1:B2 B1:C2)` keeps its parens (a union
    // prints its own)
    case ReferenceOperators.OperatorCall(call) =>
      call.spec.name != ReferenceOperators.IntersectionName
    // GH-713: `@(A1:INDEX(…))` keeps its parens — the stored form's `_xlfn.SINGLE(…)` wraps one
    // reference token and one call, never a `:` chain
    case ReferenceOperators.RangeOperatorCall(_) => false
    case _: TExpr.Add | _: TExpr.Sub | _: TExpr.Mul | _: TExpr.Div | _: TExpr.Pow |
        _: TExpr.Percent | _: TExpr.Concat | _: TExpr.UnaryPlus[?] | _: TExpr.Eq[?] |
        _: TExpr.Neq[?] | _: TExpr.Lt[?] | _: TExpr.Lte[?] | _: TExpr.Gt[?] | _: TExpr.Gte[?] =>
      false
    case TExpr.Coerced(inner, _) => isPrimaryShape(inner)
    case TExpr.ToInt(inner) => isPrimaryShape(inner)
    case TExpr.DateToSerial(inner) => isPrimaryShape(inner)
    case TExpr.DateTimeToSerial(inner) => isPrimaryShape(inner)
    case _ => true

  private def renderIntersectionOperand(arg: ArgSpec.SumProductArg, printer: ArgPrinter): String =
    arg match
      case Left(location) => printer.location(location)
      case Right(expr) =>
        val text = printer.expr(expr)
        if isPrimaryShape(expr) then text else s"($text)"

  /**
   * SINGLE(x) — GH-604: the stored form (`_xlfn.SINGLE`) of Excel 365's implicit-intersection
   * operator, spelled `@x` in the formula bar and in this model (the parser accepts both, the
   * printer emits `@x`, `FormulaStorage` maps the two at the `<f>` boundary).
   *
   * Semantics: a scalar or a single cell is itself; a range intersects with the formula's cell (see
   * [[Evaluator.implicitIntersection]]) — the cell in the formula's row for a column vector, in its
   * column for a row vector, `#VALUE!` otherwise; a reference a name, a LET name or a function
   * (OFFSET, INDIRECT, INDEX, IF, CHOOSE…) evaluates to intersects the same way, so `@f` is the
   * plain cell's `f`; an array VALUE (SEQUENCE, FILTER, arithmetic) collapses to its top-left
   * element.
   */
  @SuppressWarnings(Array("org.wartremover.warts.AsInstanceOf"))
  val single: FunctionSpec[CellValue] { type Args = ArgSpec.SumProductArg } =
    FunctionSpec.simple[CellValue, ArgSpec.SumProductArg](
      "SINGLE",
      Arity.one,
      renderFn = Some((arg, printer) => s"@${renderIntersectionOperand(arg, printer)}")
    ) { (arg, ctx) =>
      def intersect(targetSheet: Sheet, range: CellRange): Either[EvalError, CellValue] =
        Evaluator
          .implicitIntersection(range, ctx.currentCell)
          .flatMap(rangeCellReader(targetSheet, ctx))
      def resolved(location: TExpr.RangeLocation): Option[(Sheet, CellRange)] =
        Evaluator.resolveRangeLocation(location, ctx.sheet, ctx.workbook).toOption
      arg match
        case Left(location) =>
          Evaluator.resolveRangeLocation(location, ctx.sheet, ctx.workbook).flatMap {
            case (targetSheet, range) => intersect(targetSheet, range)
          }
        case Right(expr) =>
          nameLocation(expr).flatMap(resolved) match
            case Some((targetSheet, range)) => intersect(targetSheet, range)
            // a function that returns a reference (OFFSET, INDIRECT, INDEX, IF, CHOOSE…), a name
            // computing one, a LET name bound to one: the reference it evaluates to intersects
            case None if denotesReference(expr) =>
              ctx.evalReference(expr.asInstanceOf[TExpr[Any]]).flatMap {
                case RangeOperand(targetSheet, range) => intersect(targetSheet, range)
                case other => Right(topLeft(other))
              }
            case None =>
              val value = expr match
                case _: TExpr.PolyRef | _: TExpr.SheetPolyRef | _: TExpr.UnaryPlus[?] =>
                  TExpr.asResolvedValueExpr(expr)
                case other => other
              ctx.evalArrayExpr(value.asInstanceOf[TExpr[Any]]).map(topLeft)
    }

  /** An array value's top-left element (Empty when empty); a scalar as its CellValue. */
  private def topLeft(value: Any): CellValue = value match
    case ar: ArrayResult => if ar.isEmpty then CellValue.Empty else ar(0, 0)
    case scalar => ArrayArithmetic.anyToCellValue(scalar)

  /** An operand of `@` that may evaluate to a reference rather than an array value. */
  private def denotesReference(expr: TExpr[?]): Boolean = expr match
    case call: TExpr.Call[?] => Evaluator.referenceFunctions.contains(call.spec.name)
    case _: TExpr.NameRef | _: TExpr.SheetNameRef | _: TExpr.BindingRef |
        _: TExpr.CoercedBindingRef[?] | _: TExpr.Let[?] =>
      true
    case TExpr.Coerced(inner, _) => denotesReference(inner)
    case _ => false

  // ===== GH-655: ANCHORARRAY — the spill reference `x#` =====

  /**
   * The shapes the spill operator `#` applies to: one cell reference or one defined name, qualified
   * or not. The parser's postfix arm and the printer share this rule so `x#` re-parses whenever it
   * prints.
   */
  def isSpillAnchorShape(expr: TExpr[?]): Boolean = expr match
    case _: TExpr.PolyRef | _: TExpr.SheetPolyRef | _: TExpr.Ref[?] | _: TExpr.SheetRef[?] |
        _: TExpr.ExternalRef | _: TExpr.NameRef | _: TExpr.SheetNameRef =>
      true
    case _ => false

  /** The anchor an `x#` operand names, as a range location: one cell, or a name (bound to one). */
  private def anchorLocation(arg: ArgSpec.SumProductArg): Option[TExpr.RangeLocation] =
    arg match
      case Left(location) => Some(location)
      case Right(expr) => anchorOf(expr)

  // the scrutinee is a TExpr[?]: constructor patterns on the Nothing-typed reference cases are
  // unreachable against a TExpr[Any] (invariant GADT), so the widening is load-bearing
  private def anchorOf(expr: TExpr[?]): Option[TExpr.RangeLocation] =
    expr match
      case TExpr.PolyRef(at, _) => Some(TExpr.RangeLocation.Local(CellRange(at, at)))
      case TExpr.Ref(at, _, _) => Some(TExpr.RangeLocation.Local(CellRange(at, at)))
      case TExpr.SheetPolyRef(sheet, at, _) =>
        Some(TExpr.RangeLocation.CrossSheet(sheet, CellRange(at, at)))
      case TExpr.SheetRef(sheet, at, _, _) =>
        Some(TExpr.RangeLocation.CrossSheet(sheet, CellRange(at, at)))
      case other => nameLocation(other)

  /**
   * Return the array referenced by `anchor#`. If the file includes an array range and a saved
   * result at the anchor, read the saved cells in that range. This also lets xl read a saved spill
   * from a function it cannot calculate. Otherwise, evaluate the formula at the anchor cell.
   *
   * #803: a formula returning one value produces a one-cell array. A formula returning an Excel
   * error produces a one-cell array containing that error. Constants, blank cells and cells inside
   * another formula's spill still return `#REF!`.
   */
  private def spillOf(
    anchorSheet: Sheet,
    anchor: ARef,
    ctx: EvalContext
  ): Either[EvalError, ArrayResult] =
    def notAnchor: Either[EvalError, ArrayResult] =
      Left(
        EvalError.ErrorValue(
          CellError.Ref,
          Some(s"${anchor.toA1}#: not the anchor of a spilled array")
        )
      )
    // An existing array stays an array. A single value becomes a one-cell array.
    // For single values and errors, follow the same rules as the existing cellResult helper
    // in eval/SheetEvaluator.scala. We apply those rules here without calling that helper:
    // a formula that refers to an empty cell returns 0, so its array contains 0.
    // An Excel error becomes a one-cell array containing that error.
    // Other failures, such as cycles or exceeding the depth limit, remain Left.
    def asSpill(raw: Either[EvalError, Any]): Either[EvalError, ArrayResult] =
      raw match
        case Right(ar: ArrayResult) => Right(ar)
        case Right(scalar) =>
          unwrapCachedValue(EvalResult.toCellValue(scalar)) match
            case CellValue.Empty => Right(ArrayResult.single(CellValue.Number(BigDecimal(0))))
            case value => Right(ArrayResult.single(value))
        case Left(err) =>
          EvalError.toErrorValue(err) match
            case Some(code) => Right(ArrayResult.single(CellValue.Error(code)))
            case None => Left(err)
    def evaluated(text: String): Either[EvalError, ArrayResult] =
      asSpill(
        Evaluator.evalSpillFormula(
          text,
          anchorSheet,
          ctx.clock,
          ctx.workbook,
          ctx.depth,
          ctx.rng,
          ctx.passMemo,
          ctx.workbookPath,
          ctx.aggregateMemo,
          anchor
        )
      )
    anchorSheet.cells.valueAt(anchor) match
      case CellValue.Formula(text, cached, FormulaKind.ArrayFormula(ref, _, _, _)) =>
        // GH-695: an evaluation fold that computed this anchor in the current generation recorded
        // its result; the recorded extent's cells are then the previous generation's spill
        ctx.aggregateMemo.flatMap(_.recordedSpill(anchorSheet.name, anchor)) match
          case Some(raw) => asSpill(raw)
          case None =>
            if cached.isDefined then readRangeArray(ref, anchorSheet, ctx)
            else evaluated(text)
      case CellValue.Formula(text, _, _: FormulaKind.Normal) => evaluated(text)
      case _ => notAnchor

  private def renderSpillReference(arg: ArgSpec.SumProductArg, printer: ArgPrinter): String =
    arg match
      case Right(expr) if isSpillAnchorShape(expr) => s"${printer.expr(expr)}#"
      // not a shape `#` can follow (a range, a value): the call spelling, which re-parses
      case Left(location) => s"ANCHORARRAY(${printer.location(location)})"
      case Right(expr) => s"ANCHORARRAY(${printer.expr(expr)})"

  /**
   * ANCHORARRAY(x) — GH-655: the stored form (`_xlfn.ANCHORARRAY`) of Excel 365's spill reference,
   * spelled `x#` in the formula bar and in this model (the parser accepts both, the printer emits
   * `x#`, `FormulaStorage` maps the two at every formula-text boundary). `x` is one cell — a
   * reference or a defined name bound to a cell — and the value is the whole array that cell's
   * formula spills (see [[spillOf]]). Reference-returning like OFFSET, so it collapses in scalar
   * positions, folds under aggregates and spills standalone. `dynamicDeps`: the static graph sees
   * the anchor cell, never its spill, so readers are deferred to the end of recalculation order.
   */
  val anchorArray: FunctionSpec[ArrayResult] { type Args = ArgSpec.SumProductArg } =
    FunctionSpec.simple[ArrayResult, ArgSpec.SumProductArg](
      "ANCHORARRAY",
      Arity.one,
      flags = FunctionFlags(dynamicDeps = true),
      renderFn = Some((arg, printer) => renderSpillReference(arg, printer))
    ) { (arg, ctx) =>
      anchorLocation(arg) match
        case None =>
          Left(
            EvalError.ErrorValue(
              CellError.Ref,
              Some("the spill operator # takes a cell reference or a name")
            )
          )
        case Some(location) =>
          Evaluator.resolveRangeLocation(location, ctx.sheet, ctx.workbook).flatMap {
            case (targetSheet, range) =>
              if range.width == 1 && range.height == 1 then spillOf(targetSheet, range.start, ctx)
              else
                Left(
                  EvalError.ErrorValue(
                    CellError.Ref,
                    Some(s"${range.toA1}#: the spill operator takes one cell, a spill's anchor")
                  )
                )
          }
    }
