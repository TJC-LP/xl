package com.tjclp.xl.formula

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{Column, Row, SheetName}
import com.tjclp.xl.cells.{Cell, CellError, CellValue}
import com.tjclp.xl.sheets.{ColumnProperties, RowProperties, Sheet}
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.numfmt.NumFmt
import munit.FunSuite

/**
 * #982: CELL("format"), CELL("color") and CELL("parentheses") read the referenced cell's number
 * format. The expected values are Microsoft Excel's: Excel 16.115 for Mac (en-US) recalculated one
 * made-up book per format code below, with CELL beside each cell.
 */
class CellFormatInfoSpec extends FunSuite:

  private val emptySheet = new Sheet(name = SheetName.unsafe("Test"))

  private def styled(
    style: CellStyle,
    value: CellValue = CellValue.Number(BigDecimal("45000.25"))
  ) =
    emptySheet.put(ref"B2", value).withCellStyle(ref"B2", style)

  private def info(sheet: Sheet, infoType: String): Either[Any, CellValue] =
    sheet.evaluateFormula(s"=CELL(\"$infoType\",B2)")

  /** (format code, CELL("format"), CELL("color"), CELL("parentheses")) as Excel reported them. */
  private val excel: List[(String, String, Int, Int)] = List(
    ("General", "G", 0, 0),
    ("0", "F0", 0, 0),
    ("0.00", "F2", 0, 0),
    ("#,##0", ",0", 0, 0),
    ("#,##0.00", ",2", 0, 0),
    ("0.000", "F3", 0, 0),
    ("#,##0.000", ",3", 0, 0),
    ("0.0000000000", "F10", 0, 0),
    ("#", "F0", 0, 0),
    ("#.##", "F2", 0, 0),
    ("#,##0,,", ",0", 0, 0),
    ("$#,##0_);($#,##0)", ",0", 0, 0),
    ("$#,##0_);[Red]($#,##0)", ",0-", 1, 0),
    ("$#,##0.00_);($#,##0.00)", ",2", 0, 0),
    ("$#,##0.00_);[Red]($#,##0.00)", ",2-", 1, 0),
    ("$#,##0.00", ",2", 0, 0),
    ("[$€-407] #,##0.00", ",2", 0, 0),
    ("£#,##0.00", ",2", 0, 0),
    ("\"$\"#,##0.00", "C2", 0, 0),
    ("0%", "P0", 0, 0),
    ("0.00%", "P2", 0, 0),
    ("0.0%", "P1", 0, 0),
    ("0.00E+00", "S2", 0, 0),
    ("0.0E+0", "S1", 0, 0),
    ("##0.0E+0", "S1", 0, 0),
    ("# ?/?", "G", 0, 0),
    ("# ??/??", "G", 0, 0),
    ("@", "G", 0, 0),
    ("m/d/yy", "D4", 0, 0),
    ("m/d/yyyy", "D4", 0, 0),
    ("d-mmm-yy", "D1", 0, 0),
    ("dd-mmm-yy", "D1", 0, 0),
    ("d-mmm", "D2", 0, 0),
    ("dd-mmm", "D2", 0, 0),
    ("mmm-yy", "D3", 0, 0),
    ("mm/dd", "D5", 0, 0),
    ("m/d/yy h:mm", "D4", 0, 0),
    ("h:mm AM/PM", "D7", 0, 0),
    ("h:mm:ss AM/PM", "D6", 0, 0),
    ("h:mm", "D9", 0, 0),
    ("h:mm:ss", "D8", 0, 0),
    ("mm:ss", "G", 0, 0),
    ("[h]:mm:ss", "G", 0, 0),
    ("mmss.0", "G", 0, 0),
    ("yyyy-mm-dd", "G", 0, 0),
    ("dddd, mmmm d, yyyy", "D2", 0, 0),
    ("mmmm yyyy", "D3", 0, 0),
    ("yyyy", "G", 0, 0),
    ("mmm", "G", 0, 0),
    ("0.00;[Red]0.00", "F2-", 1, 0),
    ("0.00;[Red]-0.00", "F2-", 1, 0),
    ("[Red]0.00", "F2", 0, 0),
    ("[Blue]0.00;[Red]0.00", "F2-", 1, 0),
    ("[Blue]0.00", "F2", 0, 0),
    ("(0.00)", "F2()", 0, 1),
    ("0.00_);(0.00)", "F2", 0, 0),
    ("0.00;(0.00)", "F2", 0, 0),
    ("#,##0 ;(#,##0)", ",0", 0, 0),
    ("#,##0 ;[Red](#,##0)", ",0-", 1, 0),
    ("#,##0.00;(#,##0.00)", ",2", 0, 0),
    ("#,##0.00;[Red](#,##0.00)", ",2-", 1, 0),
    ("_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)", ",0", 0, 0),
    ("_(\"$\"* #,##0_);_(\"$\"* (#,##0);_(\"$\"* \"-\"_);_(@_)", "C0", 0, 0),
    ("_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)", ",2", 0, 0),
    ("_(\"$\"* #,##0.00_);_(\"$\"* (#,##0.00);_(\"$\"* \"-\"??_);_(@_)", "C2", 0, 0),
    ("0.00 \"kg\"", "F2", 0, 0),
    ("0;-0;0;@", "F0", 0, 0),
    ("d-mmm-yyyy", "D1", 0, 0),
    ("d mmm yy", "D1", 0, 0),
    ("d/mmm/yy", "D1", 0, 0),
    ("mmm d, yyyy", "D4", 0, 0),
    ("mmm d", "D5", 0, 0),
    ("mmmm d", "D5", 0, 0),
    ("d mmmm yyyy", "D1", 0, 0),
    ("mmm-yyyy", "D3", 0, 0),
    ("mmm yy", "D3", 0, 0),
    ("mmmm", "G", 0, 0),
    ("yy", "G", 0, 0),
    ("mm/dd/yy", "D4", 0, 0),
    ("mm/dd/yyyy", "D4", 0, 0),
    ("m-d-yy", "D4", 0, 0),
    ("d/m/yy", "D1", 0, 0),
    ("dd/mm/yyyy", "D1", 0, 0),
    ("yyyy/m/d", "G", 0, 0),
    ("m/yy", "D3", 0, 0),
    ("mm/yy", "D3", 0, 0),
    ("m/d h:mm", "D5", 0, 0),
    ("d-mmm h:mm", "D2", 0, 0),
    ("dd-mmm-yy h:mm", "D1", 0, 0),
    ("m/d/yy h:mm:ss", "D4", 0, 0),
    ("mm/dd/yy hh:mm AM/PM", "D4", 0, 0),
    ("h:mm:ss.0", "D8", 0, 0),
    ("h AM/PM", "G", 0, 0),
    ("hh:mm", "D9", 0, 0),
    ("hh:mm:ss", "D8", 0, 0),
    ("h:mm A/P", "D7", 0, 0),
    ("h:mm:ss A/P", "D6", 0, 0),
    ("ddd", "G", 0, 0),
    ("dddd", "G", 0, 0),
    ("mmmmm", "G", 0, 0),
    ("d.m.yy", "D1", 0, 0),
    ("mm/d", "D5", 0, 0),
    ("m/dd", "D5", 0, 0),
    ("m/d;@", "D5", 0, 0),
    ("[$-409]m/d/yy", "D2", 0, 0),
    ("[$-409]h:mm AM/PM", "G", 0, 0),
    ("[$-F800]dddd, mmmm dd, yyyy", "G", 0, 0),
    ("[$-F400]h:mm:ss AM/PM", "G", 0, 0),
    ("[$-409]d-mmm-yy;@", "G", 0, 0),
    ("dddd, mmmm d", "D2", 0, 0),
    ("mmmm d, yyyy", "D4", 0, 0),
    ("ddd, mmm d, yyyy", "D2", 0, 0),
    ("d-mmm-yy;[Red]d-mmm-yy", "D1-", 1, 0),
    ("$#,##0", ",0", 0, 0),
    ("[$$-409]#,##0.00", ",2", 0, 0),
    ("\"€\"#,##0.00", ",2", 0, 0),
    ("#,##0.00 \"$\"", "C2", 0, 0),
    ("\"USD \"#,##0", ",0", 0, 0),
    ("\"$\" 0", "C0", 0, 0),
    ("0.00\"$\"", "C2", 0, 0),
    ("\\$#,##0.00", ",2", 0, 0),
    ("\"$\"0.000", "C3", 0, 0),
    ("\"$\"#,##0.00;[Red]\"$\"#,##0.00", "C2-", 1, 0),
    ("[Red]0.00;0.00", "F2-", 1, 0),
    ("0.00;0.00;[Red]0", "F2", 0, 0),
    ("[Color10]0;[Color3]0", "F0-", 1, 0),
    ("0.00;-0.00", "F2", 0, 0),
    ("(#,##0)", ",0()", 0, 1),
    ("(0%)", "P0()", 0, 1),
    ("0%;(0%)", "P0", 0, 0),
    ("0.00 \\(x\\)", "F2()", 0, 1),
    ("\"(\"0.00\")\"", "F2", 0, 0),
    ("0.00_)", "F2", 0, 0),
    ("(0.00);(0.00)", "F2()", 0, 1),
    ("0.00;(0.00);(0)", "F2", 0, 0),
    ("0.00%;[Red]-0.00%", "P2-", 1, 0),
    ("# ?/?;[Red]# ?/?", "G-", 1, 0),
    ("General;[Red]-General", "G-", 1, 0),
    ("[Red]General;[Blue]General", "G-", 1, 0),
    ("0.000000000000000", "F15", 0, 0),
    ("0,000.00", ",2", 0, 0),
    ("#,##0.00,", ",2", 0, 0),
    ("0.00E+00;[Red]-0.00E+00", "S2-", 1, 0),
    ("(0.00E+00)", "S2()", 0, 1),
    ("(\"$\"#,##0.00)", "C2()", 0, 1),
    ("\"$\"#,##0.00_);[Red](\"$\"#,##0.00)", "C2-", 1, 0),
    ("0.00;[Red](0.00)", "F2-", 1, 0),
    ("#,##0;-#,##0", ",0", 0, 0),
    ("0.0_);[Red](0.0)", "F1-", 1, 0),
    // both suffixes: colour first (Excel, verify book on the PR head)
    ("(0.00);[Red](0.00)", "F2-()", 1, 1),
    ("[$-409]mm/dd/yy", "D2", 0, 0),
    ("[$-409]m/d/yyyy", "D2", 0, 0),
    ("[$-409]d/m/yy", "G", 0, 0),
    ("[$-409]mmm-yy", "D1", 0, 0),
    ("[$-409]m/d", "D2", 0, 0),
    ("[$-409]d-mmm", "G", 0, 0),
    ("[$-409]yyyy", "G", 0, 0),
    ("[$-409]0.00", "F2", 0, 0),
    ("[$-409]#,##0", ",0", 0, 0),
    ("[$-409]General", "G", 0, 0),
    ("[$-409]h:mm", "G", 0, 0),
    ("[$-409]h:mm:ss", "G", 0, 0),
    ("[$-409]mmmm d, yyyy;@", "D2", 0, 0),
    ("[$-409]mmm d, yyyy", "D2", 0, 0),
    ("[$-409]d-mmm-yy", "G", 0, 0),
    ("[$-809]dd/mm/yyyy", "G", 0, 0),
    ("[$-407]d.m.yy", "G", 0, 0),
    ("m/d/yy;@", "D4", 0, 0),
    ("d-mmm-yy;@", "D1", 0, 0),
    ("h:mm;@", "D9", 0, 0),
    ("mmm-yy;@", "D3", 0, 0),
    ("h:mm m/d/yy", "D9", 0, 0),
    ("h:mm:ss AM/PM m/d/yy", "D6", 0, 0),
    ("\"$ \"0", "F0", 0, 0),
    ("\"$$\"0", "F0", 0, 0),
    ("0.00\\)", "F2", 0, 0),
    ("[$€-407]0.00", "F2", 0, 0),
    ("[Red][$-409]0.00;0.00", "F2-", 1, 0),
    ("yyyy-mm-dd h:mm", "G", 0, 0),
    ("m/d/yy\\ h:mm", "D4", 0, 0),
    ("mmmm d yyyy", "D4", 0, 0),
    ("d mmmm", "D2", 0, 0),
    ("mmmm yy", "D3", 0, 0),
    ("\"x\"m/d/yy", "D4", 0, 0)
  )

  excel.foreach { case (code, format, color, parentheses) =>
    test(
      s"#982 CELL format, color and parentheses of '$code' are Excel's $format, $color, $parentheses"
    ) {
      val sheet = styled(CellStyle.default.withNumFmt(NumFmt.parse(code)))
      assertEquals(info(sheet, "format"), Right(CellValue.Text(format)))
      assertEquals(info(sheet, "color"), Right(CellValue.Number(BigDecimal(color))))
      assertEquals(info(sheet, "parentheses"), Right(CellValue.Number(BigDecimal(parentheses))))
    }
  }

  test("#982 CELL format of a built-in format id is the code Excel shows for that id") {
    // A file stores Excel's built-in formats by id alone; xl folds several ids into one NumFmt
    // (5-8 are all Currency, 15-17 all Date, 18-21 all Time), so the id decides. Excel: the
    // Currency, date and time built-ins give these codes in en-US.
    val expected = List(
      5 -> "C0",
      6 -> "C0-",
      7 -> "C2",
      8 -> "C2-",
      14 -> "D4",
      15 -> "D1",
      16 -> "D2",
      17 -> "D3",
      18 -> "D7",
      19 -> "D6",
      20 -> "D9",
      21 -> "D8",
      22 -> "D4",
      37 -> ",0",
      38 -> ",0-",
      42 -> "C0",
      44 -> "C2",
      45 -> "G",
      49 -> "G"
    )
    expected.foreach { (id, format) =>
      val fmt = NumFmt.fromId(id).getOrElse(NumFmt.General)
      val sheet = styled(CellStyle.default.withNumFmtId(id, fmt))
      assertEquals(info(sheet, "format"), Right(CellValue.Text(format)), s"numFmtId $id")
    }
  }

  test("#982 CELL format of an xl named format is the code of the built-in it is written as") {
    // Excel, on a book xl wrote: currency C2, date D4, datetime D4, time D8, percent P0
    val expected = List(
      NumFmt.Currency -> "C2",
      NumFmt.Date -> "D4",
      NumFmt.DateTime -> "D4",
      NumFmt.Time -> "D8",
      NumFmt.Percent -> "P0",
      NumFmt.Text -> "G"
    )
    expected.foreach { (fmt, format) =>
      val sheet = styled(CellStyle.default.withNumFmt(fmt))
      assertEquals(info(sheet, "format"), Right(CellValue.Text(format)), fmt.toString)
    }
  }

  test("#982 CELL format of a blank or unstyled cell is G, and ignores the value") {
    assertEquals(emptySheet.evaluateFormula("=CELL(\"format\",B2)"), Right(CellValue.Text("G")))
    val text = emptySheet.put(ref"B2", CellValue.Text("abc"))
    assertEquals(info(text, "format"), Right(CellValue.Text("G")))
    // Excel: a text cell formatted 0.00 is F2
    val formattedText =
      styled(CellStyle.default.withNumFmt(NumFmt.Decimal), CellValue.Text("abc"))
    assertEquals(info(formattedText, "format"), Right(CellValue.Text("F2")))
  }

  test("#982 CELL format of a range reads its top-left cell; of another sheet, that sheet's cell") {
    val sheet = styled(CellStyle.default.withNumFmt(NumFmt.Percent))
    assertEquals(sheet.evaluateFormula("=CELL(\"format\",B2:C9)"), Right(CellValue.Text("P0")))
    val other = Sheet("Other")
      .put(ref"A1", CellValue.Number(BigDecimal(1)))
      .withCellStyle(ref"A1", CellStyle.default.withNumFmt(NumFmt.Scientific))
    val book = Workbook(Vector(emptySheet, other))
    assertEquals(
      emptySheet.evaluateFormula("=CELL(\"format\",Other!A1)", workbook = Some(book)),
      Right(CellValue.Text("S2"))
    )
  }

  test("#982 CELL format of an error cell is its format, not the error") {
    val sheet =
      styled(CellStyle.default.withNumFmt(NumFmt.Decimal), CellValue.Error(CellError.Div0))
    assertEquals(info(sheet, "format"), Right(CellValue.Text("F2")))
  }

  test("#982 CELL format with no reference reads the formula's own cell") {
    val sheet = emptySheet
      .put(ref"B5", CellValue.Formula("CELL(\"format\")", None))
      .withCellStyle(ref"B5", CellStyle.default.withNumFmt(NumFmt.ThousandsDecimal))
    assertEquals(sheet.evaluateCell(ref"B5"), Right(CellValue.Text(",2")))
  }

  test("#982 CELL format of a cell with no style of its own is its row's, else its column's") {
    // Excel shows an unstyled cell in a formatted row or column in that format
    val withPercentColumn = emptySheet
      .withCellStyle(ref"C1", CellStyle.default.withNumFmt(NumFmt.Percent))
    val percentId = withPercentColumn(ref"C1").styleId
    val withDecimalRow = withPercentColumn
      .withCellStyle(ref"A1", CellStyle.default.withNumFmt(NumFmt.Decimal))
    val decimalId = withDecimalRow(ref"A1").styleId
    val sheet = withDecimalRow
      .setColumnProperties(Column.from0(2), ColumnProperties(styleId = percentId))
      .setRowProperties(Row.from1(5), RowProperties(styleId = decimalId))
    assertEquals(sheet.evaluateFormula("=CELL(\"format\",C9)"), Right(CellValue.Text("P0")))
    assertEquals(sheet.evaluateFormula("=CELL(\"format\",D5)"), Right(CellValue.Text("F2")))
    assertEquals(sheet.evaluateFormula("=CELL(\"format\",C5)"), Right(CellValue.Text("F2")))
    assertEquals(sheet.evaluateFormula("=CELL(\"format\",D9)"), Right(CellValue.Text("G")))
  }

  test("#982 CELL format of a cell record with no style is G, even in a formatted row or column") {
    // A <c> with no s attribute is General in Excel whatever its row or column carries: only a
    // position with no cell record shows the row's or column's format (SheetEdits keeps an
    // empty record for exactly this reason when a styled row's cell is cleared)
    val withPercentColumn = emptySheet
      .withCellStyle(ref"C1", CellStyle.default.withNumFmt(NumFmt.Percent))
    val percentId = withPercentColumn(ref"C1").styleId
    val withRedRow = withPercentColumn
      .withCellStyle(ref"A1", CellStyle.default.withNumFmt(NumFmt.parse("(0.00);[Red](0.00)")))
    val redId = withRedRow(ref"A1").styleId
    val sheet = withRedRow
      .setColumnProperties(Column.from0(2), ColumnProperties(styleId = percentId))
      .setRowProperties(Row.from1(5), RowProperties(styleId = redId))
      // explicit Cells: a typed put would give them their column's / row's style (GH-1002)
      .put(Cell(ref"C9", CellValue.Number(BigDecimal(1))))
      .put(Cell(ref"D5", CellValue.Text("label")))
    assertEquals(sheet(ref"C9").styleId, None)
    assertEquals(sheet.evaluateFormula("=CELL(\"format\",C9)"), Right(CellValue.Text("G")))
    assertEquals(sheet.evaluateFormula("=CELL(\"format\",D5)"), Right(CellValue.Text("G")))
    assertEquals(sheet.evaluateFormula("=CELL(\"color\",D5)"), Right(CellValue.Number(0)))
    assertEquals(sheet.evaluateFormula("=CELL(\"parentheses\",D5)"), Right(CellValue.Number(0)))
    // the same row's positions with no record still show the row's format
    assertEquals(sheet.evaluateFormula("=CELL(\"format\",E5)"), Right(CellValue.Text("F2-()")))
  }
