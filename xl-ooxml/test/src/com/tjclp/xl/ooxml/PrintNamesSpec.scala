package com.tjclp.xl.ooxml

import com.tjclp.xl.addressing.{CellRange, SheetName}
import com.tjclp.xl.sheets.{RepeatColumns, Sheet}
import com.tjclp.xl.workbooks.DefinedName
import munit.FunSuite

/**
 * GH-263: sheet names that parse as cell references (Q1, A1, R1C1, ...) must be single-quoted in
 * defined-name formulas, or the generated workbook.xml is spec-invalid (Excel writes
 * `'Q1'!$A$1:$B$2`, never `Q1!$A$1:$B$2`). Quoting delegates to the shared `SheetName.needsQuoting`
 * predicate.
 */
class PrintNamesSpec extends FunSuite:

  private def range(s: String): CellRange =
    CellRange.parse(s).fold(e => fail(s"bad range: $e"), identity)

  test("GH-263: quoteSheetName quotes cell-ref-shaped names") {
    assertEquals(PrintNames.quoteSheetName("Q1"), "'Q1'")
    assertEquals(PrintNames.quoteSheetName("A1"), "'A1'")
    assertEquals(PrintNames.quoteSheetName("XFD1048576"), "'XFD1048576'")
    assertEquals(PrintNames.quoteSheetName("R1C1"), "'R1C1'")
    assertEquals(PrintNames.quoteSheetName("RC"), "'RC'")
  }

  test("GH-263: quoteSheetName keeps safe names bare") {
    assertEquals(PrintNames.quoteSheetName("Sheet1"), "Sheet1")
    assertEquals(PrintNames.quoteSheetName("Sales_2024"), "Sales_2024")
    assertEquals(PrintNames.quoteSheetName("XFE1"), "XFE1") // beyond max column: not a cell ref
  }

  test("GH-263: quoteSheetName quotes leading digits, spaces, and escapes quotes") {
    assertEquals(PrintNames.quoteSheetName("2024Q1"), "'2024Q1'")
    assertEquals(PrintNames.quoteSheetName("Q1 Report"), "'Q1 Report'")
    assertEquals(PrintNames.quoteSheetName("It's Q1"), "'It''s Q1'")
  }

  test("GH-263: print-area defined-name formula for sheet Q1 is quoted") {
    assertEquals(
      PrintNames.printAreaFormula(SheetName.unsafe("Q1"), range("A1:B2")),
      "'Q1'!$A$1:$B$2"
    )
  }

  test("GH-263: print-titles defined-name formula for sheet Q1 is quoted") {
    assertEquals(PrintNames.printTitlesFormula(SheetName.unsafe("Q1"), (1, 3)), "'Q1'!$1:$3")
  }

  test("GH-263: quoted print formulas parse back to the model (round-trip)") {
    val sheet = SheetName.unsafe("Q1")
    val area = range("A1:B2")
    val areaFormula = PrintNames.printAreaFormula(sheet, area)
    assertEquals(PrintNames.parsePrintArea(areaFormula, sheet), Some(area))
    val titlesFormula = PrintNames.printTitlesFormula(sheet, (1, 3))
    assertEquals(
      PrintNames.parsePrintTitles(titlesFormula, sheet),
      Some(PrintNames.Titles(rows = Some((1, 3))))
    )
  }

  test("GH-685: quoted sheet qualifiers containing commas and apostrophes are atomic") {
    val sheet = SheetName.unsafe("Dec, O'Brien!")
    val columns = RepeatColumns.parse("Z:AA").fold(e => fail(e.message), identity)
    val titles = PrintNames.Titles(Some((2, 4)), Some(columns))
    val rows = "'Dec, O''Brien!'!$2:$4"
    val cols = "'Dec, O''Brien!'!$Z:$AA"
    assertEquals(PrintNames.parsePrintTitles(s"$rows, $cols", sheet), Some(titles))
    assertEquals(PrintNames.parsePrintTitles(s"$cols,$rows", sheet), Some(titles))
  }

  test("GH-685: only a quoted sheet name can contain a union comma") {
    val sheets = Vector(Sheet("First,Other"), Sheet("Other"))
    val first = DefinedName("First", "Other!$A$1")
    val union = DefinedName(DefinedName.PrintTitles, "First,Other!$A:$B", Some(0))
    val names = Vector(first, union)
    assertEquals(PrintNames.extract(sheets, names), (sheets, names))

    val trailing = Vector(first, union.copy(formula = "'First,Other'!$1:$2,First,Other!$A:$B"))
    assertEquals(PrintNames.extract(sheets, trailing), (sheets, trailing))

    val quoted = union.copy(formula = "'First,Other'!$A:$B")
    val (lifted, kept) = PrintNames.extract(sheets, Vector(first, quoted))
    val columns = RepeatColumns.parse("A:B").fold(e => fail(e.message), identity)
    assertEquals(lifted(0).pageSetup.flatMap(_.repeatColumns), Some(columns))
    assertEquals(kept, Vector(first))
    assertEquals(
      PrintNames.parsePrintTitles("First.Other!$A:$B", SheetName.unsafe("First.Other")),
      Some(PrintNames.Titles(columns = Some(columns)))
    )
  }

  test("GH-685: resolve each title qualifier exactly or by a unique folded match") {
    val sheets = Vector(Sheet("Sales"), Sheet("SALES"))
    val title = DefinedName(DefinedName.PrintTitles, "SALES!$A:$B,SALES!$1:$2", Some(1))
    val (exact, kept) = PrintNames.extract(sheets, Vector(title))
    assertEquals(exact(1).pageSetup.flatMap(_.repeatRows), Some((1, 2)))
    assertEquals(kept, Vector.empty)

    Vector("sales!$A:$B", "SALES!$A:$B,'sales'!$1:$2", "Sales!$A:$B").foreach { formula =>
      val raw = Vector(title.copy(formula = formula))
      assertEquals(PrintNames.extract(sheets, raw), (sheets, raw), formula)
    }
    val mixed = title.copy(formula = "sales!$A:$B,'sALEs'!$1:$2", localSheetId = Some(0))
    val (unique, remaining) = PrintNames.extract(sheets.take(1), Vector(mixed))
    assertEquals(unique(0).pageSetup.flatMap(_.repeatRows), Some((1, 2)))
    assertEquals(remaining, Vector.empty)
  }

  test("GH-685: malformed, foreign and attributed titles stay entirely in metadata") {
    val sheet = Sheet(SheetName.unsafe("Sales"))
    val title = DefinedName(DefinedName.PrintTitles, "Sales!$A:$B", Some(0))
    val names = Vector(
      "Sales!$A:$XFE",
      "Sales!$B:$A",
      "Sales!A:B",
      "Sales!$A:$B,",
      "Sales!$A:$B,$1:$2",
      "Sales!$A:$B,Other!$1:$2",
      "Sales!$A:$B,Sales!$C:$D",
      "Sales!$1:$2,Sales!$3:$4",
      "Sales!$A:$B,Sales!$0:$2",
      "Sales!$A:$B,Sales!$2:$1048577",
      "Sales!$A:$B,Sales!$1:$2,Sales!$3:$4",
      "Sales!$A:$B,Sales!$1:$2+1"
    ).map(f => title.copy(formula = f)) ++ Vector(
      title.copy(hidden = true),
      title.copy(comment = Some("keep")),
      title.copy(localSheetId = None)
    )
    names.foreach { dn =>
      val input = Vector(dn)
      assertEquals(PrintNames.extract(Vector(sheet), input), (Vector(sheet), input), dn.toString)
    }
    val dup = Vector(title, title.copy(comment = Some("keep")))
    assertEquals(PrintNames.extract(Vector(sheet), dup), (Vector(sheet), dup))
  }

end PrintNamesSpec
