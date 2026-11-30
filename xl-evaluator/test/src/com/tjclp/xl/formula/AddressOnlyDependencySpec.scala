package com.tjclp.xl.formula

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.formula.eval.{IterativeMode, RecalcOptions, RecalcResult}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook
import munit.FunSuite

/**
 * #941: ROW, COLUMN, ROWS, COLUMNS, AREAS and CELL with an address-only info type read the address
 * or shape of their reference, never its value. Naming the formula's own cell there is not a
 * circular reference in Excel, so the dependency graph records no edge for it. A value read beside
 * it, or a selector that computes the reference, still is one.
 */
class AddressOnlyDependencySpec extends FunSuite:

  private val S = SheetName.unsafe("S")
  private val options = RecalcOptions(
    clock = Clock.fixedDate(java.time.LocalDate.of(2026, 1, 2)),
    iterative = IterativeMode.Off
  )

  private def book(cells: (String, String)*): Workbook =
    Workbook(cells.foldLeft(Sheet("S")) { case (sheet, (at, text)) =>
      sheet.put(ARef.parse(at).getOrElse(ARef.from0(0, 0)), CellValue.Formula(text, None))
    })

  private def recalc(wb: Workbook): RecalcResult = wb.recalculate(options)

  private def cached(result: RecalcResult, at: String): Option[CellValue] =
    for
      sheet <- result.workbook.sheets.find(_.name == S)
      ref <- ARef.parse(at).toOption
      cell <- sheet.cells.get(ref)
      value <- cell.value match
        case CellValue.Formula(_, cached, _) => cached
        case other => Some(other)
    yield value

  private def circular(result: RecalcResult): Set[String] =
    result.errors.filter(_.error.message.contains("Circular reference")).map(_.ref.toA1).toSet

  private def number(n: Int): Option[CellValue] = Some(CellValue.Number(BigDecimal(n)))

  // The issue's examples, plus AREAS and CELL's address-only info types
  List(
    ("A1", "ROW(A1)", 1),
    ("B1", "COLUMN(B1)", 2),
    ("A1", "ROWS(A1:A2)", 2),
    ("B1", "COLUMNS($A$1:B1)", 2),
    ("C3", "ROW(C3)+COLUMN(C3)", 6),
    ("B2", "AREAS(B2)", 1),
    ("D4", "CELL(\"row\",D4)", 4),
    ("D4", "CELL(\"col\",D4)", 4),
    ("A1", "ROWS(INDEX(A1:A5,0))", 5),
    ("A1", "ROWS(IF(TRUE,A1:A3,A1))", 3)
  ).foreach { (at, formula, expected) =>
    test(s"#941: =$formula in $at is not circular and caches $expected") {
      val result = recalc(book(at -> formula))
      assertEquals(circular(result), Set.empty[String])
      assertEquals(cached(result, at), number(expected))
    }
  }

  test("#941: CELL(\"address\") of its own cell is not circular") {
    val result = recalc(book("B3" -> "CELL(\"address\",B3)"))
    assertEquals(circular(result), Set.empty[String])
    assertEquals(cached(result, "B3"), Some(CellValue.Text("$B$3")))
  }

  test("#941: a running row count over its own column (Excel's numbering idiom) is not circular") {
    val result = recalc(book((2 to 6).map(r => s"A$r" -> s"ROWS($$A$$2:A$r)")*))
    assertEquals(circular(result), Set.empty[String])
    assertEquals((2 to 6).map(r => cached(result, s"A$r")), (1 to 5).map(number))
  }

  // Guards: what the formula does read is still a dependency
  List(
    ("A1", "ROW(A1)+A1"),
    ("A1", "ROWS(INDEX(A:A,A1))"),
    ("A1", "ROWS(OFFSET(B1,A1,0))"),
    ("A1", "CELL(\"contents\",A1)"),
    ("A1", "ROW(IF(A1>0,B1,C1))")
  ).foreach { (at, formula) =>
    test(s"#941: =$formula in $at still reads its own value and stays circular") {
      assertEquals(circular(recalc(book(at -> formula))), Set(at))
    }
  }

  test("#941: ROW of another cell no longer orders after it, but its value still recalculates") {
    val result = recalc(book("A1" -> "ROW(B5)", "B5" -> "A1+1"))
    assertEquals(circular(result), Set.empty[String])
    assertEquals(cached(result, "A1"), number(5))
    assertEquals(cached(result, "B5"), number(6))
  }
