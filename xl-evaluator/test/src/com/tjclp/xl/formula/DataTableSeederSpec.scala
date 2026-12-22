package com.tjclp.xl.formula

import java.io.ByteArrayInputStream
import java.nio.charset.StandardCharsets
import java.nio.file.Files
import java.time.{LocalDate, LocalDateTime}
import java.util.zip.ZipInputStream

import munit.FunSuite

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.cells.{CellError, CellValue}
import com.tjclp.xl.error.XLError
import com.tjclp.xl.ooxml.{TestFixtures, XlsxReader, XlsxWriter}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.{CalcPr, Workbook}

/**
 * GH-419 DataTableSeeder: explicit, tolerant cache seeding for data-table interiors. The
 * Excel-authored fixtures are the oracle — stripping every interior and re-seeding must reproduce
 * the caches Excel itself computed. Seeding is SHAPE-PRESERVING (kinds never change, so foreign
 * every-interior books keep their per-cell faithfulness) and never all-or-nothing (unsupported
 * corners leave their cells untouched; error VALUES are legitimate data and cache as
 * CellValue.Error).
 */
class DataTableSeederSpec extends FunSuite:

  private def range(a1: String): CellRange = CellRange.parse(a1).fold(fail(_), identity)
  private def aref(a1: String): ARef = ARef.parse(a1).fold(fail(_), identity)
  private def num(n: Int): CellValue = CellValue.Number(BigDecimal(n))

  private def sheetNamed(wb: Workbook, n: String): Sheet =
    wb.sheets.find(_.name == SheetName.unsafe(n)).getOrElse(fail(s"missing sheet $n"))

  private def colKind(refA1: String, input: String): FormulaKind.DataTable =
    FormulaKind.DataTable(
      ref = range(refA1),
      dt2D = false,
      dtr = false,
      r1 = Some(aref(input)),
      r2 = None
    )

  /** Strip an interior back to the state a builder ships: records uncached, plain values gone. */
  private def stripInterior(sheet: Sheet, interior: CellRange): Sheet =
    interior.cellsRowMajor.foldLeft(sheet) { (s, r) =>
      s.cells.get(r).map(_.value) match
        case Some(f @ CellValue.Formula(_, _, _: FormulaKind.DataTable)) =>
          s.put(r, f.copy(cachedValue = None))
        case Some(_) => s.remove(r)
        case None => s
    }

  private def readFixture(name: String): Workbook =
    XlsxReader.read(TestFixtures.copyToTemp(name)).fold(err => fail(err.message), identity)

  private def assertInteriorsMatchOracle(
    oracle: Sheet,
    seeded: Sheet,
    interiors: List[CellRange]
  ): Unit =
    interiors.foreach { interior =>
      interior.cellsRowMajor.foreach { r =>
        assertEquals(
          seeded.cells.get(r).map(_.value),
          oracle.cells.get(r).map(_.value),
          s"seeded ${r.toA1} must equal Excel's own computation"
        )
      }
    }

  test("strip-then-seed on datatable-excel.xlsx reproduces Excel's caches (all three shapes)") {
    val wb = readFixture("datatable-excel.xlsx")
    val oracle = wb.sheets.headOption.getOrElse(fail("missing sheet"))
    val interiors = List(range("F2:H4"), range("F10:F12"), range("B21:D21"))
    val stripped = interiors.foldLeft(oracle)(stripInterior)
    // Sanity: the strip really removed Excel's work.
    assertEquals(
      stripped.cells.get(aref("G3")).map(_.value),
      None,
      "strip must remove plain interiors"
    )
    val seeded = wb
      .put(stripped)
      .seedDataTables()
      .fold(err => fail(s"seeding failed: $err"), identity)
    assertInteriorsMatchOracle(oracle, sheetNamed(seeded, "Sheet1"), interiors)
  }

  test("strip-then-seed on datatable-excel-edge.xlsx: empty corner -> 0, 1x1, two-result 1-D") {
    val wb = readFixture("datatable-excel-edge.xlsx")
    val oracle = wb.sheets.headOption.getOrElse(fail("missing sheet"))
    val interiors = List(range("L2:M3"), range("Q2:Q2"), range("T2:U4"))
    val stripped = interiors.foldLeft(oracle)(stripInterior)
    val seeded = wb
      .put(stripped)
      .seedDataTables()
      .fold(err => fail(s"seeding failed: $err"), identity)
    val out = sheetNamed(seeded, "Sheet1")
    assertInteriorsMatchOracle(oracle, out, interiors)
    // Spelled out: the empty-corner grid caches Number(0) everywhere (Excel-verified bytes).
    out.cells.get(aref("L2")).map(_.value) match
      case Some(CellValue.Formula(_, cached, _)) => assertEquals(cached, Some(num(0)))
      case other => fail(s"L2 must stay a record, got $other")
    assertEquals(out.cells.get(aref("M3")).map(_.value), Some(num(0)))
  }

  test("an error-computing corner caches the error VALUE (#NUM! interiors are data)") {
    val sheet = Sheet("S")
      .put(ref"A2", num(4))
      .put(ref"F9", CellValue.Formula("SQRT(A2)"))
      .put(ref"E10", num(-4))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F10", "A2"), None))
    val seeded = Workbook(sheet)
      .seedDataTables()
      .fold(err => fail(s"seeding failed: $err"), identity)
    sheetNamed(seeded, "S").cells.get(ref"F10").map(_.value) match
      case Some(CellValue.Formula(_, cached, _)) =>
        assertEquals(cached, Some(CellValue.Error(CellError.Num)))
      case other => fail(s"F10 must stay a record with an error cache, got $other")
  }

  test("an unsupported-function corner leaves its cells untouched and the op stays Right") {
    val sheet = Sheet("S")
      .put(ref"A2", num(4))
      .put(ref"F9", CellValue.Formula("NOSUCHFN(A2)"))
      .put(ref"E10", num(1))
      .put(ref"E11", num(2))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F11", "A2"), None))
    val seeded = Workbook(sheet)
      .seedDataTables()
      .fold(err => fail(s"tolerant seeding must not fail the op: $err"), identity)
    val out = sheetNamed(seeded, "S")
    assertEquals(out.cells.get(ref"F10").map(_.value), Some(sheet(ref"F10").value))
    assertEquals(out.cells.get(ref"F11"), None)
  }

  test("del1/del2 records and records missing required inputs are skipped untouched") {
    val delKind = colKind("F10:F10", "A2").copy(del1 = true)
    val noInput = colKind("H10:H10", "A2").copy(r1 = None)
    val atOrigin: FormulaKind.DataTable = FormulaKind.DataTable(
      ref = range("A1:A1"),
      dt2D = true,
      dtr = true,
      r1 = Some(aref("X1")),
      r2 = Some(aref("X2"))
    )
    val sheet = Sheet("S")
      .put(ref"A2", num(4))
      .put(ref"F9", CellValue.Formula("A2*2"))
      .put(ref"E10", num(1))
      .put(ref"F10", CellValue.dataTable(delKind, None))
      .put(ref"H10", CellValue.dataTable(noInput, None))
      .put(ref"A1", CellValue.dataTable(atOrigin, None))
    val seeded = Workbook(sheet)
      .seedDataTables()
      .fold(err => fail(s"seeding failed: $err"), identity)
    val out = sheetNamed(seeded, "S")
    assertEquals(out(ref"F10").value, sheet(ref"F10").value)
    assertEquals(out(ref"H10").value, sheet(ref"H10").value)
    assertEquals(out(ref"A1").value, sheet(ref"A1").value)
  }

  test("every-interior foreign books keep their shape: kinds preserved, caches refreshed") {
    // Foreign dtr=0 every-interior dialect over D5:E5 (like the Sentinel books).
    val foreign: FormulaKind.DataTable = FormulaKind.DataTable(
      ref = range("D5:E5"),
      dt2D = true,
      dtr = false,
      r1 = Some(aref("B1")),
      r2 = Some(aref("B2"))
    )
    val sheet = Sheet("S")
      .put(ref"B1", num(1))
      .put(ref"B2", num(2))
      .put(ref"C4", CellValue.Formula("B1*B2"))
      .put(ref"D4", num(10))
      .put(ref"E4", num(20))
      .put(ref"C5", num(100))
      .put(ref"D5", CellValue.dataTable(foreign, Some(num(999))))
      .put(ref"E5", CellValue.dataTable(foreign.copy(ca = true), Some(num(999))))
    val seeded = Workbook(sheet)
      .seedDataTables()
      .fold(err => fail(s"seeding failed: $err"), identity)
    val out = sheetNamed(seeded, "S")
    // dt2D geometry: r1 <- row above (D4/E4), r2 <- column left (C5).
    assertEquals(out(ref"D5").value, CellValue.dataTable(foreign, Some(num(1000))))
    assertEquals(out(ref"E5").value, CellValue.dataTable(foreign.copy(ca = true), Some(num(2000))))
  }

  test("pinned-cache semantics stay landed after seeding: recalc never clobbers the new caches") {
    val sheet = Sheet("S")
      .put(ref"A2", num(4))
      .put(ref"F9", CellValue.Formula("A2*100"))
      .put(ref"E10", num(3))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F10", "A2"), None))
    val seeded = Workbook(sheet)
      .seedDataTables()
      .fold(err => fail(s"seeding failed: $err"), identity)
    val out = sheetNamed(seeded, "S")
    assertEquals(out.evaluateCell(ref"F10"), Right(num(300)))
    val recalced = seeded.recalculate()
    assert(recalced.isClean, s"recalc errors: ${recalced.errors}")
    assertEquals(sheetNamed(recalced.workbook, "S")(ref"F10").value, out(ref"F10").value)
  }

  test("seedDataTables(sheetName) is Left(SheetNotFound) for a bad name") {
    val wb = Workbook(Sheet("S").put(ref"A1", num(1)))
    assertEquals(
      wb.seedDataTables(SheetName.unsafe("NoSuch")),
      Left(XLError.SheetNotFound("NoSuch", Vector("S"))): XLResult[Workbook]
    )
  }

  test("the `only` scope seeds just the intersecting table") {
    val sheet = Sheet("S")
      .put(ref"A2", num(4))
      .put(ref"F9", CellValue.Formula("A2*100"))
      .put(ref"E10", num(3))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F10", "A2"), None))
      .put(ref"H9", CellValue.Formula("A2*2"))
      .put(ref"G10", num(5))
      .put(ref"H10", CellValue.dataTable(colKind("H10:H10", "A2"), None))
    val seeded = Workbook(sheet)
      .seedDataTables(SheetName.unsafe("S"), Some(range("F10:F10")), Clock.system)
      .fold(err => fail(s"seeding failed: $err"), identity)
    val out = sheetNamed(seeded, "S")
    assertEquals(out(ref"F10").value, CellValue.dataTable(colKind("F10:F10", "A2"), Some(num(300))))
    assertEquals(out(ref"H10").value, CellValue.dataTable(colKind("H10:H10", "A2"), None))
  }

  test("#752: a sheet name in another case seeds the tab it names") {
    val sheet = Sheet("S")
      .put(ref"A2", num(4))
      .put(ref"F9", CellValue.Formula("A2*100"))
      .put(ref"E10", num(3))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F10", "A2"), None))
    val seeded = Workbook(sheet)
      .seedDataTables(SheetName.unsafe("s"))
      .fold(err => fail(s"seeding failed: $err"), identity)
    assertEquals(
      sheetNamed(seeded, "S")(ref"F10").value,
      CellValue.dataTable(colKind("F10:F10", "A2"), Some(num(300)))
    )
  }

  test("seedDataTables() covers every sheet and resolves cross-sheet upstream refs") {
    val data = Sheet("Data").put(ref"B5", num(100))
    val s = Sheet("S")
      .put(ref"A2", num(0))
      .put(ref"F9", CellValue.Formula("Data!B5*A2"))
      .put(ref"E10", num(2))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F10", "A2"), None))
    val d2 = data
      .put(ref"C9", CellValue.Formula("B5+A2"))
      .put(ref"B10", num(7))
      .put(ref"C10", CellValue.dataTable(colKind("C10:C10", "A2"), None))
    val seeded = Workbook(Vector(d2, s))
      .seedDataTables()
      .fold(err => fail(s"seeding failed: $err"), identity)
    assertEquals(
      sheetNamed(seeded, "S")(ref"F10").value,
      CellValue.dataTable(colKind("F10:F10", "A2"), Some(num(200)))
    )
    assertEquals(
      sheetNamed(seeded, "Data")(ref"C10").value,
      CellValue.dataTable(colKind("C10:C10", "A2"), Some(num(107)))
    )
  }

  test("a no-op seed never dirties: pristine fixture write stays byte-verbatim") {
    // A pristine Excel book already carries every cache the seeder would compute, so seeding
    // must not mark the sheet modified — otherwise the writer regenerates sheet1.xml instead of
    // riding the verbatim-copy loop (attribute reordering, showGridLines, t="n" drift).
    val in = TestFixtures.copyToTemp("datatable-excel.xlsx")
    val wb = XlsxReader.read(in).fold(err => fail(err.message), identity)
    val seeded = wb.seedDataTables().fold(err => fail(s"seeding failed: $err"), identity)
    val out = Files.createTempFile("xl-dt-seeder-noop-", ".xlsx")
    val outputBytes =
      try
        XlsxWriter.write(seeded, out).fold(err => fail(err.message), identity)
        Files.readAllBytes(out)
      finally Files.deleteIfExists(out)
    assertEquals(
      zipEntry(outputBytes, "xl/worksheets/sheet1.xml"),
      zipEntry(Files.readAllBytes(in), "xl/worksheets/sheet1.xml"),
      "a no-op seed must keep the clean read->write verbatim-copy fidelity law"
    )
  }

  test("a grid-covering corrupt record ref is skipped untouched (interior area cap)") {
    // The record ref comes from the FILE: a crafted B2:XFD1048576 interior is ~1.7e10 cells.
    // The seeder must skip it like any other malformed record (tolerant, Right, fast) instead
    // of materializing the extent — without the area cap this test OOMs/hangs.
    val huge: FormulaKind.DataTable = FormulaKind.DataTable(
      ref = range("B2:XFD1048576"),
      dt2D = true,
      dtr = true,
      r1 = Some(aref("A1")),
      r2 = Some(aref("A2"))
    )
    val sheet = Sheet("S")
      .put(ref"A1", num(1))
      .put(ref"A2", num(2))
      .put(ref"B2", CellValue.dataTable(huge, None))
    val seeded = Workbook(sheet)
      .seedDataTables()
      .fold(err => fail(s"oversized records must skip tolerantly, not fail the op: $err"), identity)
    assertEquals(sheetNamed(seeded, "S")(ref"B2").value, sheet(ref"B2").value)
  }

  // ===== GH-453: circular books — seeding honors the book's CalcPr / an explicit IterativeCalc =====

  // #891: the recalculation graph narrows VLOOKUP/HLOOKUP to the key strip and the strip its
  // selector picks. A selector held in a table INPUT is substituted by the what-if pass, so every
  // strip must stay in the corner's cone or the other axis seeds the strips the graph left out
  // stale. Excel: interior(row j, column k) = lookup with selector k while the other input is j.
  private def selectorTable(corner: String, cells: (String, String)*): Workbook =
    val kind: FormulaKind.DataTable = FormulaKind.DataTable(
      range("G5:I6"),
      dt2D = true,
      dtr = false,
      r1 = Some(aref("K1")),
      r2 = Some(aref("J1"))
    )
    val base: Sheet = Sheet("S")
      .put(ref"J1", num(5))
      .put(ref"K1", num(2))
      .put(ref"F4", CellValue.Formula(corner))
      .put(ref"G4", num(2))
      .put(ref"H4", num(3))
      .put(ref"I4", num(4))
      .put(ref"F5", num(1))
      .put(ref"F6", num(3))
      .put(ref"G5", CellValue.dataTable(kind, None))
    Workbook(cells.foldLeft(base) { case (sheet: Sheet, (a1, text)) =>
      sheet.put(aref(a1), text.toIntOption.fold[CellValue](CellValue.Formula(text))(num))
    })

  private def seededInterior(wb: Workbook): Vector[Option[BigDecimal]] =
    val settled = wb.recalculate().workbook
    val seeded = settled.seedDataTablesReport().fold(err => fail(s"seed failed: $err"), identity)
    assertEquals(seeded.warnings, Vector.empty)
    val sheet = sheetNamed(seeded.workbook, "S")
    Vector("G5", "H5", "I5", "G6", "H6", "I6").map(a1 => interiorNum(sheet, aref(a1)))

  private val selectorExpected: Vector[Option[BigDecimal]] =
    Vector(2, 20, 200, 6, 60, 600).map(n => Some(BigDecimal(n)))

  test("#891: a VLOOKUP whose column selector is a table input seeds every selected column") {
    val wb = selectorTable(
      "VLOOKUP(2,A10:D11,K1,FALSE)",
      "A10" -> "1",
      "B10" -> "J1*1",
      "C10" -> "J1*10",
      "D10" -> "J1*100",
      "A11" -> "2",
      "B11" -> "J1*2",
      "C11" -> "J1*20",
      "D11" -> "J1*200"
    )
    assertEquals(seededInterior(wb), selectorExpected)
  }

  private def selfLookupTable(horizontal: Boolean, result: CellValue, second: CellValue): Sheet =
    val kind: FormulaKind.DataTable = colKind("F10:F11", "K1")
    val lookup = if horizontal then "HLOOKUP(1,A1:A3,K1,FALSE)" else "VLOOKUP(1,A1:C1,K1,FALSE)"
    val reader = if horizontal then "A2" else "B1"
    Sheet("S")
      .put(ref"A1", num(1))
      .put(if horizontal then ref"A3" else ref"C1", result)
      .put(ref"K1", num(3))
      .put(aref(reader), CellValue.Formula(lookup))
      .put(ref"F9", CellValue.Formula(reader))
      .put(ref"E10", num(3))
      .put(ref"E11", second)
      .put(ref"F10", CellValue.dataTable(kind, None))

  test("#905: a lookup inside its table seeds when no selector reads its own strip") {
    for horizontal <- List(false, true); result <- List(7, 9) do
      val sheet = selfLookupTable(horizontal, num(result), num(1))
      val recalculated = Workbook(sheet).recalculate()
      assertEquals(recalculated.errors, Vector.empty)
      val reader = if horizontal then ref"A2" else ref"B1"
      assertEquals(
        interiorNum(sheetNamed(recalculated.workbook, "S"), reader),
        Some(BigDecimal(result))
      )
      val seeded =
        recalculated.workbook.seedDataTablesReport().fold(err => fail(err.message), identity)
      assertEquals(seeded.warnings, Vector.empty)
      val out = sheetNamed(seeded.workbook, "S")
      assertEquals(interiorNum(out, ref"F10"), Some(BigDecimal(result)))
      assertEquals(interiorNum(out, ref"F11"), Some(BigDecimal(1)))
      assertEquals(interiorNum(out, ref"K1"), Some(BigDecimal(3)))
  }

  test("#905: a selector can reach a formula strip absent from the base lookup") {
    val sheet = selfLookupTable(false, CellValue.Formula("K1*3"), num(1)).put(ref"K1", num(1))
    val wb = Workbook(sheet).recalculate().workbook
    val seeded = wb.seedDataTablesReport().fold(err => fail(err.message), identity)
    assertEquals(seeded.warnings, Vector.empty)
    val out = sheetNamed(seeded.workbook, "S")
    assertEquals(interiorNum(out, ref"F10"), Some(BigDecimal(9)))
    assertEquals(interiorNum(out, ref"F11"), Some(BigDecimal(1)))
    val stale = seeded.workbook.put(out.put(ref"F11", num(99)))
    assert(com.tjclp.xl.formula.eval.WorkbookAudit.of(stale).staleDataTables.nonEmpty)
  }

  test("#905: a horizontal axis can use repeated records and recompute after an edit") {
    val kind: FormulaKind.DataTable = FormulaKind.DataTable(
      range("F10:G10"),
      dt2D = false,
      dtr = true,
      r1 = Some(ref"K1"),
      r2 = None
    )
    val sheet = selfLookupTable(false, num(7), num(1))
      .put(ref"E10", CellValue.Formula("B1"))
      .put(ref"F9", num(3))
      .put(ref"G9", num(1))
      .put(ref"F10", CellValue.dataTable(kind, None))
      .put(ref"G10", CellValue.dataTable(kind, None))
    def seed(s: Sheet, expected: Int): Sheet =
      val wb = Workbook(s).recalculate().workbook
      val report = wb.seedDataTablesReport().fold(err => fail(err.message), identity)
      assertEquals(report.warnings, Vector.empty)
      val out = sheetNamed(report.workbook, "S")
      assertEquals(interiorNum(out, ref"F10"), Some(BigDecimal(expected)))
      assertEquals(interiorNum(out, ref"G10"), Some(BigDecimal(1)))
      out
    val first = seed(sheet, 7)
    val edited = seed(first.put(ref"C1", num(9)), 9)
    assertEquals(interiorNum(edited, ref"B1"), Some(BigDecimal(9)))
  }

  test("#905: another table may read the selector without substituting it") {
    val sheet = selfLookupTable(false, num(7), num(1))
    val other = Sheet("Other")
      .put(ref"F9", CellValue.Formula("S!B1"))
      .put(ref"E10", num(2))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F10", "K1"), None))
    val seeded =
      Workbook(sheet, other).seedDataTablesReport().fold(err => fail(err.message), identity)
    assertEquals(interiorNum(sheetNamed(seeded.workbook, "S"), ref"F10"), None)
    assert(seeded.warnings.nonEmpty)
  }

  test("#905: a real self-selection or an uncertain axis keeps the cycle warning") {
    for second <- List(num(2), CellValue.Formula("1+1"), CellValue.Text("2")) do
      val sheet = selfLookupTable(false, num(7), second)
      val seeded = Workbook(sheet).seedDataTablesReport().fold(err => fail(err.message), identity)
      assert(seeded.warnings.exists {
        case _: SeedTableWarning.CircularNotIterated => true
        case _ => false
      })
      assertEquals(seeded.workbook, Workbook(sheet))
  }

  // A conservative refusal is preferable to accepting a result from another iteration's cache.
  private def assertSelectorRefused(sheet: Sheet, output: ARef, expected: Int): Unit =
    val calculated = Workbook(sheet).recalculate()
    assertEquals(calculated.errors, Vector.empty)
    val report = calculated.workbook.seedDataTablesReport().fold(err => fail(err.message), identity)
    val actual = interiorNum(sheetNamed(report.workbook, "S"), output)
    assertEquals(actual, Option.empty[BigDecimal], s"refuse unless this can safely seed $expected")
    assert(report.warnings.exists {
      case _: SeedTableWarning.CircularNotIterated => true
      case _ => false
    })

  test("#905: an unresolved name must not hide a selector dependency behind a saved cache") {
    for horizontal <- List(false, true) do
      val cached = CellValue.Formula("rate", Some(num(10)))
      val sheet = selfLookupTable(horizontal, cached, num(1)).put(ref"K1", num(1))
      val wb = Workbook(sheet).withDefinedName("rate", "S!$K$1*10+UNKNOWNTEST(0)")
      val report = wb.seedDataTablesReport().fold(err => fail(err.message), identity)
      assertEquals(
        interiorNum(sheetNamed(report.workbook, "S"), ref"F10"),
        Option.empty[BigDecimal]
      )
      assert(report.warnings.exists {
        case _: SeedTableWarning.CircularNotIterated => true
        case _ => false
      })
  }

  test("#905: a resolvable name still tracks the input on every axis value") {
    val cached = CellValue.Formula("rate", Some(num(10)))
    val sheet = selfLookupTable(false, cached, num(1)).put(ref"K1", num(1))
    val wb = Workbook(sheet).withDefinedName("rate", "S!$K$1*10")
    val report = wb.seedDataTablesReport().fold(err => fail(err.message), identity)
    assertEquals(report.warnings, Vector.empty)
    assertEquals(interiorNum(sheetNamed(report.workbook, "S"), ref"F10"), Some(BigDecimal(30)))
  }

  test("#905 review: a cached unparsed formula can hide an input read or a real cycle") {
    for horizontal <- List(false, true) do
      val reader = if horizontal then "A2" else "B1"
      for formula <- List("K1*10+SIN(0)", s"$reader*10+UNKNOWNTEST(0)") do
        val cached = CellValue.Formula(formula, Some(num(10)))
        val sheet = selfLookupTable(horizontal, cached, num(1)).put(ref"K1", num(1))
        val report = Workbook(sheet)
          .recalculate()
          .workbook
          .seedDataTablesReport()
          .fold(err => fail(err.message), identity)
        assert(report.warnings.exists {
          case _: SeedTableWarning.CircularNotIterated => true
          case _ => false
        })
        assertEquals(
          interiorNum(sheetNamed(report.workbook, "S"), ref"F10"),
          Option.empty[BigDecimal]
        )
  }

  test("#905 review: an opaque XLSB formula hides its reads behind a parseable error literal") {
    val kind = FormulaKind.OpaqueBinary("unknown token", Vector.empty)
    val cached = CellValue.Formula("#NAME?", Some(num(10)), kind)
    // The saved 10 could be K1*10 with K1 = 1. The first axis value substitutes 3.
    for horizontal <- List(false, true) do
      val sheet = selfLookupTable(horizontal, cached, num(1)).put(ref"K1", num(1))
      assertSelectorRefused(sheet, ref"F10", 30)
  }

  test("#905 review: a parsed strip may depend on an unparsed formula outside the lookup") {
    val sheet = selfLookupTable(false, CellValue.Formula("Z9"), num(1))
      .put(ref"K1", num(1))
      .put(ref"Z9", CellValue.Formula("K1*10+UNKNOWNTEST(0)", Some(num(10))))
    assertSelectorRefused(sheet, ref"F10", 30)
  }

  test("#905 review: a second output may read a stale cache of the first") {
    val sheet = selfLookupTable(false, num(7), num(1))
      .put(ref"G9", CellValue.Formula("F9*10"))
      .put(ref"F10", CellValue.dataTable(colKind("F10:G11", "K1"), None))
    assertSelectorRefused(sheet, ref"G11", 10)
  }

  test("#905 review: the chosen strip may contain a stale array member") {
    val sheet = selfLookupTable(false, num(7), num(1))
      .put(ref"B1", CellValue.Formula("VLOOKUP(1,A1:D1,K1,FALSE)"))
      .put(ref"J1", num(5))
      .put(ref"K1", num(1))
      .put(ref"C1", CellValue.Formula("J1:K1*2", None, FormulaKind.ArrayFormula(range("C1:D1"))))
      .put(ref"D1", num(2))
      .put(ref"E10", num(4))
    assertSelectorRefused(sheet, ref"F10", 8)
  }

  test("#905 review: the chosen strip may contain a stale dynamic spill child") {
    val sheet = selfLookupTable(false, num(7), num(1))
      .put(ref"B1", CellValue.Formula("VLOOKUP(1,A1:D1,K1,FALSE)"))
      .put(ref"J1", num(5))
      .put(ref"K1", num(1))
      .put(ref"C1", CellValue.Formula("J1:K1*2", None, FormulaKind.dynamicArray(range("C1:D1"))))
      .put(ref"D1", num(2))
      .put(ref"E10", num(4))
    assertSelectorRefused(sheet, ref"F10", 8)
  }

  test("#891: the audit re-derives a selector table as seeding does (no stale note)") {
    // the audit hands seeding the recalculation graph, which narrowed the lookup on K1: seeding
    // must set that graph aside, or the correct caches below are reported stale
    val wb = selectorTable(
      "VLOOKUP(2,A10:D11,K1,FALSE)",
      "A10" -> "1",
      "B10" -> "J1*1",
      "C10" -> "J1*10",
      "D10" -> "J1*100",
      "A11" -> "2",
      "B11" -> "J1*2",
      "C11" -> "J1*20",
      "D11" -> "J1*200"
    )
    val seeded = wb
      .recalculate()
      .workbook
      .seedDataTablesReport()
      .fold(err => fail(s"seed failed: $err"), identity)
      .workbook
    val audit = com.tjclp.xl.formula.eval.WorkbookAudit.of(seeded)
    assertEquals(audit.staleDataTables, Vector.empty)
  }

  test("#891: a volatile strip the selector can reach exempts the table from the stale note") {
    // K1 = 2 picks column B today, so the narrowed recalculation graph does not see RAND() in
    // column C; the table substitutes K1 = 3 and draws it (the draw depends on the other input,
    // so the what-if pass re-evaluates it). The exemption must ask the graph the
    // what-if pass uses, or a freshly seeded table is reported stale on every run.
    val wb = selectorTable(
      "VLOOKUP(2,A10:D11,K1,FALSE)",
      "A10" -> "1",
      "B10" -> "J1*1",
      "C10" -> "J1*RAND()",
      "D10" -> "J1*100",
      "A11" -> "2",
      "B11" -> "J1*2",
      "C11" -> "J1*RAND()",
      "D11" -> "J1*200"
    )
    val seeded = wb
      .recalculate()
      .workbook
      .seedDataTablesReport()
      .fold(err => fail(s"seed failed: $err"), identity)
      .workbook
    val audit = com.tjclp.xl.formula.eval.WorkbookAudit.of(seeded)
    assertEquals(audit.staleDataTables, Vector.empty)
  }

  test("#891: an HLOOKUP whose row selector is a table input seeds every selected row") {
    val wb = selectorTable(
      "HLOOKUP(2,A10:B13,K1,FALSE)",
      "A10" -> "1",
      "B10" -> "2",
      "A11" -> "J1*1",
      "B11" -> "J1*2",
      "A12" -> "J1*10",
      "B12" -> "J1*20",
      "A13" -> "J1*100",
      "B13" -> "J1*200"
    )
    assertEquals(seededInterior(wb), selectorExpected)
  }

  /**
   * Canonical circular fixture: C1=100 (plain), B1=C1+B2, B2=$A$1*(C1+B1)/2 (declared-cycle
   * average-balance idiom over rate input A1), corner F9=IFERROR(B1/2,0), 1-var column table
   * F10:F12 over input A1 with left axis E10:E12 = 0.002/0.004/0.006. Analytic per-axis fixpoint:
   * B1 = (100+50r)/(1-r/2), interior = B1/2 — 50.1001/50.2004/50.3009, strictly increasing.
   * Pre-GH-453 every interior silently seeded the base value (FLAT).
   */
  private def circularTableSheet: Sheet =
    Sheet("S")
      .put(ref"A1", num(0))
      .put(ref"C1", num(100))
      .put(ref"B1", CellValue.Formula("C1+B2"))
      .put(ref"B2", CellValue.Formula("$A$1*(C1+B1)/2"))
      .put(ref"F9", CellValue.Formula("IFERROR(B1/2,0)"))
      .put(ref"E10", CellValue.Number(BigDecimal("0.002")))
      .put(ref"E11", CellValue.Number(BigDecimal("0.004")))
      .put(ref"E12", CellValue.Number(BigDecimal("0.006")))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F12", "A1"), None))

  private val tightCalcPr =
    CalcPr(iterativeCalculation = true, Some(200), Some(BigDecimal("0.0000001")))

  private val analyticInteriors = Vector(50.1001001, 50.2004008, 50.3009027)
  private val interiorRefs = Vector(ref"F10", ref"F11", ref"F12")

  private def interiorNum(sheet: Sheet, r: ARef): Option[BigDecimal] =
    sheet.cells.get(r).map(_.value).flatMap {
      case CellValue.Number(n) => Some(n)
      case CellValue.Formula(_, Some(CellValue.Number(n)), _) => Some(n)
      case _ => None
    }

  test("GH-453: declared-cycle table seeds per-axis fixpoints under the book's calcPr") {
    val wb = Workbook(circularTableSheet).withCalcPr(tightCalcPr)
    val seeded = wb.seedDataTables().fold(err => fail(s"seeding failed: $err"), identity)
    val out = sheetNamed(seeded, "S")
    val values = interiorRefs.map(r => interiorNum(out, r).getOrElse(fail(s"${r.toA1} must seed")))
    values.zip(analyticInteriors).foreach { (v, expected) =>
      assert(
        (v.toDouble - expected).abs < 1e-4,
        s"interior $v must be within 1e-4 of the analytic fixpoint $expected"
      )
    }
    assertEquals(
      values.distinct.size,
      3,
      s"interiors must be pairwise distinct — flat interiors are the GH-453 bug: $values"
    )
  }

  test("GH-453: no calcPr -> table skipped untouched, one CircularNotIterated names the cycle") {
    val wb = Workbook(circularTableSheet)
    val report = wb.seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)
    val out = sheetNamed(report.workbook, "S")
    // Skip keeps interiors uncached, so the data-table-unseeded lint still fires downstream.
    assertEquals(out(ref"F10").value, CellValue.dataTable(colKind("F10:F12", "A1"), None))
    assertEquals(out.cells.get(ref"F11"), None)
    assertEquals(out.cells.get(ref"F12"), None)
    assertEquals(
      report.warnings,
      Vector(
        SeedTableWarning.CircularNotIterated(
          SheetName.unsafe("S"),
          range("F10:F12"),
          Vector("S!B1", "S!B2")
        )
      )
    )
    // The tolerant-Right doctrine holds on the plain overload too: Right, untouched.
    val plain = wb.seedDataTables().fold(err => fail(s"must stay Right: $err"), identity)
    assertEquals(sheetNamed(plain, "S").cells.get(ref"F11"), None)
  }

  test("GH-453: explicit IterativeCalc overload overrides an absent calcPr") {
    val wb = Workbook(circularTableSheet) // no calcPr declared
    val seeded = wb
      .seedDataTables(IterativeCalc(200, BigDecimal("0.0000001")))
      .fold(err => fail(s"seeding failed: $err"), identity)
    val out = sheetNamed(seeded, "S")
    val mid = interiorNum(out, ref"F11").getOrElse(fail("F11 must seed"))
    assert((mid.toDouble - 50.2004008).abs < 1e-4, s"F11=$mid, expected ~50.2004008")
  }

  // #961: a cycle member that reaches a workbook xl has not loaded keeps its saved value in the
  // seeder's per-axis fixpoint, through a defined name exactly as through a direct `[1]` reference
  // (which the fixpoint pins). Excel would read the external value from its link cache; xl reads
  // the member's saved value, so the interiors are the same either way. The seeder starts its
  // fixpoint cold, and a direct pin used to hold that seed (0) instead of the saved value.
  private def externalCycleSheet(b1: String): Sheet =
    Sheet("S")
      .put(ref"A1", num(0))
      .put(ref"B1", CellValue.Formula(b1, Some(num(110))))
      .put(ref"B2", CellValue.Formula("$A$1*B1/2", Some(num(0))))
      .put(ref"F9", CellValue.Formula("B1/2+B2"))
      .put(ref"E10", num(1))
      .put(ref"E11", num(2))
      .put(ref"E12", num(3))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F12", "A1"), None))

  private def externalCycleSeed(
    b1: String
  ): (Vector[Option[BigDecimal]], Vector[SeedTableWarning]) =
    val wb = Workbook(externalCycleSheet(b1))
      .withDefinedName("ExtRate", "[1]Data!$B$1")
      .withCalcPr(tightCalcPr)
    val report = wb.seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)
    (interiorRefs.map(interiorNum(sheetNamed(report.workbook, "S"), _)), report.warnings)

  test("#961: a cycle member reaching an external name seeds as a direct external pin does") {
    val (direct, directWarnings) = externalCycleSeed("[1]Data!$B$1+B2")
    val (named, namedWarnings) = externalCycleSeed("ExtRate+B2")
    // B1 keeps its saved 110 on every axis; B2 = a*110/2; F9 = 55 + B2
    val expected = Vector(110, 165, 220).map(n => Some(BigDecimal(n)))
    assertEquals(direct, expected)
    assertEquals(named, expected)
    assertEquals(namedWarnings, directWarnings)
  }

  test("GH-453: acyclic table on a cyclic book still seeds while the cyclic one skips") {
    val sheet = circularTableSheet
      .put(ref"H9", CellValue.Formula("$A$1*10"))
      .put(ref"G10", num(5))
      .put(ref"H10", CellValue.dataTable(colKind("H10:H10", "A1"), None))
    val report =
      Workbook(sheet).seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)
    val out = sheetNamed(report.workbook, "S")
    assertEquals(
      out(ref"H10").value,
      CellValue.dataTable(colKind("H10:H10", "A1"), Some(CellValue.Number(BigDecimal(50))))
    )
    assertEquals(out.cells.get(ref"F11"), None, "the cyclic table must stay unseeded")
    report.warnings match
      case Vector(SeedTableWarning.CircularNotIterated(_, tableRef, _)) =>
        assertEquals(tableRef, range("F10:F12"))
      case other => fail(s"expected exactly one CircularNotIterated, got $other")
  }

  test("GH-453: non-convergent cycle seeds last-round values and reports NotConverged") {
    // B1 = 1-B1 oscillates with period 2 from the 0 seed under ANY scheme (a single member reads
    // only its own previous value): rounds alternate 1/0; round 5 lands on 1 — deterministic
    // last-round values, per Excel.
    val sheet = Sheet("S")
      .put(ref"A1", num(0))
      .put(ref"B1", CellValue.Formula("1-B1"))
      .put(ref"F9", CellValue.Formula("B1"))
      .put(ref"E10", num(1))
      .put(ref"E11", num(2))
      .put(ref"E12", num(3))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F12", "A1"), None))
    val wb = Workbook(sheet).withCalcPr(CalcPr(iterativeCalculation = true, Some(5), None))
    val report = wb.seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)
    val out = sheetNamed(report.workbook, "S")
    interiorRefs.foreach { r =>
      assertEquals(interiorNum(out, r), Some(BigDecimal(1)), s"${r.toA1} must seed the last round")
    }
    assertEquals(
      report.warnings,
      Vector(SeedTableWarning.NotConverged(SheetName.unsafe("S"), range("F10:F12"), 3, 5))
    )
  }

  test("GH-482: the B1/B2 oscillator converges under the Gauss–Seidel sweep; Jacobi still warns") {
    // B1 = 1-B2, B2 = 1-B1: swept B1 then B2 with the latest values, round 1 gives (1, 0) and
    // round 2 repeats it — a fixpoint (Excel finds the same one). Under Jacobi the pair reads the
    // previous round and alternates (1,1)/(0,0) forever: round 5 lands on (1,1) with a warning.
    val sheet = Sheet("S")
      .put(ref"A1", num(0))
      .put(ref"B1", CellValue.Formula("1-B2"))
      .put(ref"B2", CellValue.Formula("1-B1"))
      .put(ref"F9", CellValue.Formula("B1"))
      .put(ref"E10", num(1))
      .put(ref"E11", num(2))
      .put(ref"E12", num(3))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F12", "A1"), None))
    val wb = Workbook(sheet).withCalcPr(CalcPr(iterativeCalculation = true, Some(5), None))
    val gs = wb.seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)
    interiorRefs.foreach { r =>
      assertEquals(interiorNum(sheetNamed(gs.workbook, "S"), r), Some(BigDecimal(1)), r.toA1)
    }
    assertEquals(gs.warnings, Vector.empty)
    val jacobi = wb
      .seedDataTablesReport(
        Clock.system,
        Some(
          com.tjclp.xl.formula.eval.IterativeCalc(
            5,
            BigDecimal("0.001"),
            scheme = com.tjclp.xl.formula.eval.IterationScheme.Jacobi
          )
        )
      )
      .fold(err => fail(s"report failed: $err"), identity)
    interiorRefs.foreach { r =>
      assertEquals(interiorNum(sheetNamed(jacobi.workbook, "S"), r), Some(BigDecimal(1)), r.toA1)
    }
    assertEquals(
      jacobi.warnings,
      Vector(SeedTableWarning.NotConverged(SheetName.unsafe("S"), range("F10:F12"), 3, 5))
    )
  }

  test("GH-453: a cyclic source seeds its last Jacobi round without one extra evaluation") {
    // F9 is both the table source and a self-cycle member. From the zero seed with A1 pinned to 1,
    // its two Jacobi rounds are 2 then 3; evaluating F9 once more would incorrectly seed 3.5.
    val sheet = Sheet("S")
      .put(ref"A1", num(0))
      .put(ref"F9", CellValue.Formula("F9/2+A1+1"))
      .put(ref"E10", num(1))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F10", "A1"), None))
    val wb = Workbook(sheet).withCalcPr(CalcPr(iterativeCalculation = true, Some(2), None))
    val report = wb.seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)
    val out = sheetNamed(report.workbook, "S")
    assertEquals(interiorNum(out, ref"F10"), Some(BigDecimal(3)))
    assertEquals(
      report.warnings,
      Vector(SeedTableWarning.NotConverged(SheetName.unsafe("S"), range("F10:F10"), 1, 2))
    )
  }

  test("GH-453: NotConverged reports the normalized one-round minimum") {
    val sheet = Sheet("S")
      .put(ref"A1", num(0))
      .put(ref"F9", CellValue.Formula("F9+1"))
      .put(ref"E10", num(1))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F10", "A1"), None))
    val wb = Workbook(sheet).withCalcPr(CalcPr(iterativeCalculation = true, Some(0), None))
    val report = wb.seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)
    assertEquals(interiorNum(sheetNamed(report.workbook, "S"), ref"F10"), Some(BigDecimal(1)))
    assertEquals(
      report.warnings,
      Vector(SeedTableWarning.NotConverged(SheetName.unsafe("S"), range("F10:F10"), 1, 1))
    )
  }

  test("GH-453: re-seeding is a no-op and source cycle-member cells are never mutated") {
    val wb = Workbook(circularTableSheet).withCalcPr(tightCalcPr)
    val first = wb.seedDataTables().fold(err => fail(s"seeding failed: $err"), identity)
    val second = first.seedDataTables().fold(err => fail(s"re-seeding failed: $err"), identity)
    assertEquals(second, first, "a re-seed must be a no-op (deterministic fixpoints)")
    val out = sheetNamed(first, "S")
    // The what-if lives entirely on temp sheets: cycle members and the input keep their
    // original uncached formulas / value.
    assertEquals(out(ref"B1").value, CellValue.Formula("C1+B2"))
    assertEquals(out(ref"B2").value, CellValue.Formula("$A$1*(C1+B1)/2"))
    assertEquals(out(ref"A1").value, num(0))
  }

  test("GH-453: input cell inside the cycle stays pinned to the axis value (no silent flat)") {
    // The cycle runs THROUGH the what-if input: A1=B1/2, B1=A1+10. Excel semantics: the axis
    // substitution pins the input cell, breaking the cycle through it — interiors are 11/12/13,
    // NOT the unperturbed fixpoint B1=20 repeated (the silent-FLAT failure class of GH-453).
    val sheet = Sheet("S")
      .put(ref"A1", CellValue.Formula("B1/2"))
      .put(ref"B1", CellValue.Formula("A1+10"))
      .put(ref"F9", CellValue.Formula("B1"))
      .put(ref"E10", num(1))
      .put(ref"E11", num(2))
      .put(ref"E12", num(3))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F12", "A1"), None))
    val wb = Workbook(sheet).withCalcPr(tightCalcPr)
    val report = wb.seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)
    assertEquals(report.warnings, Vector.empty)
    val out = sheetNamed(report.workbook, "S")
    interiorRefs.zip(Vector(11, 12, 13)).foreach { (r, expected) =>
      assertEquals(
        interiorNum(out, r),
        Some(BigDecimal(expected)),
        s"${r.toA1} must reflect the pinned axis value, not the unperturbed cycle fixpoint"
      )
    }
  }

  // ===== GH-453 review follow-ups: one volatile generation, Skipped visibility, budget guard =====

  /** Every now() read ticks one second — exposes a second volatile generation mid-seed. */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private final class TickingClock extends Clock:
    private var ticks = 0
    def today(): LocalDate = LocalDate.of(2026, 1, 1)
    def now(): LocalDateTime =
      ticks += 1
      LocalDateTime.of(2026, 1, 1, 0, 0, 0).plusSeconds(ticks.toLong)

  test("GH-453: NOW() corner seeds ONE volatile generation across the interior (acyclic path)") {
    val sheet = Sheet("S")
      .put(ref"A1", num(0))
      .put(ref"F9", CellValue.Formula("NOW()"))
      .put(ref"E10", num(1))
      .put(ref"E11", num(2))
      .put(ref"E12", num(3))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F12", "A1"), None))
    val seeded = Workbook(sheet)
      .seedDataTables(SheetName.unsafe("S"), None, new TickingClock)
      .fold(err => fail(s"seeding failed: $err"), identity)
    val out = sheetNamed(seeded, "S")
    val values = interiorRefs.map { r =>
      out.cells.get(r).map(_.value) match
        case Some(CellValue.Formula(_, Some(v), _)) => v
        case Some(v) => v
        case None => fail(s"${r.toA1} must seed")
    }
    assertEquals(
      values.distinct.size,
      1,
      s"one seeding run is one volatile generation — interiors must agree: $values"
    )
  }

  test("GH-453: iterated-path axis failure leaves cells untouched and reports one Skipped") {
    // E10 (the axis value feeding F10) references a missing sheet: its evaluation is a host
    // failure, so F10 stays unseeded — the report must SAY so instead of reading clean.
    val sheet = circularTableSheet.put(ref"E10", CellValue.Formula("Missing!A1"))
    val wb = Workbook(sheet).withCalcPr(tightCalcPr)
    val report = wb.seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)
    val out = sheetNamed(report.workbook, "S")
    assertEquals(out(ref"F10").value, CellValue.dataTable(colKind("F10:F12", "A1"), None))
    assert(interiorNum(out, ref"F11").isDefined, "F11 must still seed")
    assert(interiorNum(out, ref"F12").isDefined, "F12 must still seed")
    report.warnings match
      case Vector(SeedTableWarning.Skipped(sheet, tableRef, cells, reason)) =>
        assertEquals(sheet, SheetName.unsafe("S"))
        assertEquals(tableRef, range("F10:F12"))
        assertEquals(cells, 1)
        assert(reason.nonEmpty, "the Skipped warning must carry a reason")
      case other => fail(s"expected exactly one Skipped, got $other")
  }

  test("GH-453: iterated table whose worst-case cost blows the budget skips with a Skipped") {
    // 3 interiors x 50,000,000 declared rounds x 2 cycle members = 3e8 member-evaluations —
    // far past the budget; the table must skip untouched instead of honoring a hostile calcPr.
    val wb = Workbook(circularTableSheet)
      .withCalcPr(CalcPr(iterativeCalculation = true, Some(50000000), None))
    val report = wb.seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)
    val out = sheetNamed(report.workbook, "S")
    assertEquals(out(ref"F10").value, CellValue.dataTable(colKind("F10:F12", "A1"), None))
    assertEquals(out.cells.get(ref"F11"), None)
    assertEquals(out.cells.get(ref"F12"), None)
    report.warnings match
      case Vector(SeedTableWarning.Skipped(sheet, tableRef, cells, reason)) =>
        assertEquals(sheet, SheetName.unsafe("S"))
        assertEquals(tableRef, range("F10:F12"))
        assertEquals(cells, 3)
        assert(reason.contains("budget"), s"the reason must name the budget: $reason")
      case other => fail(s"expected exactly one Skipped, got $other")
  }

  test("GH-453: 20x20 two-var battery over a small cycle stays within budget") {
    // 400 axis combinations x a 2-member fixpoint: guards the narrowed-iteration design —
    // a full-book recalculation per combination would blow this budget.
    val interior = range("D5:W24")
    val rowAxis = (0 until 20).foldLeft(Sheet("S")) { (s, i) =>
      s.put(ARef.from0(3 + i, 3), num(i + 1)) // D4..W4 -> input A1
    }
    val bothAxes = (0 until 20).foldLeft(rowAxis) { (s, j) =>
      s.put(ARef.from0(2, 4 + j), num(j + 1)) // C5..C24 -> input A2
    }
    val twoVar: FormulaKind.DataTable = FormulaKind.DataTable(
      ref = interior,
      dt2D = true,
      dtr = false,
      r1 = Some(aref("A1")),
      r2 = Some(aref("A2"))
    )
    val sheet = bothAxes
      .put(ref"A1", num(0))
      .put(ref"A2", num(0))
      .put(ref"Y1", CellValue.Formula("(Y2+$A$1)/2"))
      .put(ref"Y2", CellValue.Formula("Y1/2"))
      .put(ref"C4", CellValue.Formula("Y1+$A$2")) // corner: cycle fixpoint Y1 = (2/3)*A1
      .put(ref"D5", CellValue.dataTable(twoVar, None))
    val wb = Workbook(sheet).withCalcPr(CalcPr(iterativeCalculation = true, Some(100), None))
    // the suite's 30 s munitTimeout is the backstop against a fixpoint per combination (#843)
    val report = wb.seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)
    assertEquals(report.warnings, Vector.empty)
    val out = sheetNamed(report.workbook, "S")
    // Spot-check E6 (row axis 2 -> A1, col axis 2 -> A2): (2/3)*2 + 2 = 10/3
    val e6 = interiorNum(out, ref"E6").getOrElse(fail("E6 must seed"))
    assert((e6.toDouble - 10.0 / 3.0).abs < 1e-2, s"E6=$e6, expected ~${10.0 / 3.0}")
  }

  // ===== GH-493 / GH-494: the what-if lane must evaluate the precedent cone =====

  /**
   * GH-494 gate lesson: a seeded-value assertion MUST reject text / error / non-finite reads
   * explicitly. `math.abs(NaN - x) > tol` is false, so a NaN (or a "NM " text arm coerced by a
   * lenient reader) silently satisfies a bare tolerance gate — that is exactly how the field
   * dt-twin gate passed over 100%-text grids.
   */
  private def assertSeededNumber(sheet: Sheet, r: ARef, expected: Double, tol: Double): Unit =
    val seeded = sheet.cells.get(r).map(_.value) match
      case Some(CellValue.Formula(_, Some(inner), _)) => inner
      case Some(CellValue.Formula(_, None, _)) => fail(s"${r.toA1} must seed a cached value")
      case Some(other) => other
      case None => fail(s"${r.toA1} must seed")
    val actual = seeded match
      case CellValue.Number(n) => n.toDouble
      case other => fail(s"${r.toA1} must seed a NUMBER, got $other")
    assert(actual.isFinite, s"${r.toA1} seeded a non-finite value: $actual")
    assert((actual - expected).abs <= tol, s"${r.toA1}=$actual, expected ~$expected (tol $tol)")

  test("GH-493: acyclic table with a CACHED intermediate precedent seeds a live grid, not FLAT") {
    // B1 carries the cache a prior recalculation wrote (the CLI `recalc --tables` lane ALWAYS
    // does this before seeding). Pre-GH-493 the what-if never propagated through B1's cache:
    // every interior seeded 0*10+1 = 1 — a FLAT grid with zero warnings.
    val sheet = Sheet("S")
      .put(ref"A1", num(0)) // what-if input
      .put(ref"B1", CellValue.Formula("A1*10", Some(num(0)))) // cached intermediate
      .put(ref"F9", CellValue.Formula("B1+1")) // corner
      .put(ref"E10", num(1))
      .put(ref"E11", num(2))
      .put(ref"E12", num(3))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F12", "A1"), None))
    val report =
      Workbook(sheet).seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)
    assertEquals(report.warnings, Vector.empty)
    val out = sheetNamed(report.workbook, "S")
    interiorRefs.zip(Vector(11.0, 21.0, 31.0)).foreach { (r, expected) =>
      assertSeededNumber(out, r, expected, 1e-9)
    }
    // The cone is re-derived on TEMP sheets only: B1 keeps its authored formula AND its cache.
    assertEquals(out(ref"B1").value, CellValue.Formula("A1*10", Some(num(0))))
    assertEquals(out(ref"A1").value, num(0))
  }

  test("GH-493: a cross-sheet cached intermediate is re-derived too") {
    val other = Sheet("Calc").put(ref"A1", CellValue.Formula("S!A1*10", Some(num(0))))
    val table = Sheet("S")
      .put(ref"A1", num(0))
      .put(ref"F9", CellValue.Formula("Calc!A1+1"))
      .put(ref"E10", num(1))
      .put(ref"E11", num(2))
      .put(ref"E12", num(3))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F12", "A1"), None))
    val seeded = Workbook(table, other)
      .seedDataTables()
      .fold(err => fail(s"seeding failed: $err"), identity)
    val out = sheetNamed(seeded, "S")
    interiorRefs.zip(Vector(11.0, 21.0, 31.0)).foreach { (r, expected) =>
      assertSeededNumber(out, r, expected, 1e-9)
    }
    // The other sheet is never mutated by the what-if.
    assertEquals(sheetNamed(seeded, "Calc")(ref"A1").value, other(ref"A1").value)
  }

  /**
   * GH-494: the house-standard guarded headline over a cash-flow strip whose flows are UNCACHED
   * formulas. `numericValues`/`dateValues` drop undecodable cells and SHRINK the array, so XIRR's
   * length guard fires, ISERROR sees TRUE and the seeder banks `"NM "` into every interior.
   */
  private def xirrSeedSheet: Sheet =
    Sheet("S")
      .put(ref"A1", num(1)) // what-if input: exit multiple
      .put(ref"D1", num(1000))
      .put(ref"B1", CellValue.Formula("-D1")) // uncached entry flow
      .put(ref"B2", CellValue.Formula("D1*A1")) // uncached, input-dependent exit flow
      .put(ref"C1", CellValue.DateTime(LocalDate.of(2020, 1, 1).atStartOfDay))
      .put(ref"C2", CellValue.DateTime(LocalDate.of(2022, 1, 1).atStartOfDay))
      .put(ref"F9", CellValue.Formula("IF(ISERROR(XIRR(B1:B2,C1:C2)),\"NM \",XIRR(B1:B2,C1:C2))"))
      .put(ref"E10", CellValue.Number(BigDecimal("1.5")))
      .put(ref"E11", CellValue.Number(BigDecimal("2.0")))
      .put(ref"E12", CellValue.Number(BigDecimal("2.5")))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F12", "A1"), None))

  test("GH-494: guarded XIRR corner seeds real rates, not its ISERROR text arm") {
    val report = Workbook(xirrSeedSheet)
      .seedDataTablesReport()
      .fold(err => fail(s"report failed: $err"), identity)
    val out = sheetNamed(report.workbook, "S")
    // 2020-01-01 -> 2022-01-01 is 731 days (2020 is a leap year): rate = m^(365/731) - 1.
    Vector(1.5, 2.0, 2.5).zip(interiorRefs).foreach { (m, r) =>
      assertSeededNumber(out, r, math.pow(m, 365.0 / 731.0) - 1.0, 1e-6)
    }
    assertEquals(report.warnings, Vector.empty, "a fully-evaluated guard must not warn")
  }

  test("GH-494: a guard that really resolves to its error arm reports ErrorGuardFired") {
    // All-positive flows: XIRR has no sign change, so the guard legitimately fires for every
    // axis combination. The seeded "NM " text is correct — but it must NEVER read as clean.
    val sheet = xirrSeedSheet.put(ref"B1", CellValue.Formula("D1"))
    val report =
      Workbook(sheet).seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)
    val out = sheetNamed(report.workbook, "S")
    interiorRefs.foreach { r =>
      assertEquals(
        out.cells.get(r).map(_.value).collect {
          case CellValue.Formula(_, Some(v), _) => v
          case v => v
        },
        Some(CellValue.Text("NM ")),
        s"${r.toA1} must bank the guard's text arm"
      )
    }
    report.warnings match
      case Vector(SeedTableWarning.ErrorGuardFired(s, tableRef, cells, guard)) =>
        assertEquals(s, SheetName.unsafe("S"))
        assertEquals(tableRef, range("F10:F12"))
        assertEquals(cells, 3)
        assert(guard.contains("XIRR"), s"the warning must name the guarded expression: $guard")
      case other => fail(s"expected exactly one ErrorGuardFired, got $other")
  }

  test("GH-494: the circular lane evaluates the cone too (guarded XIRR over a cycle)") {
    // The exit flow reads a declared cycle (average-balance idiom); the iterated lane strips the
    // downstream caches, so without cone evaluation the stripped flow VANISHES from the array.
    val sheet = xirrSeedSheet
      .put(ref"B2", CellValue.Formula("G1*A1"))
      .put(ref"G1", CellValue.Formula("1000+G2/1000", Some(num(1000))))
      .put(ref"G2", CellValue.Formula("G1-1000", Some(num(0))))
    val wb = Workbook(sheet).withCalcPr(tightCalcPr)
    val report = wb.seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)
    val out = sheetNamed(report.workbook, "S")
    Vector(1.5, 2.0, 2.5).zip(interiorRefs).foreach { (m, r) =>
      assertSeededNumber(out, r, math.pow(m * 1000.0 / 1000.0, 365.0 / 731.0) - 1.0, 1e-3)
    }
    assert(
      !report.warnings.exists {
        case _: SeedTableWarning.ErrorGuardFired => true
        case _ => false
      },
      s"the guard must not fire once the cone is evaluated: ${report.warnings}"
    )
  }

  test("GH-494: an IFERROR guard fires per COMBINATION, not per table") {
    // Axis 0 divides by zero (guard fires, "n/a" seeded); axes 1 and 2 are ordinary numbers.
    val sheet = Sheet("S")
      .put(ref"A1", num(1))
      .put(ref"F9", CellValue.Formula("IFERROR(1/A1,\"n/a\")"))
      .put(ref"E10", num(0))
      .put(ref"E11", num(1))
      .put(ref"E12", num(2))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F12", "A1"), None))
    val report =
      Workbook(sheet).seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)
    val out = sheetNamed(report.workbook, "S")
    assertSeededNumber(out, ref"F11", 1.0, 1e-9)
    assertSeededNumber(out, ref"F12", 0.5, 1e-9)
    report.warnings match
      case Vector(SeedTableWarning.ErrorGuardFired(_, tableRef, cells, guard)) =>
        assertEquals(tableRef, range("F10:F12"))
        assertEquals(cells, 1, "only the divide-by-zero combination took the fallback")
        assert(guard.contains("A1"), s"the warning must name the guarded expression: $guard")
      case other => fail(s"expected exactly one ErrorGuardFired, got $other")
  }

  test("GH-493: a cone the interior cannot afford skips the table with a budget Skipped") {
    // 1,000,000 interior cells x a 21-cell axis-dependent cone = 2.1e7 cell evaluations, past the
    // cone budget: the table must skip untouched rather than grind (or seed a stale FLAT grid).
    val base = Sheet("S").put(ref"A1", num(1)).put(ref"A2", num(1)) // the two what-if inputs
    val chain = (0 until 21).foldLeft(base) { (s, i) =>
      val from = if i == 0 then "A1" else ARef.from0(1, i - 1).toA1
      s.put(ARef.from0(1, i), CellValue.Formula(s"$from+1")) // B1..B21
    }
    val interior = CellRange(ARef.from0(3, 4), ARef.from0(1002, 1003)) // 1000 x 1000
    val huge: FormulaKind.DataTable = FormulaKind.DataTable(
      ref = interior,
      dt2D = true,
      dtr = false,
      r1 = Some(aref("A1")),
      r2 = Some(aref("A2"))
    )
    val sheet = chain
      .put(ref"C4", CellValue.Formula("B21")) // corner: 21 axis-dependent precedents
      .put(ARef.from0(3, 4), CellValue.dataTable(huge, None))
    val report =
      Workbook(sheet).seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)
    val out = sheetNamed(report.workbook, "S")
    assertEquals(out(ARef.from0(3, 4)).value, CellValue.dataTable(huge, None), "untouched")
    report.warnings match
      case Vector(SeedTableWarning.Skipped(_, tableRef, _, reason)) =>
        assertEquals(tableRef, interior)
        assert(reason.contains("cone budget"), s"the reason must name the budget: $reason")
      case other => fail(s"expected exactly one Skipped, got $other")
  }

  test("GH-494: a chained IFERROR ladder whose inner rung is never taken stays clean") {
    // Review rework: the inner `1/(A1-A1)` ALWAYS resolves to #DIV/0! when probed standalone, but
    // the outer rung holds for every axis value, so no fallback is ever banked. Firing here would
    // brand a perfectly live grid as a fallback grid — the same signal loss #494 filed, inverted.
    val sheet = Sheet("S")
      .put(ref"A1", num(1))
      .put(ref"F9", CellValue.Formula("IFERROR(A1*2,IFERROR(1/(A1-A1),0))"))
      .put(ref"E10", num(1))
      .put(ref"E11", num(2))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F11", "A1"), None))
    val report =
      Workbook(sheet).seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)
    val out = sheetNamed(report.workbook, "S")
    assertSeededNumber(out, ref"F10", 2.0, 1e-9)
    assertSeededNumber(out, ref"F11", 4.0, 1e-9)
    assertEquals(report.warnings, Vector.empty, "no rung's fallback was ever banked")
  }

  test("GH-494: a guard inside an UNTAKEN IF branch stays clean") {
    // Review rework: the guard lives in the false branch, which no axis value reaches.
    val sheet = Sheet("S")
      .put(ref"A1", num(1))
      .put(ref"F9", CellValue.Formula("IF(A1>0,A1*2,IFERROR(1/(A1-A1),\"x\"))"))
      .put(ref"E10", num(1))
      .put(ref"E11", num(2))
      .put(ref"E12", num(3))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F12", "A1"), None))
    val report =
      Workbook(sheet).seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)
    val out = sheetNamed(report.workbook, "S")
    interiorRefs.zip(Vector(2.0, 4.0, 6.0)).foreach { (r, expected) =>
      assertSeededNumber(out, r, expected, 1e-9)
    }
    assertEquals(report.warnings, Vector.empty, "the guarded branch was never evaluated")
  }

  /**
   * GH-494 (round-2 review): a guarded column table over `A1`, axis values 0/1/2 — axis 0 is the
   * combination whose protected expression errors, so exactly one interior banks the fallback.
   */
  private def guardedColumnTable(formula: String, extra: Sheet => Sheet = identity): Sheet =
    extra(
      Sheet("S")
        .put(ref"A1", num(1))
        .put(ref"F9", CellValue.Formula(formula))
        .put(ref"E10", num(0))
        .put(ref"E11", num(1))
        .put(ref"E12", num(2))
        .put(ref"F10", CellValue.dataTable(colKind("F10:F12", "A1"), None))
    )

  /** The banked value of an interior cell, reading plain values and record caches alike. */
  private def bankedValue(sheet: Sheet, r: ARef): CellValue =
    sheet.cells.get(r).map(_.value) match
      case Some(CellValue.Formula(_, Some(inner), _)) => inner
      case Some(CellValue.Formula(_, None, _)) => fail(s"${r.toA1} must seed a cached value")
      case Some(other) => other
      case None => fail(s"${r.toA1} must seed")

  private def assertOneGuardFired(warnings: Vector[SeedTableWarning], cells: Int): String =
    warnings match
      case Vector(SeedTableWarning.ErrorGuardFired(_, tableRef, fired, guard)) =>
        assertEquals(tableRef, range("F10:F12"))
        assertEquals(fired, cells)
        guard
      case other => fail(s"expected exactly one ErrorGuardFired, got $other")

  private def seedReport(sheet: Sheet): DataTableSeedReport =
    Workbook(sheet).seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)

  test("GH-494: IF(ISERROR(x), <cell ref>, x) reports the guard it banked") {
    // Round-2 review: the numeric-fallback house shape. The fallback is a bare cell ref, which
    // parses as a PolyRef inside IF's Any-typed arg slots — a value-equality probe of it goes
    // SILENT even though the guard is exactly what banked -5.
    val report = seedReport(
      guardedColumnTable("IF(ISERROR(1/A1),D1,1/A1)", _.put(ref"D1", num(-5)))
    )
    val out = sheetNamed(report.workbook, "S")
    assertEquals(bankedValue(out, ref"F10"), CellValue.Number(BigDecimal(-5)))
    assertSeededNumber(out, ref"F11", 1.0, 1e-9)
    assertSeededNumber(out, ref"F12", 0.5, 1e-9)
    val guard = assertOneGuardFired(report.warnings, 1)
    assert(guard.contains("A1"), s"the warning must name the guarded expression: $guard")
  }

  test("GH-494: an absolute-ref fallback arm reports the guard too") {
    val report = seedReport(
      guardedColumnTable("IF(ISERROR(1/A1),$D$1,1/A1)", _.put(ref"D1", num(-5)))
    )
    val out = sheetNamed(report.workbook, "S")
    assertEquals(bankedValue(out, ref"F10"), CellValue.Number(BigDecimal(-5)))
    assertOneGuardFired(report.warnings, 1)
  }

  test("GH-494: the guard reports whatever shape its arms take") {
    // Round-2 review: the fallback arm is irrelevant to the verdict — the walk asks only whether
    // ISERROR's own argument errored on the path Excel took.
    Vector(
      ("IF(ISERROR(1/A1),D1,7)", BigDecimal(-5)),
      ("IF(ISERROR(1/A1),D1,D2)", BigDecimal(-5)),
      ("IF(ISERROR(1/A1),7,D1)", BigDecimal(7))
    ).foreach { (formula, banked) =>
      val report = seedReport(
        guardedColumnTable(formula, s => s.put(ref"D1", num(-5)).put(ref"D2", num(3)))
      )
      val out = sheetNamed(report.workbook, "S")
      assertEquals(bankedValue(out, ref"F10"), CellValue.Number(banked), s"$formula at axis 0")
      assertOneGuardFired(report.warnings, 1)
    }
  }

  test("GH-494: a guard that is not the ROOT of the source formula still reports") {
    // `IFERROR(...)+5` banks 5, which no fallback arm equals on its own — the value-equality
    // probe missed every non-root guard, the straight loss of true positives the review found.
    val report = seedReport(guardedColumnTable("IFERROR(1/A1,0)+5"))
    val out = sheetNamed(report.workbook, "S")
    assertSeededNumber(out, ref"F10", 5.0, 1e-9)
    assertSeededNumber(out, ref"F11", 6.0, 1e-9)
    assertOneGuardFired(report.warnings, 1)
  }

  test("GH-494: a guard inside a function argument still reports") {
    val report = seedReport(guardedColumnTable("SUM(IFERROR(1/A1,0),5)"))
    val out = sheetNamed(report.workbook, "S")
    assertSeededNumber(out, ref"F10", 5.0, 1e-9)
    assertSeededNumber(out, ref"F11", 6.0, 1e-9)
    assertOneGuardFired(report.warnings, 1)
  }

  test("GH-494: an untaken inner rung whose fallback COINCIDES with the banked value stays clean") {
    // Round-2 review: at axis 0 the outer rung succeeds with 0, and the untaken inner fallback
    // also evaluates to 0 — value equality false-positives on the coincidence.
    val report = seedReport(guardedColumnTable("IFERROR(A1*2,IFERROR(1/(A1-A1),0))"))
    val out = sheetNamed(report.workbook, "S")
    assertSeededNumber(out, ref"F10", 0.0, 1e-9)
    assertSeededNumber(out, ref"F11", 2.0, 1e-9)
    assertSeededNumber(out, ref"F12", 4.0, 1e-9)
    assertEquals(report.warnings, Vector.empty, "the outer rung held for every combination")
  }

  test("GH-494: CHOOSE does not probe an unselected guarded value") {
    // Review regression: axis 0 makes the third argument's standalone probe divide by zero, but
    // CHOOSE selects 42 without evaluating that argument.
    val report = seedReport(guardedColumnTable("CHOOSE(1,42,IFERROR(1/A1,0))"))
    val out = sheetNamed(report.workbook, "S")
    interiorRefs.foreach(r => assertSeededNumber(out, r, 42.0, 1e-9))
    assertEquals(report.warnings, Vector.empty, "the guarded CHOOSE value was never selected")
  }

  test("GH-494: IFS and SWITCH do not probe unselected guarded values") {
    Vector(
      "IFS(TRUE,42,FALSE,IFERROR(1/A1,0))",
      "SWITCH(1,1,42,2,IFERROR(1/A1,0))"
    ).foreach { formula =>
      val report = seedReport(guardedColumnTable(formula))
      val out = sheetNamed(report.workbook, "S")
      interiorRefs.foreach(r => assertSeededNumber(out, r, 42.0, 1e-9))
      assertEquals(report.warnings, Vector.empty, s"$formula must follow only its selected path")
    }
  }

  test("#960: the SWITCH guard matches a case equal to 15 significant digits") {
    // Excel matches 1 with 1.0000000000000044, so the guarded default is never selected
    val report = seedReport(guardedColumnTable("SWITCH(1,1.0000000000000044,42,IFERROR(1/A1,0))"))
    val out = sheetNamed(report.workbook, "S")
    interiorRefs.foreach(r => assertSeededNumber(out, r, 42.0, 1e-9))
    assertEquals(report.warnings, Vector.empty, "the near-equal case is the selected path")
  }

  test("GH-494: SWITCH scalar-collapses dynamic-array targets and cases") {
    Vector(
      "SWITCH(SEQUENCE(1),1,42,IFERROR(1/A1,0))",
      "SWITCH(1,SEQUENCE(1),42,IFERROR(1/A1,0))"
    ).foreach { formula =>
      val report = seedReport(guardedColumnTable(formula))
      val out = sheetNamed(report.workbook, "S")
      interiorRefs.foreach(r => assertSeededNumber(out, r, 42.0, 1e-9))
      assertEquals(report.warnings, Vector.empty, s"$formula must select 42, not its default")
    }
  }

  test("GH-494: selected CHOOSE, IFS, and SWITCH guards still report") {
    Vector(
      "CHOOSE(1,IFERROR(1/A1,0),42)",
      "IFS(TRUE,IFERROR(1/A1,0),FALSE,42)",
      "SWITCH(1,1,IFERROR(1/A1,0),2,42)"
    ).foreach { formula =>
      val report = seedReport(guardedColumnTable(formula))
      val out = sheetNamed(report.workbook, "S")
      assertSeededNumber(out, ref"F10", 0.0, 1e-9)
      assertSeededNumber(out, ref"F11", 1.0, 1e-9)
      assertOneGuardFired(report.warnings, 1)
    }
  }

  test("GH-494: IFS's banked branch follows its condition as the plain source cell reads it") {
    // the source F9 is a plain cell: its range condition reads the cell in row 9 (implicit
    // intersection), never the range's first cell, and the probe follows the same branch
    val selected = seedReport(
      guardedColumnTable(
        "IFS(B8:B10,IFERROR(1/A1,0),TRUE,42)",
        s => s.put(ref"B8", num(0)).put(ref"B9", num(1)).put(ref"B10", num(0))
      )
    )
    val selectedOut = sheetNamed(selected.workbook, "S")
    assertSeededNumber(selectedOut, ref"F10", 0.0, 1e-9)
    assertOneGuardFired(selected.warnings, 1)

    val selectedAway = seedReport(
      guardedColumnTable(
        "IFS(B8:B10,IFERROR(1/A1,0),TRUE,42)",
        s => s.put(ref"B8", num(1)).put(ref"B9", num(0)).put(ref"B10", num(1))
      )
    )
    val selectedAwayOut = sheetNamed(selectedAway.workbook, "S")
    interiorRefs.foreach(r => assertSeededNumber(selectedAwayOut, r, 42.0, 1e-9))
    assertEquals(
      selectedAway.warnings,
      Vector.empty,
      "the guarded branch was not selected in row 9"
    )
  }

  test("GH-494: ISERR over #N/A is false and does not report a fired guard") {
    val report = seedReport(
      guardedColumnTable(
        "IF(ISERR(D1),99,42)",
        _.put(ref"D1", CellValue.Error(CellError.NA))
      )
    )
    val out = sheetNamed(report.workbook, "S")
    interiorRefs.foreach(r => assertSeededNumber(out, r, 42.0, 1e-9))
    assertEquals(report.warnings, Vector.empty, "ISERR excludes #N/A, so its TRUE arm was not used")
  }

  test("GH-494: ISERR still reports a non-#N/A error selected into its TRUE arm") {
    val report = seedReport(guardedColumnTable("IF(ISERR(1/A1),99,42)"))
    val out = sheetNamed(report.workbook, "S")
    assertSeededNumber(out, ref"F10", 99.0, 1e-9)
    assertSeededNumber(out, ref"F11", 42.0, 1e-9)
    assertOneGuardFired(report.warnings, 1)
  }

  test("GH-511: an IFNA corner seeds and reports its fired guard") {
    // Was pinned as "seeds NOTHING today" while IFNA had no FunctionSpec: the corner failed to
    // parse, every combination returned Left, and the tolerant acyclic lane left the whole grid
    // uncached with no warning (#506). With IFNA on the roster the walk in `errorGuardFires`
    // becomes reachable and does the discriminating thing — it fires on #N/A only.
    val report = seedReport(
      guardedColumnTable("IFNA(D1,42)", _.put(ref"D1", CellValue.Error(CellError.NA)))
    )
    val out = sheetNamed(report.workbook, "S")
    interiorRefs.foreach(r => assertSeededNumber(out, r, 42.0, 1e-9))
    assertOneGuardFired(report.warnings, interiorRefs.size)
  }

  test("GH-511: an IFNA corner over a NON-#N/A error propagates and reports no guard") {
    val report = seedReport(
      guardedColumnTable("IFNA(D1,42)", _.put(ref"D1", CellValue.Error(CellError.Div0)))
    )
    val out = sheetNamed(report.workbook, "S")
    assertEquals(
      bankedValue(out, ref"F10"),
      CellValue.Error(CellError.Div0),
      "IFNA must propagate #DIV/0! rather than swallow it"
    )
    assertEquals(report.warnings, Vector.empty, s"no fallback was taken: ${report.warnings}")
  }

  // GH-662: a legacy-lookup miss is the #N/A the IFNA/ISNA arms of the guard walk classify. The
  // corners below look D1 up in H1:I2, whose keys 1 and 2 never match the miss key 7.
  private def lookupTable(sheet: Sheet, key: Int): Sheet =
    sheet
      .put(ref"D1", num(key))
      .put(ref"H1", num(1))
      .put(ref"I1", num(10))
      .put(ref"H2", num(2))
      .put(ref"I2", num(20))

  test("GH-662: an IFNA(VLOOKUP(miss)) corner banks the fallback and reports the fired guard") {
    val report = seedReport(
      guardedColumnTable("IFNA(VLOOKUP(D1,$H$1:$I$2,2,FALSE),42)", lookupTable(_, 7))
    )
    val out = sheetNamed(report.workbook, "S")
    interiorRefs.foreach(r => assertSeededNumber(out, r, 42.0, 1e-9))
    val guard = assertOneGuardFired(report.warnings, interiorRefs.size)
    assert(guard.startsWith("VLOOKUP("), s"the fired guard names the protected lookup: $guard")
  }

  test("GH-662: an IF(ISNA(MATCH(miss)),…) corner banks the TRUE arm and reports the fired guard") {
    val report = seedReport(
      guardedColumnTable("IF(ISNA(MATCH(D1,$H$1:$H$2,0)),42,1)", lookupTable(_, 7))
    )
    val out = sheetNamed(report.workbook, "S")
    interiorRefs.foreach(r => assertSeededNumber(out, r, 42.0, 1e-9))
    val guard = assertOneGuardFired(report.warnings, interiorRefs.size)
    assert(guard.startsWith("MATCH("), s"the fired guard names the protected lookup: $guard")
  }

  test("GH-662: an IFNA(VLOOKUP(hit)) corner banks the looked-up value and reports no guard") {
    val report = seedReport(
      guardedColumnTable("IFNA(VLOOKUP(D1,$H$1:$I$2,2,FALSE),42)", lookupTable(_, 2))
    )
    val out = sheetNamed(report.workbook, "S")
    interiorRefs.foreach(r => assertSeededNumber(out, r, 20.0, 1e-9))
    assertEquals(report.warnings, Vector.empty, s"no fallback was taken: ${report.warnings}")
  }

  test("GH-662: a miss over a key column holding #DIV/0! is still a miss — IFNA banks 42") {
    val report = seedReport(
      guardedColumnTable(
        "IFNA(VLOOKUP(D1,$H$1:$I$2,2,FALSE),42)",
        s => lookupTable(s, 7).put(ref"H2", CellValue.Error(CellError.Div0))
      )
    )
    val out = sheetNamed(report.workbook, "S")
    interiorRefs.foreach(r => assertSeededNumber(out, r, 42.0, 1e-9))
    assertOneGuardFired(report.warnings, interiorRefs.size)
  }

  test("GH-493: a cone cell that cannot be re-derived is reported, never silently FLAT") {
    // Review rework: B1 is axis-DEPENDENT (it reads the what-if input) so it enters the cone, but
    // its cross-sheet leg is unresolvable — the same Left any unsupported function produces. The
    // cone resolution leaves it on its stale cache, so the grid goes FLAT (8 for every axis). The
    // tolerant seed stands, but it must be VISIBLE: one ConeUnresolved naming the distinct cone
    // refs. Round-2 review: NOT a Skipped — every interior here WAS seeded.
    val sheet = Sheet("S")
      .put(ref"A1", num(0))
      .put(ref"B1", CellValue.Formula("A1*10+Missing!A1", Some(num(7))))
      .put(ref"F9", CellValue.Formula("B1+1"))
      .put(ref"E10", num(1))
      .put(ref"E11", num(2))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F11", "A1"), None))
    val report =
      Workbook(sheet).seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)
    val out = sheetNamed(report.workbook, "S")
    assertSeededNumber(out, ref"F10", 8.0, 1e-9)
    assertSeededNumber(out, ref"F11", 8.0, 1e-9)
    report.warnings match
      case Vector(SeedTableWarning.ConeUnresolved(s, tableRef, cells, refs)) =>
        assertEquals(s, SheetName.unsafe("S"))
        assertEquals(tableRef, range("F10:F11"))
        assertEquals(cells, 1, "one DISTINCT cone ref, reported once per table not per combination")
        assertEquals(refs, Vector("S!B1"), "the warning must name the stale cone cell")
      case other => fail(s"expected exactly one ConeUnresolved, got $other")
  }

  // ===== CSE sources: the what-if recalculates the source as the array formula it is stored as =====

  /** B1:B20 = 1..20: a plain formula in rows 1-20 intersects it, a CSE formula reads it whole. */
  private def columnB(sheet: Sheet): Sheet =
    (1 to 20).foldLeft(sheet)((s, i) => s.put(ARef.from0(1, i - 1), num(i)))

  private def cseSource(formula: String, at: String): CellValue =
    CellValue.Formula(formula, None, FormulaKind.ArrayFormula(range(s"$at:$at")))

  /**
   * Input A1 = 1, source F9, column table F10:F12 over A1 with left axis E10:E12 = 0, 1, 2. A plain
   * F9 reads B1:B20 through row 9 (B9 = 9); a CSE F9 reads the whole column, and so must its table.
   */
  private def cseColumnTable(source: CellValue): Sheet =
    columnB(Sheet("S"))
      .put(ref"A1", num(1))
      .put(ref"F9", source)
      .put(ref"E10", num(0))
      .put(ref"E11", num(1))
      .put(ref"E12", num(2))
      .put(ref"F10", CellValue.dataTable(colKind("F10:F12", "A1"), None))

  Vector(
    ("SUM(B1:B20*A1)", 210),
    ("SUM(IF(B1:B20>5,B1:B20*A1,0))", 195),
    ("MAX(B1:B20*A1)", 20)
  ).foreach { (formula, atOne) =>
    test(s"a CSE source {=$formula} seeds its array value at every axis value") {
      val sheet = cseColumnTable(cseSource(formula, "F9"))
      // the interior at the source's own input value is what the source cell itself computes
      assertEquals(sheet.evaluateCell(ref"F9"), Right(num(atOne)))
      val report = seedReport(sheet)
      assertEquals(report.warnings, Vector.empty)
      val out = sheetNamed(report.workbook, "S")
      interiorRefs.zip(Vector(0, 1, 2)).foreach { (r, a) =>
        assertSeededNumber(out, r, (atOne * a).toDouble, 1e-9)
      }
    }
  }

  test("a plain source keeps its legacy value: SUM(B1:B20*A1) in row 9 seeds 9 per unit") {
    val sheet = cseColumnTable(CellValue.Formula("SUM(B1:B20*A1)"))
    assertEquals(sheet.evaluateCell(ref"F9"), Right(num(9)))
    val report = seedReport(sheet)
    assertEquals(report.warnings, Vector.empty)
    val out = sheetNamed(report.workbook, "S")
    interiorRefs.zip(Vector(0.0, 9.0, 18.0)).foreach { (r, expected) =>
      assertSeededNumber(out, r, expected, 1e-9)
    }
  }

  test("a two-variable table over a CSE corner seeds the array value per combination") {
    // corner D4 {=SUM(B1:B20*A1)*A2}; row axis E4:F4 = 1, 2 -> A1, column axis D5:D6 = 10, 100 ->
    // A2. The plain corner would read B4 = 4 and seed 40, 80, 400, 800.
    val twoVar: FormulaKind.DataTable = FormulaKind.DataTable(
      ref = range("E5:F6"),
      dt2D = true,
      dtr = false,
      r1 = Some(aref("A1")),
      r2 = Some(aref("A2"))
    )
    val sheet = columnB(Sheet("S"))
      .put(ref"A1", num(1))
      .put(ref"A2", num(1))
      .put(ref"D4", cseSource("SUM(B1:B20*A1)*A2", "D4"))
      .put(ref"E4", num(1))
      .put(ref"F4", num(2))
      .put(ref"D5", num(10))
      .put(ref"D6", num(100))
      .put(ref"E5", CellValue.dataTable(twoVar, None))
    val report = seedReport(sheet)
    assertEquals(report.warnings, Vector.empty)
    val out = sheetNamed(report.workbook, "S")
    Vector(ref"E5" -> 2100.0, ref"F5" -> 4200.0, ref"E6" -> 21000.0, ref"F6" -> 42000.0).foreach {
      (r, expected) => assertSeededNumber(out, r, expected, 1e-9)
    }
  }

  test("the circular lane evaluates a CSE source off the converged cycle as an array") {
    // G1/G2 is a declared cycle (fixpoint G1 = 2) the source reads but is not part of, so each axis
    // value fixpoints the cycle and then evaluates the source formula itself.
    val sheet = cseColumnTable(cseSource("SUM(B1:B20*A1)*G1", "F9"))
      .put(ref"G1", CellValue.Formula("G2+1"))
      .put(ref"G2", CellValue.Formula("G1*0+1"))
    val wb = Workbook(sheet).withCalcPr(CalcPr(iterativeCalculation = true, Some(100), None))
    val report = wb.seedDataTablesReport().fold(err => fail(s"report failed: $err"), identity)
    assertEquals(report.warnings, Vector.empty)
    val out = sheetNamed(report.workbook, "S")
    interiorRefs.zip(Vector(0.0, 420.0, 840.0)).foreach { (r, expected) =>
      assertSeededNumber(out, r, expected, 1e-9)
    }
  }

  test("a CSE source's error-guard probe reads the source as an array, as its value was") {
    // As an array SUM(B1:B20*A1) is 210*A1, so the guard fires at A1 = 1 only. Read as the plain
    // cell (9*A1) the probe would miss that firing and would report one at 9 instead.
    val fired = seedReport(cseColumnTable(cseSource("IFERROR(1/(SUM(B1:B20*A1)-210),-1)", "F9")))
    val firedOut = sheetNamed(fired.workbook, "S")
    assertSeededNumber(firedOut, ref"F10", -1.0 / 210.0, 1e-9)
    assertSeededNumber(firedOut, ref"F11", -1.0, 1e-9)
    assertSeededNumber(firedOut, ref"F12", 1.0 / 210.0, 1e-9)
    val guard = assertOneGuardFired(fired.warnings, 1)
    assert(guard.contains("SUM"), s"the warning must name the guarded expression: $guard")

    val clean = seedReport(cseColumnTable(cseSource("IFERROR(1/(SUM(B1:B20*A1)-9),-1)", "F9")))
    val cleanOut = sheetNamed(clean.workbook, "S")
    assertSeededNumber(cleanOut, ref"F11", 1.0 / 201.0, 1e-9)
    assertEquals(clean.warnings, Vector.empty, "no combination took the fallback")
  }

  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def zipEntry(bytes: Array[Byte], name: String): String =
    val zip = new ZipInputStream(new ByteArrayInputStream(bytes))
    var current = zip.getNextEntry
    var result: Option[String] = None
    try
      while current != null && result.isEmpty do
        if current.getName == name then
          result = Some(new String(zip.readAllBytes(), StandardCharsets.UTF_8))
        else
          zip.closeEntry()
          current = zip.getNextEntry
    finally zip.close()
    result.getOrElse(fail(s"missing ZIP entry $name"))
