package com.tjclp.xl.cli

import munit.FunSuite

import java.nio.charset.StandardCharsets
import java.nio.file.{Files, Path}

import cats.effect.{IO, unsafe}
import com.tjclp.xl.{CalcMode, CalcPr, CellRange, Workbook, Sheet, given}
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.cells.{CellError, CellValue}
import com.tjclp.xl.cli.commands.WriteCommands
import com.tjclp.xl.cli.contract.{CliException, CliHarness, ErrorCode, Warning, WarningCode}
import com.tjclp.xl.formula.FormulaParser
import com.tjclp.xl.formula.eval.WorkbookAudit
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.writer.WriterConfig
import com.tjclp.xl.sheets.dataTableSyntax.*

/**
 * GH-352: batch must end with one global recalculation so batch putf carries cached values (`<v>`)
 * exactly like single-op putf, formula errors surface in the summary without aborting the write,
 * presentation-only batches skip the recalculation, and the standalone `recalc` command freshens
 * any workbook.
 */
@SuppressWarnings(
  Array("org.wartremover.warts.OptionPartial", "org.wartremover.warts.IterableOps")
)
class BatchRecalcSpec extends FunSuite:

  given unsafe.IORuntime = unsafe.IORuntime.global

  val config: WriterConfig = WriterConfig.default

  private def tempXlsx(): Path = Files.createTempFile("recalc-test", ".xlsx")

  private def writeOps(json: String): Path =
    val path = Files.createTempFile("batch-ops", ".json")
    Files.write(path, json.getBytes(StandardCharsets.UTF_8))
    path

  private def readBack(path: Path): Workbook =
    ExcelIO.instance[IO].read(path).unsafeRunSync()

  /** Raw bytes of a zip entry (e.g. `xl/worksheets/sheet2.xml`) inside an xlsx package. */
  private def zipEntryBytes(path: Path, entryName: String): Array[Byte] =
    val zip = new java.util.zip.ZipFile(path.toFile)
    try
      Option(zip.getEntry(entryName)) match
        case Some(entry) => zip.getInputStream(entry).readAllBytes()
        case None => fail(s"missing $entryName in $path")
    finally zip.close()

  /**
   * Marker comment that the writer never emits: it survives ONLY when the surgical writer copies
   * the worksheet part verbatim, so its presence distinguishes byte-for-byte preservation from a
   * (possibly byte-identical) regeneration.
   */
  private val preservationMarker = "<!--BatchRecalcSpec preservation marker-->"

  /** Rewrite one zip entry in place, leaving every other entry untouched. */
  private def rewriteZipEntry(path: Path, entryName: String)(
    transform: Array[Byte] => Array[Byte]
  ): Unit =
    import java.util.zip.{ZipEntry, ZipFile, ZipOutputStream}
    import scala.jdk.CollectionConverters.*
    val tmp = Files.createTempFile("zip-edit", ".xlsx")
    val zip = new ZipFile(path.toFile)
    try
      val out = new ZipOutputStream(Files.newOutputStream(tmp))
      try
        zip.entries().asScala.foreach { entry =>
          val bytes = zip.getInputStream(entry).readAllBytes()
          out.putNextEntry(new ZipEntry(entry.getName))
          out.write(if entry.getName == entryName then transform(bytes) else bytes)
          out.closeEntry()
        }
      finally out.close()
    finally zip.close()
    Files.move(tmp, path, java.nio.file.StandardCopyOption.REPLACE_EXISTING)

  /** Inject the preservation marker just before `</worksheet>` in a worksheet part. */
  private def injectPreservationMarker(path: Path, entryName: String): Unit =
    rewriteZipEntry(path, entryName) { bytes =>
      val xml = new String(bytes, StandardCharsets.UTF_8)
      assert(xml.contains("</worksheet>"), s"unexpected worksheet XML in $entryName")
      xml
        .replace("</worksheet>", s"$preservationMarker</worksheet>")
        .getBytes(StandardCharsets.UTF_8)
    }

  /** Cached value of the formula cell at (col0, row0) on the first sheet, failing otherwise. */
  private def cachedFormulaValue(wb: Workbook, col0: Int, row0: Int): Option[CellValue] =
    wb.sheets.head.cells.get(ARef.from0(col0, row0)).map(_.value) match
      case Some(CellValue.Formula(_, cached, _)) => cached
      case other => fail(s"Expected Formula cell, got $other")

  private def assertCachedNumber(cached: Option[CellValue], expected: Double): Unit =
    cached match
      case Some(CellValue.Number(n)) => assertEquals(n.toDouble, expected)
      case other => fail(s"Expected cached Number($expected), got $other")

  test("GH-344: recalc summary counts error VALUES and the error cell round-trips the file") {
    val wb = Workbook(
      Sheet("Data")
        .put(ARef.from0(0, 0), CellValue.Number(BigDecimal(5)))
        .put(ARef.from0(2, 0), CellValue.Formula("1/0", None))
    )
    val out = tempXlsx()
    val result = WriteCommands.recalc(wb, out, config).unsafeRunSync()

    // Error values are data conditions: the run is clean, the summary reports the count
    assert(
      result.contains(
        "Recalculated 1 formula (1 error value: Data!C1 #DIV/0! — Division by zero: 1 / 0)"
      ),
      s"summary was: $result"
    )

    // The cached #DIV/0! survives the write/read round-trip (t="e" cell)
    cachedFormulaValue(readBack(out), 2, 0) match
      case Some(CellValue.Error(err)) => assertEquals(err.toExcel, "#DIV/0!")
      case other => fail(s"expected cached #DIV/0!, got $other")
    Files.deleteIfExists(out)
  }

  test("GH-344: recalc summary reports host failures and error values side by side") {
    val wb = Workbook(
      Sheet("Data")
        .put(ARef.from0(0, 0), CellValue.Formula("NOSUCHFN(1)", None))
        .put(ARef.from0(1, 0), CellValue.Formula("1/0", None))
    )
    val out = tempXlsx()
    val result = WriteCommands.recalc(wb, out, config).unsafeRunSync()
    assert(result.contains("(1 error value: Data!B1 #DIV/0!"), s"summary was: $result")
    assert(result.contains("1 error ("), s"summary was: $result")
    Files.deleteIfExists(out)
  }

  test("batch put+putf caches the formula value (GH-352 repro)") {
    val wb = Workbook(Sheet("Data"))
    val ops = writeOps("""[
      {"op":"put","ref":"A1","value":5},
      {"op":"putf","ref":"C1","value":"=A1*2"}
    ]""")
    val out = tempXlsx()

    val result = WriteCommands
      .batch(wb, Some(wb.sheets.head), ops.toString, out, config)
      .unsafeRunSync()

    assert(result.contains("Applied 2 operations"))
    assert(result.contains("Recalculated 1 formula"))

    assertCachedNumber(cachedFormulaValue(readBack(out), 2, 0), 10.0)
    Files.deleteIfExists(out)
    Files.deleteIfExists(ops)
  }

  test("GH-665: a `&` label over a scaled number caches Excel's General text, not the scale") {
    // A batch-JSON `1070` lands as <v>1070.0</v>; the label must cache "Total 1070" (Excel), not
    // "Total 1070.0" (BigDecimal.toString) — cache readers and `view` never recompute it.
    val wb = Workbook(Sheet("Data").put(ref"B1", CellValue.Number(BigDecimal("1070.0"))))
    val out = tempXlsx()
    WriteCommands
      .putFormula(wb, wb.sheets.headOption, "C1", List("=\"Total \"&B1"), out, config)
      .unsafeRunSync()

    assertEquals(cachedFormulaValue(readBack(out), 2, 0), Some(CellValue.Text("Total 1070")))
    val sheetXml =
      new String(zipEntryBytes(out, "xl/worksheets/sheet1.xml"), StandardCharsets.UTF_8)
    assert(sheetXml.contains("<v>Total 1070</v>"), s"cached text in the part: $sheetXml")
    // B1 itself still stores <v>1070.0</v> (the value writer keeps every digit); only the label's
    // cached TEXT must not carry the scale
    assert(!sheetXml.contains("Total 1070.0"), s"the scale leaked into the cached text: $sheetXml")

    val view = CliHarness.run("-f", out.toString, "view", "C1", "--eval").unsafeRunSync()
    assertEquals(view.exit, 0, view.stderr)
    assert(view.stdout.contains("Total 1070"), s"view --eval: ${view.stdout}")
    assert(!view.stdout.contains("1070.0"), s"view --eval shows the scale: ${view.stdout}")
    Files.deleteIfExists(out)
  }

  test("batch putf and single-op putf converge on the same cached value") {
    val wb = Workbook(Sheet("Data").put(ARef.from0(0, 0), CellValue.Number(BigDecimal(5))))

    val singleOut = tempXlsx()
    WriteCommands
      .putFormula(wb, Some(wb.sheets.head), "C1", List("=A1*2"), singleOut, config)
      .unsafeRunSync()

    val batchOut = tempXlsx()
    val ops = writeOps("""[{"op":"putf","ref":"C1","value":"=A1*2"}]""")
    WriteCommands
      .batch(wb, Some(wb.sheets.head), ops.toString, batchOut, config)
      .unsafeRunSync()

    val singleCached = cachedFormulaValue(readBack(singleOut), 2, 0)
    val batchCached = cachedFormulaValue(readBack(batchOut), 2, 0)
    assertCachedNumber(singleCached, 10.0)
    assertEquals(batchCached, singleCached)
    Files.deleteIfExists(singleOut)
    Files.deleteIfExists(batchOut)
    Files.deleteIfExists(ops)
  }

  test("GH-499: putf writes every uncached cash flow into its NPV result") {
    val sheet = Sheet("Data")
      .put(ref"A1", CellValue.Formula("100"))
      .put(ref"A2", CellValue.Number(BigDecimal(121)))
    val wb = Workbook(sheet)
    val out = tempXlsx()
    try
      WriteCommands
        .putFormula(wb, Some(sheet), "C1", List("=NPV(0,A1:A2)"), out, config)
        .unsafeRunSync()
      assertCachedNumber(cachedFormulaValue(readBack(out), 2, 0), 221.0)
    finally Files.deleteIfExists(out)
  }

  test("GH-563: recalc persists cache invalidation on a source-backed workbook") {
    val sheet = Sheet("Data")
      .put(ref"A1", CellValue.Formula("UNSUPPORTED(1)", Some(CellValue.Number(6))))
      .put(ref"A2", CellValue.Formula("A1*2", Some(CellValue.Number(12))))
    val source = tempXlsx()
    val out = tempXlsx()
    try
      ExcelIO.instance[IO].write(Workbook(sheet), source).unsafeRunSync()
      val summary = WriteCommands.recalc(readBack(source), out, config).unsafeRunSync()
      val result = readBack(out)
      assertEquals(formulaOn(result, "Data", ref"A1").cachedValue, None)
      assertEquals(formulaOn(result, "Data", ref"A2").cachedValue, None)
      assert(summary.contains("2 errors"), summary)
    finally
      Files.deleteIfExists(source)
      Files.deleteIfExists(out)
  }

  test("GH-507: default structural writes withdraw unknown named caches and dependent caches") {
    val before = blindNameWorkbook("Data!$A$1:$A$3,Data!$A$8:$A$10,", 33)
    val other = before.sheets
      .find(_.name.value == "Other")
      .get
      .put(ref"B3", CellValue.Formula("B2*2", Some(CellValue.Number(66))))
    val wb = before.put(other)
    val out = tempXlsx()
    try
      val summary = WriteCommands
        .deleteRows(
          wb,
          wb.sheets.find(_.name.value == "Data"),
          2,
          1,
          out,
          config
        )
        .unsafeRunSync()
      val result = readBack(out)
      assertEquals(formulaOn(result, "Other", ref"B2").cachedValue, None)
      assertEquals(formulaOn(result, "Other", ref"B3").cachedValue, None)
      assert(summary.contains("2 errors"), summary)
    finally Files.deleteIfExists(out)
  }

  test("batch with a formula error still writes and reports it in the summary") {
    val wb = Workbook(Sheet("Data"))
    val ops = writeOps("""[
      {"op":"put","ref":"A1","value":5},
      {"op":"putf","ref":"B1","value":"=B1+1"},
      {"op":"putf","ref":"C1","value":"=A1*3"}
    ]""")
    val out = tempXlsx()

    val result = WriteCommands
      .batch(wb, Some(wb.sheets.head), ops.toString, out, config)
      .unsafeRunSync()

    // Write proceeded and the error is surfaced (count + ref), not thrown
    assert(result.contains("Saved:"))
    assert(result.contains("1 error"))
    assert(result.contains("B1"))
    assert(result.contains("Circular reference"))

    val imported = readBack(out)
    // The healthy formula still cached; the circular one stays uncached
    assertCachedNumber(cachedFormulaValue(imported, 2, 0), 15.0)
    assertEquals(cachedFormulaValue(imported, 1, 0), None)
    Files.deleteIfExists(out)
    Files.deleteIfExists(ops)
  }

  test("style-only batch does not recalculate (uncached formulas stay uncached)") {
    // Disk round-trip so the no-recalc path is pinned against the SourceContext /
    // ModificationTracker seam, not just the in-memory workbook.
    val srcFile = tempXlsx()
    ExcelIO
      .instance[IO]
      .write(
        Workbook(
          Sheet("Data")
            .put(ARef.from0(0, 0), CellValue.Number(BigDecimal(5)))
            .put(ARef.from0(2, 0), CellValue.Formula("A1*2", None))
        ),
        srcFile
      )
      .unsafeRunSync()
    val wb = readBack(srcFile)
    val ops = writeOps("""[{"op":"style","range":"A1","bold":true}]""")
    val out = tempXlsx()

    val result = WriteCommands
      .batch(wb, Some(wb.sheets.head), ops.toString, out, config)
      .unsafeRunSync()

    assert(!result.contains("Recalculated"))
    assertEquals(cachedFormulaValue(readBack(out), 2, 0), None)
    Files.deleteIfExists(srcFile)
    Files.deleteIfExists(out)
    Files.deleteIfExists(ops)
  }

  test("styles-only clear does not recalculate (values untouched, presentation-only path)") {
    // BatchParser.applyClear only clears contents when `all || (!styles && !comments)`;
    // a styles-only clear must classify as non-mutating and skip the recalculation.
    val wb = Workbook(
      Sheet("Data")
        .put(ARef.from0(0, 0), CellValue.Number(BigDecimal(5)))
        .put(ARef.from0(2, 0), CellValue.Formula("A1*2", None))
    )
    val ops = writeOps("""[{"op":"clear","range":"A1","styles":true}]""")
    val out = tempXlsx()

    val result = WriteCommands
      .batch(wb, Some(wb.sheets.head), ops.toString, out, config)
      .unsafeRunSync()

    assert(!result.contains("Recalculated"))
    val imported = readBack(out)
    // The cleared-styles cell keeps its value; the formula stays uncached
    assertEquals(
      imported.sheets.head.cells.get(ARef.from0(0, 0)).map(_.value),
      Some(CellValue.Number(BigDecimal(5)))
    )
    assertEquals(cachedFormulaValue(imported, 2, 0), None)
    Files.deleteIfExists(out)
    Files.deleteIfExists(ops)
  }

  test("contents clear still recalculates (default clear mutates cell values)") {
    val wb = Workbook(
      Sheet("Data")
        .put(ARef.from0(0, 0), CellValue.Number(BigDecimal(5)))
        .put(ARef.from0(2, 0), CellValue.Formula("A1*2", None))
    )
    val ops = writeOps("""[{"op":"clear","range":"A1"}]""")
    val out = tempXlsx()

    val result = WriteCommands
      .batch(wb, Some(wb.sheets.head), ops.toString, out, config)
      .unsafeRunSync()

    assert(result.contains("Recalculated"))
    Files.deleteIfExists(out)
    Files.deleteIfExists(ops)
  }

  test("mutating batch preserves untouched formula-bearing sheets byte-for-byte") {
    // Regression pin for the GH-352 over-marking hazard: a batch edit on Inputs recalculates
    // the whole workbook, but Report's formula recomputes to the value it already cached, so
    // Report must NOT be marked modified — the surgical writer then preserves its worksheet
    // XML verbatim (which is also what keeps unparsed parts like pivot tables alive).
    val srcFile = tempXlsx()
    ExcelIO
      .instance[IO]
      .write(
        Workbook(
          Sheet("Inputs").put(ARef.from0(0, 0), CellValue.Number(BigDecimal(5))),
          Sheet("Report")
            .put(ARef.from0(0, 0), CellValue.Number(BigDecimal(3)))
            .put(
              ARef.from0(1, 0),
              CellValue.Formula("A1*2", Some(CellValue.Number(BigDecimal(6))))
            )
        ),
        srcFile
      )
      .unsafeRunSync()
    // Stand-in for content our writer can't regenerate (pivot tables, slicers, ...): it
    // survives only if Report is never marked modified and rides the verbatim copy path.
    injectPreservationMarker(srcFile, "xl/worksheets/sheet2.xml")
    val wb = readBack(srcFile)

    // Edit Inputs!A1; no Report formula depends on it, so Report's caches are already correct
    val ops = writeOps("""[{"op":"put","ref":"Inputs!A1","value":7}]""")
    val out = tempXlsx()
    val result = WriteCommands
      .batch(wb, wb.sheets.headOption, ops.toString, out, config)
      .unsafeRunSync()
    assert(result.contains("Recalculated"))

    // Report (sheet2.xml) rides byte-for-byte preservation; the Inputs edit still lands
    assertEquals(
      zipEntryBytes(out, "xl/worksheets/sheet2.xml").toSeq,
      zipEntryBytes(srcFile, "xl/worksheets/sheet2.xml").toSeq
    )
    assert(
      new String(zipEntryBytes(out, "xl/worksheets/sheet2.xml"), StandardCharsets.UTF_8)
        .contains(preservationMarker),
      "Report worksheet was regenerated: preservation marker lost"
    )
    val imported = readBack(out)
    assertEquals(
      imported.sheets.head.cells.get(ARef.from0(0, 0)).map(_.value),
      Some(CellValue.Number(BigDecimal(7)))
    )
    val report = imported.sheets.find(_.name.value == "Report").getOrElse(fail("no Report"))
    report.cells.get(ARef.from0(1, 0)).map(_.value) match
      case Some(CellValue.Formula(_, Some(CellValue.Number(n)), _)) => assertEquals(n.toDouble, 6.0)
      case other => fail(s"Expected cached Report formula, got $other")
    Files.deleteIfExists(srcFile)
    Files.deleteIfExists(out)
    Files.deleteIfExists(ops)
  }

  test("recalc command caches a previously-uncached workbook (disk round-trip)") {
    // Round-trip through disk: workbooks read from a file carry a SourceContext whose
    // ModificationTracker gates the surgical writer — recalculated caches must survive it
    // (GH-352: recalculateImpl now reinstalls changed sheets via Workbook.put).
    val staleFile = tempXlsx()
    ExcelIO
      .instance[IO]
      .write(
        Workbook(
          Sheet("Data")
            .put(ARef.from0(0, 0), CellValue.Number(BigDecimal(5)))
            .put(ARef.from0(2, 0), CellValue.Formula("A1*2", None))
        ),
        staleFile
      )
      .unsafeRunSync()
    val wb = readBack(staleFile)
    assertEquals(cachedFormulaValue(wb, 2, 0), None) // starts uncached on disk

    val out = tempXlsx()
    val result = WriteCommands.recalc(wb, out, config).unsafeRunSync()

    assert(result.contains("Recalculated 1 formula"))
    assertCachedNumber(cachedFormulaValue(readBack(out), 2, 0), 10.0)
    Files.deleteIfExists(staleFile)
    Files.deleteIfExists(out)
  }

  test("recalc on an already-fresh workbook preserves worksheet XML byte-for-byte") {
    // Every recomputed value equals its existing cache, so no sheet may be marked modified
    // and the surgical writer must copy the worksheet part verbatim.
    val srcFile = tempXlsx()
    ExcelIO
      .instance[IO]
      .write(
        Workbook(
          Sheet("Data")
            .put(ARef.from0(0, 0), CellValue.Number(BigDecimal(5)))
            .put(
              ARef.from0(2, 0),
              CellValue.Formula("A1*2", Some(CellValue.Number(BigDecimal(10))))
            )
        ),
        srcFile
      )
      .unsafeRunSync()
    injectPreservationMarker(srcFile, "xl/worksheets/sheet1.xml")
    val wb = readBack(srcFile)

    val out = tempXlsx()
    val result = WriteCommands.recalc(wb, out, config).unsafeRunSync()

    assert(result.contains("Recalculated 1 formula"))
    assertEquals(
      zipEntryBytes(out, "xl/worksheets/sheet1.xml").toSeq,
      zipEntryBytes(srcFile, "xl/worksheets/sheet1.xml").toSeq
    )
    assert(
      new String(zipEntryBytes(out, "xl/worksheets/sheet1.xml"), StandardCharsets.UTF_8)
        .contains(preservationMarker),
      "worksheet was regenerated despite fresh caches: preservation marker lost"
    )
    Files.deleteIfExists(srcFile)
    Files.deleteIfExists(out)
  }

  test("batch refreshes cross-sheet dependent caches read from disk") {
    // A batch edit on Data must refresh the cached value of an Other!A1 formula that
    // depends on it — including through the surgical writer's preservation logic.
    val srcFile = tempXlsx()
    ExcelIO
      .instance[IO]
      .write(
        Workbook(
          Sheet("Data").put(ARef.from0(0, 0), CellValue.Number(BigDecimal(5))),
          Sheet("Other").put(ARef.from0(0, 0), CellValue.Formula("Data!A1*10", None))
        ),
        srcFile
      )
      .unsafeRunSync()
    val wb = readBack(srcFile)

    val ops = writeOps("""[{"op":"put","ref":"Data!A1","value":7}]""")
    val out = tempXlsx()
    WriteCommands.batch(wb, wb.sheets.headOption, ops.toString, out, config).unsafeRunSync()

    val imported = readBack(out)
    val otherSheet = imported.sheets.find(_.name.value == "Other").getOrElse(fail("no Other"))
    otherSheet.cells.get(ARef.from0(0, 0)).map(_.value) match
      case Some(CellValue.Formula(_, Some(CellValue.Number(n)), _)) =>
        assertEquals(n.toDouble, 70.0)
      case other => fail(s"Expected cached cross-sheet formula, got $other")
    Files.deleteIfExists(srcFile)
    Files.deleteIfExists(out)
    Files.deleteIfExists(ops)
  }

  // ===== GH-442: `recalc --tables` seeds data-table interiors =====

  /**
   * A 2-D what-if table over D5:F6 with NO seeds: corner formula C4 = B1*B2 over base-case inputs
   * B1=5/B2=7, row axis D4:F4 substituting into B1, column axis C5:C6 substituting into B2. Seeded
   * interiors come out as the axis product (D5 = 1*10 ... F6 = 3*20) and the base inputs are left
   * alone; unseeded the record carries no cache and the plain interiors are never materialized.
   */
  private def unseededDataTableWorkbook(): Workbook =
    val interior = CellRange.parse("D5:F6").fold(err => fail(err), identity)
    val authored = Sheet("Data")
      .put(ref"B1" -> 5, ref"B2" -> 7)
      .put(ref"C4", CellValue.Formula("B1*B2"))
      .put(ref"D4" -> 1, ref"E4" -> 2, ref"F4" -> 3)
      .put(ref"C5" -> 10, ref"C6" -> 20)
      .dataTable(interior, ref"B1", ref"B2")
      .fold(err => fail(s"authoring failed: ${err.message}"), identity)
    Workbook(authored)

  /** Interior value as an Int, reading a record cell through its cache. */
  private def interiorInt(wb: Workbook, a1: ARef): Option[Int] =
    wb.sheets.head.cells.get(a1).map(_.value).flatMap {
      case CellValue.Number(n) => Some(n.toInt)
      case CellValue.Formula(_, Some(CellValue.Number(n)), _) => Some(n.toInt)
      case _ => None
    }

  test("GH-442: recalc --tables refreshes every data-table interior cache") {
    val out = tempXlsx()
    val summary =
      WriteCommands.recalc(unseededDataTableWorkbook(), out, config, false, true).unsafeRunSync()
    val seeded = readBack(out)
    assertEquals(
      interiorInt(seeded, ref"D5"),
      Some(10)
    ) // record cell keeps its kind, gains a cache
    assertEquals(interiorInt(seeded, ref"E5"), Some(20))
    assertEquals(interiorInt(seeded, ref"F5"), Some(30))
    assertEquals(interiorInt(seeded, ref"D6"), Some(20))
    assertEquals(interiorInt(seeded, ref"E6"), Some(40))
    assertEquals(interiorInt(seeded, ref"F6"), Some(60))
    // The what-if substitution is scoped to the seed: the base-case inputs survive untouched.
    assertEquals(interiorInt(seeded, ref"B1"), Some(5))
    assertEquals(interiorInt(seeded, ref"C4"), Some(35))
    assert(
      summary.contains("Data table cache evaluation completed"),
      s"summary must report the seeding: $summary"
    )
    Files.deleteIfExists(out)
  }

  test("GH-442: default recalc leaves data-table caches pinned (GH-353/GH-430 semantics)") {
    val out = tempXlsx()
    val summary = WriteCommands.recalc(unseededDataTableWorkbook(), out, config).unsafeRunSync()
    val pinned = readBack(out)
    // The record's cache stays absent and the plain interiors are never materialized.
    assertEquals(interiorInt(pinned, ref"D5"), None)
    assertEquals(interiorInt(pinned, ref"E5"), None)
    assertEquals(interiorInt(pinned, ref"F6"), None)
    // The ordinary corner formula still recalculates on the default path.
    assertEquals(interiorInt(pinned, ref"C4"), Some(35))
    assert(!summary.contains("data table"), s"default recalc must not mention seeding: $summary")
    Files.deleteIfExists(out)
  }

  test("GH-442: recalc --tables parses to Recalc(tables = true); bare recalc stays false") {
    val cmd = com.monovore.decline.Command("xl", "test")(Main.recalcCmd)
    cmd.parse(Seq("recalc", "--tables"), Map.empty) match
      case Right(CliCommand.Recalc(tables, _)) => assert(tables, "--tables must set tables = true")
      case other => fail(s"expected Recalc(true), got $other")
    cmd.parse(Seq("recalc"), Map.empty) match
      case Right(CliCommand.Recalc(tables, _)) =>
        assert(!tables, "bare recalc must keep the pinned-cache default")
      case other => fail(s"expected Recalc(false), got $other")
  }

  test("GH-520: recalc --parallel N parses; bare recalc stays sequential; 0 is refused") {
    val cmd = com.monovore.decline.Command("xl", "test")(Main.recalcCmd)
    cmd.parse(Seq("recalc", "--parallel", "4"), Map.empty) match
      case Right(CliCommand.Recalc(_, parallel)) => assertEquals(parallel, Some(4))
      case other => fail(s"expected Recalc(_, Some(4)), got $other")
    cmd.parse(Seq("recalc"), Map.empty) match
      case Right(CliCommand.Recalc(_, parallel)) =>
        assertEquals(parallel, None)
      case other => fail(s"expected Recalc(_, None), got $other")
    assert(
      cmd.parse(Seq("recalc", "--parallel", "0"), Map.empty).isLeft,
      "--parallel 0 must be refused by validation"
    )
  }

  test("GH-520: recalc --parallel evaluates a wide wave and writes its caches") {
    val sheet = (1 to 32).foldLeft(Sheet("Data").put(ref"A1" -> 10)) { (s, col0) =>
      s.put(ARef.from0(col0, 0), CellValue.Formula("=A1+1"))
    }
    val out = tempXlsx()

    val summary = WriteCommands
      .recalc(Workbook(sheet), out, config, parallel = Some(4))
      .unsafeRunSync()

    assert(summary.contains("Recalculated 32 formulas"), s"summary was: $summary")
    assertCachedNumber(cachedFormulaValue(readBack(out), 1, 0), 11.0)
    Files.deleteIfExists(out)
  }

  test("GH-520: an iterative book reports the --parallel sequential fallback in-band") {
    val wb = Workbook(
      Sheet("Data")
        .put(ref"A1" -> 10)
        .put(ref"B1", CellValue.Formula("=A1+1"))
    ).withCalcPr(
      com.tjclp.xl.workbooks.CalcPr(
        iterativeCalculation = true,
        maxIterations = Some(10),
        maxChange = Some(BigDecimal("0.001"))
      )
    )
    val out = tempXlsx()

    val summary = WriteCommands.recalc(wb, out, config, parallel = Some(4)).unsafeRunSync()

    assert(summary.contains("NOTE: --parallel ignored"), s"summary was: $summary")
    assertCachedNumber(cachedFormulaValue(readBack(out), 1, 0), 11.0)
    Files.deleteIfExists(out)
  }

  // ===== GH-453/GH-454: recalc honors the file's declared calcPr; --tables on circular books =====

  /**
   * Canonical circular fixture (GH-453): C1=100, B1=C1+B2, B2=$A$1*(C1+B1)/2 over rate input A1,
   * corner F9=IFERROR(B1/2,0), 1-var column table F10:F12 with left axis E10:E12 =
   * 0.002/0.004/0.006. Analytic per-axis interiors 50.1001/50.2004/50.3009 (strictly increasing);
   * flat interiors are the GH-453 bug.
   */
  private def circularTableWorkbook(calcPr: Option[com.tjclp.xl.workbooks.CalcPr]): Workbook =
    val kind: com.tjclp.xl.cells.FormulaKind.DataTable = com.tjclp.xl.cells.FormulaKind.DataTable(
      ref = CellRange.parse("F10:F12").fold(err => fail(err), identity),
      dt2D = false,
      dtr = false,
      r1 = Some(ref"A1"),
      r2 = None
    )
    val sheet = Sheet("Data")
      .put(ref"A1" -> 0, ref"C1" -> 100)
      .put(ref"B1", CellValue.Formula("C1+B2"))
      .put(ref"B2", CellValue.Formula("$A$1*(C1+B1)/2"))
      .put(ref"F9", CellValue.Formula("IFERROR(B1/2,0)"))
      .put(ref"E10" -> 0.002, ref"E11" -> 0.004, ref"E12" -> 0.006)
      .put(ref"F10", CellValue.dataTable(kind, None))
    calcPr.fold(Workbook(sheet))(cp => Workbook(sheet).withCalcPr(cp))

  private val iterateTight = com.tjclp.xl.workbooks.CalcPr(
    iterativeCalculation = true,
    Some(200),
    Some(BigDecimal("0.0000001"))
  )

  /** Interior value as BigDecimal, reading plain values or record caches. */
  private def interiorDec(wb: Workbook, a1: ARef): Option[BigDecimal] =
    wb.sheets.head.cells.get(a1).map(_.value).flatMap {
      case CellValue.Number(n) => Some(n)
      case CellValue.Formula(_, Some(CellValue.Number(n)), _) => Some(n)
      case _ => None
    }

  test("GH-453: recalc --tables on an iterate-declared circular book seeds varied interiors") {
    val out = tempXlsx()
    val summary = WriteCommands
      .recalc(circularTableWorkbook(Some(iterateTight)), out, config, false, true)
      .unsafeRunSync()
    // GH-454 verification instrument: the declared settings were honored and converged.
    assert(summary.contains("converged in"), s"summary: $summary")
    assert(!summary.contains("Circular reference"), s"summary: $summary")
    assert(!summary.contains("WARNING"), s"summary: $summary")
    val seeded = readBack(out)
    val values =
      Vector(ref"F10", ref"F11", ref"F12").map(r =>
        interiorDec(seeded, r).getOrElse(fail(s"${r.toA1} must seed"))
      )
    assertEquals(
      values.distinct.size,
      3,
      s"interiors must vary per axis — flat interiors are the GH-453 bug: $values"
    )
    values.zip(Vector(50.1001001, 50.2004008, 50.3009027)).foreach { (v, expected) =>
      assert((v.toDouble - expected).abs < 1e-4, s"interior $v, expected ~$expected")
    }
    Files.deleteIfExists(out)
  }

  test("GH-453: recalc without iterate declared keeps the circular-error posture") {
    val out = tempXlsx()
    val summary =
      WriteCommands.recalc(circularTableWorkbook(None), out, config).unsafeRunSync()
    assert(summary.contains("Circular reference"), s"summary: $summary")
    assert(!summary.contains("converged in"), s"summary: $summary")
    Files.deleteIfExists(out)
  }

  test("GH-453: recalc --tables without iterate warns and leaves the circular table unseeded") {
    val out = tempXlsx()
    val summary = WriteCommands
      .recalc(circularTableWorkbook(None), out, config, false, true)
      .unsafeRunSync()
    assert(summary.contains("depends on a circular reference"), s"summary: $summary")
    assert(summary.contains("left unseeded"), s"summary: $summary")
    assert(summary.contains("Saved:"), s"exit must stay clean: $summary")
    val written = readBack(out)
    assertEquals(interiorDec(written, ref"F10"), None, "record cache must stay absent")
    assertEquals(interiorDec(written, ref"F11"), None)
    assertEquals(interiorDec(written, ref"F12"), None)
    Files.deleteIfExists(out)
  }

  test("GH-453: recalc --tables renders the Skipped warning for unseedable interiors") {
    // The axis value feeding F10 references a missing sheet: the seeder leaves that interior
    // unseeded and reports one Skipped — the summary must surface it instead of reading clean.
    val base = circularTableWorkbook(Some(iterateTight))
    val broken = base.sheets.headOption.getOrElse(fail("missing sheet"))
    val wb = base.put(broken.put(ref"E10", CellValue.Formula("Missing!A1")))
    val out = tempXlsx()
    val summary = WriteCommands.recalc(wb, out, config, false, true).unsafeRunSync()
    assert(summary.contains("1 interior cell(s) left unseeded"), s"summary: $summary")
    assert(summary.contains("Saved:"), s"exit must stay clean: $summary")
    Files.deleteIfExists(out)
  }

  test("GH-498/GH-506: strict table recalculation reports skipped dynamic and failed sources") {
    val kind: com.tjclp.xl.cells.FormulaKind.DataTable = com.tjclp.xl.cells.FormulaKind.DataTable(
      ref = ref"D5:D7",
      dt2D = false,
      dtr = false,
      r1 = Some(ref"A1"),
      r2 = None
    )
    // a reference to a sheet the book lacks is the host-failure fixture (GH-564: AND(range) folds
    // like Excel, and a plain cell reads NOT(B1:B1) as NOT(B1), as Excel does)
    List("INDIRECT(\"B1\")+1", "NOT(B1)+Missing!A1").foreach { expression =>
      val sheet = Sheet("Data")
        .put(ref"A1" -> 0)
        .put(ref"B1", CellValue.Formula("A1*10", Some(CellValue.Number(0))))
        .put(ref"D4", CellValue.Formula(expression))
        .put(ref"C5" -> 1, ref"C6" -> 2, ref"C7" -> 3)
        .put(ref"D5", CellValue.dataTable(kind, None))
      val out = tempXlsx()
      try
        val outcome = WriteCommands
          .recalc(
            Workbook(sheet),
            out,
            config,
            seedTables = true,
            policy = strictPolicy
          )
          .attempt
          .unsafeRunSync()
        val summary = outcome match
          case Left(error: StrictFailure) => error.summary
          case other => fail(s"Expected strict failure, got $other")
        assert(summary.contains("3 interior cell(s) left unseeded"), summary)
        assert(summary.contains("seeding warning"), summary)
        assert(summary.contains("Data table cache evaluation completed"), summary)
        assertEquals(formulaOn(readBack(out), "Data", ref"D5").cachedValue, None)
      finally Files.deleteIfExists(out)
    }
  }

  test("GH-493: an unresolvable cone reports the CONE, never 'interior cell(s) left unseeded'") {
    // The base calculation succeeds; only the substituted axis reaches the missing sheet.
    // The seeder retains that base cache and reports the unresolved cone for the seeded grid.
    val kind: com.tjclp.xl.cells.FormulaKind.DataTable = com.tjclp.xl.cells.FormulaKind.DataTable(
      ref = CellRange.parse("D5:D7").fold(err => fail(err), identity),
      dt2D = false,
      dtr = false,
      r1 = Some(ref"A1"),
      r2 = None
    )
    val sheet = Sheet("Data")
      .put(ref"A1" -> 0)
      .put(
        ref"B1",
        CellValue.Formula("IF(A1=0,10,A1*10+Missing!A1)", Some(CellValue.Number(BigDecimal(10))))
      )
      .put(ref"D4", CellValue.Formula("B1+1"))
      .put(ref"C5" -> 1, ref"C6" -> 2, ref"C7" -> 3)
      .put(ref"D5", CellValue.dataTable(kind, None))
    val out = tempXlsx()
    val summary =
      WriteCommands.recalc(Workbook(sheet), out, config, false, true).unsafeRunSync()
    assert(
      summary.contains("precedent cell(s) in the what-if cone could not be re-derived"),
      s"summary: $summary"
    )
    assert(
      !summary.contains("left unseeded"),
      s"the interiors WERE seeded — the warning must not claim otherwise: $summary"
    )
    assert(summary.contains("Data!B1"), s"the warning must name the cone cell: $summary")
    val written = readBack(out)
    Vector(ref"D5", ref"D6", ref"D7").foreach { r =>
      assertEquals(interiorDec(written, r), Some(BigDecimal(11)), s"${r.toA1} was seeded: $summary")
    }
    Files.deleteIfExists(out)
  }

  test("GH-454: exhausted iterative declaration renders the non-convergence WARNING") {
    // GH-482: a self-referencing oscillator exhausts under any sweep (a two-cell `1-B2`/`1-B1`
    // pair now converges to (1, 0) under the default Gauss–Seidel sweep, as it does in Excel).
    val wb = Workbook(
      Sheet("Data")
        .put(ref"B1", CellValue.Formula("1-B1"))
        .put(ref"B2", CellValue.Formula("B1*2"))
    ).withCalcPr(com.tjclp.xl.workbooks.CalcPr(iterativeCalculation = true, Some(5), None))
    val out = tempXlsx()
    val summary = WriteCommands.recalc(wb, out, config).unsafeRunSync()
    assert(
      summary.contains(
        "WARNING: iterative calculation exhausted 5 round(s) without converging"
      ),
      s"summary: $summary"
    )
    Files.deleteIfExists(out)
  }

  test("GH-537: a stalled iterative component renders the stall, not exhaustion") {
    // B1 fails every round (a missing sheet is a host failure); round 2 replays round 1 exactly,
    // so the fixpoint stops at stationarity instead of burning the declared 400 rounds — and the
    // CLI summary (RecalcResult.summary verbatim) must say so.
    val wb = Workbook(
      Sheet("Data")
        .put(ref"A1", CellValue.Formula("B1*0.5+10"))
        .put(ref"B1", CellValue.Formula("A1*0.5+Nowhere!A1"))
    ).withCalcPr(com.tjclp.xl.workbooks.CalcPr(iterativeCalculation = true, Some(400), None))
    val out = tempXlsx()
    val summary = WriteCommands.recalc(wb, out, config).unsafeRunSync()
    assert(
      summary.contains(
        "WARNING: iterative calculation stalled after 2 round(s): a cyclic member fails every round"
      ),
      s"summary: $summary"
    )
    assert(!summary.contains("exhausted"), s"summary: $summary")
    Files.deleteIfExists(out)
  }

  test("recalc command reports formula errors without failing (exit stays clean)") {
    val wb = Workbook(
      Sheet("Data")
        .put(ARef.from0(0, 0), CellValue.Formula("A1+1", None)) // self-circular
        .put(ARef.from0(2, 0), CellValue.Formula("41+1", None))
    )
    val out = tempXlsx()

    // Must not raise: formula errors are data conditions, not tool failures
    val result = WriteCommands.recalc(wb, out, config).unsafeRunSync()

    assert(result.contains("1 error"))
    assert(result.contains("Circular reference"))
    assert(result.contains("Saved:"))

    val imported = readBack(out)
    assertCachedNumber(cachedFormulaValue(imported, 2, 0), 42.0)
    assertEquals(cachedFormulaValue(imported, 0, 0), None)
    Files.deleteIfExists(out)
  }

  // ===== GH-468: a write must not stomp caches outside its dirty dependency cone =====

  /**
   * Stand-in for the GH-468 field repro: caches authored out-of-band (an external engine, a
   * LibreOffice arbiter) that xl's own evaluator disagrees with. C1 caches 999 for `=A1*2` and F1
   * caches 888 for `=D1*2`; any whole-book recalculation rewrites both to 10/14 — the re-poisoning
   * signature. Two independent chains so a dirty-cone scope is observable: an edit to A1 may
   * refresh C1 and must still leave F1 alone.
   */
  private def splicedCacheWorkbook(): Workbook =
    Workbook(
      Sheet("Data")
        .put(ref"A1" -> 5, ref"D1" -> 7)
        .put(ref"C1", CellValue.Formula("A1*2", Some(CellValue.Number(BigDecimal(999)))))
        .put(ref"F1", CellValue.Formula("D1*2", Some(CellValue.Number(BigDecimal(888)))))
    )

  private def assertCached(wb: Workbook, at: ARef, expected: Double): Unit =
    wb.sheets.head.cells.get(at).map(_.value) match
      case Some(CellValue.Formula(_, Some(CellValue.Number(n)), _)) =>
        assertEquals(n.toDouble, expected, s"${at.toA1} cache")
      case other => fail(s"expected cached number at ${at.toA1}, got $other")

  private def assertCachedOn(wb: Workbook, sheet: String, at: ARef, expected: Double): Unit =
    wb.sheets.find(_.name.value == sheet).flatMap(_.cells.get(at)).map(_.value) match
      case Some(CellValue.Formula(_, Some(CellValue.Number(n)), _)) =>
        assertEquals(n.toDouble, expected, s"$sheet!${at.toA1} cache")
      case other => fail(s"expected cached number at $sheet!${at.toA1}, got $other")

  test("GH-468: an unrelated batch put leaves externally-authored caches untouched") {
    val wb = splicedCacheWorkbook()
    val ops = writeOps("""[{"op":"put","ref":"Z99","value":1}]""")
    val out = tempXlsx()

    WriteCommands.batch(wb, wb.sheets.headOption, ops.toString, out, config).unsafeRunSync()

    val written = readBack(out)
    assertCached(written, ref"C1", 999.0) // NOT the evaluator's 10
    assertCached(written, ref"F1", 888.0) // NOT the evaluator's 14
    assertEquals(
      written.sheets.head.cells.get(ref"Z99").map(_.value),
      Some(CellValue.Number(BigDecimal(1))),
      "the edit itself must still land"
    )
    Files.deleteIfExists(out)
    Files.deleteIfExists(ops)
  }

  test("GH-468: a batch edit refreshes its dirty cone and nothing else") {
    val wb = splicedCacheWorkbook()
    val ops = writeOps("""[{"op":"put","ref":"A1","value":6}]""")
    val out = tempXlsx()

    val summary =
      WriteCommands.batch(wb, wb.sheets.headOption, ops.toString, out, config).unsafeRunSync()

    val written = readBack(out)
    assertCached(written, ref"C1", 12.0) // A1's dependent: inside the cone, refreshed
    assertCached(written, ref"F1", 888.0) // untouched chain: outside the cone, preserved
    assert(summary.contains("Recalculated 1 formula"), s"summary: $summary")
    Files.deleteIfExists(out)
    Files.deleteIfExists(ops)
  }

  test("GH-468: insert-rows keeps the caches of a sheet that does not reference the edited one") {
    // Narrow claim, deliberately: `Other` is SELF-CONTAINED (Other!B1 = Other!A1*2), the only
    // shape whose caches survive a structural edit today. StructuralEditor drops the cache of
    // every formula that transitively READS the edited sheet (GH-455's `stale` predicate),
    // cross-sheet readers included — pinned by the next test, tracked as GH-503. What GH-468
    // fixes here is the trailing global recalculate(), which rewrote even THIS 888 cache to 14.
    val wb = Workbook(
      Sheet("Data")
        .put(ref"D10" -> 7)
        .put(ref"F10", CellValue.Formula("D10*2", None)),
      Sheet("Other")
        .put(ref"A1" -> 7)
        .put(ref"B1", CellValue.Formula("A1*2", Some(CellValue.Number(BigDecimal(888)))))
    )
    val out = tempXlsx()

    WriteCommands.insertRows(wb, wb.sheets.headOption, 5, 1, out, config).unsafeRunSync()

    val written = readBack(out)
    assertCached(written, ref"F11", 14.0) // shifted by the edit: recalculated
    val other = written.sheets.find(_.name.value == "Other").getOrElse(fail("no Other"))
    other.cells.get(ref"B1").map(_.value) match
      case Some(CellValue.Formula(_, Some(CellValue.Number(n)), _)) =>
        assertEquals(n.toDouble, 888.0, "an untouched sheet's cache must survive a structural edit")
      case other => fail(s"expected a cached formula at Other!B1, got $other")
    Files.deleteIfExists(out)
  }

  /**
   * Data lives in rows 1 and 6 only, and every formula caches an out-of-band 777. A structural edit
   * at row 20 / column AA therefore shifts NOTHING — no cell moves, no formula text is rewritten —
   * so every one of these caches is still the truth about the file afterwards. `Other!B1` reads the
   * edited sheet across the sheet boundary; `Data!C30` is the one cell that genuinely moves under
   * an insert at row 20 while keeping its text byte-identical (its reference is absolute and above
   * the band).
   */
  private def structuralPoisonWorkbook(): Workbook =
    Workbook(
      Sheet("Data")
        .put(ref"A1" -> 5)
        .put(ref"C1", CellValue.Formula("A1*2", Some(CellValue.Number(BigDecimal(777)))))
        .put(ref"S1", CellValue.Formula("SUM(A1:A10)", Some(CellValue.Number(BigDecimal(777)))))
        .put(ref"C30", CellValue.Formula("$A$1*3", Some(CellValue.Number(BigDecimal(777))))),
      Sheet("Other")
        .put(ref"B1", CellValue.Formula("Data!A1*2", Some(CellValue.Number(BigDecimal(777)))))
    )

  test("insert-rows over-invalidates a cross-sheet reader's cache (pins current behavior)") {
    // GH-503: StructuralEditor.rewriteFormulas' `stale` predicate is "transitively reads the
    // edited sheet", not "reads something the edit moved", so an insert at row 20 of a sheet
    // whose data stops at row 6 still drops these caches and the cone re-derives them. The
    // expected values below are WRONG on purpose — flip every one of them back to 777.0 when
    // GH-503 tightens the predicate.
    val wb = structuralPoisonWorkbook()
    val out = tempXlsx()

    WriteCommands.insertRows(wb, wb.sheets.headOption, 20, 1, out, config).unsafeRunSync()

    val written = readBack(out)
    assertCachedOn(written, "Data", ref"C1", 10.0) // GH-503: should be 777.0
    assertCachedOn(written, "Data", ref"S1", 5.0) // GH-503: should be 777.0
    assertCachedOn(written, "Other", ref"B1", 10.0) // GH-503: should be 777.0 (CROSS-SHEET)
    Files.deleteIfExists(out)
  }

  test("GH-503: the DEFAULT path still re-bakes a reader that reaches the edit by NAME") {
    // The seed narrowing is gated on --no-recalc for exactly this shape. `SUM(TotalRange)` never
    // spells "Data" in its text, so it rides `keepNonParticipant` — the branch `staleCaches` feeds
    // on EVERY path. Narrowing unconditionally would let it keep its poisoned cache here, drop out
    // of `changedRefs`, and escape the dirty cone entirely: a verb that promises to recalculate
    // would silently resurface 777. Off the flag the seeds stay the whole edited sheet.
    val wb = Workbook(
      (1 to 10).foldLeft(Sheet("Data")) { (s, i) =>
        s.put(ARef.from0(0, i - 1), CellValue.Number(BigDecimal(i)))
      },
      Sheet("Other").put(
        ref"B1",
        CellValue.Formula("SUM(TotalRange)", Some(CellValue.Number(BigDecimal(777))))
      )
    ).withDefinedName("TotalRange", "Data!$A$1:$A$10")
    val out = tempXlsx()

    WriteCommands.insertRows(wb, wb.sheets.headOption, 20, 1, out, config).unsafeRunSync()

    assertCachedOn(readBack(out), "Other", ref"B1", 55.0)
    Files.deleteIfExists(out)
  }

  // ===== GH-481: batch honors the file's declared calcPr like recalc does =====

  /** C1=100, B1=C1+B2, B2=$A$1*(C1+B1)/2 over rate input A1 — a declared circular book. */
  private def circularRateWorkbook(calcPr: Option[com.tjclp.xl.workbooks.CalcPr]): Workbook =
    val sheet = Sheet("Data")
      .put(ref"A1" -> 0, ref"C1" -> 100)
      .put(ref"B1", CellValue.Formula("C1+B2"))
      .put(ref"B2", CellValue.Formula("$A$1*(C1+B1)/2"))
    calcPr.fold(Workbook(sheet))(cp => Workbook(sheet).withCalcPr(cp))

  test("GH-481: a batch edit to an iterate-declared circular book fixpoints instead of erroring") {
    val wb = circularRateWorkbook(Some(iterateTight))
    val ops = writeOps("""[{"op":"put","ref":"A1","value":0.01}]""")
    val out = tempXlsx()

    val summary =
      WriteCommands.batch(wb, wb.sheets.headOption, ops.toString, out, config).unsafeRunSync()

    assert(summary.contains("converged in"), s"summary: $summary")
    assert(!summary.contains("Circular reference"), s"summary: $summary")
    // B1 = 100 + 0.005*(100 + B1)  =>  B1 = 100.5 / 0.995 = 101.00502...
    readBack(out).sheets.head.cells.get(ref"B1").map(_.value) match
      case Some(CellValue.Formula(_, Some(CellValue.Number(n)), _)) =>
        assert((n.toDouble - 101.005).abs < 1e-3, s"B1 fixpoint was $n")
      case other => fail(s"expected a cached fixpoint at B1, got $other")
    Files.deleteIfExists(out)
    Files.deleteIfExists(ops)
  }

  // ===== GH-468: --no-recalc / --preserve-caches =====

  private val preserveCaches: WritePolicy = WritePolicy(noRecalc = true)
  private val strictPolicy: WritePolicy = WritePolicy(strict = true)

  test("GH-468: batch --no-recalc applies the edit and recalculates nothing") {
    val wb = splicedCacheWorkbook()
    val ops = writeOps("""[{"op":"put","ref":"A1","value":6}]""")
    val out = tempXlsx()

    val summary = WriteCommands
      .batch(wb, wb.sheets.headOption, ops.toString, out, config, false, preserveCaches)
      .unsafeRunSync()

    assert(summary.contains("Recalculation skipped (--no-recalc)"), s"summary: $summary")
    assert(!summary.contains("Recalculated"), s"summary: $summary")
    val written = readBack(out)
    assertCached(written, ref"C1", 999.0) // even the dirty cone is left alone
    assertCached(written, ref"F1", 888.0)
    assertEquals(
      written.sheets.head.cells.get(ref"A1").map(_.value),
      Some(CellValue.Number(BigDecimal(6))),
      "the edit itself must still land"
    )
    Files.deleteIfExists(out)
    Files.deleteIfExists(ops)
  }

  test("GH-468: put --no-recalc leaves the dependent's cache alone") {
    val wb = splicedCacheWorkbook()
    val out = tempXlsx()

    val summary = WriteCommands
      .put(wb, wb.sheets.headOption, "A1", List("6"), out, config, policy = preserveCaches)
      .unsafeRunSync()

    assert(summary.contains("Recalculation skipped (--no-recalc)"), s"summary: $summary")
    assertCached(readBack(out), ref"C1", 999.0)
    Files.deleteIfExists(out)
  }

  test("GH-468: put without the flag still refreshes its dependents (default unchanged)") {
    val wb = splicedCacheWorkbook()
    val out = tempXlsx()

    val summary =
      WriteCommands.put(wb, wb.sheets.headOption, "A1", List("6"), out, config).unsafeRunSync()

    assert(!summary.contains("--no-recalc"), s"summary: $summary")
    assertCached(readBack(out), ref"C1", 12.0)
    Files.deleteIfExists(out)
  }

  /** GH-509: the honesty marker a `--no-recalc` STRUCTURAL write must leave in the file. */
  private def assertFullCalcOnLoad(out: Path, written: Workbook): Unit =
    assertEquals(
      written.metadata.calcPr.flatMap(_.fullCalcOnLoad),
      Some(true),
      s"a --no-recalc structural write must mark the book fullCalcOnLoad: ${written.metadata.calcPr}"
    )
    assert(
      workbookXml(out).contains("fullCalcOnLoad=\"1\""),
      s"workbook.xml must carry fullCalcOnLoad=\"1\": ${workbookXml(out)}"
    )

  private def workbookXml(out: Path): String =
    new String(zipEntryBytes(out, "xl/workbook.xml"), StandardCharsets.UTF_8)

  private val markerLine = "workbook marked for full recalculation on load (fullCalcOnLoad)"

  private def preservedLine(n: Int): String = s"$n cached value(s) preserved"

  /**
   * The withdrawn clause of the structural `--no-recalc` summary: the edit could have changed them.
   */
  private def withdrawnLine(n: Int): String =
    s"$n withdrawn (the edit could have changed them; written without <v>)"

  private val noneWithdrawn = "none withdrawn"

  test("GH-503: --no-recalc keeps the caches an insert below them cannot have changed") {
    // Inserting at row 20 on a sheet whose data stops at row 6 moves nothing C1/S1/Other!B1 read,
    // and rewrites none of their text — their (externally authored, deliberately poisoned) 777s
    // ride through, which is exactly what --no-recalc is for. C30 MOVED to C31: a relocated cell
    // is position-sensitive by construction, so its cache is withdrawn (written without a <v>) and
    // the file is marked fullCalcOnLoad for Excel.
    val wb = structuralPoisonWorkbook()
    val out = tempXlsx()

    val summary = WriteCommands
      .insertRows(wb, wb.sheets.headOption, 20, 1, out, config, false, preserveCaches)
      .unsafeRunSync()

    assert(summary.contains("Recalculation skipped (--no-recalc)"), s"summary: $summary")
    val written = readBack(out)
    val poisoned = Some(CellValue.Number(BigDecimal(777)))
    assertEquals(formulaOn(written, "Data", ref"C1").cachedValue, poisoned)
    assertEquals(formulaOn(written, "Data", ref"S1").cachedValue, poisoned)
    assertEquals(formulaOn(written, "Other", ref"B1").cachedValue, poisoned)
    assertEquals(formulaOn(written, "Data", ref"C31").cachedValue, None, "relocated: withdrawn")
    assert(summary.contains(preservedLine(3)), s"summary: $summary")
    assert(summary.contains(withdrawnLine(1)), s"summary: $summary")
    assert(summary.contains(markerLine), s"summary: $summary")
    assertFullCalcOnLoad(out, written)
    Files.deleteIfExists(out)
  }

  test("GH-503: --no-recalc keeps the same caches across a delete below or beside them") {
    // The delete twins of the insert case. Deleting row 20 relocates C30 (-> C29, cache
    // withdrawn: relocated) and touches nothing else; deleting column AA touches nothing at all.
    val wb = structuralPoisonWorkbook()
    val rowsOut = tempXlsx()
    val colsOut = tempXlsx()
    val poisoned = Some(CellValue.Number(BigDecimal(777)))

    WriteCommands
      .deleteRows(wb, wb.sheets.headOption, 20, 1, rowsOut, config, false, preserveCaches)
      .unsafeRunSync()
    val colsSummary = WriteCommands
      .deleteColumns(wb, wb.sheets.headOption, "AA", 1, colsOut, config, false, preserveCaches)
      .unsafeRunSync()

    val rows = readBack(rowsOut)
    assertEquals(formulaOn(rows, "Data", ref"C1").cachedValue, poisoned)
    assertEquals(formulaOn(rows, "Other", ref"B1").cachedValue, poisoned)
    assertEquals(formulaOn(rows, "Data", ref"C29").cachedValue, None, "C30 relocated: withdrawn")
    assertFullCalcOnLoad(rowsOut, rows)
    val cols = readBack(colsOut)
    assertEquals(formulaOn(cols, "Data", ref"C1").cachedValue, poisoned)
    assertEquals(formulaOn(cols, "Other", ref"B1").cachedValue, poisoned)
    assertEquals(formulaOn(cols, "Data", ref"C30").cachedValue, poisoned)
    assert(colsSummary.contains(preservedLine(4)), s"summary: $colsSummary")
    assert(colsSummary.contains(noneWithdrawn), s"summary: $colsSummary")
    assert(!colsSummary.contains("none dropped"), s"old wording must be gone: $colsSummary")
    assert(!colsSummary.contains("carried forward"), s"old wording must be gone: $colsSummary")
    // an edit beside the data marks the book too: the marker is per write, not per drop
    assertFullCalcOnLoad(colsOut, cols)
    Files.deleteIfExists(rowsOut)
    Files.deleteIfExists(colsOut)
  }

  test("GH-468: --no-recalc still rides an INDEPENDENT sheet's caches through verbatim") {
    // A self-contained sheet keeps its externally-authored caches byte for byte; Data!F10's
    // pre-existing gap is not a withdrawal and is not reported as one.
    val wb = Workbook(
      Sheet("Data").put(ref"D10" -> 7).put(ref"F10", CellValue.Formula("D10*2", None)),
      Sheet("Other")
        .put(ref"A1" -> 7)
        .put(ref"B1", CellValue.Formula("A1*2", Some(CellValue.Number(888))))
    )
    val out = tempXlsx()

    val summary = WriteCommands
      .insertRows(wb, wb.sheets.headOption, 5, 1, out, config, false, preserveCaches)
      .unsafeRunSync()

    val written = readBack(out)
    assertCachedOn(written, "Other", ref"B1", 888.0)
    assertEquals(formulaOn(written, "Data", ref"F11").cachedValue, None, "the gap stays a gap")
    assert(summary.contains(preservedLine(1)), s"summary: $summary")
    assert(summary.contains(noneWithdrawn), s"a pre-existing gap is not a withdrawal: $summary")
    assertFullCalcOnLoad(out, written)
    Files.deleteIfExists(out)
  }

  test(
    "GH-509: --no-recalc withdraws the cache of a formula the edit REWROTE, under fullCalcOnLoad"
  ) {
    // F10's `D10*2` becomes `D11*2` at F11 and loses its 999: a rewritten formula asks a
    // different question, so the cell is written without a <v>. Excel recomputes it on open
    // (fullCalcOnLoad); LibreOffice computes the uncached cell on open; a cache-only reader sees a
    // blank, never the pre-edit number. (The GH-509 first cut carried the 999 and LibreOffice,
    // which ignores the marker, displayed it.)
    val wb = Workbook(
      Sheet("Data")
        .put(ref"D10" -> 7)
        .put(ref"F10", CellValue.Formula("D10*2", Some(CellValue.Number(BigDecimal(999)))))
    )
    val out = tempXlsx()

    val summary = WriteCommands
      .insertRows(wb, wb.sheets.headOption, 5, 1, out, config, false, preserveCaches)
      .unsafeRunSync()

    val written = readBack(out)
    val moved = formulaOn(written, "Data", ref"F11")
    assertEquals(moved.expression, "D11*2")
    assertEquals(moved.cachedValue, None)
    assert(summary.contains(preservedLine(0)), s"summary: $summary")
    assert(summary.contains(withdrawnLine(1)), s"summary: $summary")
    assertFullCalcOnLoad(out, written)
    Files.deleteIfExists(out)
  }

  test(
    "GH-509 review: --no-recalc delete-rows withdraws every reader of the deleted band, transitively"
  ) {
    // The original LibreOffice review reproduction (the oracle now uses an INDEX variant): A1=5,
    // A2=10, B1=SUM(A1:A2) cached 15, B2=ROW()*10 cached 20, C1=B1+B2 cached 35, then delete row
    // 2. B1 becomes SUM(A1:A1) (truth 5) and C1 becomes B1+#REF! (truth #REF!): both read the
    // removed band — B1 through a range the band shortens, C1 through a deleted cell and through
    // B1 — so neither pre-edit number may reach the file. Other!A1 reads C1 two hops away across
    // the sheet boundary and is withdrawn too; Other!A2 reads only A1, above the cut, and keeps
    // its cache. Before this fix the first cut of GH-509 carried 15 and 35 and LibreOffice, which
    // ignores fullCalcOnLoad, displayed them (5,15,35 where the truth is 5,5,#REF!).
    val wb = Workbook(
      Sheet("Data")
        .put(ref"A1" -> 5, ref"A2" -> 10)
        .put(ref"B1", CellValue.Formula("SUM(A1:A2)", Some(CellValue.Number(15))))
        .put(ref"B2", CellValue.Formula("ROW()*10", Some(CellValue.Number(20))))
        .put(ref"C1", CellValue.Formula("B1+B2", Some(CellValue.Number(35)))),
      Sheet("Other")
        .put(ref"A1", CellValue.Formula("Data!C1*2", Some(CellValue.Number(70))))
        .put(ref"A2", CellValue.Formula("Data!A1*2", Some(CellValue.Number(10))))
    )
    val out = tempXlsx()

    val summary = WriteCommands
      .deleteRows(wb, wb.sheets.headOption, 2, 1, out, config, false, preserveCaches)
      .unsafeRunSync()

    val written = readBack(out)
    val sum = formulaOn(written, "Data", ref"B1")
    assertEquals(sum.expression, "SUM(A1:A1)")
    assertEquals(sum.cachedValue, None, s"the pre-edit 15 must not reach the file: $sum")
    val broken = formulaOn(written, "Data", ref"C1")
    assertEquals(broken.expression, "B1+#REF!")
    assertEquals(broken.cachedValue, None, s"the pre-edit 35 must not reach the file: $broken")
    assertEquals(formulaOn(written, "Other", ref"A1").cachedValue, None, "two-hop cross-sheet")
    assertEquals(
      formulaOn(written, "Other", ref"A2").cachedValue,
      Some(CellValue.Number(10)),
      "a reader of a cell above the cut is provably unaffected"
    )
    assert(written.sheets.head.cells.get(ref"B2").isEmpty, "row 2 is gone")
    val sheetXml =
      new String(zipEntryBytes(out, "xl/worksheets/sheet1.xml"), StandardCharsets.UTF_8)
    assert(!sheetXml.contains("<v>15"), s"no stale <v> in the worksheet: $sheetXml")
    assert(!sheetXml.contains("<v>35"), s"no stale <v> in the worksheet: $sheetXml")
    assert(summary.contains(preservedLine(1)), s"summary: $summary")
    assert(summary.contains(withdrawnLine(3)), s"summary: $summary")
    assert(summary.contains(markerLine), s"summary: $summary")
    assertFullCalcOnLoad(out, written)
    Files.deleteIfExists(out)

    // The external oracle's INDEX fixture must also pin formula/cache state on CI without LO.
    val indexWb = Workbook(
      Sheet("Data")
        .put(ref"A1" -> 5, ref"A2" -> 10)
        .put(ref"B1", CellValue.Formula("SUM(A1:A2)", Some(CellValue.Number(15))))
        .put(ref"B2", CellValue.Formula("ROW()*10", Some(CellValue.Number(20))))
        .put(ref"C1", CellValue.Formula("B1+INDEX(B1:B2,2)", Some(CellValue.Number(35))))
    )
    List(false, true).foreach { noRecalc =>
      val indexOut = tempXlsx()
      try
        WriteCommands
          .deleteRows(
            indexWb,
            indexWb.sheets.headOption,
            2,
            1,
            indexOut,
            config,
            false,
            WritePolicy(noRecalc = noRecalc)
          )
          .unsafeRunSync()
        val cached = if noRecalc then None else Some(CellValue.Error(CellError.Ref))
        assertEquals(
          formulaOn(readBack(indexOut), "Data", ref"C1"),
          CellValue.Formula("B1+INDEX(B1:B1,2)", cached)
        )
      finally Files.deleteIfExists(indexOut)
    }
  }

  /** The formula cell at `at` on `sheet`, failing when the cell is absent or not a formula. */
  private def formulaOn(wb: Workbook, sheet: String, at: ARef): CellValue.Formula =
    wb.sheets.find(_.name.value == sheet).flatMap(_.cells.get(at)).map(_.value) match
      case Some(f: CellValue.Formula) => f
      case other => fail(s"expected a formula at $sheet!${at.toA1}, got $other")

  test("GH-509: --no-recalc withdraws a POSITION-DEPENDENT cache across a row shift") {
    // `=ROW()` at C30 caches 30 and lands at C31, where the truth is 31. The 30 must not ride
    // along: LibreOffice (default "never recalculate on load") and every cache-only reader would
    // display it. The cell is written without a <v>; Excel recomputes it via fullCalcOnLoad.
    val wb = Workbook(
      Sheet("Data")
        .put(ref"C30", CellValue.Formula("ROW()", Some(CellValue.Number(BigDecimal(30)))))
    )
    val out = tempXlsx()

    WriteCommands
      .insertRows(wb, wb.sheets.headOption, 20, 1, out, config, false, preserveCaches)
      .unsafeRunSync()

    val written = readBack(out)
    val moved = formulaOn(written, "Data", ref"C31")
    assertEquals(moved.expression, "ROW()")
    assertEquals(moved.cachedValue, None)
    assertFullCalcOnLoad(out, written)
    Files.deleteIfExists(out)
  }

  test("GH-509: --no-recalc withdraws a POSITION-DEPENDENT cache across a column shift") {
    // `=COLUMN()` at D30 caches 4; two inserted columns land it at F30, where the truth is 6, so
    // the 4 is withdrawn.
    val wb = Workbook(
      Sheet("Data")
        .put(ref"D30", CellValue.Formula("COLUMN()", Some(CellValue.Number(BigDecimal(4)))))
    )
    val out = tempXlsx()

    WriteCommands
      .insertColumns(wb, wb.sheets.headOption, "A", 2, out, config, false, preserveCaches)
      .unsafeRunSync()

    val written = readBack(out)
    val moved = formulaOn(written, "Data", ref"F30")
    assertEquals(moved.expression, "COLUMN()")
    assertEquals(moved.cachedValue, None)
    assertFullCalcOnLoad(out, written)
    Files.deleteIfExists(out)
  }

  test("GH-509: --no-recalc withdraws a DYNAMIC-reference cache under fullCalcOnLoad") {
    // F1 = INDIRECT("A30")*2 caches 10 off A30 = 5. The insert moves that content to A31 without
    // rewriting the string literal, so the static graph cannot say what F1 reads now: the 10 is
    // withdrawn (a dynamic reference is in the dirty cone under every policy but CarryForward).
    val wb = Workbook(
      Sheet("Data")
        .put(ref"A30" -> 5)
        .put(
          ref"F1",
          CellValue.Formula("INDIRECT(\"A30\")*2", Some(CellValue.Number(BigDecimal(10))))
        )
    )
    val out = tempXlsx()

    WriteCommands
      .insertRows(wb, wb.sheets.headOption, 20, 1, out, config, false, preserveCaches)
      .unsafeRunSync()

    val written = readBack(out)
    val dynamic = formulaOn(written, "Data", ref"F1")
    assertEquals(dynamic.cachedValue, None)
    assertFullCalcOnLoad(out, written)
    Files.deleteIfExists(out)
  }

  /**
   * The dominant real shape: a contiguous block the edit cuts through. A1:A10 data, B1:B10 = An*2,
   * D1 = SUM(A1:A10) — every cache poisoned to 777 so any recalculation is visible.
   */
  private def contiguousBlockWorkbook(): Workbook =
    val poisoned = CellValue.Number(BigDecimal(777))
    val block = (1 to 10).foldLeft(Sheet("Data")) { (s, i) =>
      s.put(ARef.from0(0, i - 1), CellValue.Number(BigDecimal(i)))
        .put(ARef.from0(1, i - 1), CellValue.Formula(s"A$i*2", Some(poisoned)))
    }
    Workbook(block.put(ref"D1", CellValue.Formula("SUM(A1:A10)", Some(poisoned))))

  test(
    "GH-509: --no-recalc inside a contiguous block keeps the provably unchanged caches, withdraws the rest and marks fullCalcOnLoad"
  ) {
    // The dominant real shape: an edit INSIDE a contiguous block. B1:B4 read A1:A4 above the cut
    // with unchanged text and address, so their caches are provably unaffected and ride through
    // (4 of 11). B5:B10 relocate to B6:B11 with rewritten text and D1 becomes SUM(A1:A11): the
    // edit could have changed all seven, so they are written without a <v> — LibreOffice computes
    // them on open, a cache-only reader sees a blank, and fullCalcOnLoad="1" in workbook.xml
    // (visible through `describe --full`) has Excel recompute the whole book.
    val wb = contiguousBlockWorkbook()
    val out = tempXlsx()

    val summary = WriteCommands
      .insertRows(wb, wb.sheets.headOption, 5, 1, out, config, false, preserveCaches)
      .unsafeRunSync()

    val written = readBack(out)
    val poisoned = Some(CellValue.Number(BigDecimal(777)))
    (1 to 4).foreach { i =>
      val cell = formulaOn(written, "Data", ARef.from0(1, i - 1))
      assertEquals(cell.expression, s"A$i*2")
      assertEquals(cell.cachedValue, poisoned, s"B$i reads A$i, above the cut: $cell")
    }
    (6 to 11).foreach { i =>
      val cell = formulaOn(written, "Data", ARef.from0(1, i - 1))
      assertEquals(cell.expression, s"A$i*2", s"B$i must carry rewritten text")
      assertEquals(cell.cachedValue, None, s"B$i relocated with rewritten text: withdrawn: $cell")
    }
    val total = formulaOn(written, "Data", ref"D1")
    assertEquals(total.expression, "SUM(A1:A11)")
    assertEquals(total.cachedValue, None)
    assertFullCalcOnLoad(out, written)
    assert(summary.contains("Recalculation skipped (--no-recalc)"), s"summary: $summary")
    assert(summary.contains(preservedLine(4)), s"summary: $summary")
    assert(summary.contains(withdrawnLine(7)), s"summary: $summary")
    assert(summary.contains(markerLine), s"summary: $summary")
    assert(!summary.contains("left uncached"), s"old wording must be gone: $summary")
    assert(!summary.contains("none dropped"), s"old wording must be gone: $summary")
    assert(!summary.contains("carried forward"), s"old wording must be gone: $summary")
    assert(
      !summary.contains("every existing cached value preserved"),
      s"the structural arm keeps its own wording: $summary"
    )
    // The marker is observable without reading workbook.xml.
    val describe =
      CliHarness.run("-f", out.toString, "--json", "describe", "--full").unsafeRunSync()
    assertEquals(describe.exit, 0, describe.stderr)
    assertEquals(ujson.read(describe.stdout)("data")("calcPr")("fullCalcOnLoad"), ujson.True)
    Files.deleteIfExists(out)
  }

  test("GH-509: the DEFAULT structural path still recalculates and never sets fullCalcOnLoad") {
    // The carrying policy is reachable only through --no-recalc. Without the flag the same edit
    // refreshes its cone (the poisoned 777s are gone) and the scratch book keeps no calcPr at all.
    val wb = contiguousBlockWorkbook()
    val out = tempXlsx()

    val summary =
      WriteCommands.insertRows(wb, wb.sheets.headOption, 5, 1, out, config).unsafeRunSync()

    val written = readBack(out)
    assertCachedOn(written, "Data", ref"B1", 2.0)
    assert(written.sheets.head.cells.get(ref"B5").isEmpty, "the inserted row 5 is blank")
    assertCachedOn(written, "Data", ref"B6", 10.0) // the old B5, now A6*2 over the moved 5
    assertCachedOn(written, "Data", ref"B11", 20.0)
    assertCachedOn(written, "Data", ref"D1", 55.0)
    assertEquals(written.metadata.calcPr, None)
    assert(!workbookXml(out).contains("fullCalcOnLoad"), workbookXml(out))
    assert(!summary.contains("--no-recalc"), s"summary: $summary")
    assert(!summary.contains("fullCalcOnLoad"), s"summary: $summary")
    Files.deleteIfExists(out)
  }

  test("GH-509: a non-structural --no-recalc write never sets fullCalcOnLoad") {
    // put/putf/fill/copy/batch move no cell and rewrite no formula, so their blanket claim is
    // true as it stands and the file needs no marker.
    val wb = splicedCacheWorkbook()
    val out = tempXlsx()

    val summary = WriteCommands
      .put(wb, wb.sheets.headOption, "A1", List("6"), out, config, policy = preserveCaches)
      .unsafeRunSync()

    assert(summary.contains("every existing cached value preserved"), s"summary: $summary")
    assert(!summary.contains("fullCalcOnLoad"), s"summary: $summary")
    val written = readBack(out)
    assertEquals(written.metadata.calcPr.flatMap(_.fullCalcOnLoad), None)
    assert(!workbookXml(out).contains("fullCalcOnLoad"), workbookXml(out))
    Files.deleteIfExists(out)
  }

  test("GH-509: --strict with --no-recalc on a structural verb exits clean") {
    // No recalculation ran, so there is nothing for the strict gate to promote.
    val wb = contiguousBlockWorkbook()
    val out = tempXlsx()

    val summary = WriteCommands
      .insertRows(
        wb,
        wb.sheets.headOption,
        5,
        1,
        out,
        config,
        false,
        WritePolicy(noRecalc = true, strict = true)
      )
      .unsafeRunSync()

    assert(summary.contains(markerLine), s"summary: $summary")
    assert(!summary.contains("STRICT"), s"summary: $summary")
    assertFullCalcOnLoad(out, readBack(out))
    Files.deleteIfExists(out)
  }

  /**
   * A source-backed book carrying the TJC house `<calcPr>` plus an attribute xl does not model
   * (`refMode`), so the GH-509 overlay has something to lose.
   */
  private def houseCalcPr: CalcPr = CalcPr(
    iterativeCalculation = true,
    maxIterations = Some(100),
    calcMode = Some(CalcMode.AutoNoTable),
    calcId = Some(191029)
  )

  private def houseCalcPrSource(): Path =
    val source = tempXlsx()
    ExcelIO
      .instance[IO]
      .write(contiguousBlockWorkbook().withCalcPr(houseCalcPr), source)
      .unsafeRunSync()
    rewriteZipEntry(source, "xl/workbook.xml") { bytes =>
      val xml = new String(bytes, StandardCharsets.UTF_8)
      assert(xml.contains("<calcPr "), s"premise: the scratch write emits a calcPr: $xml")
      xml.replace("<calcPr ", "<calcPr refMode=\"A1\" ").getBytes(StandardCharsets.UTF_8)
    }
    source

  private val houseAttrs = List(
    "calcId=\"191029\"",
    "calcMode=\"autoNoTable\"",
    "iterate=\"1\"",
    "iterateCount=\"100\"",
    "refMode=\"A1\"",
    "fullCalcOnLoad=\"1\""
  )

  test("GH-509: the marker overlays a preserved <calcPr> without losing its attributes") {
    val source = houseCalcPrSource()
    val out = tempXlsx()
    try
      val wb = readBack(source)
      assertEquals(wb.metadata.calcPr, Some(houseCalcPr), "premise: the house calcPr round-trips")
      assert(wb.sourceContext.isDefined, "premise: the write must be source-backed")

      val summary = WriteCommands
        .insertRows(wb, wb.sheets.headOption, 5, 1, out, config, false, preserveCaches)
        .unsafeRunSync()

      val written = readBack(out)
      assertEquals(written.metadata.calcPr, Some(houseCalcPr.copy(fullCalcOnLoad = Some(true))))
      val xml = workbookXml(out)
      houseAttrs.foreach(attr => assert(xml.contains(attr), s"$attr missing from $xml"))
      assertEquals("fullCalcOnLoad=".r.findAllIn(xml).size, 1, s"one marker, no duplicate: $xml")
      assert(summary.contains(preservedLine(4)), s"summary: $summary")
      assert(summary.contains(withdrawnLine(7)), s"summary: $summary")
      // the iterate triple is 'model is truth' on write: it must have been carried, not defaulted
      assertEquals(written.metadata.calcPr.map(_.iterativeCalculation), Some(true))
    finally
      Files.deleteIfExists(source)
      Files.deleteIfExists(out)
  }

  test("GH-509: --stream structural --no-recalc carries the marker too") {
    // The streaming write is the same XlsxWriter behind the SAX backend, which re-sorts calcPr
    // attributes itself: every preserved attribute and the marker must survive that path too.
    val source = houseCalcPrSource()
    val out = tempXlsx()
    try
      val wb = readBack(source)
      val summary = WriteCommands
        .deleteRows(wb, wb.sheets.headOption, 5, 1, out, config, true, preserveCaches)
        .unsafeRunSync()

      val written = readBack(out)
      assertEquals(written.metadata.calcPr, Some(houseCalcPr.copy(fullCalcOnLoad = Some(true))))
      val xml = workbookXml(out)
      houseAttrs.foreach(attr => assert(xml.contains(attr), s"$attr missing from $xml"))
      assertEquals(formulaOn(written, "Data", ref"D1").expression, "SUM(A1:A9)")
      assertEquals(formulaOn(written, "Data", ref"D1").cachedValue, None, "shrunk SUM: withdrawn")
      // B5's formula cell was deleted with its row and is NOT a withdrawal: of the 10 cached
      // formulas that remain, B1:B4 (above the cut) keep their caches, B6:B10 relocated to B5:B9
      // and D1 was rewritten — six withdrawn.
      assert(summary.contains(preservedLine(4)), s"summary: $summary")
      assert(summary.contains(withdrawnLine(6)), s"a deleted cell is not a withdrawal: $summary")
    finally
      Files.deleteIfExists(source)
      Files.deleteIfExists(out)
  }

  test("GH-509: --no-recalc withdraws a STATIC DEPENDENT of a dynamic cell with the cell itself") {
    // F1 = INDIRECT("A30")*2 and G1 = F1+1 both lose their pre-edit numbers: the dirty cone is
    // transitive, so a reader of a dynamic cell is as unknowable as the cell itself.
    val wb = Workbook(
      Sheet("Data")
        .put(ref"A30" -> 5)
        .put(ref"F1", CellValue.Formula("INDIRECT(\"A30\")*2", Some(CellValue.Number(10))))
        .put(ref"G1", CellValue.Formula("F1+1", Some(CellValue.Number(11))))
    )
    val out = tempXlsx()

    WriteCommands
      .insertRows(wb, wb.sheets.headOption, 20, 1, out, config, false, preserveCaches)
      .unsafeRunSync()

    val written = readBack(out)
    assertEquals(formulaOn(written, "Data", ref"F1").cachedValue, None)
    val dependent = formulaOn(written, "Data", ref"G1")
    assertEquals(dependent.expression, "F1+1")
    assertEquals(dependent.cachedValue, None)
    assertFullCalcOnLoad(out, written)
    Files.deleteIfExists(out)
  }

  /** Data!A1:A10 = 1..10 under the workbook-scoped name `MyRange`, summed from another sheet. */
  private def definedRangeWorkbook(): Workbook =
    val data = (1 to 10).foldLeft(Sheet("Data")) { (s, i) =>
      s.put(ARef.from0(0, i - 1), CellValue.Number(BigDecimal(i)))
    }
    Workbook(
      data,
      Sheet("Other").put(ref"B2", CellValue.Formula("SUM(MyRange)", Some(CellValue.Number(55))))
    ).withDefinedName("MyRange", "Data!$A$1:$A$10")

  test("GH-509: --no-recalc withdraws a cache reached through a REWRITTEN defined name") {
    // A mainstream deal-model shape. Deleting Data row 3 shrinks the name to Data!$A$1:$A$9, so
    // SUM(MyRange) is 52 on recompute: the name resolves in the pre-edit graph to a range the
    // band cuts, so B2 is in the dirty cone and its 55 is withdrawn. The name itself still
    // shrinks with the edit.
    val wb = definedRangeWorkbook()
    val out = tempXlsx()

    val summary = WriteCommands
      .deleteRows(
        wb,
        wb.sheets.find(_.name.value == "Data"),
        3,
        1,
        out,
        config,
        false,
        preserveCaches
      )
      .unsafeRunSync()

    val written = readBack(out)
    assertEquals(
      written.metadata.definedNames.find(_.name == "MyRange").map(_.formula),
      Some("Data!$A$1:$A$9"),
      "the name itself must still shrink with the edit"
    )
    val summed = formulaOn(written, "Other", ref"B2")
    assertEquals(summed.expression, "SUM(MyRange)")
    assertEquals(summed.cachedValue, None)
    assert(summary.contains(preservedLine(0)), s"summary: $summary")
    assert(summary.contains(withdrawnLine(1)), s"summary: $summary")
    assertFullCalcOnLoad(out, written)
    Files.deleteIfExists(out)
  }

  test("GH-509: --no-recalc withdraws a cache reached through a name the edit degrades to #REF!") {
    // The name's whole target is deleted, so MyName degrades to #REF! and `=MyName*3` has no
    // answer any more. The default path leaves B2 uncached and reports the error; --no-recalc
    // leaves it uncached too: the PRE-edit name resolved to Data!A30, a cell the band removes,
    // so B2 is a direct reader in the dirty cone (round 3 of #468 feared exactly this cell would
    // keep its 15). Excel shows #REF! after its fullCalcOnLoad recompute; so does LibreOffice,
    // computing the uncached cell.
    val wb = Workbook(
      Sheet("Data").put(ref"A30" -> 5),
      Sheet("Other").put(ref"B2", CellValue.Formula("MyName*3", Some(CellValue.Number(15))))
    ).withDefinedName("MyName", "Data!$A$30")
    val out = tempXlsx()

    val summary = WriteCommands
      .deleteRows(
        wb,
        wb.sheets.find(_.name.value == "Data"),
        30,
        1,
        out,
        config,
        false,
        preserveCaches
      )
      .unsafeRunSync()

    val written = readBack(out)
    assertEquals(
      written.metadata.definedNames.find(_.name == "MyName").map(_.formula),
      Some("#REF!")
    )
    val broken = formulaOn(written, "Other", ref"B2")
    assertEquals(broken.expression, "MyName*3")
    assertEquals(broken.cachedValue, None)
    assert(summary.contains(withdrawnLine(1)), s"summary: $summary")
    assertFullCalcOnLoad(out, written)
    Files.deleteIfExists(out)
  }

  /** Data!A1:A10 = 1..10 plus a workbook-scoped name the parser cannot read, summed elsewhere. */
  private def blindNameWorkbook(refersTo: String, cached: Int): Workbook =
    val data = (1 to 10).foldLeft(Sheet("Data")) { (s, i) =>
      s.put(ARef.from0(0, i - 1), CellValue.Number(BigDecimal(i)))
    }
    Workbook(
      data,
      Sheet("Other")
        .put(ref"B2", CellValue.Formula("SUM(Blind)", Some(CellValue.Number(BigDecimal(cached)))))
    ).withDefinedName("Blind", refersTo)

  test("GH-507: --no-recalc drops a cache reached through an ALIAS of a blind defined name") {
    // Round-5 escape: the blind set must be TRANSITIVE. `Outer -> Blind` parses fine, so `Outer`
    // is not itself blind, and `SUM(Outer)` never mentions `Blind` textually — a single
    // non-transitive pass misses it entirely. Resolving Outer still requires Blind's unparseable
    // definition, so the graph is just as blind here. Truth after deleting Data row 2 is 31.
    val data = (1 to 10).foldLeft(Sheet("Data")) { (s, i) =>
      s.put(ARef.from0(0, i - 1), CellValue.Number(BigDecimal(i)))
    }
    val wb = Workbook(
      data,
      Sheet("Other")
        .put(ref"B2", CellValue.Formula("SUM(Outer)", Some(CellValue.Number(BigDecimal(33)))))
    ).withDefinedName("Blind", "Data!$A$1:$A$3,Data!$A$8:$A$10,")
      .withDefinedName("Outer", "Blind")
    val out = tempXlsx()

    val summary = WriteCommands
      .deleteRows(
        wb,
        wb.sheets.find(_.name.value == "Data"),
        2,
        1,
        out,
        config,
        false,
        preserveCaches
      )
      .unsafeRunSync()

    assert(
      FormulaParser.parse("Blind").isRight,
      "premise: the ALIAS itself must parse (else it would be caught without the closure)"
    )
    assert(
      FormulaParser.parseDefinition("Data!$A$1:$A$3,Data!$A$8:$A$10,").isLeft,
      "premise: the aliased name must still be unparseable (else the graph is not blind here)"
    )
    val summed = formulaOn(readBack(out), "Other", ref"B2")
    assertEquals(summed.expression, "SUM(Outer)", "the formula text itself must ride verbatim")
    assertEquals(
      summed.cachedValue,
      None,
      s"a cache behind an ALIAS of an unparseable name must not ride through: $summed"
    )
    assert(summary.contains(withdrawnLine(1)), s"the strip must be counted: $summary")
    assert(summary.contains(preservedLine(0)), s"summary: $summary")
    assertFullCalcOnLoad(out, readBack(out))
    Files.deleteIfExists(out)
  }

  test("GH-507: --no-recalc drops a cache reached through a MULTI-AREA (union) defined name") {
    // Round-4 escape. `Data!$A$1:$A$3,Data!$A$8:$A$10` is an ordinary Excel construct (Ctrl-click
    // two areas) that FormulaParser rejects, so it contributes no NameRef edge and B2 has no
    // precedents at all — StructuralEditor.staleCaches provably never considered it. Deleting
    // Data row 2 makes the truth 1+3 + 8+9+10 = 31, but the file certified 33.
    val wb = blindNameWorkbook("Data!$A$1:$A$3,Data!$A$8:$A$10,", 33)
    val out = tempXlsx()

    val summary = WriteCommands
      .deleteRows(
        wb,
        wb.sheets.find(_.name.value == "Data"),
        2,
        1,
        out,
        config,
        false,
        preserveCaches
      )
      .unsafeRunSync()

    assert(
      FormulaParser.parseDefinition("Data!$A$1:$A$3,Data!$A$8:$A$10,").isLeft,
      "premise: the parser must still reject the malformed union (else the graph is not blind here)"
    )
    val summed = formulaOn(readBack(out), "Other", ref"B2")
    assertEquals(summed.expression, "SUM(Blind)", "the formula text itself must ride verbatim")
    assertEquals(
      summed.cachedValue,
      None,
      s"a cache behind a name the graph cannot parse must not ride through: $summed"
    )
    assert(summary.contains(withdrawnLine(1)), s"the strip must be counted: $summary")
    assertFullCalcOnLoad(out, readBack(out))
    Files.deleteIfExists(out)
  }

  test("GH-669: --no-recalc rewrites an intersection name with the edit, both operands shifted") {
    // GH-507 refused this rewrite while the parser could not read the intersection operator; it
    // parses now, so the name follows the deleted row like any reference
    val wb = blindNameWorkbook("Data!$A$1:$A$8 Data!$A$5:$A$10", 26)
    val out = tempXlsx()
    try
      WriteCommands
        .deleteRows(
          wb,
          wb.sheets.find(_.name.value == "Data"),
          2,
          1,
          out,
          config,
          false,
          preserveCaches
        )
        .unsafeRunSync()
      assertEquals(
        readBack(out).metadata.definedNames.find(_.name == "Blind").map(_.formula),
        Some("Data!$A$1:$A$7 Data!$A$4:$A$9")
      )
    finally Files.deleteIfExists(out)
  }

  test("GH-507: a blind name withdraws only the caches that actually mention it") {
    // The strip is whole-token and case-insensitive, and it must not become a book-wide nuke:
    // `SUM(BLIND)` matches, the text "Blind" inside a string literal does not, `Blindfold` does
    // not, and a formula naming no blind name at all keeps its cache.
    val data = (1 to 10).foldLeft(Sheet("Data")) { (s, i) =>
      s.put(ARef.from0(0, i - 1), CellValue.Number(BigDecimal(i)))
    }
    val wb = Workbook(
      data,
      Sheet("Other")
        .put(ref"B2", CellValue.Formula("SUM(BLIND)", Some(CellValue.Number(33))))
        .put(ref"B3", CellValue.Formula("Blindfold*2", Some(CellValue.Number(BigDecimal("0.16")))))
        .put(ref"B4", CellValue.Formula("\"Blind\"&\"x\"", Some(CellValue.Text("Blindx"))))
        .put(ref"B5", CellValue.Formula("1+1", Some(CellValue.Number(2))))
    ).withDefinedName("Blind", "Data!$A$1:$A$3,Data!$A$8:$A$10,")
      .withDefinedName("Blindfold", "0.08")
    val out = tempXlsx()

    val summary = WriteCommands
      .deleteRows(
        wb,
        wb.sheets.find(_.name.value == "Data"),
        2,
        1,
        out,
        config,
        false,
        preserveCaches
      )
      .unsafeRunSync()

    val written = readBack(out)
    // the three unrelated caches are preserved, the one blind cache is counted as withdrawn
    assert(summary.contains(preservedLine(3)), s"summary: $summary")
    assert(summary.contains(withdrawnLine(1)), s"summary: $summary")
    assertFullCalcOnLoad(out, written)
    assertEquals(formulaOn(written, "Other", ref"B2").cachedValue, None, "case-insensitive match")
    assertEquals(
      formulaOn(written, "Other", ref"B3").cachedValue,
      Some(CellValue.Number(BigDecimal("0.16"))),
      "Blindfold is a different whole token and its own definition (a constant) parses"
    )
    assertEquals(
      formulaOn(written, "Other", ref"B4").cachedValue,
      Some(CellValue.Text("Blindx")),
      "a name inside a string literal is not a reference"
    )
    assertEquals(
      formulaOn(written, "Other", ref"B5").cachedValue,
      Some(CellValue.Number(2)),
      "an unrelated independent formula keeps its cache"
    )
    Files.deleteIfExists(out)
  }

  // ===== GH-606: blind readers outside the edit's textual reach keep their caches =====

  /**
   * The dogfood shape of #606: a formula-free cover sheet, then sheets whose formulas the parser
   * rejects (`ZZZNOTAFUNC` is a stable UnknownFunction failure) and whose text names only cells on
   * `Summary`. Written to disk with preservation markers on the blind sheets so a regenerated part
   * is distinguishable from a verbatim copy.
   */
  private def blindModelOnDisk(): Path =
    val srcFile = tempXlsx()
    ExcelIO
      .instance[IO]
      .write(
        Workbook(
          Sheet("Cover").put(ref"A1", CellValue.Text("Projection model")),
          Sheet("Summary")
            .put(ref"A1", CellValue.Number(BigDecimal(5)))
            .put(ref"B1", CellValue.Formula("ZZZNOTAFUNC(A1)", Some(CellValue.Number(7))))
            .put(
              ref"B2",
              CellValue.Formula("ZZZNOTAFUNC(A1:A5,\"B16\")", Some(CellValue.Number(8)))
            ),
          Sheet("Detail")
            .put(ref"C1", CellValue.Formula("ZZZNOTAFUNC('Summary'!A1)", Some(CellValue.Number(9))))
        ),
        srcFile
      )
      .unsafeRunSync()
    injectPreservationMarker(srcFile, "xl/worksheets/sheet2.xml")
    injectPreservationMarker(srcFile, "xl/worksheets/sheet3.xml")
    srcFile

  private def assertVerbatim(out: Path, srcFile: Path, entry: String): Unit =
    assertEquals(zipEntryBytes(out, entry).toSeq, zipEntryBytes(srcFile, entry).toSeq, entry)
    assert(
      new String(zipEntryBytes(out, entry), StandardCharsets.UTF_8).contains(preservationMarker),
      s"$entry was regenerated: preservation marker lost"
    )

  test("GH-606: a put outside every blind reader's reach keeps their caches and worksheet parts") {
    val srcFile = blindModelOnDisk()
    val wb = readBack(srcFile)
    val out = tempXlsx()
    val warnings = scala.collection.mutable.ListBuffer.empty[Warning]
    try
      val summary = WriteCommands
        .put(
          wb,
          wb.sheets.find(_.name.value == "Cover"),
          "B16",
          List("dogfood"),
          out,
          config,
          warn = w => IO(warnings += w)
        )
        .unsafeRunSync()
      assert(!summary.contains("error"), s"no cone formula can fail: $summary")
      assertEquals(warnings.toList, Nil, "no RECALC_ERRORS for formulas the edit cannot reach")

      val written = readBack(out)
      assertEquals(formulaOn(written, "Summary", ref"B1").cachedValue, Some(CellValue.Number(7)))
      assertEquals(formulaOn(written, "Summary", ref"B2").cachedValue, Some(CellValue.Number(8)))
      assertEquals(formulaOn(written, "Detail", ref"C1").cachedValue, Some(CellValue.Number(9)))
      assertEquals(
        written.sheets.head.cells.get(ref"B16").map(_.value),
        Some(CellValue.Text("dogfood"))
      )
      assertVerbatim(out, srcFile, "xl/worksheets/sheet2.xml")
      assertVerbatim(out, srcFile, "xl/worksheets/sheet3.xml")

      val audit = CliHarness.run("-f", out.toString, "--json", "audit").unsafeRunSync()
      assertEquals(audit.exit, 0, audit.stderr)
      val data = ujson.read(audit.stdout)("data")
      assertEquals(data("uncachedFormulas").arr.size, 0, audit.stdout)
      assertEquals(data("unparseable").arr.size, 3, "the formulas are still unparseable, cached")
    finally
      Files.deleteIfExists(srcFile)
      Files.deleteIfExists(out)
  }

  test("GH-606: a put inside a blind reader's reach withdraws its cache and warns") {
    val srcFile = blindModelOnDisk()
    val wb = readBack(srcFile)
    val out = tempXlsx()
    val warnings = scala.collection.mutable.ListBuffer.empty[Warning]
    try
      val summary = WriteCommands
        .put(
          wb,
          wb.sheets.find(_.name.value == "Summary"),
          "A1",
          List("6"),
          out,
          config,
          warn = w => IO(warnings += w)
        )
        .unsafeRunSync()
      assert(summary.contains("3 errors"), summary)
      assertEquals(warnings.map(_.code).toList, List(WarningCode.RECALC_ERRORS))
      val written = readBack(out)
      assertEquals(formulaOn(written, "Summary", ref"B1").cachedValue, None)
      assertEquals(formulaOn(written, "Summary", ref"B2").cachedValue, None)
      assertEquals(formulaOn(written, "Detail", ref"C1").cachedValue, None)
      // Detail's only formula was withdrawn, so its part is regenerated without the marker
      assert(
        !new String(zipEntryBytes(out, "xl/worksheets/sheet3.xml"), StandardCharsets.UTF_8)
          .contains(preservationMarker)
      )
    finally
      Files.deleteIfExists(srcFile)
      Files.deleteIfExists(out)
  }

  test("GH-606: a batch put outside every blind reader's reach rides their parts verbatim") {
    val srcFile = blindModelOnDisk()
    val wb = readBack(srcFile)
    val out = tempXlsx()
    val ops = writeOps("""[{"op":"put","ref":"Cover!B16","value":"dogfood"}]""")
    try
      WriteCommands.batch(wb, None, ops.toString, out, config).unsafeRunSync()
      val written = readBack(out)
      assertEquals(formulaOn(written, "Summary", ref"B1").cachedValue, Some(CellValue.Number(7)))
      assertEquals(formulaOn(written, "Detail", ref"C1").cachedValue, Some(CellValue.Number(9)))
      assertVerbatim(out, srcFile, "xl/worksheets/sheet2.xml")
      assertVerbatim(out, srcFile, "xl/worksheets/sheet3.xml")
    finally
      Files.deleteIfExists(srcFile)
      Files.deleteIfExists(out)
      Files.deleteIfExists(ops)
  }

  test("GH-606: a strict batch put outside every blind reader's reach reports no errors") {
    // The batch path recalculates the whole book, so the blind formulas fail in that pass; their
    // caches are kept (outside the cone), and a failure on a kept cache must not be reported,
    // must not warn, and must not fail --strict: the summary may never say "left uncached" about
    // a cache the file still carries.
    val srcFile = blindModelOnDisk()
    val wb = readBack(srcFile)
    val out = tempXlsx()
    val ops = writeOps("""[{"op":"put","ref":"Cover!B16","value":"dogfood"}]""")
    val warnings = scala.collection.mutable.ListBuffer.empty[Warning]
    try
      val summary = WriteCommands
        .batch(
          wb,
          None,
          ops.toString,
          out,
          config,
          policy = WritePolicy(strict = true),
          warn = w => IO(warnings += w)
        )
        .unsafeRunSync()
      assert(summary.contains("Recalculated 0 formulas"), summary)
      assert(!summary.contains("error"), s"a kept cache is not a failure: $summary")
      assertEquals(warnings.toList, Nil, "no RECALC_ERRORS for caches the write preserved")
      val written = readBack(out)
      assertEquals(formulaOn(written, "Summary", ref"B1").cachedValue, Some(CellValue.Number(7)))
      assertEquals(formulaOn(written, "Summary", ref"B2").cachedValue, Some(CellValue.Number(8)))
      assertEquals(formulaOn(written, "Detail", ref"C1").cachedValue, Some(CellValue.Number(9)))
      assertVerbatim(out, srcFile, "xl/worksheets/sheet2.xml")
      assertVerbatim(out, srcFile, "xl/worksheets/sheet3.xml")
    finally
      Files.deleteIfExists(srcFile)
      Files.deleteIfExists(out)
      Files.deleteIfExists(ops)
  }

  test("GH-606: a batch that authors a formula that cannot evaluate is reported, fails --strict") {
    // The authored cell is a seed, hence in the cone: the #572 guarantee is untouched, while the
    // blind formulas elsewhere still ride through cached and unreported. The formula parses (an
    // undefined name is a legal reference) and fails only at evaluation — GH-663 refuses an
    // UNPARSEABLE one before any write, see the next test.
    val srcFile = blindModelOnDisk()
    val wb = readBack(srcFile)
    val ops = writeOps("""[{"op":"putf","ref":"Cover!B16","formula":"=NoSuchName*2"}]""")
    val advisoryOut = tempXlsx()
    val strictOut = tempXlsx()
    val warnings = scala.collection.mutable.ListBuffer.empty[Warning]
    try
      val advisory = WriteCommands
        .batch(wb, None, ops.toString, advisoryOut, config, warn = w => IO(warnings += w))
        .unsafeRunSync()
      assert(advisory.contains("1 error"), advisory)
      assert(advisory.contains("Cover!B16"), advisory)
      assertEquals(warnings.map(_.code).toList, List(WarningCode.RECALC_ERRORS))

      val strict = strictFailure(
        WriteCommands
          .batch(wb, None, ops.toString, strictOut, config, policy = WritePolicy(strict = true))
      )
      assert(strict.contains("Cover!B16"), strict)
      assert(strict.contains("1 formula evaluation error"), strict)
      val written = readBack(strictOut)
      assertEquals(formulaOn(written, "Cover", ref"B16").cachedValue, None)
      assertEquals(formulaOn(written, "Summary", ref"B1").cachedValue, Some(CellValue.Number(7)))
      assertEquals(formulaOn(written, "Detail", ref"C1").cachedValue, Some(CellValue.Number(9)))
      assertVerbatim(strictOut, srcFile, "xl/worksheets/sheet2.xml")
    finally
      Files.deleteIfExists(srcFile)
      Files.deleteIfExists(advisoryOut)
      Files.deleteIfExists(strictOut)
      Files.deleteIfExists(ops)
  }

  test("GH-663: a batch that authors an UNPARSEABLE formula is refused before any write") {
    // Before #663 this document was applied (exit 0, one RECALC_ERRORS warning, the text in the
    // sheet XML) and --strict exited 1 but still wrote the file. Now the document is refused as
    // the verb refuses the same text, advisory and strict alike, and no output exists.
    val srcFile = blindModelOnDisk()
    val wb = readBack(srcFile)
    val ops = writeOps("""[{"op":"putf","ref":"Cover!B16","formula":"=ZZZNOTAFUNC(A1)"}]""")
    val advisoryOut = tempXlsx()
    val strictOut = tempXlsx()
    Files.deleteIfExists(advisoryOut)
    Files.deleteIfExists(strictOut)
    val warnings = scala.collection.mutable.ListBuffer.empty[Warning]
    def refused(io: IO[String]): CliException =
      io.attempt.unsafeRunSync() match
        case Left(e: CliException) => e
        case Left(other) => fail(s"expected the batch to be refused, got $other")
        case Right(summary) => fail(s"expected the batch to be refused, got: $summary")
    try
      val advisory = refused(
        WriteCommands
          .batch(wb, None, ops.toString, advisoryOut, config, warn = w => IO(warnings += w))
      )
      assertEquals(advisory.error.code, ErrorCode.BATCH_OP_INVALID)
      assert(
        advisory.error.message
          .startsWith("Object 1 (putf): the formula does not parse\n=ZZZNOTAFUNC(A1)\n"),
        advisory
      )
      assert(advisory.error.message.contains("Unknown function 'ZZZNOTAFUNC'"), advisory)
      assertEquals(advisory.error.location.flatMap(_.opIndex), Some(1))
      assertEquals(warnings.toList, Nil, "a refusal carries no RECALC_ERRORS warning")
      assert(!Files.exists(advisoryOut), "a refused batch must not write")

      val strict = refused(
        WriteCommands
          .batch(wb, None, ops.toString, strictOut, config, policy = WritePolicy(strict = true))
      )
      assertEquals(strict.error.code, ErrorCode.BATCH_OP_INVALID)
      assert(!Files.exists(strictOut), "a refused strict batch must not write either")
    finally
      Files.deleteIfExists(srcFile)
      Files.deleteIfExists(advisoryOut)
      Files.deleteIfExists(strictOut)
      Files.deleteIfExists(ops)
  }

  test("GH-468: the unconditional preservation claim still holds for the NON-structural verbs") {
    val wb = splicedCacheWorkbook()
    val out = tempXlsx()

    val summary = WriteCommands
      .put(wb, wb.sheets.headOption, "A1", List("6"), out, config, policy = preserveCaches)
      .unsafeRunSync()

    assert(summary.contains("every existing cached value preserved"), s"summary: $summary")
    Files.deleteIfExists(out)
  }

  // ===== GH-496: --strict =====

  private def strictFailure(io: cats.effect.IO[String]): String =
    io.attempt.unsafeRunSync() match
      case Left(f: StrictFailure) => f.summary
      case Left(other) => fail(s"expected StrictFailure, got $other")
      case Right(summary) => fail(s"expected StrictFailure, got a clean summary: $summary")

  test(
    "GH-496: --strict promotes recalc's formula errors to a failure (the verb writes its staging " +
      "output; the runner withholds it, #677)"
  ) {
    val wb = Workbook(Sheet("Data").put(ref"A1", CellValue.Formula("A1+1", None)))
    val lenientOut = tempXlsx()
    val strictOut = tempXlsx()

    // Default posture is unchanged: reported, never raised.
    val advisory = WriteCommands.recalc(wb, lenientOut, config).unsafeRunSync()
    assert(advisory.contains("Circular reference"), s"summary: $advisory")

    val failed = strictFailure(WriteCommands.recalc(wb, strictOut, config, policy = strictPolicy))
    assert(failed.contains("Circular reference"), s"the summary must survive verbatim: $failed")
    assert(failed.contains("STRICT FAILURE (--strict)"), s"summary: $failed")
    assert(failed.contains("1 formula evaluation error(s)"), s"summary: $failed")
    assert(
      java.nio.file.Files.size(strictOut) > 0L,
      "the verb writes its output path (the CLI's staging file) either way"
    )
    Files.deleteIfExists(lenientOut)
    Files.deleteIfExists(strictOut)
  }

  test(
    "#677: --strict decides only the verdict — the gated write's bytes equal the advisory write's"
  ) {
    // Why no opt-in keeps the gated -o file: the same command without --strict writes it
    val cyclic = Workbook(Sheet("Data").put(ref"A1", CellValue.Formula("A1+1", None)))
    val recalcAdvisory = tempXlsx()
    val recalcStrict = tempXlsx()
    val book =
      Workbook(Sheet("Data").put(ref"A1" -> 1).put(ref"C1", CellValue.Formula("A1*2", None)))
    val ops = writeOps("""[{"op":"putf","ref":"B1","formula":"=NoSuchName*2"}]""")
    val batchAdvisory = tempXlsx()
    val batchStrict = tempXlsx()
    try
      WriteCommands.recalc(cyclic, recalcAdvisory, config).unsafeRunSync()
      strictFailure(WriteCommands.recalc(cyclic, recalcStrict, config, policy = strictPolicy))
      assert(
        java.util.Arrays
          .equals(Files.readAllBytes(recalcAdvisory), Files.readAllBytes(recalcStrict)),
        "recalc: --strict must not change what is written"
      )
      WriteCommands
        .batch(
          book,
          book.sheets.headOption,
          ops.toString,
          batchAdvisory,
          config,
          warn = _ => IO.unit
        )
        .unsafeRunSync()
      strictFailure(
        WriteCommands
          .batch(
            book,
            book.sheets.headOption,
            ops.toString,
            batchStrict,
            config,
            false,
            strictPolicy
          )
      )
      assert(
        java.util.Arrays.equals(Files.readAllBytes(batchAdvisory), Files.readAllBytes(batchStrict)),
        "batch: --strict must not change what is written"
      )
    finally
      List(recalcAdvisory, recalcStrict, batchAdvisory, batchStrict, ops).foreach(
        Files.deleteIfExists
      )
  }

  test("GH-496: --strict promotes the GH-454 non-convergence WARNING") {
    // GH-482: a self-referencing oscillator exhausts under any sweep (see the GH-454 test).
    val wb = Workbook(
      Sheet("Data")
        .put(ref"B1", CellValue.Formula("1-B1"))
        .put(ref"B2", CellValue.Formula("B1*2"))
    ).withCalcPr(com.tjclp.xl.workbooks.CalcPr(iterativeCalculation = true, Some(5), None))
    val out = tempXlsx()

    val failed = strictFailure(WriteCommands.recalc(wb, out, config, policy = strictPolicy))
    assert(failed.contains("exhausted 5 round(s) without converging"), s"summary: $failed")
    Files.deleteIfExists(out)
  }

  test("GH-537: --strict names a stalled cycle as stalled, in the summary's own words") {
    // The summary (RecalcResult.summary) says "stalled after 2 round(s)"; the strict reason on the
    // line below it must not contradict it with "exhausted 2 round(s)" — one verdict per book.
    val wb = Workbook(
      Sheet("Data")
        .put(ref"A1", CellValue.Formula("B1*0.5+10"))
        .put(ref"B1", CellValue.Formula("A1*0.5+Nowhere!A1"))
    ).withCalcPr(com.tjclp.xl.workbooks.CalcPr(iterativeCalculation = true, Some(400), None))
    val out = tempXlsx()
    val failed = strictFailure(WriteCommands.recalc(wb, out, config, policy = strictPolicy))
    val verdict =
      "iterative calculation stalled after 2 round(s): a cyclic member fails every round"
    assert(failed.contains(s"WARNING: $verdict"), s"summary: $failed")
    assert(
      failed.contains(s"STRICT FAILURE (--strict): 2 formula evaluation error(s); $verdict"),
      s"summary: $failed"
    )
    assert(!failed.contains("exhausted"), s"summary: $failed")
    Files.deleteIfExists(out)
  }

  test("GH-496: --strict promotes the GH-453 seed warnings of recalc --tables") {
    val out = tempXlsx()
    val failed = strictFailure(
      WriteCommands.recalc(circularTableWorkbook(None), out, config, false, true, strictPolicy)
    )
    assert(failed.contains("data table"), s"summary: $failed")
    assert(failed.contains("1 data-table seeding warning(s)"), s"summary: $failed")
    Files.deleteIfExists(out)
  }

  test("GH-496: --strict on a clean write is a no-op") {
    val wb = Workbook(
      Sheet("Data").put(ref"A1" -> 5).put(ref"C1", CellValue.Formula("A1*2", None))
    )
    val out = tempXlsx()
    val summary = WriteCommands.recalc(wb, out, config, policy = strictPolicy).unsafeRunSync()
    assert(summary.contains("Recalculated 1 formula"), s"summary: $summary")
    assert(!summary.contains("STRICT"), s"summary: $summary")
    Files.deleteIfExists(out)
  }

  test("GH-496: --strict fails a batch whose dirty cone contains a formula error") {
    val wb = Workbook(Sheet("Data"))
    val ops = writeOps("""[{"op":"putf","ref":"B1","value":"=B1+1"}]""")
    val out = tempXlsx()

    val failed = strictFailure(
      WriteCommands.batch(wb, wb.sheets.headOption, ops.toString, out, config, false, strictPolicy)
    )
    assert(failed.contains("Circular reference"), s"summary: $failed")
    assert(failed.contains("STRICT FAILURE (--strict)"), s"summary: $failed")
    Files.deleteIfExists(out)
    Files.deleteIfExists(ops)
  }

  test("--strict scopes iterative convergence metadata to a batch edit's dirty cone") {
    val wb = Workbook(
      Sheet("Data")
        // This cycle converges in four rounds after the A1 edit (GH-482: the Gauss–Seidel sweep;
        // Jacobi took six) and belongs to the dirty cone.
        .put(ref"A1" -> 0, ref"C1" -> 100)
        .put(ref"B1", CellValue.Formula("C1+B2"))
        .put(ref"B2", CellValue.Formula("$A$1*(C1+B1)/2"))
        // This independent self-referencing oscillator exhausts the 20-round budget under any
        // sweep; it lies outside the cone. It holds values (#891: a formula holding none joins
        // every edit's cone, as Excel computes every formula)
        .put(ref"D1", CellValue.Formula("1-D1", Some(CellValue.Number(BigDecimal("0.5")))))
        .put(ref"D2", CellValue.Formula("D1*2", Some(CellValue.Number(BigDecimal(1)))))
    ).withCalcPr(
      com.tjclp.xl.workbooks.CalcPr(
        iterativeCalculation = true,
        Some(20),
        Some(BigDecimal("0.001"))
      )
    )
    val ops = writeOps("""[{"op":"put","ref":"A1","value":0.01}]""")
    val out = tempXlsx()

    val summary = WriteCommands
      .batch(wb, wb.sheets.headOption, ops.toString, out, config, false, strictPolicy)
      .unsafeRunSync()

    assert(summary.contains("Recalculated 2 formulas"), s"summary: $summary")
    assert(summary.contains("converged in 4 iterative round(s)"), s"summary: $summary")
    assert(!summary.contains("exhausted 20 round(s)"), s"summary: $summary")
    assert(!summary.contains("STRICT FAILURE"), s"summary: $summary")
    Files.deleteIfExists(out)
    Files.deleteIfExists(ops)
  }

  test("--strict retains non-convergence from an SCC inside the batch dirty cone") {
    // GH-482: `$A$1-B1` oscillates 1/0 under any sweep once A1 is 1; B2 rides in the cone as its
    // dependent (the former `$A$1-B2`/`$A$1-B1` pair converges to (1, 0) under Gauss–Seidel).
    val wb = Workbook(
      Sheet("Data")
        .put(ref"A1" -> 0)
        .put(ref"B1", CellValue.Formula("$A$1-B1"))
        .put(ref"B2", CellValue.Formula("B1*2"))
    ).withCalcPr(
      com.tjclp.xl.workbooks.CalcPr(iterativeCalculation = true, Some(5), None)
    )
    val ops = writeOps("""[{"op":"put","ref":"A1","value":1}]""")
    val out = tempXlsx()

    val failed = strictFailure(
      WriteCommands.batch(wb, wb.sheets.headOption, ops.toString, out, config, false, strictPolicy)
    )

    assert(failed.contains("Recalculated 2 formulas"), s"summary: $failed")
    assert(failed.contains("exhausted 5 round(s) without converging"), s"summary: $failed")
    assert(failed.contains("STRICT FAILURE (--strict)"), s"summary: $failed")
    Files.deleteIfExists(out)
    Files.deleteIfExists(ops)
  }

  test("GH-481: without the declaration the same batch keeps the circular-error posture") {
    val wb = circularRateWorkbook(None)
    val ops = writeOps("""[{"op":"put","ref":"A1","value":0.01}]""")
    val out = tempXlsx()

    val summary =
      WriteCommands.batch(wb, wb.sheets.headOption, ops.toString, out, config).unsafeRunSync()

    assert(summary.contains("Circular reference"), s"summary: $summary")
    assert(!summary.contains("converged in"), s"summary: $summary")
    assert(summary.contains("Saved:"), s"exit must stay clean: $summary")
    Files.deleteIfExists(out)
    Files.deleteIfExists(ops)
  }

  test("GH-662: the dogfood batch — IFNA/ISNA-guarded lookup misses cache 0, the bare miss #N/A") {
    // The issue's repro plus an unguarded B20. Before: B18 uncached with RECALC_ERRORS, B19 cached 1.
    val wb = Workbook(Sheet("Data"))
    val ops = writeOps(
      """[{"op":"put","ref":"A3:A7","values":[2021,2022,2023,2024,2025]},
        | {"op":"put","ref":"B3:B7","values":[190,202,214,226,238]},
        | {"op":"putf","ref":"B18","value":"=IFNA(VLOOKUP(2030,A3:B7,2,FALSE),0)"},
        | {"op":"putf","ref":"B19","value":"=IF(ISNA(VLOOKUP(2030,A3:B7,2,FALSE)),0,1)"},
        | {"op":"putf","ref":"B20","value":"=VLOOKUP(2030,A3:B7,2,FALSE)"}]""".stripMargin
    )
    val out = tempXlsx()
    val warnings = scala.collection.mutable.ListBuffer.empty[Warning]
    try
      val summary = WriteCommands
        .batch(wb, wb.sheets.headOption, ops.toString, out, config, warn = w => IO(warnings += w))
        .unsafeRunSync()
      assert(
        summary.contains(
          "Recalculated 3 formulas (1 error value: Data!B20 #N/A — VLOOKUP exact match not found: " +
            "VLOOKUP(2030, A3:B7, 2, FALSE))"
        ),
        s"summary: $summary"
      )
      assert(!summary.contains(" error ("), s"the miss is a value, not a failure: $summary")
      assertEquals(warnings.toList, Nil, "no RECALC_ERRORS: every formula computed a value")

      val written = readBack(out)
      assertEquals(formulaOn(written, "Data", ref"B18").cachedValue, Some(CellValue.Number(0)))
      assertEquals(formulaOn(written, "Data", ref"B19").cachedValue, Some(CellValue.Number(0)))
      assertEquals(
        formulaOn(written, "Data", ref"B20").cachedValue,
        Some(CellValue.Error(CellError.NA))
      )
      val audit = WorkbookAudit.of(written)
      assertEquals(audit.errorCells.map(_._1.ref.toA1), Vector("B20"))
      assertEquals(audit.uncachedFormulas, Vector.empty)
    finally
      Files.deleteIfExists(out)
      Files.deleteIfExists(ops)
  }
