// Deliberately OUTSIDE com.tjclp.xl: scripts import the prelude from a fresh namespace,
// so this test must not see the package-level exports that files under com.tjclp.xl inherit.
package xlprelude

import java.time.{LocalDate, LocalDateTime}

import munit.FunSuite

import com.tjclp.xl.scripting.{*, given}

/**
 * Gate test for the scripting prelude: every public surface a script touches must resolve through
 * `import com.tjclp.xl.scripting.{*, given}` alone — macros (transparent inline through an export
 * hop), given instances, DSL operators, evaluator extensions, sync IO, and the unsafe boundary.
 * Compile success is most of the test; runtime assertions confirm semantics.
 */
class ScriptingPreludeTest extends FunSuite:

  test("closure evaluation API and typed cycle path resolve through the prelude"):
    val sheet = Sheet("Data").put(ref"D5", 99).put(ref"A1", 10)
    val book = Workbook(sheet)
    val circular: Either[FormulaEvaluationError, CellValue] =
      SheetEvaluator.evaluateAt(book, sheet, "=D5+1", ref"D5")
    assertEquals(circular.left.toOption.flatMap(_.cycle), Some(List(ref"D5", ref"D5")))
    circular match
      case Left(FormulaEvaluationError.Cycle(_, path)) => assertEquals(path, List(ref"D5", ref"D5"))
      case other => fail(s"Expected a cycle through the prelude, got $other")
    assertEquals(
      SheetEvaluator
        .evaluateWithClosure(book, sheet, "=A1*2", clock = Clock.system, rng = Rng.seeded(1L)),
      Right(CellValue.Number(BigDecimal(20)))
    )
    assert(SheetEvaluator.evaluateArrayWithClosure(book, sheet, "=A1*2", ref"F1").isRight)

  test("compile-time ref macros resolve through the prelude"):
    val cell: ARef = ref"A1"
    val range: CellRange = ref"A1:B10"
    assertEquals(cell.toA1, "A1")
    assertEquals(range.start.toA1, "A1")
    assertEquals(range.end.toA1, "B10")

  test("formatted literal macros resolve through the prelude"):
    val m: Formatted = money"$$1,234.56"
    val p: Formatted = percent"12.5%"
    val d: Formatted = date"2025-11-24"
    val f: CellValue = fx"=SUM(A1:B10)"
    assert(m.numFmt != NumFmt.General)
    assert(p.numFmt != NumFmt.General)
    assert(d.numFmt != NumFmt.General)
    f match
      case CellValue.Formula(expr, _, _) => assert(expr.nonEmpty)
      case other => fail(s"fx literal should produce CellValue.Formula, got $other")

  test("Sheet construction and literal-string puts are infallible"):
    val sheet = Sheet("Demo")
      .put("A1", "Title")
      .put("B1", 42)
    assertEquals(sheet.cells.size, 2)

  test("CellCodec givens and conversions resolve: typed put and readTyped"):
    val sheet = Sheet("Typed")
      .put(ref"A1", "text")
      .put(ref"B1", 42)
      .put(ref"C1", BigDecimal("1000.50"))
      .put(ref"D1", LocalDate.of(2025, 1, 15))
      .put(ref"E1", LocalDateTime.of(2025, 1, 15, 10, 30))
    assertEquals(sheet.readTyped[Int](ref"B1"), Right(Some(42)): Either[CodecError, Option[Int]])
    assertEquals(
      sheet.readTyped[String](ref"A1"),
      Right(Some("text")): Either[CodecError, Option[String]]
    )
    assertEquals(
      sheet.readTyped[BigDecimal](ref"C1"),
      Right(Some(BigDecimal("1000.50"))): Either[CodecError, Option[BigDecimal]]
    )

  test("Patch DSL composes: :=, ++, styled, merge, comment, conditionalFormat"):
    val patch =
      (ref"A1" := "Report") ++
        ref"A1".styled(CellStyle.default.bold) ++
        ref"A1:C1".merge ++
        (ref"B2" := 19.99) ++
        ref"B2".comment(Comment.plainText("unit price", Some("gen"))) ++
        ref"B2:B9".conditionalFormat(CfRule.expression("B2>10", Dxf.fill(Color.Rgb(0xffffcc00))))
    val sheet = Sheet("Patched").put(patch)
    assertEquals(sheet.cells.size, 2)
    assertEquals(sheet.mergedRanges.size, 1)
    assertEquals(sheet.getComment(ref"B2").map(_.text.toPlainText), Some("unit price"))
    assertEquals(sheet.conditionalFormats.size, 1)

  test("conditional formatting paints through the prelude, SVG and HTML alike (GH-497)"):
    val window = ref"A1:A3"
    val sheet = Sheet("CF")
      .put(ref"A1", 50)
      .put(ref"A2", 150)
      .conditionalFormat(
        window,
        CfRule.cellIs(CfOperator.GreaterThan, "100", Dxf.fill(Color.Rgb(0xffffc7ce)))
      )
    val overlay = sheet.conditionalFormatOverlay(window)
    assertEquals(overlay.cells.keySet.map(_.toA1), Set("A2"))
    assert(sheet.toSvg(window, overlay).contains("#FFC7CE"))
    assert(sheet.toHtml(window, overlay).contains("background-color: #FFC7CE"))
    assert(!sheet.toSvg(window).contains("#FFC7CE"), "the CF-blind render stays CF-blind")
    val report = sheet.evaluateConditionalFormats(window, None, Clock.system)
    assertEquals(report.unevaluated, Vector.empty[CfUnevaluated])

  test("range fill := and ARef navigation resolve through the prelude"):
    val sheet = Sheet("Fill").put(ref"A1:B2" := 0)
    assertEquals(sheet.cells.size, 4)
    assertEquals(ref"A1".down(2).right(1), ref"B3")

  test("runtime ref interpolation returns Either and := works on RefType"):
    val row = "5"
    val patch = (for refType <- ref"A$row"
    yield refType := "dynamic").getOrElse(Patch.empty)
    val sheet = Sheet("Dyn").put(patch)
    assertEquals(sheet.cells.size, 1)

  test("runtime column letters drive setColumnProperties (no macro literal, GH-361)"):
    val widths = Vector("C" -> 14.0, "D" -> 22.0)
    val sheet = widths.foldLeft(Sheet("Widths")) { case (s, (letter, w)) =>
      val col = Column.parse(letter).getOrElse(fail(s"unparseable column: $letter"))
      s.setColumnProperties(col, ColumnProperties(width = Some(w)))
    }
    assertEquals(sheet.columnProperties.size, 2)
    assertEquals(sheet.getColumnProperties(Column.from0(3)).width, Some(22.0))
    // Runtime-parsed RefType exposes the column handle directly
    assertEquals(RefType.parse("E3").map(_.col.toLetter), Right("E"))
    assertEquals(RefType.parse("Sales!C2:E9").map(_.col.toLetter), Right("C"))

  test("rich text extensions resolve"):
    val rich = "Status: ".bold + "ACTIVE".green
    val sheet = Sheet("Rich").put(ref"A1", rich)
    assertEquals(sheet.cells.size, 1)

  test("unsafe boundary resolves: .unsafe unwraps XLResult"):
    val runtimeRef = "A1"
    val sheet = Sheet("Unsafe").put(runtimeRef, "value").unsafe
    assertEquals(sheet.cells.size, 1)
    // Literal invalid refs fail at compile time (verified: the macro rejects them through the
    // prelude hop); a runtime string is needed to exercise the XLException path.
    val invalidRef = "NOT A REF!!!"
    intercept[XLException]:
      Sheet("Unsafe").put(invalidRef, "boom").unsafe

  test("XLError.code / hint / candidates / root / opIndex resolve through the prelude (ADR-017)"):
    val notFound: XLError = XLError.SheetNotFound("x")
    assertEquals(notFound.code, "SHEET_NOT_FOUND")
    assertEquals(notFound.hint, Some("list sheets with `xl -f <file> sheets`"))
    val required: XLError = XLError.SheetRequired("view", Vector("Data"))
    assertEquals(required.code, "SHEET_REQUIRED")
    assertEquals(required.candidates, Vector("Data"))
    val failed: XLError = XLError.EditFailed(2, "put", notFound)
    assertEquals(failed.code, "SHEET_NOT_FOUND")
    assertEquals(failed.root, notFound)
    assertEquals(failed.opIndex, Some(2))
    assert(XLError.codes.contains("EDIT_FAILED"))
    assert(XLError.Other("a") == XLError.Other("a"))

  test("formula evaluation extensions resolve through the prelude"):
    val sheet = Sheet("Calc")
      .put(ref"A1", 2)
      .put(ref"A2", 3)
    val result = sheet.evaluateFormula("=SUM(A1:A2)")
    assert(result.exists {
      case CellValue.Number(n) => n == BigDecimal(5)
      case _ => false
    })
    assert(Workbook(sheet).recalculate().isClean)
    assert(FormulaParser.parse("=SUM(A1:A10)").isRight)
    val clock = Clock.system
    assert(clock != null || true)

  test("per-cell range evaluation (view --eval) resolves through the prelude, both overloads"):
    val sheet = Sheet("Calc")
      .put(ref"A1", 2)
      .put(ref"B1", fx"=A1*10")
      .put(ref"B2", fx"=Missing!A1")
      .put(ref"B3", fx"=B2+1")
    val result: RangeEvalResult = sheet.evaluateForRangePerCell(ref"A1:B3", Clock.system, None)
    assertEquals(result.values.get(ref"B1"), Some(CellValue.Number(BigDecimal(20))))
    assertEquals(result.failures.map(_.ref), Vector(ref"B2"))
    assertEquals(result.blocked, Vector(ref"B3"))
    assert(!result.isClean)
    assert(result.summary.startsWith("Calc!B2: "), result.summary)
    assertEquals(sheet.evaluateForRangePerCell(ref"A1:B3"), result)

  test("GH-612: RangeForm resolves and whole-column references survive shift and print"):
    assertEquals(FormulaOps.shift("=COUNTIF($A:$A,B1)", 0, 2), Right("=COUNTIF($A:$A,B3)"))
    assertEquals(FormulaOps.shift("=SUM(1:1)", 3, 0), Right("=SUM(1:1)"))
    assertEquals(FormulaOps.shift("=A1", 0, -1), Right("=#REF!"))
    FormulaParser.parse("=E:E") match
      case Right(TExpr.RangeRef(range, form)) =>
        assert(range.isFullColumn)
        assertEquals(form, RangeForm.Columns)
        assertEquals(FormulaPrinter.print(TExpr.RangeRef(range)), "=E1:E1048576")
      case other => fail(s"expected a whole-column RangeRef, got $other")

  test("display interpolator resolves with given Sheet"):
    val sheet = Sheet("Disp").put(ref"A1", 100)
    given Sheet = sheet
    assertEquals(excel"${ref"A1"}", "100")

  test("display interpolator evaluates formulas (evaluating strategy wins in the prelude)"):
    val sheet = Sheet("DispF")
      .put(ref"A1", 100)
      .put(ref"B1", fx"=A1*2")
    given Sheet = sheet
    assertEquals(excel"${ref"B1"}", "200")

  test("upsert, wb.evaluateFormula, and readTypedOr resolve through the prelude"):
    val wb = Workbook(Sheet("Sales").put(ref"A1", 10).put(ref"A2", 20))
      .upsert("Summary", _.put(ref"A1", 5))
    assertEquals(
      wb.evaluateFormula("=SUM(Sales!A1:A2) + A1", "Summary"),
      Right(CellValue.Number(BigDecimal(35))): XLResult[CellValue]
    )
    val sheet = wb.sheets.headOption.getOrElse(fail("missing sheet"))
    assertEquals(sheet.readTypedOr[Int](ref"A1", 0), 10)
    assertEquals(sheet.readTypedOpt[Int](ref"Z9"), None)

  test(
    "GH-477: typed reads see a formula's cached value; readTypedStrict resolves via the prelude"
  ):
    val sheet = Sheet("Calc477").put(ref"A1", 2).put(ref"B1", fx"=A1*3")
    // Authored, not yet recalculated: the formula has no cache, so there is nothing to read.
    assertEquals(sheet.readTypedOpt[BigDecimal](ref"B1"), None)
    val recalculated = Workbook(sheet)
      .recalculate()
      .workbook
      .sheets
      .headOption
      .getOrElse(fail("missing sheet"))
    assertEquals(recalculated.readTypedOpt[BigDecimal](ref"B1"), Some(BigDecimal(6)))
    assertEquals(
      recalculated.readTyped[Double](ref"B1"),
      Right(Some(6.0)): Either[CodecError, Option[Double]]
    )
    assertEquals(recalculated.readTypedOr[Int](ref"B1", -1), 6)
    // The strict escape hatch keeps rejecting the formula cell even though it is cached.
    recalculated.readTypedStrict[BigDecimal](ref"B1") match
      case Left(CodecError.TypeMismatch("BigDecimal", _: CellValue.Formula)) => ()
      case other => fail(s"readTypedStrict must reject a formula cell, got $other")
    assertEquals(
      recalculated.cells.get(ref"B1").map(_.effectiveValue),
      Some(CellValue.Number(BigDecimal(6)))
    )

  test("recalculate with per-cell errors resolves through the prelude"):
    val sheet = Sheet("Calc2")
      .put(ref"A1", 10)
      .put(ref"A2", fx"=A1*2")
      .put(ref"A3", fx"=NOSUCHFN(A1)")
    val result: RecalcResult = Workbook(sheet).recalculate()
    assert(!result.isClean)
    assertEquals(result.errors.map(_.ref.toA1), Vector("A3"))
    assertEquals(
      result.evaluated.values.headOption.flatMap(_.get(ref"A2")),
      Some(CellValue.Number(BigDecimal(20)))
    )

  test("workbook construction, withCachedFormulas, and sync Excel round-trip"):
    val sheet = Sheet("Data")
      .put(ref"A1", 10)
      .put(ref"A2", 20)
      .put(ref"A3", fx"=SUM(A1:A2)")
    val wb = Workbook(sheet).withCachedFormulas()
    val path = java.nio.file.Files.createTempDirectory("xl-prelude").resolve("roundtrip.xlsx")
    Excel.write(wb, path.toString)
    val loaded = Excel.read(path.toString)
    assertEquals(loaded.sheets.size, 1)
    assertEquals(
      loaded.sheets.headOption.map(_.cells.size),
      Some(3)
    )

  test("fx formulas serialize without the display form's leading '=' in <f> (GH-456)"):
    val wb = Workbook(Sheet("S").put(ref"A1", 2).put(ref"B1", fx"=A1*2"))
    val dir = java.nio.file.Files.createTempDirectory("xl-prelude-fx")
    val path = dir.resolve("fx.xlsx")
    try
      Excel.write(wb, path.toString)
      val zip = new java.util.zip.ZipFile(path.toFile)
      try
        val entry = Option(zip.getEntry("xl/worksheets/sheet1.xml"))
          .getOrElse(fail("sheet part missing"))
        val xml = new String(zip.getInputStream(entry).readAllBytes(), "UTF-8")
        assert(xml.contains("<f>A1*2</f>"), xml)
        assert(!xml.contains("<f>="), xml)
      finally zip.close()
    finally
      val _ = java.nio.file.Files.deleteIfExists(path)
      val _ = java.nio.file.Files.deleteIfExists(dir)

  test("writeRecalculated caches uncached formulas on disk and returns the RecalcResult (GH-360)"):
    val sheet = Sheet("Calc3")
      .put(ref"A1", 10)
      .put(ref"A2", 20)
      .put(ref"A3", fx"=SUM(A1:A2)")
    val path = java.nio.file.Files.createTempDirectory("xl-prelude-wrecalc").resolve("clean.xlsx")
    val result: RecalcResult = Excel.writeRecalculated(Workbook(sheet), path.toString)
    assert(result.isClean)
    assertEquals(
      result.evaluated.values.headOption.flatMap(_.get(ref"A3")),
      Some(CellValue.Number(BigDecimal(30)))
    )
    val cached = Excel
      .read(path.toString)
      .sheets
      .headOption
      .flatMap(_.cells.get(ref"A3"))
      .map(_.value)
    cached match
      case Some(CellValue.Formula(_, Some(CellValue.Number(n)), _)) =>
        assertEquals(n, BigDecimal(30))
      case other => fail(s"expected a cached formula on disk, got $other")

  test("writeRecalculated writes anyway on formula errors — errors are data (GH-360)"):
    val sheet = Sheet("Err")
      .put(ref"A1", 2)
      .put(ref"A2", fx"=NOSUCHFN(A1)")
      .put(ref"A3", fx"=A1*3")
    val path = java.nio.file.Files.createTempDirectory("xl-prelude-wrecalc").resolve("partial.xlsx")
    val result = Excel.writeRecalculated(Workbook(sheet), path.toString)
    assert(!result.isClean)
    assertEquals(result.errors.map(_.ref.toA1), Vector("A2"))
    val cells = Excel.read(path.toString).sheets.headOption.map(_.cells).getOrElse(CellStore.empty)
    cells.get(ref"A3").map(_.value) match
      case Some(CellValue.Formula(_, Some(CellValue.Number(n)), _)) =>
        assertEquals(n, BigDecimal(6))
      case other => fail(s"expected A3 cached on disk, got $other")
    cells.get(ref"A2").map(_.value) match
      case Some(CellValue.Formula(_, None, _)) => () // failed cell stays uncached
      case other => fail(s"expected A2 uncached on disk, got $other")

  test("writeRecalculated accepts XLResult[Workbook], throwing only on Left (GH-360)"):
    val wb = Workbook(Sheet("R").put(ref"A1", 4).put(ref"B1", fx"=A1*2"))
    val dir = java.nio.file.Files.createTempDirectory("xl-prelude-wrecalc")
    val okPath = dir.resolve("fromResult.xlsx")
    val result = Excel.writeRecalculated(wb.update("R", _.put(ref"A2", 1)), okPath.toString)
    assert(result.isClean)
    assert(java.nio.file.Files.exists(okPath))
    intercept[XLException]:
      Excel.writeRecalculated(
        wb.update("NoSuchSheet", identity),
        dir.resolve("never.xlsx").toString
      )

  test("writeRecalculated threads the clock and rng overloads (GH-360)"):
    val dir = java.nio.file.Files.createTempDirectory("xl-prelude-wrecalc")
    val clock = Clock.fixedDate(java.time.LocalDate.of(2026, 7, 15))
    val clocked = Excel.writeRecalculated(
      Workbook(Sheet("Vol").put(ref"A1", fx"=TODAY()")),
      dir.resolve("clock.xlsx").toString,
      clock
    )
    assertEquals(
      clocked.evaluated.values.headOption.flatMap(_.get(ref"A1")),
      Some(CellValue.DateTime(java.time.LocalDate.of(2026, 7, 15).atStartOfDay()))
    )
    val seeded = Sheet("Rand").put(ref"A1", fx"=RANDBETWEEN(1,10)")
    val r1 = Excel.writeRecalculated(
      Workbook(seeded),
      dir.resolve("rng1.xlsx").toString,
      Clock.system,
      Rng.seeded(42L)
    )
    val r2 = Excel.writeRecalculated(
      Workbook(seeded),
      dir.resolve("rng2.xlsx").toString,
      Clock.system,
      Rng.seeded(42L)
    )
    assert(r1.isClean && r2.isClean)
    assertEquals(
      r1.evaluated.values.headOption.flatMap(_.get(ref"A1")),
      r2.evaluated.values.headOption.flatMap(_.get(ref"A1"))
    )

  test("smart detection: FormattedParsers.detect and String.toFormatted via the prelude"):
    val detected = "$1,234.56".toFormatted
    assertEquals(detected.numFmt, NumFmt.Currency)
    assertEquals(FormattedParsers.detect("45.5%").numFmt, NumFmt.Percent)
    val sheet = Sheet("Smart").put(ref"A1", detected)
    assertEquals(sheet.cells.size, 1)

  test("ExcelIO escape hatch is reachable"):
    val io = ExcelIO
    assert(io != null || true)

  test("chart layer resolves through the prelude: addChart round-trips a typed chart"):
    val data = SheetName.unsafe("Data")
    val chart = Chart
      .bar(
        Vector(
          Series(
            values = DataRef(data, ref"B2:B4"),
            categories = Some(DataRef(data, ref"A2:A4")),
            name = Some(SeriesName.Literal("Units"))
          )
        ),
        direction = BarDirection.Col,
        grouping = BarGrouping.Clustered,
        title = Some("Prelude Chart"),
        legend = Some(Legend(LegendPosition.Right))
      )
      .unsafe
    val sheet = Sheet("Data")
      .put(ref"A2", "Q1")
      .put(ref"A3", "Q2")
      .put(ref"A4", "Q3")
      .put(ref"B2", 1)
      .put(ref"B3", 2)
      .put(ref"B4", 3)
      .addChart(chart, ref"D2:K15")
    assertEquals(sheet.charts.size, 1)
    assertEquals(chart.chartType, ChartType.Bar(): ChartType)
    val dir = java.nio.file.Files.createTempDirectory("xl-prelude-chart")
    val path = dir.resolve("chart.xlsx")
    Excel.write(Workbook(sheet), path.toString)
    val loaded = Excel.read(path.toString)
    val frames = loaded.sheets.headOption.map(_.charts).getOrElse(Vector.empty)
    assertEquals(frames.size, 1)
    // GH-407: the writer materializes an accent-cycle fill for fill-less series (LibreOffice
    // renders spPr-less series invisible) and the reader captures it back into the model
    val materialized =
      chart.copy(series = chart.series.map(_.copy(fill = Some(Color.Rgb(0xff4472c4)))))
    assertEquals(frames.headOption.map(_.chart), Some(materialized))

  test("drawing layer resolves through the prelude: addImage round-trips an embedded image"):
    // 1x1-style tiny PNG (the 2x3 generator template, inlined: prelude tests are self-contained)
    val pngHex =
      "89504e470d0a1a0a0000000d4948445200000002000000030802000000368849d60000000e49444154785e63f8cf8001fe0300150001ff0bfeb2140000000049454e44ae426082"
    val bytes = scala.collection.immutable.ArraySeq.unsafeWrapArray(
      pngHex.grouped(2).map(Integer.parseInt(_, 16).toByte).toArray
    )
    val image = ImageData.detect(bytes).unsafe
    assertEquals(image.format, ImageFormat.Png)
    val sheet = Sheet("Pics")
      .put(ref"A1", "with image")
      .addImage(image, ref"B2")
      .unsafe // natural-size overload returns XLResult (Tiff/Emf/Wmf are unsniffable)
      .addImage(image, DrawingAnchor.over(ref"C3:E6", EditAs.OneCell))
    assertEquals(sheet.pictures.size, 2)
    val dir = java.nio.file.Files.createTempDirectory("xl-prelude-drawing")
    val path = dir.resolve("image.xlsx")
    Excel.write(Workbook(sheet), path.toString)
    val loaded = Excel.read(path.toString)
    val pictures = loaded.sheets.headOption.map(_.pictures).getOrElse(Vector.empty)
    assertEquals(pictures.size, 2)
    assertEquals(pictures.map(_.image.format), Vector(ImageFormat.Png, ImageFormat.Png))
    assertEquals(pictures(0).image.bytes, bytes)

  test("GH-419: dataTable authoring + seedDataTables resolve through the prelude"):
    // The typed overload carries a DEFAULT seeds argument and the string overloads ride
    // @targetName — both must survive the wildcard-export hop (the export-landmine gate).
    val base = Sheet("DT419")
      .put(ref"B1", 10)
      .put(ref"B2", 20)
      .put(ref"C4", fx"=B1*B2")
      .put(ref"D4", 1)
      .put(ref"E4", 2)
      .put(ref"C5", 100)
      .put(ref"C6", 200)
    val authored: Sheet = base.dataTable(ref"D5:E6", ref"B1", ref"B2").unsafe
    authored(ref"D5").value match
      case CellValue.Formula(expr, cached, kind: FormulaKind.DataTable) =>
        assertEquals(expr, "TABLE(B1,B2)")
        assertEquals(cached, None)
        assertEquals(kind.dt2D, true)
        assertEquals(kind.ca, true)
      case other => fail(s"expected the corner record, got $other")
    // Explicit seeds + the runtime-string overload both resolve.
    val seeds = Seq(
      Seq(CellValue.Number(BigDecimal(1)), CellValue.Number(BigDecimal(2))),
      Seq(CellValue.Number(BigDecimal(3)), CellValue.Number(BigDecimal(4)))
    )
    assert(base.dataTable(ref"D5:E6", ref"B1", ref"B2", seeds).isRight)
    assert(base.dataTable("D5:E6", "B1", "B2").isRight)
    // 1-D forms resolve (row axis above + formulas left / column axis left + formulas above).
    val oneD = Sheet("DT419b")
      .put(ref"A1", 3)
      .put(ref"B20", 7)
      .put(ref"A21", fx"=A1+1")
    assert(oneD.dataTableRow(ref"B21:B21", ref"A1").isRight)
    assert(oneD.dataTableRow("B21:B21", "A1").isRight)
    val oneDCol = Sheet("DT419c")
      .put(ref"A2", 3)
      .put(ref"F9", fx"=A2*100")
      .put(ref"E10", 5)
    assert(oneDCol.dataTableCol(ref"F10:F10", ref"A2").isRight)
    assert(oneDCol.dataTableCol("F10:F10", "A2").isRight)
    // Seeding: the what-if engine computes Excel's grid (D5 = B1<-1, B2<-100 -> 100).
    val seeded: Workbook = Workbook(authored).seedDataTables().unsafe
    seeded.sheets.headOption.flatMap(_.cells.get(ref"D5")).map(_.value) match
      case Some(CellValue.Formula(_, cached, _: FormulaKind.DataTable)) =>
        assertEquals(cached, Some(CellValue.Number(BigDecimal(100))))
      case other => fail(s"expected a seeded corner record, got $other")
    assertEquals(
      seeded.sheets.headOption.flatMap(_.cells.get(ref"E6")).map(_.value),
      Some(CellValue.Number(BigDecimal(400)))
    )
    // The scoped overload resolves too.
    assert(
      Workbook(authored)
        .seedDataTables(SheetName.unsafe("DT419"), Some(ref"D5:E6"), Clock.system)
        .isRight
    )

  test("GH-465: runtime twins putAt/styleAt/mergeAt/commentAt and Workbook.named resolve"):
    // Runtime strings (defeat constant folding): the twins spell XLResult in their signatures, so
    // a computed ref never flips the return type the way the transparent put/style/merge do.
    val s: String = List("Dyn").mkString
    val r: String = List("B", "2").mkString
    val built: XLResult[Sheet] = Sheet.named(s).flatMap(_.putAt(r, 1))
    val finished: XLResult[Sheet] = for
      a <- built
      b <- a.putAt("C2", BigDecimal("2.50"), CellStyle.default.bold)
      c <- b.styleAt("A1:C1", CellStyle.default.bold)
      d <- c.mergeAt("A1:C1")
      e <- d.commentAt(r, Comment.plainText("note", Some("gen")))
    yield e
    finished match
      case Right(sheet) =>
        assertEquals(sheet.name.value, "Dyn")
        assertEquals(sheet.cells.get(ref"B2").map(_.value), Some(CellValue.Number(BigDecimal(1))))
        assertEquals(sheet.readTypedOr[BigDecimal](ref"C2", BigDecimal(0)), BigDecimal("2.50"))
        assertEquals(sheet.mergedRanges, Set(ref"A1:C1"))
        assertEquals(sheet.getComment(ref"B2").map(_.text.toPlainText), Some("note"))
        assertEquals(sheet.cells.size, 5) // B2, C2 + the three styled blanks A1:C1
      case Left(err) => fail(s"expected Right, got Left($err)")
    // The shared parsing contract is visible from outside the package too.
    assertEquals(
      Sheet("Q").putAt("Sales!A1", 1),
      Left(
        XLError.InvalidReference(
          "sheet-qualified refs are not accepted by Sheet.putAt/styleAt/mergeAt/commentAt; " +
            "use wb.update(sheet, ...)"
        )
      ): XLResult[Sheet]
    )
    assertEquals(
      Sheet("Q").putAt("A1:B2", 1),
      Left(XLError.InvalidCellRef("A1:B2", "expected a single cell")): XLResult[Sheet]
    )
    val wb: XLResult[Workbook] = Workbook.named("A", "B")
    assertEquals(
      wb.map(_.sheets.map(_.name.value)),
      Right(Vector("A", "B")): XLResult[Vector[String]]
    )
    assertEquals(Workbook.named("A", "A"), Left(XLError.DuplicateSheet("A")): XLResult[Workbook])
    assertEquals(Workbook.named(s).map(_.sheets.size), Right(1): XLResult[Int])

  test("GH-465: bounded navigation, range slicing and withUnderline resolve through the prelude"):
    // ARef extensions resolve via the companion implicit scope (no export forwarders — the
    // opaque-type landmine); this probe is what proves it from outside com.tjclp.xl.
    assertEquals(ref"A1".tryDown(1), Some(ref"A2"))
    assertEquals(ref"A1".tryShift(-1, 0), None)
    assertEquals(ref"A1".tryRight(1), Some(ref"B1"))
    assertEquals(ref"XFD1".tryRight(1), None)
    assertEquals(ref"A1".clampShift(-3, -3), ref"A1")
    assertEquals(ref"C3".clampShift(-10, 5), ref"A8")
    assertEquals(ref"A1:B3".rows.size, 3)
    assertEquals(ref"A1:B3".columns.size, 2)
    assertEquals(ref"A1:B3".row(1), Some(ref"A2:B2"))
    assertEquals(ref"A1:B3".column(0), Some(ref"A1:A3"))
    assertEquals(ref"A1:B3".column(5), None)
    assertEquals(
      CellStyle.default.withUnderline(Underline.Single).font.underline,
      Underline.Single
    )
    // Bounded steps compose with the patch DSL without an Either in the loop body
    val patch = ref"A1".tryDown(2).fold(Patch.empty)(_ := "third row")
    assertEquals(Sheet("Nav").put(patch).cells.refs.toSet, Set(ref"A3"))

  // The deprecated Map-shaped accessors are the subject here.
  @annotation.nowarn("cat=deprecation")
  private def legacyCellAccessors(): Unit =
    val before = Sheet("L").put(ref"B2", 2).put(ref"A1", "a").put(ref"C1", 3)
    val after = before.put(ref"D4", 4)
    // Map.keys / values: traversed more than once, as code written against the Map does
    val keys: Iterable[ARef] = before.cells.keys
    assertEquals(keys.toList, List(ref"A1", ref"C1", ref"B2"))
    assertEquals(keys.size, 3)
    assertEquals(keys.filter(_.row.index0 == 0).map(_.toA1).toList, List("A1", "C1"))
    val values: Iterable[Cell] = before.cells.values
    assertEquals(values.map(_.ref).toList, keys.toList)
    assertEquals(values.count(_.value != CellValue.Empty), 3)
    assertEquals(before.cells.keysIterator.toList, keys.toList)
    assertEquals(before.cells.valuesIterator.map(_.ref).toList, keys.toList)
    // Map.keySet: a real set (the diff recipe's union has no duplicates)
    val keySet: Set[ARef] = before.cells.keySet
    assert(keySet.contains(ref"B2") && !keySet(ref"Z9"))
    assertEquals(keySet, Set(ref"A1", ref"B2", ref"C1"))
    assertEquals((before.cells.keySet ++ after.cells.keySet).size, 4)
    assertEquals(after.cells.keySet -- before.cells.keySet, Set(ref"D4"))
    assertEquals(keySet + ref"Z9" - ref"A1", Set(ref"B2", ref"C1", ref"Z9"))
    assertEquals(Sheet("E").cells.keySet, Set.empty[ARef])

  test("#891: the Map-shaped accessors of Sheet.cells still answer, deprecated"):
    legacyCellAccessors()

  test("#891: Sheet.cells is a CellStore usable from a script, and the lookup macros expand"):
    val sheet = Sheet("Store").put(ref"B2", 2).put(ref"A1", "a").put(ref"C1", 3)
    val store: CellStore = sheet.cells
    assertEquals(store.size, 3)
    assertEquals(sheet.cells.get(ref"B2").map(_.value), Some(CellValue.Number(BigDecimal(2))))
    assertEquals(sheet.cells.get(ref"Z9"), None)
    // Row-major iteration: rows ascending, then columns
    assertEquals(sheet.cells.iterator.map(_.ref.toA1).toList, List("A1", "C1", "B2"))
    assertEquals(sheet.cells.refs.toList, List(ref"A1", ref"C1", ref"B2"))
    // Construction from outside the package: of / from / empty / newBuilder, value equality
    val built: CellStore =
      CellStore.of(Cell(ref"A1", CellValue.Text("a")), Cell(ref"B2", CellValue.Number(1)))
    assertEquals(built.size, 2)
    assertEquals(CellStore.from(built.iterator.toVector.reverse), built)
    val b = CellStore.newBuilder
    b += Cell(ref"A1", CellValue.Text("a"))
    assertEquals(b.result().size, 1)
    assertEquals(Sheet("E").cells, CellStore.empty)
    assertEquals(
      Sheet("Copy").copy(cells = built).cells.get(ref"A1").map(_.value),
      Some(CellValue.Text("a"))
    )
    // The cell-lookup macros expand to `sheet.cells` reads at this (external) call site
    assertEquals(sheet.cell("B2").map(_.value), Some(CellValue.Number(BigDecimal(2))))
    assertEquals(sheet.range("A1:C1").map(_.ref.toA1), List("A1", "C1"))
    assertEquals(sheet.get("C1").map(_.ref.toA1), List("C1"))
    val dynamic = "A1"
    assertEquals(sheet.cell(dynamic).map(_.value), Some(CellValue.Text("a")))

  test("GH-430: a data-table record authors from scratch through the prelude and round-trips"):
    // FormulaKind must resolve through the prelude export alone (export-forwarder landmine
    // guard), and CellValue.dataTable must synthesize the derived TABLE(...) display text —
    // proving #419's authoring sugar needs no remodel of the substrate.
    val kind: FormulaKind.DataTable = FormulaKind.DataTable(
      ref"F2:G2",
      dt2D = true,
      dtr = false,
      r1 = Some(ref"A1"),
      r2 = Some(ref"A2")
    )
    val anchor = CellValue.dataTable(kind, Some(CellValue.Number(BigDecimal(42))))
    assertEquals(anchor.expression, "TABLE(A1,A2)")
    val sheet = Sheet("DT")
      .put(ref"A1", 8)
      .put(ref"A2", 3)
      .put(ref"F2", anchor)
      .put(
        ref"G2",
        CellValue.dataTable(kind.copy(ca = true), Some(CellValue.Number(BigDecimal(7))))
      )
    val path = java.nio.file.Files.createTempDirectory("xl-prelude-dt").resolve("records.xlsx")
    Excel.write(Workbook(sheet), path.toString)
    val loaded = Excel.read(path.toString)
    val cells = loaded.sheets.headOption.map(_.cells).getOrElse(CellStore.empty)
    assertEquals(cells.get(ref"F2").map(_.value), Some(anchor))
    cells.get(ref"G2").map(_.value) match
      case Some(CellValue.Formula(expr, cached, k: FormulaKind.DataTable)) =>
        assertEquals(expr, "TABLE(A1,A2)")
        assertEquals(cached, Some(CellValue.Number(BigDecimal(7))))
        assertEquals(k.ca, true)
      case other => fail(s"G2 record lost through prelude round-trip: $other")

  test("GH-559: RecalcOptions, IterativeMode and the options-driven recalculate family resolve"):
    val opts: RecalcOptions = RecalcOptions()
    assertEquals(opts.parallelism, RecalcOptions.default.parallelism)
    assertEquals(opts.iterative, IterativeMode.FromCalcPr: IterativeMode)
    val off: IterativeMode = IterativeMode.Off
    val forced: IterativeMode = IterativeMode.Force(IterativeCalc(100, BigDecimal("0.001")))
    assert(off != forced)
    val sheet1 = SheetName.unsafe("Sheet1")
    val wb = Workbook(
      Sheet("Sheet1").put(ref"A1", 5),
      Sheet("Sheet2").put(ref"A1", fx"=Sheet1!A1*2").put(ref"B1", fx"=A1+1")
    )
    val full: RecalcResult = wb.recalculate(RecalcOptions.default)
    assert(full.isClean)
    assertEquals(full.summary, "Recalculated 2 formulas")
    val parallel: RecalcResult = wb.recalculate(RecalcOptions(parallelism = 2, iterative = off))
    assertEquals(parallel.evaluated, full.evaluated)
    val afterEdit: RecalcResult = wb.recalculateAfterEdit(sheet1, Set(ref"A1"), opts)
    assert(afterEdit.isClean)
    val uncached: RecalcResult = wb.recalculateUncached(opts)
    assertEquals(uncached.evaluated, full.evaluated)
    assertEquals(uncached.workbook, full.workbook)

  test("GH-482/GH-537: IterationScheme and SccReport.stalled resolve through the prelude"):
    val gaussSeidel: IterationScheme = IterationScheme.GaussSeidel
    val jacobi: IterativeCalc =
      IterativeCalc(100, BigDecimal("0.001"), scheme = IterationScheme.Jacobi)
    assertEquals(IterativeCalc(100, BigDecimal("0.001")).scheme, gaussSeidel)
    assert(jacobi.scheme != gaussSeidel)
    // A1 = B1+1, B1 = A1: the Gauss–Seidel sweep counts to 100 (Excel's answer); no stall.
    val wb = Workbook(Sheet("S").put(ref"A1", fx"=B1+1").put(ref"B1", fx"=A1"))
    val result: RecalcResult = wb.recalculate(IterativeCalc(100, BigDecimal("0.001")))
    val report: SccReport = result.cycles.headOption.getOrElse(fail("one cyclic component"))
    assertEquals(report.stalled, false)
    assertEquals(report.rounds, 100)
    assertEquals(result.evaluated(SheetName.unsafe("S")).get(ref"A1"), Some(CellValue.Number(100)))
    val stalled =
      SccReport(Vector.empty, converged = false, rounds = 2, maxDelta = None, stalled = true)
    assert(stalled.render.contains("stalled after 2 round(s)"))

  test("#678: SccReport.errorValued, errorValuedCycles and StaleDataTable resolve"):
    // a cycle converging ONTO #DIV/0! stays certified; the flag and the summary say so
    val wb = Workbook(Sheet("S").put(ref"A1", fx"=1/B1").put(ref"B1", fx"=1/A1"))
    val result: RecalcResult = wb.recalculate(IterativeCalc(50, BigDecimal("1E-6")))
    assert(result.certified)
    val errorValued: Vector[SccReport] = result.errorValuedCycles
    assertEquals(errorValued.map(_.errorValued), Vector(true))
    assert(result.summary.contains("1 cycle settled on error values"), result.summary)
    // the audit's stale-interior note is a typed bucket, empty on a book without data tables
    val stale: Vector[StaleDataTable] = wb.audit.staleDataTables
    assertEquals(stale, Vector.empty)

  test("#692: RecalcResult.errorCells and ErrorValueCell resolve with the evaluator's reason"):
    val wb = Workbook(Sheet("S").put(ref"A1", 1).put(ref"B1", fx"=VLOOKUP(2,A1:A1,1,FALSE)"))
    val result: RecalcResult = wb.recalculate()
    val cells: Vector[ErrorValueCell] = result.errorCells
    assertEquals(cells.map(c => (c.ref, c.error)), Vector((ref"B1", CellError.NA)))
    assert(cells.exists(_.reason.exists(_.contains("VLOOKUP(2, A1:A1, 1, FALSE)"))), cells)
    assert(result.summary.contains("S!B1 #N/A — VLOOKUP exact match not found"), result.summary)
    val reasons: Map[QualifiedRef, String] = result.errorReasons
    assertEquals(reasons.keySet, Set(QualifiedRef(SheetName.unsafe("S"), ref"B1")))
    assertEquals(RecalcResult.MaxNamedErrorCells, 10)
    assertEquals(RecalcResult.MaxSummaryErrorCells, 3)
    assertEquals(ErrorValueCell.MaxReasonLength, 120)
    assertEquals(ErrorValueCell.boundReason("why\r\nnot"), "why not")
    assertEquals(ErrorValueCell.boundReason("why\u001b[31mnot\u0007"), "why [31mnot")

  test(
    "GH-559: SheetRenamer, FormulaOps, FormulaShifter, StructuralEditor and QualifiedRef resolve"
  ):
    val sheet1 = SheetName.unsafe("Sheet1")
    val data = SheetName.unsafe("Data")
    val wb = Workbook(
      Sheet("Sheet1").put(ref"A1", 5),
      Sheet("Sheet2").put(ref"A1", fx"=Sheet1!A1*2")
    )
    val refs: Vector[QualifiedRef] = SheetRenamer.references(wb, sheet1)
    assertEquals(refs, Vector(QualifiedRef(SheetName.unsafe("Sheet2"), ref"A1")))
    val renamed: XLResult[Workbook] = SheetRenamer.rename(wb, sheet1, data)
    val rewritten = renamed
      .fold(e => fail(e.message), identity)
      .sheets
      .find(_.name.value == "Sheet2")
      .map(_(ref"A1").value)
    // GH-479: fx literals store the bare expression; the rewrite keeps that canonical shape.
    assertEquals(rewritten, Some(CellValue.Formula("Data!A1*2", None)))
    assertEquals(
      FormulaOps.renameSheet("=Sheet1!A1*2", sheet1, data),
      Right("=Data!A1*2"): XLResult[String]
    )
    assertEquals(FormulaOps.shift("=A1+$B$1", 1, 1), Right("=B2+$B$1"): XLResult[String])
    assert(FormulaOps.mentionsSheet("Sheet1!A1", sheet1))
    val shifted = FormulaParser
      .parse("=A1")
      .map(expr => FormulaPrinter.print(FormulaShifter.shift(expr, 1, 1)))
    assertEquals(shifted, Right("=B2"): Either[ParseError, String])
    assert(StructuralEditor.insertRowsChecked(wb, sheet1, 0, 1).isRight)

  test("ADR-017 §2.10: wb.describe, wb.audit and QualifiedGraph.of resolve through the prelude"):
    val sheet1 = SheetName.unsafe("Sheet1")
    val sheet2 = SheetName.unsafe("Sheet2")
    val wb = Workbook(
      Sheet("Sheet1").put(ref"A1", 5),
      Sheet("Sheet2").put(ref"A1", fx"=Sheet1!A1*2").put(ref"B1", fx"=A1+1")
    ).recalculate().workbook
    // WorkbookInspect's extension block, reached through the wildcard export (no default args)
    val summary: WorkbookSummary = wb.describe
    assertEquals(summary.sheets.map(_.name.value), Vector("Sheet1", "Sheet2"))
    assertEquals(summary.sheets.map(_.formulaCount), Vector(0, 2))
    assertEquals(summary.sheets.map(_.uncachedFormulas), Vector(0, 0))
    val first: Option[SheetSummary] = summary.sheets.headOption
    assertEquals(first.map(_.cellCount), Some(1))
    assertEquals(summary.date1904, false)
    val audit: WorkbookAudit = wb.audit
    assert(audit.isClean)
    val unlocked: Vector[(QualifiedRef, String)] = audit.unlockedFormulas
    assertEquals(unlocked, Vector.empty)
    assertEquals(audit.cycles, Vector.empty)
    // The bounded cross-sheet graph: layers exactly k hops away
    val graph: QualifiedGraph = QualifiedGraph.of(wb)
    assertEquals(
      graph.precedents(QualifiedRef(sheet2, ref"A1"), 1),
      Vector(Vector(QualifiedRef(sheet1, ref"A1")))
    )
    assertEquals(
      graph.dependents(QualifiedRef(sheet1, ref"A1"), 0),
      Vector(Vector(QualifiedRef(sheet2, ref"A1")), Vector(QualifiedRef(sheet2, ref"B1")))
    )
    assertEquals(graph.sccs.count(_.cyclic), 0)
    // direct neighbours, one hop, as sets
    assertEquals(
      graph.precedentsOf(QualifiedRef(sheet2, ref"A1")),
      Set(QualifiedRef(sheet1, ref"A1"))
    )
    assertEquals(
      graph.dependentsOf(QualifiedRef(sheet1, ref"A1")),
      Set(QualifiedRef(sheet2, ref"A1"))
    )
    // the audit seen from one sheet
    val onlySheet2: WorkbookAudit = audit.restrictTo(sheet2)
    assert(onlySheet2.isClean)
    assertEquals(audit.iterativeCycles, Vector.empty)
    val dirty = Workbook(Sheet("Loop").put(ref"A1", fx"=A1+1"))
    assertEquals(dirty.audit.isClean, false)
    assertEquals(dirty.audit.cycles.map(_.members.size), Vector(1))
    // Cell.isUncachedFormula: the formula above has never been recalculated
    val loopCell: Cell =
      dirty.sheets.flatMap(_.cells.iterator).headOption.getOrElse(fail("no cell"))
    assert(loopCell.isUncachedFormula)
    assert(wb.sheets.flatMap(_.cells.iterator).forall(!_.isUncachedFormula))
    // an intentional circular model (iterative calculation declared, caches present) that
    // converges is clean; its cycle is reported as a note
    val model = Workbook(
      Sheet("Loop").put(ref"A1", CellValue.Formula("A1/2+1", Some(CellValue.Number(BigDecimal(2)))))
    ).withCalcPr(CalcPr(iterativeCalculation = true))
    val iterative: WorkbookAudit = model.audit
    assert(iterative.isClean, s"$iterative")
    assertEquals(iterative.cycles, Vector.empty)
    assertEquals(iterative.iterativeCycles.map(_.members.size), Vector(1))
    // one that never converges (#934) is a finding, worded as recalc words it
    val diverging: WorkbookAudit = Workbook(
      Sheet("Loop").put(ref"A1", CellValue.Formula("A1+1", Some(CellValue.Number(BigDecimal(1)))))
    ).withCalcPr(CalcPr(iterativeCalculation = true)).audit
    assertEquals(diverging.isClean, false)
    assertEquals(diverging.unconvergedCycles.map(_.members.size), Vector(1))
    assertEquals(diverging.iterativeCycles, Vector.empty)
    // the same cycle without the declaration is a finding
    assertEquals(model.withCalcPr(CalcPr()).audit.cycles.map(_.members.size), Vector(1))

  test(
    "ADR-017 §2.10: the declared precedent view (a range is one node) resolves through the prelude"
  ):
    val data = SheetName.unsafe("Data")
    val wb = Workbook(Sheet("Data").put(ref"A1", 1).put(ref"A2", 2).put(ref"B1", fx"=SUM(A:A)+A2"))
    val graph: QualifiedGraph = QualifiedGraph.of(wb)
    val b1 = QualifiedRef(data, ref"B1")
    val nodes: Vector[QualifiedGraph.Node] = graph.declaredPrecedentsOf(b1)
    assertEquals(nodes.map(_.label), Vector("Data!A:A", "Data!A2"))
    assertEquals(nodes, nodes.sorted(using QualifiedGraph.nodeOrder))
    // a nested enum and case class reached through `export formula.graph.QualifiedGraph`
    val column: Option[QualifiedGraph.DeclaredRange] =
      nodes.collectFirst { case QualifiedGraph.Node.Range(r) => r }
    assertEquals(column.map(_.a1), Some("A:A"))
    assertEquals(column.map(graph.occupiedIn(_).size), Some(2))
    assertEquals(
      graph.declaredPrecedents(b1, 0),
      Vector(
        Vector(
          QualifiedGraph.Node.Range(QualifiedGraph.DeclaredRange.of(data, ref"A1:A1048576")),
          QualifiedGraph.Node.Cell(QualifiedRef(data, ref"A2"))
        )
      )
    )
    assertEquals(graph.rangeCells.keySet.map(_.toString), Set("Data!A:A"))

  // ===== GH-589 (W2.8): scripting completions — one probe per new name =====

  private def tempDir(prefix: String): java.nio.file.Path =
    java.nio.file.Files.createTempDirectory(prefix)

  private def cachedNumber(sheet: Sheet, at: ARef): Option[BigDecimal] =
    sheet.cells.get(at).map(_.value).collect {
      case CellValue.Formula(_, Some(CellValue.Number(n)), _) => n
    }

  test("GH-589: writeChecked caches only the uncached formulas and returns the RecalcResult"):
    // A3 carries a (deliberately wrong) cache another engine wrote; B1 has none.
    val sheet = Sheet("Checked")
      .put(ref"A1", 10)
      .put(ref"A2", 20)
      .put(ref"A3", CellValue.Formula("SUM(A1:A2)", Some(CellValue.Number(BigDecimal(999)))))
      .put(ref"B1", fx"=A1*2")
    val path = tempDir("xl-prelude-wchecked").resolve("checked.xlsx")
    val result: RecalcResult = Excel.writeChecked(Workbook(sheet), path.toString)
    assert(result.isClean, result.summary)
    assertEquals(result.evaluated.values.flatten.map(_._1.toA1).toSet, Set("B1"))
    val loaded = Excel.readSheet(path.toString, "Checked").unsafe
    assertEquals(cachedNumber(loaded, ref"B1"), Some(BigDecimal(20)))
    // the caches-are-truth doctrine: the pre-existing cache is written byte-for-byte
    assertEquals(cachedNumber(loaded, ref"A3"), Some(BigDecimal(999)))
    // the same book through writeRecalculated recomputes A3 as well
    val full = Excel.writeRecalculated(Workbook(sheet), path.toString)
    assertEquals(
      cachedNumber(Excel.readSheet(path.toString, "Checked").unsafe, ref"A3"),
      Some(BigDecimal(30))
    )
    assert(full.isClean)

  test("GH-589: writeChecked and writeRecalculated take RecalcOptions; XLResult overloads resolve"):
    val dir = tempDir("xl-prelude-wchecked-opts")
    val clock = Clock.fixedDate(java.time.LocalDate.of(2026, 9, 7))
    // A seeded Rng is a stateful sequence: each write gets its own so the two runs are comparable.
    def opts: RecalcOptions = RecalcOptions(clock = clock, rng = Rng.seeded(7L))
    val wb =
      Workbook(Sheet("Opts").put(ref"A1", fx"=TODAY()").put(ref"A2", fx"=RANDBETWEEN(1,100)"))
    val checked = Excel.writeChecked(wb, dir.resolve("checked.xlsx").toString, opts)
    val recalculated = Excel.writeRecalculated(wb, dir.resolve("recalc.xlsx").toString, opts)
    val expectedToday = CellValue.DateTime(java.time.LocalDate.of(2026, 9, 7).atStartOfDay())
    assertEquals(checked.evaluated.values.headOption.flatMap(_.get(ref"A1")), Some(expectedToday))
    assertEquals(
      recalculated.evaluated.values.headOption.flatMap(_.get(ref"A1")),
      Some(expectedToday)
    )
    assertEquals(
      checked.evaluated.values.headOption.flatMap(_.get(ref"A2")),
      recalculated.evaluated.values.headOption.flatMap(_.get(ref"A2"))
    )
    // XLResult[Workbook] overloads: Right writes, Left throws before anything lands on disk
    val fromResult = Excel.writeChecked(wb.update("Opts", identity), dir.resolve("r.xlsx").toString)
    assert(fromResult.isClean)
    val fromResultOpts =
      Excel.writeChecked(wb.update("Opts", identity), dir.resolve("ro.xlsx").toString, opts)
    assert(fromResultOpts.isClean)
    val never = dir.resolve("never.xlsx")
    intercept[XLException]:
      Excel.writeChecked(wb.update("Missing", identity), never.toString)
    assert(!java.nio.file.Files.exists(never))

  test("GH-589: writeChecked writes anyway on an uncached failure — errors are data"):
    val sheet = Sheet("Err").put(ref"A1", 2).put(ref"A2", fx"=NOSUCHFN(A1)").put(ref"A3", fx"=A1*3")
    val path = tempDir("xl-prelude-wchecked-err").resolve("partial.xlsx")
    val result = Excel.writeChecked(Workbook(sheet), path.toString)
    assert(!result.isClean)
    assertEquals(result.errors.map(_.ref.toA1), Vector("A2"))
    val loaded = Excel.readSheet(path.toString, "Err").unsafe
    assertEquals(cachedNumber(loaded, ref"A3"), Some(BigDecimal(6)))
    assert(loaded.cells.get(ref"A2").exists(_.isUncachedFormula))

  test("GH-589: readSheet / readMetadata / modifyR resolve through the prelude"):
    val dir = tempDir("xl-prelude-facade")
    val path = dir.resolve("facade.xlsx")
    val wb = Workbook(Sheet("Data").put(ref"A1", 1), Sheet("Summary").put(ref"A1", fx"=Data!A1+1"))
    Excel.writeChecked(wb, path.toString)
    // GH-615: readSheet is an XLResult like the rest of the sync surface — `orExit` unwraps it
    val summary: Sheet = orExit(Excel.readSheet(path.toString, "Summary"))
    assertEquals(summary.name.value, "Summary")
    assertEquals(summary.readTypedOpt[Int](ref"A1"), Some(2))
    val missing: XLResult[Sheet] = Excel.readSheet(path.toString, "Sumary")
    // the candidates are the error's own, so exitMessage renders them as `xl` would
    assertEquals(missing, Left(XLError.SheetNotFound("Sumary", Vector("Data", "Summary"))))
    val err = missing.left.getOrElse(fail("expected Left"))
    assertEquals(err.candidates, Vector("Summary"))
    assert(exitMessage(err).contains("\n  did you mean: Summary\n"), exitMessage(err))
    // GH-615: Workbook.apply / update / remove name the candidates too, so orExit(wb("Sumary"))
    // prints the same "did you mean" line as readSheet and `xl -s`
    val book: Workbook = Excel.read(path.toString)
    assertEquals(book("Sumary"), Left(XLError.SheetNotFound("Sumary", Vector("Data", "Summary"))))
    assertEquals(
      book.update("Sumary", identity).left.map(_.candidates),
      Left(Vector("Summary"))
    )
    val removed: XLResult[Workbook] = book.remove("Sumary")
    assertEquals(
      removed.swap.map(err => exitMessage(err).contains("did you mean: Summary")),
      Right(true)
    )
    val meta: LightMetadata = Excel.readMetadata(path.toString)
    val info: LintSeverity = LintSeverity.Info
    assertEquals(info.slug, "info")
    assert(meta.preservedSheets.isEmpty)
    val preserved = meta.copy(preservedSheets =
      Vector(
        com.tjclp.xl.ooxml.metadata.PreservedSheetInfo(
          SheetName.unsafe("Macro"),
          com.tjclp.xl.ooxml.PreservedSheetKind.Macro,
          "hidden",
          2
        )
      )
    )
    assertEquals(preserved.preservedSheets.map(_.kind.slug), Vector("macro"))
    val infos: Vector[SheetInfo] = meta.sheets
    assertEquals(infos.map(_.name.value), Vector("Data", "Summary"))
    Excel.modifyR(path.toString)(_.update("Data", _.put(ref"B1", "note")))
    assertEquals(
      Excel.readSheet(path.toString, "Data").unsafe.readTypedOpt[String](ref"B1"),
      Some("note")
    )
    intercept[XLException]:
      Excel.modifyR(path.toString)(_.update("Nope", identity))

  test(
    "GH-589: orExit unwraps Right; exitMessage is the CLI's envelope (XLError.renderDiagnostic)"
  ):
    val wb: Workbook = orExit(Workbook.named("Data", "Summary"))
    assertEquals(wb.sheets.map(_.name.value), Vector("Data", "Summary"))
    val sheet: Sheet = orExit(Sheet.named("Dyn"))
    assertEquals(sheet.name.value, "Dyn")
    val required = XLError.SheetRequired("view", Vector("Data", "Summary"))
    val rendered = exitMessage(required)
    // Diagnostics.render in xl-cli prints exactly this for the same error (DiagnosticsSpec pins
    // Diagnostics.render(CliError.fromXLError(e)) == e.renderDiagnostic)
    assertEquals(rendered, required.renderDiagnostic)
    assertEquals(
      rendered,
      "Error: view requires a sheet: pass -s <name> or qualify the ref (Sheet!A1). Available: Data, Summary\n" +
        "  code: SHEET_REQUIRED\n  did you mean: Data, Summary\n  hint: use -s <name> or a qualified ref like 'Name'!A1"
    )
    assertEquals(exitMessage(XLError.Other("boom")), "Error: boom\n  code: OTHER")

  test("GH-589 / GH-465: collapseRows and collapseCols resolve and round-trip through the file"):
    // Whole-row/column spans are runtime-only (the ref macro rejects "2:3" and "E:F");
    // RowSpan/ColSpan.parse put the axis in the type — and orExit unwraps at the edge.
    val rows: RowSpan = orExit(RowSpan.parse("2:3"))
    val cols: ColSpan = orExit(ColSpan.parse("E:F"))
    // the CellRange overloads are XLResult: a range of the wrong axis is refused, never projected
    val colRange: CellRange = orExit("E:F".asRange)
    assert(Sheet("Axis").collapseRows(colRange).isLeft)
    assertEquals(Sheet("Axis").collapseCols(colRange), Right(Sheet("Axis").collapseCols(cols)))
    assert(ColSpan.parse("2:3").isLeft)
    val sheet = Sheet("Outline")
      .put(ref"A1", "Header")
      .put(ref"A2", 1)
      .put(ref"A3", 2)
      .put(ref"A4", fx"=SUM(A2:A3)")
      .collapseRows(rows)
      .collapseCols(cols)
    assert(sheet.getRowProperties(Row.from1(2)).hidden)
    assertEquals(sheet.getRowProperties(Row.from1(3)).outlineLevel, Some(1))
    assert(sheet.getRowProperties(Row.from1(4)).collapsed)
    assert(sheet.getColumnProperties(Column.from0(4)).hidden)
    assert(sheet.getColumnProperties(Column.from0(6)).collapsed)
    val path = tempDir("xl-prelude-outline").resolve("outline.xlsx")
    assert(Excel.writeChecked(Workbook(sheet), path.toString).isClean)
    val loaded = Excel.readSheet(path.toString, "Outline").unsafe
    assert(loaded.getRowProperties(Row.from1(2)).hidden)
    assertEquals(loaded.getRowProperties(Row.from1(2)).outlineLevel, Some(1))
    assert(loaded.getRowProperties(Row.from1(4)).collapsed)
    assert(loaded.getColumnProperties(Column.from0(5)).hidden)
    assert(loaded.getColumnProperties(Column.from0(6)).collapsed)
    // the typed overloads and the inverses resolve too
    val reopened =
      loaded.expandRows(Row.from1(2), Row.from1(3)).expandCols(Column.from0(4), Column.from0(5))
    assert(!reopened.getRowProperties(Row.from1(2)).hidden)
    assert(!reopened.getRowProperties(Row.from1(4)).collapsed)
    assert(!reopened.getColumnProperties(Column.from0(4)).hidden)
    assert(!reopened.getColumnProperties(Column.from0(6)).collapsed)
    assertEquals(reopened.expandRows(rows).expandCols(cols), reopened)

  /**
   * A minimal package whose one `<f>` is `text` — the GH-663 shape (`SUM(A1:A2` opens with Excel's
   * repair prompt). Written by hand: xl's own writer never produces it.
   */
  private def formulaBook(text: String): java.nio.file.Path =
    val main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    val rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    val pkg = "http://schemas.openxmlformats.org/package/2006"
    val parts = Vector(
      "[Content_Types].xml" ->
        s"""<?xml version="1.0" encoding="UTF-8"?><Types xmlns="$pkg/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>""",
      "_rels/.rels" ->
        s"""<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="$pkg/relationships"><Relationship Id="rId1" Type="$rel/officeDocument" Target="xl/workbook.xml"/></Relationships>""",
      "xl/workbook.xml" ->
        s"""<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="$main" xmlns:r="$rel"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>""",
      "xl/_rels/workbook.xml.rels" ->
        s"""<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="$pkg/relationships"><Relationship Id="rId1" Type="$rel/worksheet" Target="worksheets/sheet1.xml"/></Relationships>""",
      "xl/worksheets/sheet1.xml" ->
        s"""<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="$main"><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="A2"><f>$text</f><v>1</v></c></row></sheetData></worksheet>"""
    )
    val path = tempDir("xl-prelude-lint").resolve("formula.xlsx")
    val zip = java.util.zip.ZipOutputStream(java.nio.file.Files.newOutputStream(path))
    try
      parts.foreach { (name, body) =>
        zip.putNextEntry(java.util.zip.ZipEntry(name))
        zip.write(body.getBytes(java.nio.charset.StandardCharsets.UTF_8))
        zip.closeEntry()
      }
    finally zip.close()
    path

  test("GH-674: Excel.lint runs the formula-unparseable rule the CLI runs"):
    val broken = formulaBook("SUM(A1:A2")
    def unparseable(findings: Vector[Finding]): Vector[Finding] =
      findings.filter(_.category == LintCategory.FormulaUnparseable)
    val findings: Vector[Finding] = Excel.lint(broken.toString).unsafe
    val flagged = unparseable(findings)
    assertEquals(flagged.size, 1, findings.mkString("\n"))
    assertEquals(flagged.map(_.severity), Vector(LintSeverity.Repair))
    assert(flagged.exists(_.locator.contains("A2")), flagged.mkString("\n"))
    // the Path overload and the streaming lint agree
    assertEquals(unparseable(Excel.lint(broken).unsafe), flagged)
    assertEquals(unparseable(Excel.lintStream(broken.toString).unsafe), flagged)
    // a complete formula is not a finding; neither is a function the registry lacks (#NAME?)
    assertEquals(unparseable(Excel.lint(formulaBook("SUM(A1:A1)").toString).unsafe), Vector.empty)
    assertEquals(unparseable(Excel.lint(formulaBook("FOOBAR(1)").toString).unsafe), Vector.empty)
    // a book xl writes lints clean end to end
    val clean = tempDir("xl-prelude-lint-clean").resolve("clean.xlsx")
    Excel.write(Workbook(Sheet("S").put(ref"A1", 1).put(ref"A2", fx"=A1*2")), clean.toString)
    assertEquals(Excel.lint(clean.toString).unsafe, Vector.empty)

  test("GH-674: wb.describe lists the print names a read lifts into PageSetup"):
    val authored = Workbook(Sheet("Data").put(ref"A1", 1))
      .withDefinedName("TotalRev", "Data!$B$4")
      .withDefinedName("_xlnm.Print_Area", "Data!$A$1:$B$4", SheetName.unsafe("Data"))
      .unsafe
    val path = tempDir("xl-prelude-describe").resolve("names.xlsx")
    Excel.write(authored, path.toString)
    val loaded = Excel.read(path.toString)
    val names: Vector[DefinedName] = loaded.describe.definedNames
    assertEquals(names.map(_.name), Vector("TotalRev", DefinedName.PrintArea))
    assertEquals(loaded.effectiveDefinedNames, names)
