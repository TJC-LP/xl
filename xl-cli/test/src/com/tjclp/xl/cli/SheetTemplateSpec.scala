package com.tjclp.xl.cli

import java.nio.file.{Files, Path}

import cats.effect.IO
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.cli.commands.SheetTemplate
import com.tjclp.xl.cli.contract.CliHarness
import com.tjclp.xl.io.{ExcelIO, OfficeCrypto}
import com.tjclp.xl.macros.ref
import com.tjclp.xl.protection.CellProtection
import com.tjclp.xl.sheets.{
  ColumnProperties,
  HeaderFooter,
  PageSetup,
  RowProperties,
  Sheet,
  SheetView
}
import com.tjclp.xl.sheets.styleSyntax.*
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.font.Font
import com.tjclp.xl.styles.numfmt.NumFmt
import com.tjclp.xl.styles.units.StyleId
import com.tjclp.xl.workbooks.Workbook
import munit.CatsEffectSuite

class SheetTemplateSpec extends CatsEffectSuite:
  private val excel = ExcelIO.instance[IO]
  private val custom = CellStyle.default
    .withProtection(CellProtection(locked = false, hidden = true))
    .withFont(Font.default.withBold())
    .withNumFmt(NumFmt.Custom("0.00000\" kg\""))
  private val existing = CellStyle.default.withNumFmt(NumFmt.Custom("0.0\" hr\""))
  private val banner = HeaderFooter(oddHeader = Some("&CMonthly report"))
  private val merged = CellRange(ref"A1", ref"C1")

  private def tmp(): Path =
    val path = Files.createTempFile("sheet-template-", ".xlsx")
    path.toFile.deleteOnExit()
    path

  private val report = Workbook(
    Sheet("Data")
      .put(ref"A1", CellValue.Number(BigDecimal(42)))
      .withCellStyle(ref"A1", existing)
  )
  private val template = Workbook(
    Sheet("Summary")
      .put(ref"A1", CellValue.Text("private header"))
      .put(ref"B2", CellValue.Formula("=1+1", Some(CellValue.Number(BigDecimal(2)))))
      .put(ref"D2", CellValue.Text("unformatted data"))
      .withCellStyle(ref"A1", custom)
      .withCellStyle(ref"B2", custom)
      .withCellStyle(ref"B3", custom)
      .setColumnProperties(ref"E1".col, ColumnProperties(width = Some(24)))
      .setRowProperties(ref"A7".row, RowProperties(height = Some(32), hidden = true))
      .withColumnStyle(ref"E1".col, custom)
      .withRowStyle(ref"A7".row, custom)
      .freezeAt(ref"B2")
      .withViewSettings(SheetView(showGridLines = false, zoomScale = Some(85)))
      .withPageSetup(
        PageSetup(printArea = Some(merged), repeatRows = Some(1 -> 1), headerFooter = Some(banner))
      )
      .copy(mergedRanges = Set(merged))
  )

  private def style(sheet: Sheet, at: ARef): CellStyle =
    sheet
      .effectiveStyleId(at)
      .flatMap(sheet.styleRegistry.get)
      .getOrElse(fail(s"Missing style at ${at.toA1}"))

  test("copy-sheet --from remaps custom formats on styled blanks and axes, omitting content") {
    val from = tmp()
    val in = tmp()
    val out = tmp()
    for
      _ <- excel.write(report, in)
      _ <- excel.write(template, from)
      before <- IO.blocking(Files.readAllBytes(from).toVector)
      prior <- IO.blocking(Files.readAllBytes(in).toVector)
      run <- CliHarness.run(
        "--json",
        "-f",
        in.toString,
        "-o",
        out.toString,
        "copy-sheet",
        "summary",
        "--from",
        from.toString,
        "--styles-only",
        "--as",
        "Report"
      )
      _ = assertEquals(run.exit, 0, run.stdout + run.stderr)
      _ = assert(run.stdout.contains("TEMPLATE_STYLES_ONLY"), run.stdout)
      original <- excel.read(from)
      saved <- excel.read(out)
    yield
      assertEquals(Files.readAllBytes(from).toVector, before)
      assertEquals(Files.readAllBytes(in).toVector, prior)
      assertEquals(saved.sheets.map(_.name.value), Vector("Data", "Report"))
      val target = saved.sheets(1)
      assertEquals(saved.sheets(0)(ref"A1").value, CellValue.Number(BigDecimal(42)))
      assertEquals(style(saved.sheets(0), ref"A1").numFmt, existing.numFmt)
      assert(target.cells.iterator.forall(_.value == CellValue.Empty))
      assert(!target.cells.contains(ref"D2"))
      for address <- List(ref"A1", ref"B2", ref"B3", ref"E4", ref"F7") do
        assertEquals(style(target, address).numFmt, custom.numFmt)
        assert(style(target, address).font.bold)
        assertEquals(style(original.sheets(0), address).protection, custom.protection)
        assertEquals(style(target, address).protection, None)
      assertEquals(target.pageSetup.flatMap(_.headerFooter).flatMap(_.oddHeader), banner.oddHeader)
      assertEquals(target.mergedRanges, Set(merged))
      assertEquals(target.getColumnProperties(ref"E1".col).width, Some(24.0))
      assert(target.getRowProperties(ref"A7".row).hidden)
      assertEquals(target.getRowProperties(ref"A7".row).height, Some(32.0))
      assert(target.freezePane.nonEmpty)
      assert(target.viewSettings.exists(v => !v.showGridLines && v.zoomScale.contains(85)))
      assertEquals(target.pageSetup.flatMap(_.repeatRows), Some(1 -> 1))
      assertEquals(target.pageSetup.flatMap(_.printArea).map(_.toA1), Some(merged.toA1))
  }

  test("styles-only keeps General overrides in formatted rows and columns after saving") {
    val percent = CellStyle.default.withNumFmt(NumFmt.Percent)
    val source = Sheet("Summary")
      .put(ref"A2", CellValue.Text("private"))
      .put(ref"B1", CellValue.Formula("=1+1", Some(CellValue.Number(BigDecimal(2)))))
      .put(ref"D1", CellValue.Text("ordinary"))
      .withRowStyle(ref"A2".row, percent)
      .withColumnStyle(ref"B1".col, percent)
    val from = tmp()
    val in = tmp()
    for
      _ <- excel.write(Workbook(source), from)
      _ <- excel.write(report, in)
      original <- excel.read(from)
      run <- CliHarness.run(
        "-f",
        in.toString,
        "-i",
        "copy-sheet",
        "Summary",
        "--from",
        from.toString,
        "--styles-only"
      )
      _ = assertEquals(run.exit, 0, run.stderr)
      saved <- excel.read(in)
    yield
      val target = saved.sheets(1)
      for at <- List(ref"A2", ref"B1") do
        assertEquals(original.sheets(0).effectiveStyleId(at), None)
        assertEquals(target.effectiveStyleId(at), None, at.toA1)
        assertEquals(target(at).value, CellValue.Empty)
      for at <- List(ref"C2", ref"B3") do assertEquals(style(target, at).numFmt, NumFmt.Percent)
      assert(!target.cells.contains(ref"D1"))
  }

  test("a protected template uses the input password without protecting the plain destination") {
    val original = tmp()
    val from = tmp()
    val in = tmp()
    val key = "synthetic template test"
    def run(vars: Map[String, String]) =
      CliIO.capturing("").flatMap { (io, output) =>
        Cli
          .run(
            List(
              "-f",
              in.toString,
              "-i",
              "copy-sheet",
              "Summary",
              "--from",
              from.toString,
              "--styles-only"
            ),
            io.copy(environment = vars.get)
          )
          .flatMap(exit => output.map((out, err) => (exit.code, out + err)))
      }
    for
      _ <- excel.write(template, original)
      _ <- excel.write(report, in)
      encrypted <- OfficeCrypto.encryptPackage[IO](original, from, key.toCharArray)
      _ = assertEquals(encrypted, Right(()))
      prior <- IO.blocking(Files.readAllBytes(in).toVector)
      missing <- run(Map.empty)
      _ = assertEquals(Files.readAllBytes(in).toVector, prior)
      supplied <- run(Map("XL_INPUT_PASSWORD" -> key))
      _ = assert(!missing._2.contains(key) && !supplied._2.contains(key))
      _ = assertEquals(
        (missing._1, missing._2.contains("XL_INPUT_PASSWORD"), supplied._1),
        (3, true, 0)
      )
      saved <- excel.read(in)
    yield
      assertEquals(saved.sheets.map(_.name.value), Vector("Data", "Summary"))
      assertEquals(style(saved.sheets(1), ref"A1").numFmt, custom.numFmt)
      assertEquals(saved.sheets(1)(ref"A1").value, CellValue.Empty)
  }

  test("a raised size limit admits the destination and style template together") {
    val in = tmp()
    val from = tmp()
    val out = tmp()
    def run(heap: Long) =
      IO(MemoryGuard.Seams.heap.updateAndGet(_ + (in -> heap))).void.bracket { _ =>
        CliHarness.run(
          "--json",
          "-f",
          in.toString,
          "-o",
          out.toString,
          "--max-size",
          "0",
          "copy-sheet",
          "Data",
          "--from",
          from.toString,
          "--styles-only",
          "--as",
          "Report"
        )
      }(_ => IO(MemoryGuard.Seams.heap.updateAndGet(_ - in)).void)
    for
      _ <- excel.write(report, in)
      _ <- IO.blocking(Files.write(from, Files.readAllBytes(in)))
      fp <- MemoryGuard.footprint(in)
      _ = assert(fp.atLeast > 0 && fp.upTo > fp.atLeast)
      refused <- run(fp.atLeast * 2 - 1)
      size <- IO.blocking(Files.size(out))
      warned <- run(fp.atLeast + fp.upTo)
    yield
      assertEquals(
        (refused.exit, warned.exit, warned.stdout.contains("MEMORY_PRESSURE")),
        (3, 0, true)
      )
      assert(refused.stdout.contains("RESOURCE_LIMIT"))
      assertEquals(size, 0L)
      val warnings =
        ujson.read(warned.stdout)("warnings").arr.filter(_("code").str == "MEMORY_PRESSURE")
      assertEquals(warnings.size, 1)
      val message = warnings.headOption.map(_("message").str).getOrElse("")
      assert(message.contains(in.toString) && message.contains(from.toString))
  }

  test("a styles-only import can use the original name and an in-place destination") {
    val from = tmp()
    val in = tmp()
    for
      _ <- excel.write(report, in)
      _ <- excel.write(template, from)
      run <- CliHarness.run(
        "-f",
        in.toString,
        "-i",
        "copy-sheet",
        "Summary",
        "--styles-only",
        "--from",
        from.toString
      )
      _ = assertEquals(run.exit, 0, run.stderr)
      saved <- excel.read(in)
    yield
      assertEquals(saved.sheets.map(_.name.value), Vector("Data", "Summary"))
      assertEquals(saved.activeSheetIndex, 0)
      assertEquals(saved.getSheetState(saved.sheets(1).name), None)
  }

  test("invalid requests preserve an existing output and never overwrite the template") {
    val from = tmp()
    val in = tmp()
    val out = tmp()
    def run(target: Path, name: String, opts: String*) =
      CliHarness.run(
        (List("--json", "-f", in.toString, "-o", target.toString, "copy-sheet", name) ++ opts),
        ""
      )
    val args = List("--from", from.toString, "--styles-only")
    for
      _ <- excel.write(report, in)
      _ <- excel.write(template, from)
      _ <- IO.blocking(Files.writeString(out, "untouched"))
      before <- IO.blocking(Files.readAllBytes(from).toVector)
      duplicate <- run(out, "Summary", (args ++ List("--as", "DATA"))*)
      missing <- run(out, "Missing", args*)
      badFile <- run(out, "Summary", "--from", from.toString + ".missing", "--styles-only")
      refused <- run(out, "Summary", "--from", from.toString)
      wrong <- run(out, "Summary", "Name", "--styles-only")
      both <- run(out, "Summary", ("Name" :: args)*)
      same <- run(from, "Summary", args*)
    yield
      assert(duplicate.stdout.contains("DUPLICATE_SHEET"), duplicate.stdout)
      assert(missing.stdout.contains("SHEET_NOT_FOUND"), missing.stdout)
      assert(badFile.stdout.contains("IO_READ"), badFile.stdout)
      List(refused, wrong, both, same).foreach(r => assertEquals(r.exit, 2, r.stdout + r.stderr))
      assertEquals(Files.readString(out), "untouched")
      assertEquals(Files.readAllBytes(from).toVector, before)
  }

  test("map modeled border edges without keeping template XML") {
    import com.tjclp.xl.styles.border.{Border, BorderSide, BorderStyle}
    val edge = BorderSide(style = BorderStyle.Thin)
    val tagged =
      Border(left = edge, sourceXml = Some("<border outline=\"0\"><left style=\"thin\"/></border>"))
    val original = Sheet("Borders").withCellStyle(ref"A1", custom.copy(border = tagged))
    val result =
      SheetTemplate.append(report, original, original.name).fold(e => fail(e.message), identity)
    val copied = style(result.sheets(1), ref"A1")
    IO(assertEquals(copied.border, Border(left = edge)))
  }

  test("missing source style ids fail instead of silently reverting to the default style") {
    val broken = Sheet("Broken").put(Cell(ref"A1", styleId = Some(StyleId(99))))
    IO(assert(SheetTemplate.append(report, broken, broken.name).isLeft))
  }

  test("the two positional arguments still copy values inside the workbook") {
    val in = tmp()
    val out = tmp()
    for
      _ <- excel.write(report, in)
      run <- CliHarness.run(
        "-f",
        in.toString,
        "-o",
        out.toString,
        "copy-sheet",
        "Data",
        "Duplicate"
      )
      _ = assertEquals(run.exit, 0, run.stderr)
      saved <- excel.read(out)
    yield assertEquals(saved.sheets(1)(ref"A1").value, CellValue.Number(BigDecimal(42)))
  }
