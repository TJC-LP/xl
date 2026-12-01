package com.tjclp.xl.cli

import java.nio.file.{Files, Path}
import java.util.zip.{ZipEntry, ZipFile, ZipOutputStream}

import cats.effect.IO
import cats.syntax.all.*
import munit.CatsEffectSuite

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.CellRange
import com.tjclp.xl.cells.{CellValue, Hyperlink}
import com.tjclp.xl.cli.contract.{CliHarness, CliRun}
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.macros.ref
import com.tjclp.xl.sheets.{RangeHyperlink, RangeHyperlinks}

/**
 * #952: polish from the 0.28.0 dogfood. The merge rules in `merge --help`, the merge summary naming
 * the moved value and the readers it broke, one-cell range-link fragments written as Excel writes
 * them, defined names spelled with the tabs' own case, `NO_CHANGE` for a merge that changes
 * nothing, `--version --json`'s verb, and `SHEET_AUTOSELECTED` only for a batch that uses the
 * default sheet.
 */
class Gh952PolishSpec extends CatsEffectSuite:

  private val excel = ExcelIO.instance[IO]
  private val url = "https://example.net/"
  private val sheetPart = "xl/worksheets/sheet1.xml"

  private def tmp(tag: String): Path =
    val p = Files.createTempFile(s"gh952-$tag-", ".xlsx")
    p.toFile.deleteOnExit()
    p

  private def written(wb: Workbook, tag: String): IO[Path] =
    val p = tmp(tag)
    excel.write(wb, p).as(p)

  private def entryText(path: Path, name: String): String =
    val zip = new ZipFile(path.toFile)
    try
      val is = zip.getInputStream(zip.getEntry(name))
      try new String(is.readAllBytes(), "UTF-8")
      finally is.close()
    finally zip.close()

  private def warningCodes(run: CliRun): Vector[String] =
    ujson.read(run.stdout)("warnings").arr.map(_("code").str).toVector

  private def hyperlinkRefs(xml: String): List[String] =
    """<hyperlink [^>]*ref="([^"]+)"""".r.findAllMatchIn(xml).map(_.group(1)).toList

  // ===== merge help and summary =====

  test("merge --help states Excel's merge rules; unmerge --help says what it selects") {
    for
      merge <- CliHarness.run("merge", "--help")
      unmerge <- CliHarness.run("unmerge", "--help")
    yield
      assertEquals(merge.exit, 0, merge.stderr)
      List("RULES", "upper-left", "#REF!", "#SPILL!", "single cell").foreach(word =>
        assert(merge.stdout.contains(word), s"missing '$word':\n${merge.stdout}")
      )
      assert(unmerge.stdout.contains("Every merged area the range touches"), unmerge.stdout)
  }

  test("the merge summary names the moved value and the readers that became #REF!") {
    val data = Sheet("Data")
      .put(ref"A2", CellValue.Number(5))
      .put(ref"C1", CellValue.Formula("A1"))
      .put(ref"C2", CellValue.Formula("A2"))
    val other = Sheet("Other").put(ref"B1", CellValue.Formula("Data!A1"))
    for
      src <- written(Workbook(Vector(data, other)), "merge-src")
      out = tmp("merge-out")
      run <- CliHarness.run("-f", src.toString, "-s", "Data", "-o", out.toString, "merge", "A1:A3")
      wb <- excel.read(out)
    yield
      assertEquals(run.exit, 0, run.stderr)
      val summary = run.stdout.linesIterator.next()
      assertEquals(
        summary,
        "Merged: A1:A3; moved A2 to A1; 2 formulas now read #REF!: C1, Other!B1",
        run.stdout
      )
      val sheet = wb.sheets.head
      assertEquals(
        sheet(ref"C2").value match
          case CellValue.Formula(text, _, _) => text
          case other => other.toString
        ,
        "A1"
      )
  }

  test("a merge that moves nothing keeps the plain summary") {
    for
      src <- written(Workbook(Sheet("Data").put(ref"A1", CellValue.Text("Title"))), "plain")
      out = tmp("plain-out")
      run <- CliHarness.run("-f", src.toString, "-o", out.toString, "merge", "A1:D1")
    yield
      assertEquals(run.exit, 0, run.stderr)
      assertEquals(run.stdout.linesIterator.next(), "Merged: A1:D1")
  }

  // ===== NO_CHANGE =====

  test("NO_CHANGE: a single-cell merge, an already merged area, an unmerge of nothing") {
    val sheet = Sheet("Data").put(ref"A1", CellValue.Text("x")).merge(CellRange(ref"B1", ref"C1"))
    for
      src <- written(Workbook(sheet), "nochange")
      out = tmp("nochange-out")
      single <- CliHarness.run("-f", src.toString, "-o", out.toString, "--json", "merge", "A1")
      again <- CliHarness.run("-f", src.toString, "-o", out.toString, "--json", "merge", "B1:C1")
      none <- CliHarness.run("-f", src.toString, "-o", out.toString, "--json", "unmerge", "E1:F2")
      real <- CliHarness.run("-f", src.toString, "-o", out.toString, "--json", "merge", "A3:B3")
    yield
      List(single, again, none, real).foreach(r => assertEquals(r.exit, 0, r.stdout))
      List(single, again, none).foreach(r =>
        assert(warningCodes(r).contains("NO_CHANGE"), r.stdout)
      )
      assert(!warningCodes(real).contains("NO_CHANGE"), real.stdout)
  }

  test("NO_CHANGE: a batch merge op of one cell, in memory and streamed") {
    val ops = """[{"op":"merge","range":"A1"},{"op":"put","ref":"B1","value":1}]"""
    for
      src <- written(Workbook(Sheet("Data").put(ref"A1", CellValue.Text("x"))), "batch-nc")
      out = tmp("batch-nc-out")
      mem <- CliHarness.run(
        List("-f", src.toString, "-o", out.toString, "--json", "batch", "-"),
        ops
      )
      streamed <- CliHarness.run(
        List("-f", src.toString, "-o", out.toString, "--json", "--stream", "batch", "-"),
        ops
      )
    yield List(mem, streamed).foreach { r =>
      assertEquals(r.exit, 0, r.stdout)
      assert(warningCodes(r).contains("NO_CHANGE"), r.stdout)
    }
  }

  // ===== --version --json =====

  test("--version --json is the envelope of the verb 'version'") {
    CliHarness.run("--version", "--json").map { run =>
      assertEquals(run.exit, 0, run.stderr)
      val json = ujson.read(run.stdout)
      assertEquals(json("verb"), ujson.Str("version"))
      assert(json("data")("version").str.nonEmpty, run.stdout)
    }
  }

  // ===== SHEET_AUTOSELECTED for batch =====

  test("SHEET_AUTOSELECTED: a batch announces it only when an op lands on the default sheet") {
    val qualified =
      """[{"op":"put","sheet":"Data","ref":"A1","value":1},
        |{"op":"put","ref":"Data!B1","value":2}]""".stripMargin
    val bare = """[{"op":"put","ref":"A1","value":1}]"""
    val noRef = """[{"op":"colwidth","col":"A","width":12}]"""
    def batch(src: Path, ops: String, stream: Boolean): IO[CliRun] =
      CliHarness.run(
        List("-f", src.toString, "-o", tmp("auto-out").toString, "--json") ++
          (if stream then List("--stream") else Nil) ++ List("batch", "-"),
        ops
      )
    for
      src <- written(Workbook(Sheet("Data").put(ref"A1", CellValue.Text("x"))), "auto")
      runs <- List(false, true).flatTraverse { stream =>
        List(qualified, bare).traverse(ops => batch(src, ops, stream).map(r => (stream, ops, r)))
      }
      widths <- batch(src, noRef, stream = false)
      workbookOps <- batch(src, """[{"op":"add-sheet","name":"More"}]""", stream = false)
    yield
      runs.foreach { (stream, ops, r) =>
        assertEquals(r.exit, 0, r.stdout)
        val announced = warningCodes(r).contains("SHEET_AUTOSELECTED")
        assertEquals(announced, ops == bare, s"stream=$stream ops=$ops\n${r.stdout}")
      }
      assert(warningCodes(widths).contains("SHEET_AUTOSELECTED"), widths.stdout)
      assertEquals(workbookOps.exit, 0, workbookOps.stdout)
      assert(!warningCodes(workbookOps).contains("SHEET_AUTOSELECTED"), workbookOps.stdout)
  }

  // ===== defined names =====

  test("name add and batch define-name store the tab's own spelling of a sheet qualifier") {
    for
      src <- written(Workbook(Sheet("Data").put(ref"B2", CellValue.Number(3))), "names")
      viaVerb = tmp("names-verb")
      viaBatch = tmp("names-batch")
      verb <- CliHarness.run(
        "-f",
        src.toString,
        "-o",
        viaVerb.toString,
        "name",
        "add",
        "Rate",
        "data!$B$2"
      )
      batch <- CliHarness.run(
        List("-f", src.toString, "-o", viaBatch.toString, "batch", "-"),
        """[{"op":"define-name","name":"Rate","refersTo":"data!$B$2"}]"""
      )
      a <- excel.read(viaVerb)
      b <- excel.read(viaBatch)
    yield
      assertEquals(verb.exit, 0, verb.stderr)
      assertEquals(batch.exit, 0, batch.stderr)
      assert(verb.stdout.contains("-> Data!$B$2"), verb.stdout)
      List(a, b).foreach { wb =>
        val formulas = wb.metadata.definedNames.filter(_.name == "Rate").map(_.formula)
        assertEquals(formulas, Vector("Data!$B$2"))
      }
  }

  // ===== one-cell range-link fragments =====

  test("clearing the middle of a range link writes the one-cell ends as A1 and A5") {
    val linked = tmp("hl-linked")
    val cleared = tmp("hl-cleared")
    for
      src <- written(Workbook(Sheet("Data").put(ref"A1", CellValue.Text("Top"))), "hl")
      _ <- CliHarness.run(
        List("-f", src.toString, "-o", linked.toString, "batch", "-"),
        s"""[{"op":"hyperlink","ref":"A1:A5","target":"$url"}]"""
      )
      r <- CliHarness.run(
        List("-f", linked.toString, "-o", cleared.toString, "batch", "-"),
        """[{"op":"hyperlink","ref":"A2:A4"}]"""
      )
      wb <- excel.read(cleared)
    yield
      assertEquals(r.exit, 0, r.stderr)
      assertEquals(hyperlinkRefs(entryText(cleared, sheetPart)).sorted, List("A1", "A5"))
      val s = wb.sheets.head
      assertEquals(s.hyperlinkAt(ref"A1"), Some(Hyperlink(url)))
      assertEquals(s.hyperlinkAt(ref"A5"), Some(Hyperlink(url)))
      assertEquals(s.hyperlinkAt(ref"A3"), None)
  }

  test("a range link with a tooltip keeps the A1:A1 form, so the tooltip reads back") {
    val link = RangeHyperlink(CellRange(ref"A1", ref"A5"), Hyperlink(url), tooltip = Some("tip"))
    val sheet = Sheet("Data")
      .copy(rangeHyperlinks = RangeHyperlinks(link))
      .removeHyperlinks(CellRange(ref"A2", ref"A4"))
    for
      out <- written(Workbook(sheet), "hl-tip")
      wb <- excel.read(out)
    yield
      assertEquals(hyperlinkRefs(entryText(out, sheetPart)).sorted, List("A1:A1", "A5:A5"))
      val tips = wb.sheets.head.rangeHyperlinks.toVector.map(_.tooltip).distinct
      assertEquals(tips, Vector(Some("tip")))
  }

  /** `src` with the first sheet's XML rewritten by `edit`. */
  private def patchedSheet(src: Path, edit: String => String): IO[Path] =
    patchedPart(src, sheetPart, edit)

  /** `src` with the part `name` rewritten by `edit`. */
  private def patchedPart(src: Path, name: String, edit: String => String): IO[Path] =
    val out = tmp("patched")
    IO.blocking {
      val in = new ZipFile(src.toFile)
      val zip = new ZipOutputStream(Files.newOutputStream(out))
      try
        in.entries().asIterator().forEachRemaining { e =>
          val bytes = in.getInputStream(e).readAllBytes()
          val body =
            if e.getName != name then bytes
            else edit(new String(bytes, "UTF-8")).getBytes("UTF-8")
          zip.putNextEntry(new ZipEntry(e.getName))
          zip.write(body)
          zip.closeEntry()
        }
      finally
        zip.close()
        in.close()
      out
    }

  test("review: a range link with a location next to its r:id keeps A1:A1 and its location") {
    val linked = tmp("loc-linked")
    val cleared = tmp("loc-cleared")
    val again = tmp("loc-again")
    for
      src <- written(Workbook(Sheet("Data").put(ref"A1", CellValue.Text("Top"))), "loc")
      _ <- CliHarness.run(
        List("-f", src.toString, "-o", linked.toString, "batch", "-"),
        s"""[{"op":"hyperlink","ref":"A1:A5","target":"$url"}]"""
      )
      withLocation <- patchedSheet(
        linked,
        _.replace("""<hyperlink ref="A1:A5" """, """<hyperlink ref="A1:A5" location="Sheet2!B3" """)
      )
      r <- CliHarness.run(
        List("-f", withLocation.toString, "-o", cleared.toString, "batch", "-"),
        """[{"op":"hyperlink","ref":"A2:A4"}]"""
      )
      r2 <- CliHarness.run("-f", cleared.toString, "-o", again.toString, "put", "B1", "1")
    yield
      assert(entryText(withLocation, sheetPart).contains("location=\"Sheet2!B3\""))
      assertEquals(r.exit, 0, r.stderr)
      assertEquals(r2.exit, 0, r2.stderr)
      assertEquals(hyperlinkRefs(entryText(cleared, sheetPart)).sorted, List("A1:A1", "A5:A5"))
      val xml = entryText(again, sheetPart)
      assertEquals(hyperlinkRefs(xml).sorted, List("A1:A1", "A5:A5"))
      assertEquals("location=\"Sheet2!B3\"".r.findAllMatchIn(xml).size, 2, xml)
  }

  test("review: a batch op on whole columns or rows announces SHEET_AUTOSELECTED") {
    for
      src <- written(Workbook(Sheet("Data").put(ref"A1", CellValue.Text("x"))), "whole")
      run <- CliHarness.run(
        List("-f", src.toString, "-o", tmp("whole-out").toString, "--json", "batch", "-"),
        s"""[{"op":"hyperlink","ref":"A:A","target":"$url"}]"""
      )
    yield
      assertEquals(run.exit, 0, run.stdout)
      assert(warningCodes(run).contains("SHEET_AUTOSELECTED"), run.stdout)
  }

  test("review: a range link to a relative file keeps A1:A1 and its r:id across saves") {
    val linked = tmp("rel-linked")
    val cleared = tmp("rel-cleared")
    val again = tmp("rel-again")
    val rels = "xl/worksheets/_rels/sheet1.xml.rels"
    for
      src <- written(Workbook(Sheet("Data").put(ref"A1", CellValue.Text("Top"))), "rel")
      _ <- CliHarness.run(
        List("-f", src.toString, "-o", linked.toString, "batch", "-"),
        s"""[{"op":"hyperlink","ref":"A1:A5","target":"$url"}]"""
      )
      relative <- patchedPart(linked, rels, _.replace(s"Target=\"$url\"", "Target=\"Book2.xlsx\""))
      r <- CliHarness.run(
        List("-f", relative.toString, "-o", cleared.toString, "batch", "-"),
        """[{"op":"hyperlink","ref":"A2:A4"}]"""
      )
      r2 <- CliHarness.run("-f", cleared.toString, "-o", again.toString, "put", "B1", "1")
    yield
      assert(entryText(relative, rels).contains("Target=\"Book2.xlsx\""), entryText(relative, rels))
      assertEquals(r.exit, 0, r.stderr)
      assertEquals(r2.exit, 0, r2.stderr)
      val xml = entryText(again, sheetPart)
      assertEquals(hyperlinkRefs(xml).sorted, List("A1:A1", "A5:A5"), xml)
      assert(!xml.contains("location=\"Book2.xlsx\""), xml)
      assert(entryText(again, rels).contains("Target=\"Book2.xlsx\""), entryText(again, rels))
  }
