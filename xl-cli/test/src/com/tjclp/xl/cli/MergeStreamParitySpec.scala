package com.tjclp.xl.cli

import java.nio.file.{Files, Path}

import cats.effect.IO
import cats.effect.unsafe.implicits.global

import com.tjclp.xl.{*, given}
import com.tjclp.xl.cli.contract.{CliHarness, CliRun}
import com.tjclp.xl.io.ExcelIO

import munit.FunSuite

/**
 * GH-935 review 2: a streamed batch merge either writes exactly the file the in-memory batch writes
 * (values, formulas, merged areas, hyperlinks), or it refuses with no output file. Never a
 * different file. Plus the review's repros for blocked spills, unmerge re-spilling and legacy
 * arrays.
 */
class MergeStreamParitySpec extends FunSuite:

  override val munitTimeout = scala.concurrent.duration.Duration(180, "s")

  private def withDir[A](f: Path => A): A =
    val dir = Files.createTempDirectory("merge-stream-parity")
    try f(dir)
    finally
      Files.list(dir).forEach(p => Files.deleteIfExists(p))
      Files.deleteIfExists(dir)

  private def num(n: Int): CellValue = CellValue.Number(BigDecimal(n))
  private def text(s: String): CellValue = CellValue.Text(s)
  private def f(t: String, cache: Option[CellValue] = None): CellValue = CellValue.Formula(t, cache)
  private def at(a1: String): ARef = ARef.parse(a1).fold(e => fail(e), identity)
  private def rng(a1: String): CellRange = CellRange.parse(a1).fold(e => fail(e), identity)

  private def write(wb: Workbook, path: Path): Unit =
    ExcelIO.instance[IO].write(wb, path).unsafeRunSync()

  private def read(path: Path): Sheet =
    ExcelIO.instance[IO].read(path).unsafeRunSync().sheets.headOption.getOrElse(fail("no sheet"))

  private def run(args: String*): CliRun = CliHarness.run(args*).unsafeRunSync()

  private def runIn(stdin: String, args: String*): CliRun =
    CliHarness.run(args.toList, stdin).unsafeRunSync()

  /** What a reader of the file sees: every non-empty value or formula text, merges, links. */
  private def observed(s: Sheet): (Map[String, String], Set[String], Map[String, String]) =
    val values = s.cells.iterator
      .filter(_.value != CellValue.Empty)
      .map { c =>
        c.ref.toA1 -> (c.value match
          case CellValue.Formula(t, _, _) => s"=$t"
          case v => v.toString)
      }
      .toMap
    val linked = (s.cells.iterator.map(_.ref) ++ s.rangeHyperlinks.iterator.flatMap(_.range.cells))
      .flatMap(r => s.hyperlinkAt(r).map(l => r.toA1 -> l.toString))
      .toMap
    (values, s.mergedRanges.map(_.toA1), linked)

  private def sheet(cells: (String, CellValue)*): Sheet =
    cells.foldLeft(Sheet("Sheet1"))((s, kv) => s.put(at(kv._1), kv._2))

  /** name, the book, the batch, whether the stream must refuse, the in-memory expectations */
  private final case class Scenario(
    name: String,
    book: Sheet,
    ops: String,
    streamRefuses: Boolean,
    memoryRefuses: Boolean = false,
    check: Sheet => Unit = _ => ()
  )

  private val dyn = FormulaKind.dynamicArray(CellRange(ARef.from1(3, 1), ARef.from1(3, 3)))

  private val scenarios = Vector(
    Scenario(
      "a merge that grows over an existing merge moves a value (src.xlsx)",
      sheet("A2" -> text("keep"), "E1" -> f("A2", Some(text("keep"))))
        .copy(mergedRanges = Set(rng("B1:C3"))),
      """[{"op":"merge","range":"A1:B1"}]""",
      streamRefuses = true,
      check = s => {
        assertEquals(s(at("A1")).value, text("keep"))
        assertEquals(s.mergedRanges, Set(rng("A1:C3")))
        assertEquals(
          s(at("E1")).value match { case CellValue.Formula(t, _, _) => t; case o => o.toString },
          "A1"
        )
      }
    ),
    Scenario(
      "a merge that grows to a filled upper-left cell (src2.xlsx)",
      sheet("A2" -> text("top"), "A3" -> text("x")).copy(mergedRanges = Set(rng("B2:B3"))),
      """[{"op":"merge","range":"A3:B3"}]""",
      streamRefuses = false,
      check = s => {
        assertEquals(s(at("A2")).value, text("top"))
        assertEquals(s.cells.get(at("A3")).map(_.value).getOrElse(CellValue.Empty), CellValue.Empty)
        assertEquals(s.mergedRanges, Set(rng("A2:B3")))
      }
    ),
    Scenario(
      "a plain merge with a filled anchor and a reader of the cleared cell",
      sheet("A1" -> num(1), "B1" -> num(2), "D1" -> f("SUM(A1:B1)", Some(num(3)))),
      """[{"op":"merge","range":"A1:B1"}]""",
      streamRefuses = true,
      check = s => assertEquals(cache(s, "D1"), Some(num(1)))
    ),
    Scenario(
      "a merge that clears a cell read by a cached call to a function xl lacks (#1125)",
      sheet(
        "A1" -> num(1),
        "B1" -> num(2),
        "D1" -> f("SIN(B1)", Some(num(7))),
        "E1" -> f("MYADDIN(B1)", Some(num(8)))
      ),
      """[{"op":"merge","range":"A1:B1"}]""",
      streamRefuses = true,
      // in memory the edit lifts the pin: the stale values are gone, not written back
      check = s => List("D1", "E1").foreach(ref => assertEquals(cache(s, ref), None, ref))
    ),
    Scenario(
      "a data-table record's TABLE(...) text is not an unknown call: the merge goes through (#1125)",
      sheet(
        "A1" -> num(1),
        "B1" -> num(2),
        "C3" -> num(5),
        "D3" -> CellValue.dataTable(
          FormulaKind.DataTable(
            ref = rng("D3:D3"),
            dt2D = false,
            dtr = false,
            r1 = Some(at("A1")),
            r2 = None
          ),
          Some(num(9))
        )
      ),
      """[{"op":"merge","range":"A1:B1"}]""",
      streamRefuses = false,
      check = s => assertEquals(cache(s, "D3"), Some(num(9)))
    ),
    Scenario(
      "two merges in one batch, the second growing over the first",
      sheet("A1" -> num(1), "C1" -> num(3), "C2" -> num(4)),
      """[{"op":"merge","range":"A1:B1"},{"op":"merge","range":"B1:C2"}]""",
      streamRefuses = false,
      check = s => assertEquals(s.mergedRanges, Set(rng("A1:C2")))
    ),
    Scenario(
      "a merge elsewhere keeps the file's merges",
      sheet("E1" -> num(1)).copy(mergedRanges = Set(rng("B1:C2"))),
      """[{"op":"merge","range":"E1:F1"}]""",
      streamRefuses = false
    ),
    Scenario(
      "a merge over a dynamic spill",
      sheet(
        "C1" -> CellValue.Formula("SEQUENCE(3,1)", Some(num(1)), dyn),
        "C2" -> num(2),
        "C3" -> num(3)
      ),
      """[{"op":"merge","range":"B2:C3"}]""",
      streamRefuses = true
    ),
    Scenario(
      "a merge over a legacy array is refused by both",
      sheet(
        "A2" -> CellValue
          .Formula("SEQUENCE(2)", Some(num(1)), FormulaKind.ArrayFormula(rng("A2:A3"))),
        "A3" -> num(2)
      ),
      """[{"op":"merge","range":"A1:A3"}]""",
      streamRefuses = true,
      memoryRefuses = true
    ),
    Scenario(
      "a merge hiding a linked cell",
      sheet("A1" -> num(1))
        .put(Cell(at("B1"), text("x"), hyperlink = Some(Hyperlink("https://example.com")))),
      """[{"op":"merge","range":"A1:B1"}]""",
      streamRefuses = true
    )
  )

  for sc <- scenarios do
    test(s"GH-935 review 2 parity: ${sc.name}") {
      withDir { dir =>
        val in = dir.resolve("in.xlsx")
        val mem = dir.resolve("mem.xlsx")
        val str = dir.resolve("str.xlsx")
        write(Workbook(sc.book), in)
        val m = runIn(sc.ops, "-f", in.toString, "-o", mem.toString, "batch", "-")
        val s = runIn(sc.ops, "-f", in.toString, "-o", str.toString, "--stream", "batch", "-")
        if sc.memoryRefuses then
          assertNotEquals(m.exit, 0, m.stdout)
          assert(!Files.exists(mem))
        else
          assertEquals(m.exit, 0, m.stderr)
          sc.check(read(mem))
        if sc.streamRefuses then
          assertNotEquals(s.exit, 0, s.stdout)
          assert(!Files.exists(str), "a refused stream writes no file")
          assert(s.stderr.contains("drop --stream"), s.stderr)
        else
          assertEquals(s.exit, 0, s.stderr)
          assertEquals(observed(read(str)), observed(read(mem)))
      }
    }

  // ===== blocked spills (repro 2) =====

  private def formulaText(s: Sheet, a1: String): Option[String] =
    s.cells.get(at(a1)).map(_.value).collect { case CellValue.Formula(t, _, _) => t }

  private def cache(s: Sheet, a1: String): Option[CellValue] =
    s.cells.get(at(a1)).map(_.value).collect { case CellValue.Formula(_, c, _) => c }.flatten

  private def valueOf(s: Sheet, a1: String): CellValue =
    s.cells.get(at(a1)).map(_.value).getOrElse(CellValue.Empty)

  test("GH-935 review 2: a merge that blocks a spill empties the spill range; unmerge re-spills") {
    withDir { dir =>
      val base = dir.resolve("base.xlsx")
      write(Workbook(Sheet("Sheet1")), base)
      val sp = dir.resolve("sp.xlsx")
      assertEquals(
        run("-f", base.toString, "-o", sp.toString, "putf", "A1", "=SEQUENCE(3)", "--array").exit,
        0
      )
      assertEquals(run("-f", sp.toString, "-o", sp.toString, "putf", "C1", "=A3*10").exit, 0)
      assertEquals(cache(read(sp), "C1"), Some(num(30)))
      for range <- List("A2:B2", "A1:A2") do
        val merged = dir.resolve(s"merged-$range.xlsx")
        val r = run("-f", sp.toString, "-o", merged.toString, "merge", range)
        assertEquals(r.exit, 0, r.stderr)
        val s = read(merged)
        assertEquals(cache(s, "A1"), Some(CellValue.Error(CellError.Spill)), range)
        assertEquals(valueOf(s, "A2"), CellValue.Empty, range)
        assertEquals(valueOf(s, "A3"), CellValue.Empty, range)
        assertEquals(cache(s, "C1"), Some(num(0)), range)
        // a recalculation keeps it blocked, twice over
        val r1 = dir.resolve(s"recalc1-$range.xlsx")
        val r2 = dir.resolve(s"recalc2-$range.xlsx")
        assertEquals(run("-f", merged.toString, "-o", r1.toString, "recalc").exit, 0)
        assertEquals(run("-f", r1.toString, "-o", r2.toString, "recalc").exit, 0)
        assertEquals(cache(read(r2), "A1"), Some(CellValue.Error(CellError.Spill)), range)
        assertEquals(valueOf(read(r2), "A3"), CellValue.Empty, range)
        // unmerging lets it spill again, and its readers follow (verb and batch)
        val un = dir.resolve(s"unmerged-$range.xlsx")
        val unmergeRange = if range == "A2:B2" then "A2:B2" else "A1:A2"
        assertEquals(run("-f", merged.toString, "-o", un.toString, "unmerge", unmergeRange).exit, 0)
        val u = read(un)
        assertEquals(cache(u, "A1"), Some(num(1)), range)
        assertEquals(valueOf(u, "A2"), num(2), range)
        assertEquals(valueOf(u, "A3"), num(3), range)
        assertEquals(cache(u, "C1"), Some(num(30)), range)
        val unb = dir.resolve(s"unmerged-batch-$range.xlsx")
        val ops = s"""[{"op":"unmerge","range":"$unmergeRange"}]"""
        assertEquals(runIn(ops, "-f", merged.toString, "-o", unb.toString, "batch", "-").exit, 0)
        assertEquals(valueOf(read(unb), "A3"), num(3), range)
        assertEquals(cache(read(unb), "C1"), Some(num(30)), range)
    }
  }

  // ===== legacy arrays (repro 3) =====

  test("GH-935 review 2: merging into a legacy array formula is refused (verb and batch)") {
    withDir { dir =>
      val in = dir.resolve("cse.xlsx")
      val out = dir.resolve("out.xlsx")
      write(
        Workbook(
          sheet(
            "A2" -> CellValue
              .Formula("SEQUENCE(2)", Some(num(1)), FormulaKind.ArrayFormula(rng("A2:A3"))),
            "A3" -> num(2),
            "C1" -> f("SUM(A1:A3)", Some(num(3)))
          )
        ),
        in
      )
      val r = run("-f", in.toString, "-o", out.toString, "merge", "A1:A3")
      assertNotEquals(r.exit, 0)
      assert(r.stderr.contains("array formula at A2:A3"), r.stderr)
      assert(!Files.exists(out))
      val b = runIn(
        """[{"op":"merge","range":"A1:A3"}]""",
        "-f",
        in.toString,
        "-o",
        out.toString,
        "batch",
        "-"
      )
      assertNotEquals(b.exit, 0)
      assert(b.stderr.contains("array formula at A2:A3"), b.stderr)
    }
  }

  // ===== GH-935 review 3 =====

  /** In memory and streamed: the same observed file, or the stream refuses with no file. */
  private def assertParity(book: Sheet, ops: String): Unit =
    withDir { dir =>
      val in = dir.resolve("in.xlsx")
      val mem = dir.resolve("mem.xlsx")
      val str = dir.resolve("str.xlsx")
      write(Workbook(book), in)
      val m = runIn(ops, "-f", in.toString, "-o", mem.toString, "batch", "-")
      val s = runIn(ops, "-f", in.toString, "-o", str.toString, "--stream", "batch", "-")
      if s.exit == 0 then
        assertEquals(m.exit, 0, s"$ops: in memory failed where the stream did not: ${m.stderr}")
        assertEquals(observed(read(str)), observed(read(mem)), ops)
      else
        assert(!Files.exists(str), s"$ops: a refused stream writes no file")
        assert(s.stderr.contains("drop --stream") || m.exit != 0, s"$ops: ${s.stderr}")
    }

  test("GH-948: streaming refuses a merge that clears a cached formula's precedent") {
    withDir { dir =>
      val in = dir.resolve("input.xlsx")
      val mem = dir.resolve("memory.xlsx")
      val stream = dir.resolve("stream.xlsx")
      write(Workbook(sheet("A1" -> num(1), "B1" -> num(7), "E1" -> f("B1+1", Some(num(8))))), in)
      val cases = List(
        """[{"op":"merge","range":"A1:B1"}]""" -> 1,
        """[{"op":"merge","range":"A1:B1"},{"op":"unmerge","range":"A1:B1"},{"op":"put","ref":"B1","value":9}]""" -> 10
      )
      for (ops, expected) <- cases do
        val inMemory = runIn(ops, "-f", in.toString, "-o", mem.toString, "batch", "-")
        assertEquals(inMemory.exit, 0, inMemory.stderr)
        assertEquals(cache(read(mem), "E1"), Some(num(expected)))

        val streamed =
          runIn(ops, "-f", in.toString, "-o", stream.toString, "--stream", "batch", "-")
        assert(streamed.exit != 0, "a merge that would keep a stale cache must be refused")
        assert(streamed.stderr.contains("BATCH_OP_FAILED"), streamed.stderr)
        assert(streamed.stderr.contains("drop --stream"), streamed.stderr)
        assert(!Files.exists(stream), "a refused merge must leave no output workbook")
    }
  }

  // GH-1069: a formula with no cache of its own can carry a change to a cached reader.
  private val data = Sheet("Data").put(ref"A1", num(1)).put(ref"B1", num(7))
  private val merge = """{"op":"merge","range":"A1:B1"}"""

  private def indirectMerge(
    book: Workbook,
    ops: String = s"[$merge]",
    extension: String = "xlsx",
    noRecalc: Boolean = false
  )(check: (CliRun, Path) => Unit): Unit = withDir { dir =>
    val in = dir.resolve(s"input.$extension")
    val out = dir.resolve(s"output.$extension")
    write(book, in)
    val base = List("-f", in.toString, "-s", "Data", "-o", out.toString, "--stream")
    val flags = if noRecalc then base :+ "--no-recalc" else base
    check(runIn(ops, (flags ++ List("batch", "-"))*), out)
  }

  private def refusesCache(reader: String)(result: CliRun, out: Path): Unit =
    assertNotEquals(result.exit, 0, result.stdout)
    assert(result.stderr.contains("BATCH_OP_FAILED"), result.stderr)
    assert(result.stderr.contains(reader), result.stderr)
    assert(!Files.exists(out), "the refused batch must not publish a workbook")

  private val indirect = data.put(ref"C1", f("B1*2")).put(ref"E1", f("C1+1", Some(num(15))))

  test("GH-1069: a cached reader of an uncached file formula must refresh after a merge") {
    indirectMerge(Workbook(indirect))(refusesCache("Data!E1"))
  }

  test("GH-1069: a shared-string index in a formula result still counts as a cache") {
    import java.nio.charset.StandardCharsets.UTF_8
    import com.tjclp.xl.cli.read.ReadTestKit
    import com.tjclp.xl.ooxml.{SstPolicy, WriterConfig}

    withDir { dir =>
      val in = dir.resolve("text.xlsx")
      val out = dir.resolve("output.xlsx")
      val excel = ExcelIO.instance[IO]
      // Seed SST slot 0, then emulate a producer using t="s" for the formula's result.
      val book = Workbook(data.put(ref"E1", text("before")))
      excel.writeWith(book, in, WriterConfig(sstPolicy = SstPolicy.Always)).unsafeRunSync()
      val body = """<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>7</v></c>
        |<c r="C1"><f>B1*2</f></c>
        |<c r="E1" t="s"><f>IF(C1=14,"before","after")</f><v>0</v></c></row></sheetData>""".stripMargin
      ReadTestKit
        .rewriteZip(in) { (name, bytes) =>
          if name == "xl/worksheets/sheet1.xml" then
            new String(bytes, UTF_8)
              .replaceFirst("(?s)<sheetData>.*?</sheetData>", body)
              .getBytes(UTF_8)
          else bytes
        }
        .unsafeRunSync()
      val row = excel.readStream(in).compile.lastOrError.unsafeRunSync()
      assertEquals(row.cells(4), f("""IF(C1=14,"before","after")""", Some(text("before"))))
      val ops = s"[$merge]"
      val result = runIn(ops, "-f", in.toString, "-o", out.toString, "--stream", "batch", "-")
      refusesCache("Data!E1")(result, out)
    }
  }

  test("GH-1069: a cycle of uncached readers terminates and reaches any downstream cache") {
    val loop = data.put(ref"C1", f("B1+D1")).put(ref"D1", f("C1+1"))
    val safe = loop.put(ref"E1", f("A1+1", Some(num(2))))
    indirectMerge(Workbook(safe)) { (result, out) =>
      assertEquals(result.exit, 0, result.stderr)
      assertEquals(cache(read(out), "E1"), Some(num(2)))
    }
    val stale = loop.put(ref"E1", f("D1+1", Some(num(15))))
    indirectMerge(Workbook(stale))(refusesCache("Data!E1"))
  }

  // BIFF12 always stores a cache field. A formula introduced in the batch is a bridge in
  // both formats, even when the file previously held a literal at the same address.
  for extension <- List("xlsx", "xlsb") do
    test(
      s"GH-1069: a batch-authored formula carries a merge clear to a cached reader ($extension)"
    ) {
      val source = data.put(ref"C1", num(14)).put(ref"E1", f("C1+1", Some(num(15))))
      val ops = s"""[{"op":"putf","ref":"C1","formula":"=B1*2"},$merge]"""
      indirectMerge(Workbook(source), ops, extension)(refusesCache("Data!E1"))
    }

  private val other = Sheet("Other").put(ref"C1", f("Data!B1*2"))

  test("GH-1069: a cross-sheet bridge propagates to a local reader on its own sheet") {
    val reader = other.put(ref"D1", f("C1+1", Some(num(15))))
    indirectMerge(Workbook(data, reader))(refusesCache("Other!D1"))
  }

  test("GH-1069: reversed file and batch chain reaches a reader in an earlier row") {
    val source = data
      .put(ref"C2", f("C3+1", Some(num(17))))
      .put(ref"C3", f("C4+1"))
      .put(ref"C4", num(15))
      .put(ref"C5", f("B1*2"))
    val ops = s"""[{"op":"putf","ref":"C4","formula":"=C5+1"},$merge]"""
    indirectMerge(Workbook(source), ops)(refusesCache("Data!C2"))
  }

  test("GH-1069: an unrelated cache at the same coordinates on another sheet is safe") {
    val source = data.put(ref"C1", num(41)).put(ref"D1", f("C1+1", Some(num(42))))
    indirectMerge(Workbook(source, other.put(ref"D1", f("C1+1")))) { (result, out) =>
      assertEquals(result.exit, 0, result.stderr)
      val saved = read(out)
      assertEquals(valueOf(saved, "B1"), CellValue.Empty)
      assertEquals(cache(saved, "D1"), Some(num(42)))
    }
  }

  test("GH-1069: --no-recalc explicitly preserves a cache behind an uncached formula") {
    indirectMerge(Workbook(indirect), noRecalc = true) { (result, out) =>
      assertEquals(result.exit, 0, result.stderr)
      val saved = read(out)
      assertEquals(valueOf(saved, "B1"), CellValue.Empty)
      assertEquals(cache(saved, "E1"), Some(num(15)))
    }
  }

  test("GH-948: a value introduced and cleared in the same batch leaves existing caches valid") {
    withDir { dir =>
      val in = dir.resolve("input.xlsx")
      val out = dir.resolve("out.xlsx")
      write(Workbook(sheet("A1" -> num(1), "E1" -> f("B1+1", Some(num(1))))), in)
      val ops = """[{"op":"put","ref":"B1","value":7},{"op":"merge","range":"A1:B1"}]"""
      val streamed = runIn(ops, "-f", in.toString, "-o", out.toString, "--stream", "batch", "-")
      assertEquals(streamed.exit, 0, streamed.stderr)
      assertEquals(valueOf(read(out), "B1"), CellValue.Empty)
      assertEquals(cache(read(out), "E1"), Some(num(1)))
    }
  }

  test("GH-948: a literal error written by the batch has no hidden dependency") {
    withDir { dir =>
      val in = dir.resolve("input.xlsx")
      val out = dir.resolve("out.xlsx")
      write(Workbook(sheet("A1" -> num(1), "B1" -> num(7))), in)
      val ops = """[{"op":"merge","range":"A1:B1"},{"op":"putf","ref":"D1","formula":"=#REF!"}]"""
      val streamed = runIn(ops, "-f", in.toString, "-o", out.toString, "--stream", "batch", "-")
      assertEquals(streamed.exit, 0, streamed.stderr)
      assertEquals(formulaText(read(out), "D1"), Some("#REF!"))
    }
  }

  test("GH-948: a shared-formula master after its dependent cannot hide a stale cache") {
    withDir { dir =>
      val in = dir.resolve("input.xlsx")
      val mem = dir.resolve("memory.xlsx")
      val out = dir.resolve("stream.xlsx")
      val utf8 = java.nio.charset.StandardCharsets.UTF_8
      val sheetData = """<sheetData>
        |  <row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>7</v></c>
        |    <c r="E1"><f t="shared" si="0"/><v>8</v></c></row>
        |  <row r="2"><c r="B2"><v>4</v></c>
        |    <c r="E2"><f t="shared" si="0" ref="E1:E2">B2+1</f><v>5</v></c></row>
        |</sheetData>""".stripMargin
      write(Workbook(sheet("A1" -> num(1))), in)
      com.tjclp.xl.cli.read.ReadTestKit
        .rewriteZip(in) { (name, data) =>
          if name == "xl/worksheets/sheet1.xml" then
            new String(data, utf8)
              .replaceFirst("(?s)<sheetData>.*?</sheetData>", sheetData)
              .getBytes(utf8)
          else data
        }
        .unsafeRunSync()
      val ops = """[{"op":"merge","range":"A1:B1"}]"""
      assertEquals(cache(read(in), "E1"), Some(num(8)))
      assertEquals(runIn(ops, "-f", in.toString, "-o", mem.toString, "batch", "-").exit, 0)
      assertEquals(cache(read(mem), "E1"), Some(num(1)))
      val streamed = runIn(ops, "-f", in.toString, "-o", out.toString, "--stream", "batch", "-")
      assert(streamed.exit != 0, streamed.stdout)
      assert(streamed.stderr.contains("BATCH_OP_FAILED"), streamed.stderr)
      assert(!Files.exists(out))
    }
  }

  test("GH-948: a reader on another sheet also makes the streamed merge refuse") {
    withDir { dir =>
      val in = dir.resolve("input.xlsx")
      val out = dir.resolve("out.xlsx")
      write(
        Workbook(
          sheet("A1" -> num(1), "B1" -> num(7)),
          Sheet("Summary").put(at("A1"), f("Sheet1!B1+1", Some(num(8))))
        ),
        in
      )
      val ops = """[{"op":"merge","sheet":"Sheet1","range":"A1:B1"}]"""
      val streamed = runIn(ops, "-f", in.toString, "-o", out.toString, "--stream", "batch", "-")
      assert(streamed.exit != 0, streamed.stdout)
      assert(streamed.stderr.contains("Summary!A1 reads B1"), streamed.stderr)
      assert(!Files.exists(out))
    }
  }

  test("GH-948 review: a formula the batch writes has no cache, so it never refuses") {
    withDir { dir =>
      val in = dir.resolve("input.xlsx")
      val out = dir.resolve("out.xlsx")
      write(Workbook(sheet("A1" -> num(1), "B1" -> num(7))), in)
      for formula <- List("=B1", "=SUM(INDIRECT(\"B1\"))") do
        Files.deleteIfExists(out)
        val ops =
          s"""[{"op":"merge","range":"A1:B1"},{"op":"putf","ref":"D1","formula":${ujson
              .write(formula)}}]"""
        val streamed =
          runIn(ops, "-f", in.toString, "-o", out.toString, "--stream", "batch", "-")
        assertEquals(streamed.exit, 0, s"$formula: ${streamed.stderr}")
        assertEquals(cache(read(out), "D1"), None, formula)
    }
  }

  test("GH-948 review: defined names resolve, so a constant name streams and a cell name refuses") {
    withDir { dir =>
      val in = dir.resolve("input.xlsx")
      val out = dir.resolve("out.xlsx")
      def book(names: DefinedName*): Workbook =
        Workbook(
          sheet("A1" -> num(1), "B1" -> num(7)),
          Sheet("Summary").put(at("C1"), f("Rate*2", Some(num(14))))
        ).copy(metadata = WorkbookMetadata(definedNames = names.toVector))
      val ops = """[{"op":"merge","sheet":"Sheet1","range":"A1:B1"}]"""

      write(book(DefinedName("Rate", "0.07")), in)
      val constant = runIn(ops, "-f", in.toString, "-o", out.toString, "--stream", "batch", "-")
      assertEquals(constant.exit, 0, constant.stderr)

      Files.deleteIfExists(out)
      write(book(DefinedName("Rate", "Sheet1!$B$1")), in)
      val cell = runIn(ops, "-f", in.toString, "-o", out.toString, "--stream", "batch", "-")
      assert(cell.exit != 0, "a name that reads the cleared cell must refuse")
      assert(cell.stderr.contains("Summary!C1 reads B1"), cell.stderr)
      assert(!Files.exists(out))

      Files.deleteIfExists(out)
      write(book(DefinedName("Rate", "OFFSET(Sheet1!$A$1,0,1)")), in)
      val computed = runIn(ops, "-f", in.toString, "-o", out.toString, "--stream", "batch", "-")
      assert(computed.exit != 0, "a name that computes its reference stays opaque")
      assert(computed.stderr.contains("cannot rule out"), computed.stderr)
    }
  }

  test("GH-948 review: a cached add-in call keeps its pinned cache, so it does not refuse") {
    withDir { dir =>
      val in = dir.resolve("input.xlsx")
      val out = dir.resolve("out.xlsx")
      write(
        Workbook(
          sheet("A1" -> num(1), "B1" -> num(7)),
          Sheet("Feed").put(at("A1"), f("_xll.Addin.FETCH(1)", Some(num(5))))
        ),
        in
      )
      val ops = """[{"op":"merge","sheet":"Sheet1","range":"A1:B1"}]"""
      val streamed = runIn(ops, "-f", in.toString, "-o", out.toString, "--stream", "batch", "-")
      assertEquals(streamed.exit, 0, streamed.stderr)
    }
  }

  test("GH-948 review: a stored #REF! formula reads nothing, so it does not refuse") {
    withDir { dir =>
      val in = dir.resolve("input.xlsx")
      val out = dir.resolve("out.xlsx")
      write(
        Workbook(
          sheet("A1" -> num(1), "B1" -> num(7)),
          Sheet("Old").put(at("A1"), f("#REF!", Some(CellValue.Error(CellError.Ref))))
        ),
        in
      )
      val ops = """[{"op":"merge","sheet":"Sheet1","range":"A1:B1"}]"""
      val streamed = runIn(ops, "-f", in.toString, "-o", out.toString, "--stream", "batch", "-")
      assertEquals(streamed.exit, 0, streamed.stderr)
      assertEquals(valueOf(read(out), "B1"), CellValue.Empty)
    }
  }

  test("GH-948 review: OFFSET and spill reads on another sheet cannot reach the merge") {
    withDir { dir =>
      val in = dir.resolve("input.xlsx")
      val out = dir.resolve("out.xlsx")
      val ops = """[{"op":"merge","sheet":"Sheet1","range":"A1:B1"}]"""
      def run(formula: String) =
        Files.deleteIfExists(out)
        write(
          Workbook(
            sheet("A1" -> num(1), "B1" -> num(7)),
            Sheet("Calc")
              .put(at("A1"), num(2))
              .put(at("B1"), num(3))
              .put(at("C1"), f(formula, Some(num(2))))
          ),
          in
        )
        runIn(ops, "-f", in.toString, "-o", out.toString, "--stream", "batch", "-")

      for formula <- List(
          "SUM(OFFSET(Calc!A1,0,0,5,1))",
          "SUM(OFFSET(A1,0,0,5,1))",
          "SUM(OFFSET(A1:A2,1,0))",
          "SUM(B1#)",
          "SUM(Calc!B1#)"
        )
      do
        val streamed = run(formula)
        assertEquals(streamed.exit, 0, s"$formula: ${streamed.stderr}")

      for formula <- List(
          "SUM(OFFSET(Sheet1!A1,0,1))",
          "SUM(OFFSET(INDIRECT(\"A1\"),0,1))",
          "SUM(INDIRECT(\"Calc!A1\"))"
        )
      do
        val streamed = run(formula)
        assert(streamed.exit != 0, s"$formula must refuse")
        assert(streamed.stderr.contains("Calc!C1 cannot rule out"), s"$formula: ${streamed.stderr}")
    }
  }

  test("GH-948 review: --no-recalc keeps every cache, so the streamed merge does not refuse") {
    withDir { dir =>
      val in = dir.resolve("input.xlsx")
      val out = dir.resolve("out.xlsx")
      write(Workbook(sheet("A1" -> num(1), "B1" -> num(7), "E1" -> f("B1+1", Some(num(8))))), in)
      val ops = """[{"op":"merge","range":"A1:B1"}]"""
      for flag <- List("--no-recalc", "--preserve-caches") do
        Files.deleteIfExists(out)
        val streamed =
          runIn(ops, "-f", in.toString, "-o", out.toString, "--stream", flag, "batch", "-")
        assertEquals(streamed.exit, 0, s"$flag: ${streamed.stderr}")
        assertEquals(cache(read(out), "E1"), Some(num(8)), flag)
    }
  }

  test("GH-948 review: a file formula with no cache has none to leave stale") {
    withDir { dir =>
      val in = dir.resolve("input.xlsx")
      val out = dir.resolve("out.xlsx")
      write(Workbook(sheet("A1" -> num(1), "B1" -> num(7), "E1" -> f("B1+1"))), in)
      val ops = """[{"op":"merge","range":"A1:B1"}]"""
      val streamed = runIn(ops, "-f", in.toString, "-o", out.toString, "--stream", "batch", "-")
      assertEquals(streamed.exit, 0, streamed.stderr)
      assertEquals(cache(read(out), "E1"), None)
    }
  }

  test("GH-948 review: OFFSET, INDEX and range operators in a criteria range slot") {
    withDir { dir =>
      val in = dir.resolve("input.xlsx")
      val out = dir.resolve("out.xlsx")
      val ops = """[{"op":"merge","sheet":"Sheet1","range":"A1:B1"}]"""
      def run(formula: String) =
        Files.deleteIfExists(out)
        write(
          Workbook(
            sheet("A1" -> num(1), "B1" -> num(7)),
            Sheet("Calc")
              .put(at("A1"), num(2))
              .put(at("B1"), num(3))
              .put(at("D1"), f(formula, Some(num(1))))
          ),
          in
        )
        runIn(ops, "-f", in.toString, "-o", out.toString, "--stream", "batch", "-")

      for formula <- List(
          "COUNTIF(OFFSET(Calc!A1,0,0,5,1),\">0\")",
          "SUMIF(INDEX(Calc!A1:C10,0,2),\">0\")",
          "COUNTIF(Calc!A1:INDEX(Calc!A:A,5),\"x\")"
        )
      do
        val streamed = run(formula)
        assertEquals(streamed.exit, 0, s"$formula: ${streamed.stderr}")

      for formula <- List(
          "COUNTIF(OFFSET(Sheet1!A1,0,0,1,2),\">0\")",
          "COUNTIF(INDEX(Sheet1!A1:B1,0,2),\">0\")",
          "COUNTIF(INDIRECT(\"Calc!A1\"),\">0\")"
        )
      do
        val streamed = run(formula)
        assert(streamed.exit != 0, s"$formula must refuse")
        assert(streamed.stderr.contains("Calc!D1"), s"$formula: ${streamed.stderr}")
    }
  }

  test("GH-948 review: a table reference resolves, so only a table the merge reaches refuses") {
    import com.tjclp.xl.tables.{TableColumn, TableSpec}
    withDir { dir =>
      val in = dir.resolve("input.xlsx")
      val out = dir.resolve("out.xlsx")
      def table(at: String) = TableSpec(
        "Sales",
        "Sales",
        CellRange.parse(at).toOption.get,
        Vector(TableColumn(1, "Amount"))
      )
      val reader = f("SUM(Sales[Amount])", Some(num(5)))

      // the table sits on Calc, so a merge on Sheet1 cannot change what it holds
      write(
        Workbook(
          sheet("A1" -> num(1), "B1" -> num(7)),
          Sheet("Calc")
            .withTable(table("B1:B3"))
            .put(at("B1"), CellValue.Text("Amount"))
            .put(at("B2"), num(2))
            .put(at("B3"), num(3))
            .put(at("D1"), reader)
        ),
        in
      )
      val elsewhere = runIn(
        """[{"op":"merge","sheet":"Sheet1","range":"A1:B1"}]""",
        "-f",
        in.toString,
        "-o",
        out.toString,
        "--stream",
        "batch",
        "-"
      )
      assertEquals(elsewhere.exit, 0, elsewhere.stderr)

      // the table holds the cleared cell
      Files.deleteIfExists(out)
      write(
        Workbook(
          sheet("C2" -> num(1))
            .withTable(table("D1:D3"))
            .put(at("D1"), CellValue.Text("Amount"))
            .put(at("D2"), num(2))
            .put(at("D3"), num(3)),
          Sheet("Calc").put(at("D1"), reader)
        ),
        in
      )
      val inside = runIn(
        """[{"op":"merge","sheet":"Sheet1","range":"C2:D2"}]""",
        "-f",
        in.toString,
        "-o",
        out.toString,
        "--stream",
        "batch",
        "-"
      )
      assert(inside.exit != 0, inside.stdout)
      assert(inside.stderr.contains("Calc!D1 reads D2"), inside.stderr)
    }
  }

  test("GH-935 review 3: a second merge over a cleared cell keeps it cleared in the stream") {
    val p = sheet("A1" -> num(1), "A2" -> num(3), "D1" -> f("""LEN("[")""", Some(num(1))))
    for ops <- List(
        """[{"op":"merge","range":"A1:A2"},{"op":"merge","range":"A1:B2"}]""",
        """[{"op":"merge","range":"A1:B2"},{"op":"put","ref":"B1","value":9},{"op":"merge","range":"B2:E2"}]""",
        """[{"op":"merge","range":"A1:A2"},{"op":"unmerge","range":"A1:A2"},{"op":"merge","range":"A1:B2"}]"""
      )
    do assertParity(p, ops)
    // the first sequence, concretely: A2 stays gone in both
    withDir { dir =>
      val in = dir.resolve("p.xlsx")
      val str = dir.resolve("str.xlsx")
      write(Workbook(p), in)
      val ops = """[{"op":"merge","range":"A1:A2"},{"op":"merge","range":"A1:B2"}]"""
      assertEquals(
        runIn(ops, "-f", in.toString, "-o", str.toString, "--stream", "batch", "-").exit,
        0
      )
      assertEquals(valueOf(read(str), "A2"), CellValue.Empty)
    }
  }

  test("GH-935 review 3: random merge/unmerge/put sequences agree in memory and streamed") {
    val rnd = new scala.util.Random(935L)
    val cols = Vector("A", "B", "C")
    def cell = s"${cols(rnd.nextInt(3))}${rnd.nextInt(3) + 1}"
    def area =
      val (c1, c2) = (rnd.nextInt(3), rnd.nextInt(3))
      val (r1, r2) = (rnd.nextInt(3) + 1, rnd.nextInt(3) + 1)
      s"${cols(c1 min c2)}${r1 min r2}:${cols(c1 max c2)}${r1 max r2}"
    for round <- 1 to 25 do
      val book =
        (1 to rnd.nextInt(5) + 1).foldLeft(Sheet("Sheet1"))((s, i) => s.put(at(cell), num(i)))
      val ops = (1 to rnd.nextInt(4) + 1).map { _ =>
        rnd.nextInt(5) match
          case 0 => s"""{"op":"unmerge","range":"$area"}"""
          case 1 => s"""{"op":"put","ref":"$cell","value":${rnd.nextInt(90) + 10}}"""
          case _ => s"""{"op":"merge","range":"$area"}"""
      }
      assertParity(book, ops.mkString("[", ",", "]"))
  }

  test("GH-935 review 3: a spilled value at the upper-left cell does not win over real content") {
    withDir { dir =>
      val base = dir.resolve("base.xlsx")
      write(Workbook(Sheet("Sheet1")), base)
      val b = dir.resolve("b.xlsx")
      assertEquals(
        run("-f", base.toString, "-o", b.toString, "putf", "A1", "=SEQUENCE(3)", "--array").exit,
        0
      )
      assertEquals(run("-f", b.toString, "-o", b.toString, "put", "B2", "5").exit, 0)
      assertEquals(run("-f", b.toString, "-o", b.toString, "putf", "D1", "=B2*10").exit, 0)
      val out = dir.resolve("out.xlsx")
      val r = run("-f", b.toString, "-o", out.toString, "merge", "A2:B3")
      assertEquals(r.exit, 0, r.stderr)
      val s = read(out)
      assertEquals(valueOf(s, "A2"), num(5))
      assertEquals(formulaText(s, "D1"), Some("A2*10"))
      assertEquals(cache(s, "D1"), Some(num(50)))
      assertEquals(cache(s, "A1"), Some(CellValue.Error(CellError.Spill)))
      assertEquals(valueOf(s, "A3"), CellValue.Empty)
    }
  }

  test("GH-935 review 3: a moved dynamic-array anchor leaves no spilled constant behind") {
    withDir { dir =>
      val base = dir.resolve("base.xlsx")
      write(Workbook(Sheet("Sheet1")), base)
      // vertical: A2 =SEQUENCE(3), C1 =SUM(A1:A10), merge A1:A2
      val v = dir.resolve("v.xlsx")
      assertEquals(
        run("-f", base.toString, "-o", v.toString, "putf", "A2", "=SEQUENCE(3)", "--array").exit,
        0
      )
      assertEquals(run("-f", v.toString, "-o", v.toString, "putf", "C1", "=SUM(A1:A10)").exit, 0)
      val vm = dir.resolve("vm.xlsx")
      assertEquals(run("-f", v.toString, "-o", vm.toString, "merge", "A1:A2").exit, 0)
      val m = read(vm)
      assertEquals(formulaText(m, "A1"), Some("SEQUENCE(3)"))
      assertEquals(cache(m, "A1"), Some(CellValue.Error(CellError.Spill)))
      for r <- List("A2", "A3", "A4") do assertEquals(valueOf(m, r), CellValue.Empty, r)
      val vu = dir.resolve("vu.xlsx")
      assertEquals(run("-f", vm.toString, "-o", vu.toString, "unmerge", "A1:A2").exit, 0)
      val u = read(vu)
      assertEquals(
        List("A1", "A2", "A3", "A4").map(r =>
          valueOf(u, r) match
            case CellValue.Formula(_, c, _) => c.getOrElse(CellValue.Empty)
            case other => other
        ),
        List(num(1), num(2), num(3), CellValue.Empty)
      )
      assertEquals(cache(u, "C1"), Some(num(6)))
      // horizontal: B1 =SEQUENCE(1,3), merge A1:B1
      val h = dir.resolve("h.xlsx")
      assertEquals(
        run("-f", base.toString, "-o", h.toString, "putf", "B1", "=SEQUENCE(1,3)", "--array").exit,
        0
      )
      val hm = dir.resolve("hm.xlsx")
      assertEquals(run("-f", h.toString, "-o", hm.toString, "merge", "A1:B1").exit, 0)
      val hs = read(hm)
      assertEquals(valueOf(hs, "C1"), CellValue.Empty)
      assertEquals(valueOf(hs, "D1"), CellValue.Empty)
    }
  }

  test("GH-935 review 3: every path that removes the blocking merge restores the spill") {
    withDir { dir =>
      val base = dir.resolve("base.xlsx")
      write(Workbook(Sheet("Sheet1")), base)
      val sp = dir.resolve("sp.xlsx")
      assertEquals(
        run("-f", base.toString, "-o", sp.toString, "putf", "A1", "=SEQUENCE(3)", "--array").exit,
        0
      )
      assertEquals(run("-f", sp.toString, "-o", sp.toString, "putf", "C1", "=A3*10").exit, 0)
      val merged = dir.resolve("merged.xlsx")
      assertEquals(run("-f", sp.toString, "-o", merged.toString, "merge", "A2:B2").exit, 0)
      def restored(path: Path, how: String): Unit =
        val s = read(path)
        assertEquals(valueOf(s, "A2"), num(2), how)
        assertEquals(valueOf(s, "A3"), num(3), how)
        assertEquals(cache(s, "C1"), Some(num(30)), how)
      def recalc(in: Path, name: String): Path =
        val out = dir.resolve(name)
        assertEquals(run("-f", in.toString, "-o", out.toString, "recalc").exit, 0)
        out
      // batch clear with styles over the merge
      val bc = dir.resolve("bc.xlsx")
      val clearOps = """[{"op":"clear","range":"A2:B2","styles":true}]"""
      assertEquals(runIn(clearOps, "-f", merged.toString, "-o", bc.toString, "batch", "-").exit, 0)
      restored(bc, "batch clear styles")
      // clear --styles verb, and after a recalc as well
      val cs = dir.resolve("cs.xlsx")
      assertEquals(
        run("-f", merged.toString, "-o", cs.toString, "clear", "A2:B2", "--styles").exit,
        0
      )
      restored(cs, "clear --styles")
      restored(recalc(cs, "cs-r.xlsx"), "clear --styles + recalc")
      // streamed unmerge, then recalc
      val su = dir.resolve("su.xlsx")
      val unOps = """[{"op":"unmerge","range":"A2:B2"}]"""
      assertEquals(
        runIn(unOps, "-f", merged.toString, "-o", su.toString, "--stream", "batch", "-").exit,
        0
      )
      restored(recalc(su, "su-r.xlsx"), "streamed unmerge + recalc")
      // a recalc that had already run once after the unmerge (anchor no longer cached #SPILL!)
      val su2 = dir.resolve("su2.xlsx")
      assertEquals(
        run("-f", su.toString, "-o", su2.toString, "--no-recalc", "put", "F1", "1").exit,
        0
      )
      restored(recalc(su2, "su2-r.xlsx"), "after an intermediate write")
    }
  }

  test("GH-935 review 3: unmerge unmerges every merged area a selection touches") {
    withDir { dir =>
      val in = dir.resolve("un.xlsx")
      write(
        Workbook(sheet("A2" -> num(1)).copy(mergedRanges = Set(rng("A2:B2"), rng("D5:E5")))),
        in
      )
      val out = dir.resolve("out.xlsx")
      val r = run("-f", in.toString, "-o", out.toString, "unmerge", "A1:C3")
      assertEquals(r.exit, 0, r.stderr)
      assert(r.stdout.contains("Unmerged: A2:B2"), r.stdout)
      assertEquals(read(out).mergedRanges, Set(rng("D5:E5")))
      val one = dir.resolve("one.xlsx")
      val c = run("-f", in.toString, "-o", one.toString, "unmerge", "B2")
      assertEquals(c.exit, 0, c.stderr)
      assertEquals(read(one).mergedRanges, Set(rng("D5:E5")))
      val none = dir.resolve("none.xlsx")
      val n = run("-f", in.toString, "-o", none.toString, "unmerge", "G7:H8")
      assertEquals(n.exit, 0, n.stderr)
      assert(n.stdout.contains("nothing unmerged"), n.stdout)
      for streamed <- List(false, true) do
        val b = dir.resolve(s"b-$streamed.xlsx")
        val args = List("-f", in.toString, "-o", b.toString) ++
          (if streamed then List("--stream") else Nil) ++ List("batch", "-")
        val br = runIn("""[{"op":"unmerge","range":"B2"}]""", args*)
        assertEquals(br.exit, 0, br.stderr)
        assertEquals(read(b).mergedRanges, Set(rng("D5:E5")), s"stream=$streamed")
    }
  }

  test("GH-935 review 4: merging a single cell is a no-op on every path") {
    withDir { dir =>
      val in = dir.resolve("in.xlsx")
      write(Workbook(sheet("A1" -> num(1))), in)
      val out = dir.resolve("out.xlsx")
      val r = run("-f", in.toString, "-o", out.toString, "merge", "A1")
      assertEquals(r.exit, 0, r.stderr)
      assert(r.stdout.contains("A1 is a single cell: nothing to merge"), r.stdout)
      assertEquals(read(out).mergedRanges, Set.empty[CellRange])
      for streamed <- List(false, true); range <- List("A1", "A1:A1") do
        val b = dir.resolve(s"b-$streamed-${range.replace(":", "")}.xlsx")
        val args = List("-f", in.toString, "-o", b.toString) ++
          (if streamed then List("--stream") else Nil) ++ List("batch", "-")
        val br = runIn(s"""[{"op":"merge","range":"$range"}]""", args*)
        assertEquals(br.exit, 0, s"stream=$streamed $range: ${br.stderr}")
        assertEquals(read(b).mergedRanges, Set.empty[CellRange], s"stream=$streamed $range")
        assertEquals(valueOf(read(b), "A1"), num(1))
    }
  }
