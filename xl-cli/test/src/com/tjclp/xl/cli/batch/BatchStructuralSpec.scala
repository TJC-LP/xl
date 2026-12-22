package com.tjclp.xl.cli.batch

import java.nio.file.{Files, Path}

import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{Column, Row}
import com.tjclp.xl.cells.{CellValue, FormulaKind}
import com.tjclp.xl.cli.contract.{CliHarness, CliRun, TestFixtures}
import com.tjclp.xl.cli.helpers.BatchParser
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ops.Edit

/** #583: structural batch operations use the checked, workbook-wide standalone semantics. */
class BatchStructuralSpec extends CatsEffectSuite:

  private val excel = ExcelIO.instance[IO]
  private val data = Sheet("Data")
    .put(ref"D5", CellValue.Number(9173))
    .put(ref"E5", CellValue.Formula("D5+1", Some(CellValue.Number(9174))))
  private val summary = Sheet("Summary")
    .put(ref"A1", CellValue.Formula("Data!E5*2", Some(CellValue.Number(18348))))
    .put(ref"B1", CellValue.Formula("2+3", Some(CellValue.Number(5))))

  private val dir = ResourceSuiteLocalFixture(
    "structural-batches",
    Resource
      .make(IO.blocking(Files.createTempDirectory("structural-batches")))(TestFixtures.delete)
      .evalTap(d => excel.write(Workbook(Vector(data, summary)), d.resolve("in.xlsx")))
  )
  override def munitFixtures = List(dir)

  private def argsFor(out: Path): List[String] =
    List("-f", dir().resolve("in.xlsx").toString, "-s", "Data", "-o", out.toString)

  private def batch(out: Path, json: String, flags: String*): IO[CliRun] =
    CliHarness.run(argsFor(out) ++ flags.toList ++ List("batch", "-"), json)

  private def read(run: CliRun, out: Path): IO[Workbook] =
    assertEquals(run.exit, 0, run.stderr)
    excel.read(out)

  List(
    ("insert-rows", "2", ref"D7"),
    ("delete-rows", "2", ref"D3"),
    ("insert-cols", "\"B\"", ref"F5"),
    ("delete-cols", "\"B\"", ref"B5")
  ).foreach { (op, at, target) =>
    test(s"$op with count 2 matches the standalone command on both sheets") {
      val out = dir().resolve(s"$op-batch.xlsx")
      val direct = dir().resolve(s"$op-direct.xlsx")
      val json = s"""[{"op":"$op","at":$at,"count":2}]"""
      for
        dry <- CliHarness.run(argsFor(out) ++ List("batch", "--dry-run", "-"), json)
        _ = assertEquals(dry.exit, 0, dry.stderr)
        _ = assert(!Files.exists(out))
        control <- CliHarness.run(argsFor(direct) ++ List(op, at.replace("\"", ""), "2"), "")
        expected <- read(control, direct)
        run <- batch(out, json)
        result <- read(run, out)
      yield
        assertEquals(result.sheets(0)(target).value, CellValue.Number(9173))
        assertEquals(result.sheets.map(_.cells), expected.sheets.map(_.cells))
    }
  }

  test("mixed edits follow the default through rename and rewrite cross-sheet readers in order") {
    val out = dir().resolve("mixed.xlsx")
    val json =
      """[{"op":"rename-sheet","from":"Data","to":"Source"},
        | {"op":"insert-rows","at":5},
        | {"op":"insert-cols","sheet":"source","at":"d"},
        | {"op":"put","ref":"E6","value":3},
        | {"op":"delete-cols","sheet":"Summary","at":"B"}]""".stripMargin
    for
      run <- batch(out, json)
      result <- read(run, out)
    yield
      assertEquals(
        result.sheets(0)(ref"F6").value,
        CellValue.Formula("E6+1", Some(CellValue.Number(4)))
      )
      assertEquals(
        result.sheets(1)(ref"A1").value,
        CellValue.Formula("Source!F6*2", Some(CellValue.Number(8)))
      )
      assert(!result.sheets(1).cells.contains(ref"B1"))
  }

  test(
    "--no-recalc withdraws affected caches, keeps independent ones and marks for recalculation"
  ) {
    val out = dir().resolve("skip.xlsx")
    for
      run <- batch(out, """[{"op":"insert-rows","at":1}]""", "--no-recalc")
      result <- read(run, out)
    yield
      assertEquals(result.sheets(0)(ref"E6").value, CellValue.Formula("D6+1", None))
      assertEquals(result.sheets(1)(ref"A1").value, CellValue.Formula("Data!E6*2", None))
      assertEquals(result.sheets(1)(ref"B1").value, summary(ref"B1").value)
      assertEquals(result.metadata.calcPr.flatMap(_.fullCalcOnLoad), Some(true))
      assert(run.stdout.contains("fullCalcOnLoad"), run.stdout)
      assert(!run.stdout.contains("every existing cached value preserved"), run.stdout)
  }

  test("earlier put and putf targets move, follow renames and disappear on deletion") {
    val json =
      """[{"op":"put","ref":"A2","value":1},{"op":"putf","ref":"C3","value":"A2+1"},
        | {"op":"delete-rows","at":2},{"op":"insert-cols","at":"B"},
        | {"op":"rename-sheet","from":"Data","to":"Source"}]""".stripMargin
    val wb = Workbook(Vector(data, summary))
    for
      parsed <- BatchParser.parseBatchOperations(json)
      finalWb <- BatchParser.applyScoped(wb, Some(data), parsed.scoped)
    yield
      val expected = Vector(finalWb.sheets(0).name -> CellRange(ref"D2", ref"D2"))
      assertEquals(BatchParser.putTargets(finalWb, Some(data), parsed.scoped), expected)
      assertEquals(BatchParser.putfTargets(finalWb, Some(data), parsed.scoped), expected)
  }

  List(
    ("put", """[1,2,3,4]""", """{"op":"insert-rows","at":2},{"op":"insert-cols","at":"B"}"""),
    (
      "putf",
      """["=1","=2","=3","=4"]""",
      """{"op":"insert-cols","at":"B"},{"op":"insert-rows","at":2}"""
    )
  ).foreach { (op, values, inserts) =>
    test(s"$op keeps only the four original writes in row-major order across inserted gaps") {
      val sheet = Sheet("Data")
      val wb = Workbook(Vector(sheet))
      val json = s"""[{"op":"$op","ref":"A1:B2","values":$values},$inserts]"""
      for
        parsed <- BatchParser.parseBatchOperations(json)
        result <- BatchParser.applyScoped(wb, Some(sheet), parsed.scoped)
      yield
        val expected = Vector(ref"A1", ref"C1", ref"A3", ref"C3")
        assertEquals(result.sheets(0).cells.refs.toSet, expected.toSet)
        val written = BatchParser.putTargets(result, Some(sheet), parsed.scoped)
        val formulas = BatchParser.putfTargets(result, Some(sheet), parsed.scoped)
        assertEquals(written.flatMap(_._2.cells), expected)
        val advised = if op == "putf" then expected else Vector.empty
        assertEquals(formulas.flatMap(_._2.cellsRowMajor), advised)
    }
  }

  test("write targets clip at the grid edge and shrink on deletion, even on a full axis") {
    // Range arithmetic only. No cells of a whole row or column are materialized.
    def writes(range: CellRange, edit: BatchParser.StructuralEdit): Vector[String] =
      BatchParser.shiftTarget(range, edit, array = false).map(_.toA1).toVector

    val column = CellRange(ref"A1", ref"A1048576")
    val row = CellRange(ref"A1", ref"XFD1")
    val insert: BatchParser.StructuralEdit = Edit.InsertRows(None, Row.from1(1), 2)
    val delete: BatchParser.StructuralEdit = Edit.DeleteCols(None, Column.from1(2), 2)
    assertEquals(writes(column, insert), Vector("A3:A1048576"))
    assertEquals(writes(row, delete), Vector("A1:XFB1"))
    assertEquals(writes(row, Edit.InsertCols(None, Column.from1(2), 1)), Vector("A1:A1", "C1:XFD1"))
    assertEquals(writes(column, Edit.DeleteRows(None, Row.from1(1), 1048576)), Vector.empty)
    assertEquals(writes(CellRange(ref"B1", ref"C2"), delete), Vector.empty)
    assertEquals(BatchParser.shiftTarget(column, insert, array = true).toVector, Vector(column))
    assertEquals(BatchParser.shiftTarget(row, delete, array = true).toVector, Vector(row))
  }

  test("a moved legacy array member recalculates unless explicitly overwritten") {
    val sheet = Sheet("Data")
      .put(ref"A1", CellValue.Number(1))
      .put(ref"A2", CellValue.Number(2))
      .put(
        ref"B1",
        CellValue.Formula(
          "A1:A2*2",
          Some(CellValue.Number(2)),
          FormulaKind.ArrayFormula(CellRange(ref"B1", ref"B2"))
        )
      )
      .put(ref"B2", CellValue.Number(4))
    val in = dir().resolve("array.xlsx")
    val move = """{"op":"insert-cols","at":"A"}"""
    val input = """{"op":"put","ref":"B2","value":3}"""
    val overrideMember = """{"op":"put","ref":"B2","value":99}"""
    def check(file: String, json: String, expected: Int): IO[Unit] =
      val out = dir().resolve(file)
      for
        run <- CliHarness.run(List("-f", in.toString, "-o", out.toString, "batch", "-"), json)
        result <- read(run, out)
      yield assertEquals(result.sheets(0)(ref"C2").value, CellValue.Number(expected))
    for
      _ <- excel.write(Workbook(Vector(sheet)), in)
      _ <- check("refresh.xlsx", s"[$move,$input]", 6)
      _ <- check("override.xlsx", s"[$overrideMember,$move,$input]", 99)
    yield ()
  }

  test("a missing tab fails at the structural operation and preserves the input") {
    val in = dir().resolve("in.xlsx")
    val out = dir().resolve("missing.xlsx")
    val json = """[{"op":"put","ref":"A1","value":3},{"op":"delete-rows","at":1,"sheet":"Dta"}]"""
    for
      before <- IO.blocking(Files.readAllBytes(in))
      run <- batch(out, json)
      after <- IO.blocking(Files.readAllBytes(in))
    yield
      assertEquals(run.exit, 3, run.stderr)
      assert(run.stderr.contains("Object 2 (delete-rows)"), run.stderr)
      assert(run.stderr.contains("BATCH_OP_FAILED"), run.stderr)
      assert(!Files.exists(out))
      assertEquals(after.toVector, before.toVector)
  }

  test("bad coordinates and counts fail dry-run at their own index") {
    List(
      """"insert-rows","at":0""",
      """"insert-rows","at":1048577""",
      """"delete-rows","at":1.5""",
      """"insert-rows","at":"2"""",
      """"insert-cols","at":1""",
      """"delete-cols","at":"XFE"""",
      """"insert-cols","at":"A:C"""",
      """"delete-cols","at":"B","count":null""",
      """"insert-cols","at":"B","count":16385""",
      """"delete-rows","at":1,"count":0""",
      """"insert-rows","at":1,"count":2.5"""
    ).traverse_ { body =>
      val json = s"""[{"op":"unfreeze"},{"op":$body}]"""
      CliHarness.run(List("--json", "batch", "--dry-run", "-"), json).map { run =>
        assertEquals(run.exit, 2, body)
        val error = ujson.read(run.stdout)("error")
        assertEquals(error("code").str, "BATCH_OP_INVALID", body)
        assertEquals(error("location")("opIndex").num, 2.0, body)
      }
    }
  }

  test("off-grid warnings follow the affected sheet, including a rename") {
    val out = dir().resolve("moved-off-grid.xlsx")
    val json =
      """[{"op":"putf","ref":"data!Z1:Z3","value":"=B3+A2","from":"Z3"},
        | {"op":"insert-rows","sheet":"Summary","at":1},
        | {"op":"rename-sheet","from":"Data","to":"Source"},
        | {"op":"insert-rows","sheet":"source","at":1,"count":3}]""".stripMargin
    batch(out, json, "--json").map { run =>
      assertEquals(run.exit, 0, run.stdout)
      assert(run.stdout.contains("Source!Z4 (A2)"), run.stdout)
    }
  }

  test("--strict accepts a batch that deletes the only off-grid formula") {
    val out = dir().resolve("deleted-off-grid.xlsx")
    val json =
      """[{"op":"putf","ref":"data!Z1:Z3","value":"=B3+A2","from":"Z3"},
        | {"op":"delete-cols","at":"Z"}]""".stripMargin
    batch(out, json, "--strict", "--json").map { run =>
      assertEquals(run.exit, 0, run.stdout)
      assert(!run.stdout.contains("OFF_GRID_REF"), run.stdout)
      assert(Files.exists(out))
    }
  }

  test("a skipped spill warning follows both the anchor and the skipped cells") {
    val out = dir().resolve("moved-spill.xlsx")
    val json =
      """[{"op":"putf","ref":"F1","value":"=SEQUENCE(3)","array":true},
        | {"op":"clear","range":"data!F2:F3"},
        | {"op":"insert-cols","at":"B"}]""".stripMargin
    batch(out, json, "--json").map { run =>
      assertEquals(run.exit, 0, run.stdout)
      assert(run.stdout.contains("Data!G2:G3 (the spill of =SEQUENCE(3) at Data!G1)"), run.stdout)
    }
  }

  test("deleting a skipped spill removes its warning without dropping another sheet's hit") {
    val out = dir().resolve("deleted-spill.xlsx")
    val json =
      """[{"op":"putf","ref":"F1","value":"=SEQUENCE(3)","array":true},
        | {"op":"clear","range":"F2:F3"},
        | {"op":"putf","sheet":"Summary","ref":"F1:F3","value":"=B3+A2","from":"F3"},
        | {"op":"delete-cols","at":"F"}]""".stripMargin
    batch(out, json, "--json").map { run =>
      assertEquals(run.exit, 0, run.stdout)
      assert(!run.stdout.contains("SPILL_CELLS_SKIPPED"), run.stdout)
      assert(run.stdout.contains("Summary!F1 (A2)"), run.stdout)
    }
  }

  test("inserting inside a skipped spill reports the two surviving rectangles") {
    val out = dir().resolve("split-spill.xlsx")
    val json =
      """[{"op":"putf","ref":"F1","value":"=SEQUENCE(100,3)","array":true},
        | {"op":"clear","range":"G1:H100"},
        | {"op":"insert-cols","at":"H"}]""".stripMargin
    batch(out, json, "--json").map { run =>
      assertEquals(run.exit, 0, run.stdout)
      assert(run.stdout.contains("Data!G1:G100, Data!I1:I100 ("), run.stdout)
    }
  }

  test("--strict withholds a batch whose shifted formula fails to evaluate") {
    val out = dir().resolve("strict.xlsx")
    val json = """[{"op":"putf","ref":"A1","value":"NoSuchName*2"},{"op":"insert-rows","at":1}]"""
    batch(out, json, "--strict", "--json").map { run =>
      assertEquals(run.exit, 1, run.stdout)
      assertEquals(ujson.read(run.stdout)("error")("code").str, "RECALC_GATE")
      assert(!Files.exists(out))
    }
  }

  test("a checked shift past the grid fails at its own index and writes nothing") {
    val out = dir().resolve("invalid.xlsx")
    val json = """[{"op":"put","ref":"XFD1","value":1},{"op":"insert-cols","at":"A"}]"""
    batch(out, json, "--json").map { run =>
      assertEquals(run.exit, 3, run.stderr)
      val error = ujson.read(run.stdout)("error")
      assertEquals(error("code").str, "BATCH_OP_FAILED")
      assertEquals(error("location")("opIndex").num, 2.0)
      assert(error("message").str.contains("XFD"))
      assert(!Files.exists(out))
    }
  }

  test("--stream refuses each structural operation before any write") {
    val out = dir().resolve("stream.xlsx")
    val json =
      """[{"op":"put","ref":"A1","value":1},{"op":"insert-rows","at":1},
        | {"op":"delete-rows","at":1},{"op":"insert-cols","at":"A"},
        | {"op":"delete-cols","at":"A"}]""".stripMargin
    batch(out, json, "--stream").map { run =>
      assertEquals(run.exit, 2, run.stderr)
      assert(run.stderr.contains("UNSUPPORTED_IN_STREAM"), run.stderr)
      assert(
        run.stderr.contains("[2 insert-rows, 3 delete-rows, 4 insert-cols, 5 delete-cols]"),
        run.stderr
      )
      assert(!Files.exists(out))
    }
  }
