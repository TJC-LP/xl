package com.tjclp.xl.cli

import java.nio.file.{Files, Path}

import cats.effect.IO
import munit.CatsEffectSuite

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.cells.{CellValue, FormulaKind}
import com.tjclp.xl.cli.contract.{CliHarness, CliRun}
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.ooxml.xlsb.XlsbWriter
import com.tjclp.xl.macros.ref
import com.tjclp.xl.workbooks.CalcPr

/**
 * #949 end to end: a cone-scoped write (`put`, `batch`, a structural edit) rewrites the constant
 * cells of a legacy (CSE) array whose anchor it recomputes, not only the anchor and the readers.
 */
class LegacyArrayMembersCliSpec extends CatsEffectSuite:

  private def num(n: Double): CellValue = CellValue.Number(BigDecimal(n))

  /**
   * A1=10, A2=20; {=A1:A2*2} over B2:B3 as Excel saves it (B3 a constant holding `b3`); C1 reads
   * B3.
   */
  private def book(b3: Double = 40, calcPr: Option[CalcPr] = None): Workbook =
    val wb = Workbook(
      Vector(
        Sheet(SheetName.unsafe("S"))
          .put(ref"A1", num(10))
          .put(ref"A2", num(20))
          .put(
            ref"B2",
            CellValue.Formula(
              "A1:A2*2",
              Some(num(20)),
              FormulaKind.ArrayFormula(CellRange(ref"B2", ref"B3"))
            )
          )
          .put(ref"B3", num(b3))
          .put(ref"C1", CellValue.Formula("B3+1", Some(num(b3 + 1))))
      )
    )
    calcPr.fold(wb)(wb.withCalcPr)

  private def source(wb: Workbook): IO[Path] =
    IO.blocking(Files.createTempFile("xl-949-src-", ".xlsx"))
      .flatTap(p => ExcelIO.instance[IO].write(wb, p))

  private def outPath(): IO[Path] = IO.blocking {
    val p = Files.createTempFile("xl-949-out-", ".xlsx")
    Files.delete(p)
    p
  }

  private def value(p: Path, at: ARef): IO[Option[CellValue]] =
    ExcelIO.instance[IO].read(p).map { wb =>
      wb.sheets.headOption.flatMap(_.cells.get(at)).map(_.value).map {
        case CellValue.Formula(_, Some(cached), _) => cached
        case other => other
      }
    }

  private def ok(run: CliRun): Unit = assertEquals(run.exit, 0, run.toString)

  test("put on an iterative book rewrites the array's other cell and its reader") {
    val iterative = CalcPr(iterativeCalculation = true, Some(100), None)
    for
      src <- source(book(calcPr = Some(iterative)))
      out <- outPath()
      run <- CliHarness.run("-f", src.toString, "-o", out.toString, "put", "A2", "30")
      b3 <- value(out, ref"B3")
      c1 <- value(out, ref"C1")
    yield
      ok(run)
      assertEquals(b3, Some(num(60)))
      assertEquals(c1, Some(num(61)))
  }

  test("batch rewrites the array's other cell and its reader") {
    for
      src <- source(book())
      out <- outPath()
      run <- CliHarness.run(
        List("-f", src.toString, "-o", out.toString, "batch", "-"),
        """[{"op":"put","ref":"A2","value":30}]"""
      )
      b3 <- value(out, ref"B3")
      c1 <- value(out, ref"C1")
    yield
      ok(run)
      assertEquals(b3, Some(num(60)))
      assertEquals(c1, Some(num(61)))
  }

  test("batch that renames the sheet and edits an input still rewrites the array's other cell") {
    for
      src <- source(book())
      out <- outPath()
      run <- CliHarness.run(
        List("-f", src.toString, "-o", out.toString, "batch", "-"),
        """[{"op":"rename-sheet","from":"S","to":"Model"},""" +
          """{"op":"put","sheet":"Model","ref":"A2","value":30}]"""
      )
      b3 <- value(out, ref"B3")
      c1 <- value(out, ref"C1")
    yield
      ok(run)
      assertEquals(b3, Some(num(60)))
      assertEquals(c1, Some(num(61)))
  }

  test("a structural edit rewrites a stale array cell whose anchor it recomputes") {
    // {=D1:D2*2} over B2:B3 with B3 stale; inserting column C moves the inputs, not the array
    val wb = Workbook(
      Vector(
        Sheet(SheetName.unsafe("S"))
          .put(ref"D1", num(10))
          .put(ref"D2", num(20))
          .put(
            ref"B2",
            CellValue.Formula(
              "D1:D2*2",
              Some(num(20)),
              FormulaKind.ArrayFormula(CellRange(ref"B2", ref"B3"))
            )
          )
          .put(ref"B3", num(99))
          .put(ref"A1", CellValue.Formula("B3+1", Some(num(100))))
      )
    )
    for
      src <- source(wb)
      out <- outPath()
      run <- CliHarness.run("-f", src.toString, "-o", out.toString, "insert-cols", "C")
      b3 <- value(out, ref"B3")
      a1 <- value(out, ref"A1")
    yield
      ok(run)
      assertEquals(b3, Some(num(40)))
      assertEquals(a1, Some(num(41)))
  }

  test("a value written into an array cell is kept the same way by put, batch and iterative put") {
    val iterative = CalcPr(iterativeCalculation = true, Some(100), None)
    def written(
      wb: Workbook,
      args: List[String],
      stdin: String = ""
    ): IO[(Option[CellValue], Option[CellValue])] =
      for
        src <- source(wb)
        out <- outPath()
        run <- CliHarness.run(List("-f", src.toString, "-o", out.toString) ++ args, stdin)
        _ = ok(run)
        b3 <- value(out, ref"B3")
        c1 <- value(out, ref"C1")
      yield (b3, c1)
    for
      plain <- written(book(), List("put", "B3", "99"))
      batch <- written(
        book(),
        List("batch", "-"),
        """[{"op":"put","ref":"B3","value":99},{"op":"put","ref":"A2","value":30}]"""
      )
      iter <- written(book(calcPr = Some(iterative)), List("put", "B3", "99"))
    yield
      val kept = (Some(num(99)), Some(num(100)))
      assertEquals(plain, kept)
      assertEquals(batch, kept)
      assertEquals(iter, kept)
  }

  private def xlsbSource(wb: Workbook): IO[Path] = IO.blocking {
    val p = Files.createTempFile("xl-949-src-", ".xlsb")
    Files.write(p, XlsbWriter.writeToBytes(wb).fold(e => fail(e.message), identity))
    p
  }

  private def xlsbOut(): IO[Path] = IO.blocking {
    val p = Files.createTempFile("xl-949-out-", ".xlsb")
    Files.delete(p)
    p
  }

  private def kindAt(p: Path, at: ARef): IO[Option[FormulaKind]] =
    ExcelIO.instance[IO].read(p).map { wb =>
      wb.sheets.headOption.flatMap(_.cells.get(at)).map(_.value).collect {
        case CellValue.Formula(_, _, kind) => kind
      }
    }

  test("an .xlsb output refuses a value typed into an array's other cell, as the reader does") {
    for
      src <- xlsbSource(book())
      out <- xlsbOut()
      run <- CliHarness.run("-f", src.toString, "-o", out.toString, "put", "B3", "99")
      written <- IO.blocking(Files.exists(out))
      xlsx <- outPath()
      runXlsx <- CliHarness.run("-f", src.toString, "-o", xlsx.toString, "put", "B3", "99")
      noRecalc <- xlsbOut()
      runNoRecalc <- CliHarness.run(
        List("-f", src.toString, "-o", noRecalc.toString, "--no-recalc", "batch", "-"),
        """[{"op":"put","ref":"B3","value":99}]"""
      )
    yield
      // batch under --no-recalc refuses it too
      assert(runNoRecalc.toString.contains("edit XLSB formula group"), runNoRecalc.toString)
      assertNotEquals(run.exit, 0, run.toString)
      assert(run.toString.contains("edit XLSB formula group"), run.toString)
      assert(!written, "nothing is written")
      ok(runXlsx) // .xlsx stores the cell as a plain value: Excel keeps it
  }

  test("a batch copy into an array's inputs saves on .xlsb and leaves no array cell pinned") {
    // E1:E2 = 5, 50 is copied over A1:A2; the copy's own recalculation must not count as a write
    val wb = book()
      .update(SheetName.unsafe("S"), _.put(ref"E1", num(5)).put(ref"E2", num(50)))
      .fold(e => fail(e.message), identity)
    val copy = """{"op":"copy","source":"E1:E2","target":"A1:A2"}"""
    for
      src <- xlsbSource(wb)
      out <- xlsbOut()
      run <- CliHarness.run(List("-f", src.toString, "-o", out.toString, "batch", "-"), s"[$copy]")
      b3 <- value(out, ref"B3")
      c1 <- value(out, ref"C1")
      xlsxSrc <- source(wb)
      xlsx <- outPath()
      runXlsx <- CliHarness.run(
        List("-f", xlsxSrc.toString, "-o", xlsx.toString, "batch", "-"),
        s"""[$copy,{"op":"put","ref":"A2","value":70}]"""
      )
      b3Xlsx <- value(xlsx, ref"B3")
      c1Xlsx <- value(xlsx, ref"C1")
    yield
      ok(run)
      assertEquals(b3, Some(num(100)))
      assertEquals(c1, Some(num(101)))
      ok(runXlsx)
      assertEquals(b3Xlsx, Some(num(140)))
      assertEquals(c1Xlsx, Some(num(141)))
  }

  test(
    "a renamed sheet is matched to its old self: .xlsb refuses, and an added tab moves nothing"
  ) {
    val renamePut =
      """[{"op":"rename-sheet","from":"S","to":"Model"},""" +
        """{"op":"put","sheet":"Model","ref":"B3","value":99}]"""
    // [S0, S]; a tab added between them shifts S's position before the rename
    val twoTabs =
      Workbook(Vector(Sheet(SheetName.unsafe("S0")).put(ref"A1", num(1))) ++ book().sheets)
    def cell(p: Path, at: ARef): IO[Option[CellValue]] =
      ExcelIO.instance[IO].read(p).map { wb =>
        wb.sheets.find(_.name.value == "Model").flatMap(_.cells.get(at)).map(_.value).map {
          case CellValue.Formula(_, Some(cached), _) => cached
          case other => other
        }
      }
    for
      src <- xlsbSource(book())
      out <- xlsbOut()
      run <- CliHarness.run(List("-f", src.toString, "-o", out.toString, "batch", "-"), renamePut)
      written <- IO.blocking(Files.exists(out))
      src2 <- source(twoTabs)
      out2 <- outPath()
      run2 <- CliHarness.run(
        List("-f", src2.toString, "-o", out2.toString, "batch", "-"),
        """[{"op":"add-sheet","name":"New","after":"S0"},""" +
          """{"op":"rename-sheet","from":"S","to":"Model"},""" +
          """{"op":"put","sheet":"Model","ref":"A2","value":30}]"""
      )
      b3 <- cell(out2, ref"B3")
      c1 <- cell(out2, ref"C1")
    yield
      assertNotEquals(run.exit, 0, run.toString)
      assert(run.toString.contains("edit XLSB formula group"), run.toString)
      assert(!written, "nothing is written")
      ok(run2)
      assertEquals(b3, Some(num(60)))
      assertEquals(c1, Some(num(61)))
  }

  test("a sheet name reused in a batch is matched by the sheet it now names, not the old one") {
    // S holds the array, P is plain. A swap S <-> P through T leaves the array on "P"; a rename
    // S -> X then add-sheet S leaves a new, empty "S". Neither new sheet is its namesake's old self
    val twoTabs =
      Workbook(book().sheets :+ Sheet(SheetName.unsafe("P")).put(ref"A1", num(1)))
    val swap =
      """{"op":"rename-sheet","from":"S","to":"T"},{"op":"rename-sheet","from":"P","to":"S"},""" +
        """{"op":"rename-sheet","from":"T","to":"P"}"""
    val reuse = """{"op":"rename-sheet","from":"S","to":"X"},{"op":"add-sheet","name":"S"}"""
    def cell(p: Path, sheet: String, at: ARef): IO[Option[CellValue]] =
      ExcelIO.instance[IO].read(p).map { wb =>
        wb.sheets.find(_.name.value == sheet).flatMap(_.cells.get(at)).map(_.value).map {
          case CellValue.Formula(_, Some(cached), _) => cached
          case other => other
        }
      }
    def run(src: Path, out: Path, ops: String) =
      CliHarness.run(List("-f", src.toString, "-o", out.toString, "batch", "-"), s"[$ops]")
    for
      xlsx <- source(twoTabs)
      xlsb <- xlsbSource(twoTabs)
      swapOut <- outPath()
      swapRun <- run(xlsx, swapOut, swap + """,{"op":"put","sheet":"P","ref":"A2","value":30}""")
      _ = ok(swapRun)
      swapB3 <- cell(swapOut, "P", ref"B3")
      swapXlsb <- xlsbOut()
      swapRefused <- run(
        xlsb,
        swapXlsb,
        swap + """,{"op":"put","sheet":"P","ref":"B3","value":99}"""
      )
      reuseOut <- xlsbOut()
      reuseRun <- run(
        xlsb,
        reuseOut,
        reuse + """,{"op":"put","sheet":"X","ref":"A2","value":30}"""
      )
      _ = ok(reuseRun)
      reuseB3 <- cell(reuseOut, "X", ref"B3")
      reuseC1 <- cell(reuseOut, "X", ref"C1")
    yield
      ok(swapRun)
      assertEquals(swapB3, Some(num(60)))
      assertNotEquals(swapRefused.exit, 0, swapRefused.toString)
      assert(swapRefused.toString.contains("edit XLSB formula group"), swapRefused.toString)
      ok(reuseRun) // the new, empty "S" is no edit to the old S's array
      assertEquals(reuseB3, Some(num(60)))
      assertEquals(reuseC1, Some(num(61)))
  }

  test("#1146: an .xlsb put or copy that writes an array cell's current value back saves") {
    // B3 holds 40, its element; writing 40 again is no edit, so nothing is refused
    for
      src <- xlsbSource(book())
      put <- xlsbOut()
      runPut <- CliHarness.run("-f", src.toString, "-o", put.toString, "put", "B3", "40")
      b3 <- value(put, ref"B3")
      copy <- xlsbOut()
      runCopy <- CliHarness.run("-f", src.toString, "-o", copy.toString, "copy", "B3", "B3")
      member <- kindAt(copy, ref"B3")
    yield
      ok(runPut)
      assertEquals(b3, Some(num(40)))
      ok(runCopy)
      assertEquals(member, None) // still the array's constant cell
  }

  test(
    "#1146: an .xlsb write that changes an input and writes a member's value back is not stale"
  ) {
    // {=C1:C2*2} in B1:B2; B2 holds 40. put B2:C2 writes 40 back to B2 and 30 to its input C2:
    // B2 must follow its anchor to 60, never keep the 40 the write put back
    val wb = Workbook(
      Vector(
        Sheet(SheetName.unsafe("S"))
          .put(ref"C1", num(10))
          .put(ref"C2", num(20))
          .put(
            ref"B1",
            CellValue.Formula(
              "C1:C2*2",
              Some(num(20)),
              FormulaKind.ArrayFormula(CellRange(ref"B1", ref"B2"))
            )
          )
          .put(ref"B2", num(40))
          .put(ref"E2", num(40))
          .put(ref"F2", num(30))
      )
    )
    for
      src <- xlsbSource(wb)
      out <- xlsbOut()
      run <- CliHarness.run("-f", src.toString, "-o", out.toString, "put", "B2:C2", "40", "30")
      b2 <- value(out, ref"B2")
      c2 <- value(out, ref"C2")
      anchor <- value(out, ref"B1")
      anchorKind <- kindAt(out, ref"B1")
      // the same through copy: E2:F2 (40, 30) over B2:C2
      copied <- xlsbOut()
      runCopy <- CliHarness.run("-f", src.toString, "-o", copied.toString, "copy", "E2:F2", "B2:C2")
      copiedB2 <- value(copied, ref"B2")
    yield
      ok(run)
      assertEquals(c2, Some(num(30)))
      assertEquals(b2, Some(num(60)))
      // the array is saved whole: its anchor holds its first element and still spans B1:B2
      assertEquals(anchor, Some(num(20)))
      assert(
        anchorKind.exists {
          case FormulaKind.ArrayFormula(range, _, _, _) => range == CellRange(ref"B1", ref"B2")
          case _ => false
        },
        anchorKind.toString
      )
      ok(runCopy)
      assertEquals(copiedB2, Some(num(60)))
  }

  test("#1146: an .xlsb put over a dynamic array's anchor refreshes readers of its spill") {
    // =A1:A3*10 spills C1:C3; D1 reads C3. put C1 5 releases the spill, so D1 is 0+1, not 31
    val wb = Workbook(
      Vector(
        Sheet(SheetName.unsafe("S"))
          .put(ref"A1", num(1))
          .put(ref"A2", num(2))
          .put(ref"A3", num(3))
          .put(
            ref"C1",
            CellValue.Formula(
              "A1:A3*10",
              Some(num(10)),
              FormulaKind.dynamicArray(CellRange(ref"C1", ref"C3"))
            )
          )
          .put(ref"C2", num(20))
          .put(ref"C3", num(30))
          .put(ref"D1", CellValue.Formula("C3+1", Some(num(31))))
      )
    )
    for
      src <- xlsbSource(wb)
      out <- xlsbOut()
      run <- CliHarness.run("-f", src.toString, "-o", out.toString, "put", "C1", "5")
      d1 <- value(out, ref"D1")
    yield
      ok(run)
      assertEquals(d1, Some(num(1)))
  }

  test("#1146: an .xlsb put that changes only a format refreshes its CELL(\"format\") reader") {
    // A1 holds 0.5; put A1 50% keeps the value and adds a percent format
    val wb = Workbook(
      Vector(
        Sheet(SheetName.unsafe("S"))
          .put(ref"A1", num(0.5))
          .put(ref"B1", CellValue.Formula("CELL(\"format\",A1)", Some(CellValue.Text("G"))))
      )
    )
    for
      src <- xlsbSource(wb)
      out <- xlsbOut()
      run <- CliHarness.run("-f", src.toString, "-o", out.toString, "put", "A1", "50%")
      b1 <- value(out, ref"B1")
    yield
      ok(run)
      assertEquals(b1, Some(CellValue.Text("P0")))
  }

  test("#1146: an .xlsb write that re-enters an uncached formula computes it and its readers") {
    // B1 holds =A1*2 with no cached value, and C1 reads it; putf or copy of B1 onto itself
    // re-enters it, and both are computed
    val wb = Workbook(
      Vector(
        Sheet(SheetName.unsafe("S"))
          .put(ref"A1", num(5))
          .put(ref"B1", CellValue.Formula("A1*2", None))
          .put(ref"C1", CellValue.Formula("B1+1", None))
      )
    )
    for
      src <- source(wb) // an .xlsx source: an .xlsb record always carries a value
      out <- xlsbOut()
      run <- CliHarness.run("-f", src.toString, "-o", out.toString, "putf", "B1", "=A1*2")
      b1 <- value(out, ref"B1")
      c1 <- value(out, ref"C1")
      copied <- xlsbOut()
      runCopy <- CliHarness.run("-f", src.toString, "-o", copied.toString, "copy", "B1", "B1")
      copiedB1 <- value(copied, ref"B1")
      copiedC1 <- value(copied, ref"C1")
    yield
      ok(run)
      assertEquals(b1, Some(num(10)))
      assertEquals(c1, Some(num(11)))
      ok(runCopy)
      assertEquals(copiedB1, Some(num(10)))
      assertEquals(copiedC1, Some(num(11)))
  }

  test("an .xlsb book with a CSE array saves after put and recalc, the array intact") {
    for
      src <- xlsbSource(book())
      before <- value(src, ref"B3")
      put <- xlsbOut()
      run1 <- CliHarness.run("-f", src.toString, "-o", put.toString, "put", "A2", "30")
      _ = ok(run1)
      b3 <- value(put, ref"B3")
      c1 <- value(put, ref"C1")
      kind <- kindAt(put, ref"B2")
      member <- kindAt(put, ref"B3")
      again <- xlsbOut()
      run2 <- CliHarness.run("-f", put.toString, "-o", again.toString, "put", "A1", "5")
      b3Again <- value(again, ref"B3")
      recalced <- xlsbOut()
      run3 <- CliHarness.run("-f", again.toString, "-o", recalced.toString, "recalc")
      b2Recalced <- value(recalced, ref"B2")
    yield
      assertEquals(before, Some(num(40)))
      ok(run1)
      assertEquals(b3, Some(num(60)))
      assertEquals(c1, Some(num(61)))
      assertEquals(kind, Some(FormulaKind.ArrayFormula(CellRange(ref"B2", ref"B3"))))
      assertEquals(member, None) // still the array's constant cell, not a formula of its own
      ok(run2)
      assertEquals(b3Again, Some(num(60)))
      ok(run3)
      assertEquals(b2Recalced, Some(num(10)))
  }
