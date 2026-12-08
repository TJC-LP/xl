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
    yield
      assertNotEquals(run.exit, 0, run.toString)
      assert(run.toString.contains("edit XLSB formula group"), run.toString)
      assert(!written, "nothing is written")
      ok(runXlsx) // .xlsx stores the cell as a plain value: Excel keeps it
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
