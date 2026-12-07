package com.tjclp.xl.cli.contract

import java.nio.file.Files
import cats.effect.{IO, Resource}
import munit.CatsEffectSuite
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.TestFixtures

class XlsbCliSpec extends CatsEffectSuite:
  test("put writes an XLSB and updates the cached total through the ordinary CLI") {
    val source = TestFixtures.copyToTemp("poi-sample.xlsb")
    Resource
      .make(IO.blocking(Files.createTempFile("xl-cli-binary-", ".xlsb")))(p =>
        IO.blocking(Files.deleteIfExists(p)).void
      )
      .use { dest =>
        for
          put <- CliHarness.run(
            "-f",
            source.toString,
            "-s",
            "Sheet1",
            "-o",
            dest.toString,
            "put",
            "B1",
            "900"
          )
          _ = assertEquals(put.exit, 0, put.stderr)
          read <- ExcelIO.instance[IO].read(dest)
          view <- CliHarness.run(
            "-f",
            dest.toString,
            "-s",
            "Sheet1",
            "--stream",
            "view",
            "B10",
            "--format",
            "csv"
          )
        yield
          assertEquals(read.sheets(0)(ref"B1").value, CellValue.Number(900))
          val total = read.sheets(0)(ref"B10").value
          total match
            case CellValue.Formula(expr, cache, _) =>
              assertEquals(expr, "SUM(B1:B9)"); assertEquals(cache, Some(CellValue.Number(5784)))
            case _ => fail(s"expected recalculated formula, got $total")
          assertEquals(view.exit, 0, view.stderr)
          assertEquals(view.stdout.trim, "5784")
      }
  }
