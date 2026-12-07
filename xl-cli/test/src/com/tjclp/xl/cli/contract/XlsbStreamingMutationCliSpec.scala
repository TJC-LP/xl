package com.tjclp.xl.cli.contract

import java.nio.file.Files
import cats.effect.{IO, Resource}
import munit.CatsEffectSuite
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.TestFixtures
import com.tjclp.xl.styles.numfmt.NumFmt

class XlsbStreamingMutationCliSpec extends CatsEffectSuite:
  private val excel = ExcelIO.instance[IO]
  private def file = Resource.make(IO.blocking(Files.createTempFile("xl-stream-cli-", ".xlsb")))(
    p => IO.blocking(Files.deleteIfExists(p)).void
  )

  test("stream put, style, formula and batch edit the existing binary package") {
    val src = TestFixtures.copyToTemp("poi-sample.xlsb")
    file.use { dest =>
      val edit = List("-f", dest.toString, "-s", "Sheet1", "--stream", "-i")
      for
        put <- CliHarness.run(
          "-f",
          src.toString,
          "-s",
          "Sheet1",
          "--stream",
          "-o",
          dest.toString,
          "put",
          "B1",
          "1000"
        )
        _ = assertEquals(put.exit, 0, put.stderr)
        style <- CliHarness.run(edit ++ List("style", "B1", "--bold"), "")
        _ = assertEquals(style.exit, 0, style.stderr)
        formula <- CliHarness.run(edit ++ List("putf", "C1", "=B1*2"), "")
        _ = assertEquals(formula.exit, 0, formula.stderr)
        batch <- CliHarness.run(
          edit ++ List("batch", "-"),
          """[{"op":"put","ref":"D4","value":0.25,"format":"percent"},{"op":"merge","range":"F2:G2"},{"op":"rowheight","row":4,"height":22}]"""
        )
        _ = assertEquals(batch.exit, 0, batch.stderr)
        book <- excel.read(dest)
      yield
        val s = book.sheets(0)
        assertEquals(s(ref"B1").value, CellValue.Number(1000))
        assert(
          s(ref"B1").styleId.flatMap(i => s.styleRegistry.styles.lift(i.value)).exists(_.font.bold)
        )
        assert(s(ref"C1").value match {
          case f: CellValue.Formula => f.expression == "B1*2"; case _ => false
        })
        assertEquals(s(ref"D4").value, CellValue.Number(BigDecimal("0.25")))
        assertEquals(
          s(ref"D4").styleId.flatMap(i => s.styleRegistry.styles.lift(i.value)).map(_.numFmt),
          Some(NumFmt.Percent)
        )
        assert(s.mergedRanges.contains(ref"F2:G2"))
        assertEquals(s.rowProperties.get(ref"D4".row).flatMap(_.height), Some(22d))
        assertEquals(book.sheets.map(_.name.value), Vector("Sheet1", "rich test", "Sheet3"))
    }
  }
