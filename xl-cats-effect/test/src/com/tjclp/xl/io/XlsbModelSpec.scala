package com.tjclp.xl.io

import java.nio.file.Files
import cats.effect.{IO, Resource}
import munit.CatsEffectSuite
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.TestFixtures

class XlsbModelSpec extends CatsEffectSuite:
  private val excel = ExcelIO.instance[IO]

  test("ordinary workbook APIs inspect package content and preserve formula text and caches") {
    // This fixture loader gives even the binary input an .xlsx suffix.
    val source = TestFixtures.copyToTemp("poi-sample.xlsb")
    val dest = Resource.make(IO.blocking(Files.createTempFile("xl-model-", ".xlsb")))(path =>
      IO.blocking(Files.deleteIfExists(path)).void
    )
    dest.use { target =>
      for
        wb <- excel.read(source)
        _ <- excel.write(wb, target)
        reopened <- excel.readR(target)
      yield
        assertEquals(Files.mismatch(source, target), -1L)
        val book = reopened.fold(e => fail(e.message), identity)
        assert(book.sourceContext.flatMap(_.xlsb).nonEmpty)
        book.sheets(0)(ref"B10").value match
          case CellValue.Formula(expression, cached, _) =>
            assertEquals(expression, "SUM(B1:B9)")
            assertEquals(cached, Some(CellValue.Number(4995)))
          case v => fail(s"expected stored formula, got $v")
        assert(book.metadata.calcPr.isDefined)
    }
  }
