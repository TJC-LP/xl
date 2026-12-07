package com.tjclp.xl.io

import cats.effect.IO
import munit.CatsEffectSuite
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.TestFixtures
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig

class XlsbStreamingApiSpec extends CatsEffectSuite:
  private val excel = ExcelIO.instance[IO]
  private lazy val source = TestFixtures.copyToTemp("poi-sample.xlsb")

  test("metadata, dimensions, bounded row selection and preloaded tables use binary parts") {
    for
      meta <- excel.readMetadata(source)
      dim <- excel.readDimension(source, 1)
      styles <- excel.loadStyles(source)
      strings <- excel.loadSharedStrings(source, ReaderConfig.default)
      first <- excel.readStream(source).compile.toVector
      ranged <- excel.readSheetStreamRange(source, "Sheet1", ref"B9:B10", strings).compile.toVector
      byIndex <- excel.readStreamByIndexRange(source, 1, ref"B9:B10").compile.toVector
      details <- excel.streamCellDetails(source, "Sheet1", ref"B10", strings, styles)
    yield
      assertEquals(meta.sheets.map(_.name.value), Vector("Sheet1", "rich test", "Sheet3"))
      assertEquals(meta.sheets(0).dimension, dim)
      assertEquals(dim, Some(ref"A1:B10"))
      assertEquals(first.size, 10)
      assertEquals(ranged.map(_.rowIndex), Vector(9, 10))
      assertEquals(ranged, byIndex)
      assertEquals(ranged.flatMap(_.cells.keys).toSet, Set(1))
      details.value match
        case CellValue.Formula(text, cache, _) =>
          assertEquals(text, "SUM(B1:B9)")
          assertEquals(cache, Some(CellValue.Number(4995)))
        case v => fail(s"expected binary formula, got $v")
      assertEquals(ranged(1).cells.get(1), Some(details.value))
  }
