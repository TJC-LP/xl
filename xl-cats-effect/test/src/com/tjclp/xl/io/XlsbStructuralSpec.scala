package com.tjclp.xl.io

import java.nio.file.{Files, Path}
import java.util.zip.ZipFile
import scala.util.Using
import cats.effect.{IO, Resource}
import munit.CatsEffectSuite
import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.TestFixtures
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.numfmt.NumFmt

class XlsbStructuralSpec extends CatsEffectSuite:
  private val excel = ExcelIO.instance[IO]
  private def output = Resource.make(IO.blocking(Files.createTempFile("xl-structural-", ".xlsb")))(
    p => IO.blocking(Files.deleteIfExists(p)).void
  )

  test(
    "add sparse rows and cells, remove a cell, create a style and formula, and retire the stale chain"
  ) {
    val path = TestFixtures.copyToTemp("poi-sample.xlsb")
    output.use { dest =>
      for
        w <- excel.read(path)
        original = w.sheets(0)
        style = CellStyle.default.withNumFmt(NumFmt.Percent)
        (registry, id) = original.styleRegistry.register(style)
        changed = original
          .copy(styleRegistry = registry)
          .remove(ref"B1")
          .put(ref"C1", CellValue.Number(3))
          .put(Cell(ref"B40", CellValue.Number(BigDecimal("0.25")), Some(id)))
          .put(ref"XFD75", CellValue.Formula("C1*2", Some(CellValue.Number(6))))
        saved <- excel.writeR(w.put(changed), dest)
        _ = assertEquals(saved, Right(()))
        opened <- excel.read(dest)
      yield
        val sheet = opened.sheets(0)
        assertEquals(sheet.cells.get(ref"B1"), None)
        assertEquals(sheet(ref"C1").value, CellValue.Number(3))
        assertEquals(sheet(ref"B40").value, CellValue.Number(BigDecimal("0.25")))
        assertEquals(
          sheet(ref"B40").styleId
            .flatMap(i => sheet.styleRegistry.styles.lift(i.value))
            .map(_.numFmt),
          Some(NumFmt.Percent)
        )
        assertEquals(sheet(ref"XFD75").value, CellValue.Formula("C1*2", Some(CellValue.Number(6))))
        assertEquals(sheet(ref"B10").value, original(ref"B10").value)
        Using.resource(new ZipFile(dest.toFile))(zip =>
          assert(Option(zip.getEntry("xl/calcChain.bin")).isEmpty)
        )
    }
  }

  test("removing all first-sheet SST references compacts IDs still used on another worksheet") {
    val path = TestFixtures.copyToTemp("poi-sample.xlsb")
    output.use { dest =>
      for
        w <- excel.read(path)
        first = w.sheets(0)
        without = first.cells.iterator
          .filter(_.col.index0 == 0)
          .foldLeft(first)((s, c) => s.remove(c.ref))
        saved <- excel.writeR(w.put(without), dest)
        _ = assertEquals(saved, Right(()))
        again <- excel.read(dest)
      yield
        assertEquals(again.sheets(1).cells, w.sheets(1).cells)
        assertEquals(again.sheets(0).cells.size, first.cells.size - 10)
    }
  }
