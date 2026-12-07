package com.tjclp.xl.io

import java.nio.file.Files
import cats.effect.{IO, Resource}
import munit.CatsEffectSuite
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.TestFixtures

class XlsbCompactCellSpec extends CatsEffectSuite:
  private val excel = ExcelIO.instance[IO]
  test(
    "read compact contiguous cells, then delete their preceding cell without moving the survivors"
  ) {
    val source = TestFixtures.copyToTemp("compact-cells.xlsb")
    Resource
      .make(IO.blocking(Files.createTempFile("compact-edit-", ".xlsb")))(p =>
        IO.blocking(Files.deleteIfExists(p)).void
      )
      .use { out =>
        for
          wb <- excel.read(source)
          rows <- excel.readSheetStreamRange(source, "Grid", ref"C1:E2").compile.toVector
          old = wb.sheets(0)
          saved <- excel.writeR(wb.put(old.remove(ref"A1").put(ref"C2", CellValue.Number(76))), out)
          _ = assertEquals(saved, Right(()))
          reloaded <- excel.read(out)
        yield
          assertEquals(old(ref"B1").value, CellValue.Number(22))
          assertEquals(old(ref"C1").value, CellValue.Text("third"))
          assertEquals(old(ref"D1").value, CellValue.Bool(true))
          assertEquals(old(ref"E1").value, CellValue.Number(BigDecimal("0.25")))
          assertEquals(old(ref"B2").value, CellValue.Text("second"))
          assertEquals(rows(0).cells.get(2), Some(CellValue.Text("third")))
          assertEquals(rows(1).cells.get(2), Some(CellValue.Number(BigDecimal("45.125"))))
          assertEquals(reloaded.sheets(0)(ref"A1").value, CellValue.Empty)
          assertEquals(reloaded.sheets(0)(ref"B1").value, CellValue.Number(22))
          assertEquals(reloaded.sheets(0)(ref"E1").value, old(ref"E1").value)
          assertEquals(reloaded.sheets(0)(ref"C2").value, CellValue.Number(76))
      }
  }
