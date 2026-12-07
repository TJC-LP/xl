package com.tjclp.xl.io

import java.nio.file.Files
import cats.effect.{IO, Resource}
import fs2.Stream
import munit.CatsEffectSuite

import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.WriterConfig
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.numfmt.NumFmt

class XlsbStreamingWriteApiSpec extends CatsEffectSuite:
  private val excel = ExcelIO.instance[IO]
  private def file = Resource.make(IO.blocking(Files.createTempFile("xl-row-api-", ".xlsb")))(p =>
    IO.blocking(Files.deleteIfExists(p)).void
  )

  test("one-pass binary export and range read resolve shared strings through the spill directory") {
    file.use { path =>
      val first = Stream
        .emits(
          (1 to 180)
            .map(i => RowData(i, Map(0 -> CellValue.Text(s"row-$i"), 1 -> CellValue.Number(i))))
        )
        .covary[IO]
      val second = Stream
        .emit(
          RowData(
            2,
            Map(0 -> CellValue.Formula("SUM(First!B1:B180)", Some(CellValue.Number(16290))))
          )
        )
        .covary[IO]
      for
        _ <- excel.writeStreamsSeqWithAutoDetect(
          path,
          Seq("First" -> first, "Second" -> second),
          WriterConfig.default
        )
        meta <- excel.readMetadata(path)
        selected <- excel.readSheetStreamRange(path, "First", ref"A169:B169").compile.toList
        last <- excel.readStreamByIndex(path, 2).compile.lastOrError
      yield
        assertEquals(meta.sheets.map(_.dimension), Vector(Some(ref"A1:B180"), Some(ref"A2:A2")))
        assertEquals(
          selected.map(_.cells),
          List(Map(0 -> CellValue.Text("row-169"), 1 -> CellValue.Number(169)))
        )
        assertEquals(
          last.cells.get(0),
          Some(CellValue.Formula("SUM(First!B1:B180)", Some(CellValue.Number(16290))))
        )
    }
  }

  test("styled single-sheet export preserves number formats through the normal API") {
    file.use { path =>
      val row = StyledRowData(5, Map(3 -> CellValue.Number(BigDecimal("0.25"))), Map(3 -> 0))
      for
        _ <- Stream
          .emit(row)
          .covary[IO]
          .through(
            excel.writeStreamStyledWithAutoDetect(
              path,
              "Rates",
              Vector(CellStyle.default.withNumFmt(NumFmt.Percent))
            )
          )
          .compile
          .drain
        details <- excel.streamCellDetails(path, "Rates", ref"D5")
      yield
        assertEquals(details.style.map(_.numFmt), Some(NumFmt.Percent))
        assertEquals(details.value, CellValue.Number(BigDecimal("0.25")))
    }
  }
