package com.tjclp.xl.cli

import java.nio.file.{Files, Path}
import java.util.concurrent.atomic.AtomicInteger
import scala.util.Using

import cats.effect.{IO, Resource}
import fs2.Stream
import munit.CatsEffectSuite

import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.cli.commands.WorkbookCommands
import com.tjclp.xl.cli.contract.CliException
import com.tjclp.xl.io.{ExcelIO, RowData}
import com.tjclp.xl.io.streaming.StringLookup
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig

class SheetListingSpillSpec extends CatsEffectSuite:
  private def fixture = for
    dir <- Resource.make(IO.blocking(Files.createTempDirectory("xl-sheets-")))(d =>
      IO.blocking(Files.delete(d))
    )
    path <- Resource.make(IO.blocking(Files.createTempFile("xl-sheets-", ".xlsx")))(p =>
      IO.blocking(Files.delete(p))
    )
  yield (dir, path)

  private def rows = Stream
    .fromIterator[IO]((1 to 5000).iterator, 128)
    .map(i => RowData(i, Map(0 -> CellValue.Text(s"label-$i"))))

  test(
    "sheets shares one lookup for missing dimensions and releases the configured scratch files"
  ) {
    fixture.use { (dir, path) =>
      val opened = new AtomicInteger()
      def countFiles = Using.resource(Files.list(dir))(_.count())
      val reader = new ExcelIO[IO](_ => IO.unit):
        override def spillDir = Some(dir)
        override private[xl] def xmlStrings(
          p: Path,
          config: ReaderConfig
        ): Resource[IO, StringLookup] =
          super
            .xmlStrings(p, config)
            .evalTap(_ =>
              IO {
                assertEquals(countFiles, 2L)
                opened.incrementAndGet()
                ()
              }
            )
      val sheets = Seq(
        "A" -> rows,
        "B" -> Stream.emit[IO, RowData](RowData(7, Map(2 -> CellValue.Text("label-12"))))
      )
      for
        _ <- reader.writeStreamsSeq(path, sheets)
        json <- WorkbookCommands.sheetsQuickData(path, reader)
        _ <- IO {
          assertEquals(opened.get(), 1)
          assertEquals(countFiles, 0L)
          assertEquals(
            json("sheets").arr.iterator.map(_("dimension").str).toList,
            List("A1:A5000", "C7:C7")
          )
        }
        text <- WorkbookCommands.sheetsQuick(path, reader)
        _ <- IO {
          assert(text.contains("A1:A5000") && text.contains("C7:C7"), text)
          assertEquals(opened.get(), 2)
          assertEquals(countFiles, 0L)
        }
        _ <- reader.writeStreamsSeqWithAutoDetect(path, Seq("Data" -> rows))
        _ <- WorkbookCommands.sheetsQuickData(path, reader)
      yield assertEquals(opened.get(), 2, "declared dimensions must not open the string table")
    }
  }

  test("fallback scans enforce the configured shared string cap") {
    fixture.use { (dir, path) =>
      val reader = ExcelIO
        .instance[IO]
        .withSpillDir(dir)
        .withStreamLimits(ReaderConfig.default.copy(maxUncompressedSize = 65536))
      for
        _ <- rows.through(reader.writeStream(path, "Data")).compile.drain
        result <- WorkbookCommands.sheetsQuickData(path, reader).attempt
      yield result match
        case Left(e: CliException) => assertEquals(e.error.code, "SECURITY_ERROR")
        case other => fail(s"expected a shared-string security error, got $other")
    }
  }
