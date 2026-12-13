package com.tjclp.xl.cli.read

import java.nio.file.{Files, Path}
import java.util.concurrent.atomic.AtomicInteger

import scala.jdk.CollectionConverters.*
import scala.util.Using

import cats.effect.{IO, Ref, Resource}
import cats.syntax.all.*
import fs2.Stream
import munit.CatsEffectSuite

import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.cli.{CliIO, Main, ViewFormat}
import com.tjclp.xl.cli.contract.{Outcome, OutputMode}
import com.tjclp.xl.io.{ExcelIO, RowData}
import com.tjclp.xl.io.streaming.{StringLookup, WorkbookRows}
import com.tjclp.xl.ooxml.SharedStrings
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig

class MultiViewStreamSpec extends CatsEffectSuite:
  private def fixture(ext: String) = for
    dir <- Resource.make(IO.blocking(Files.createTempDirectory("xl-view-index-")))(d =>
      IO.blocking(Files.delete(d))
    )
    path <- Resource.make(IO.blocking(Files.createTempFile("xl-view-", ext)))(p =>
      IO.blocking(Files.deleteIfExists(p)).void
    )
    rows = Stream
      .fromIterator[IO]((1 to 5000).iterator, 128)
      .map(i => RowData(i, Map(0 -> CellValue.Text(s"label-$i"))))
    other = Stream.emit[IO, RowData](RowData(1, Map(0 -> CellValue.Text("label-5000"))))
    _ <- Resource.eval(
      ReadTestKit.excel.writeStreamsSeq(path, Seq("First" -> rows, "Second" -> other))
    )
  yield (dir, path)

  List(".xlsx", ".xlsb").foreach { ext =>
    test(s"$ext: a workbook-wide string limit fails before the first result and cleans up") {
      fixture(ext).use { (dir, path) =>
        val limits = ReaderConfig.default.copy(maxUncompressedSize = 65536)
        val reader = ReadTestKit.excel.withSpillDir(dir).withStreamLimits(limits)
        val query = ReadTestKit
          .view(None, ViewFormat.Json)
          .copy(ranges = List("Missing!A1", "First!A1", "Second!A1"))
        for
          source <- StreamingSource(path, reader, limits)
          payload <- Reads.run(query, source, None, OutputMode.Json, _ => IO.unit)
          sinks <- CliIO.capturing("")
          code <- Main.emit(Outcome.ok("view", payload), OutputMode.Json, sinks._1)
          output <- sinks._2
          remaining <- IO.blocking(Using.resource(Files.list(dir))(_.count()))
        yield
          assertEquals(code.code, 3, output._1.take(400))
          val envelope = ujson.read(output._1)
          assertEquals(envelope("error")("code").str, "SECURITY_ERROR")
          assertEquals(envelope("data"), ujson.Null)
          assertEquals(remaining, 0L)
      }
    }

    test(
      s"$ext: one disk index across windows, headers and spans, released even on a closed pipe"
    ) {
      fixture(ext).use { (dir, path) =>
        val acquisitions = new AtomicInteger()
        val prefix = if ext == ".xlsb" then "xl-biff-sst-" else "xl-sst-"
        def files = IO.blocking(
          Using.resource(Files.list(dir))(
            _.iterator().asScala.map(_.getFileName.toString).filter(_.startsWith(prefix)).toSet
          )
        )
        val open = Ref.of[IO, Vector[String]](Vector.empty)
        open.flatMap { scans =>
          def track(book: WorkbookRows[IO]) = book.copy(rows =
            (name, window) => Stream.exec(scans.update(_ :+ name.value)) ++ book.rows(name, window)
          )
          val reader = new ExcelIO[IO](_ => IO.unit):
            override def spillDir = Some(dir)
            override def loadSharedStrings(
              path: Path,
              config: ReaderConfig
            ): IO[Option[SharedStrings]] =
              IO.raiseError(new AssertionError("unbounded shared strings"))
            override private[xl] def binaryWorkbookRows(p: Path) =
              super
                .binaryWorkbookRows(p)
                .evalTap(_ => IO(acquisitions.incrementAndGet()).void)
                .map(track)
            override private[xl] def xmlStrings(p: Path, config: ReaderConfig) =
              super.xmlStrings(p, config).evalTap(_ => IO(acquisitions.incrementAndGet()).void)
            override private[xl] def xmlWorkbookRows(
              p: Path,
              strings: StringLookup,
              styles: com.tjclp.xl.ooxml.style.WorkbookStyles
            ) = super.xmlWorkbookRows(p, strings, styles).map(track)

          val query = ReadTestKit
            .view(None, ViewFormat.Ndjson, headerRow = Some(1))
            .copy(ranges = List("First!A5000", "Second!A:A", "First!A2"))
          def run(io: CliIO) = StreamingSource.withScope(stream = true) { scope =>
            for
              source <- StreamingSource(path, reader, ReaderConfig.default, scope)
              result <- Reads.run(query, source, None, OutputMode.Text, _ => IO.unit)
              code <- Main.emit(Outcome.ok("view", result), OutputMode.Text, io)
            yield code.code
          }

          for
            writes <- Ref.of[IO, Vector[(String, Set[String], Vector[String])]](Vector.empty)
            sinks <- CliIO.capturing("")
            io = sinks._1.copy(write =
              text =>
                (files, scans.get).tupled.flatMap((current, seen) =>
                  writes.update(_ :+ ((text, current, seen)))
                )
            )
            code <- run(io)
            chunks <- writes.get
            closed <- files
            _ = assertEquals(code, 0)
            _ = assertEquals(chunks.size, 3)
            _ = assertEquals(chunks.map(_._2).distinct.size, 1)
            _ = assertEquals(chunks(0)._2.size, 2)
            _ = assertEquals(
              chunks(0)._3,
              Vector("First", "First"),
              "first line precedes second scan"
            )
            _ = assert(chunks(0)._1.contains("label-5000"), chunks(0)._1)
            _ = assert(chunks(2)._1.contains("label-2"), chunks(2)._1)
            _ = assertEquals(acquisitions.get(), 1)
            _ = assertEquals(closed, Set.empty[String])
            _ <- scans.set(Vector.empty)
            stopped <- run(io.copy(write = _ => IO.raiseError(CliIO.StdoutClosed)))
            pulled <- scans.get
            afterStop <- files
          yield
            assertEquals(stopped, 0)
            assertEquals(pulled, Vector("First", "First"))
            assertEquals(acquisitions.get(), 2)
            assertEquals(afterStop, Set.empty[String])
        }
      }
    }
  }
