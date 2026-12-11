package com.tjclp.xl.cli.read

import java.nio.file.{Path, Paths}
import java.util.concurrent.ConcurrentLinkedQueue
import java.util.concurrent.atomic.AtomicInteger

import scala.concurrent.ExecutionContext
import scala.jdk.CollectionConverters.*

import cats.effect.{IO, Resource}
import cats.effect.unsafe.IORuntime
import fs2.Stream
import munit.CatsEffectSuite

import com.tjclp.xl.addressing.{CellRange, SheetName}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.io.{ExcelIO, RowData}
import com.tjclp.xl.io.streaming.StringLookup
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.SharedStrings
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.metadata.LightMetadata
import com.tjclp.xl.ooxml.style.WorkbookStyles

/**
 * The streaming source's dense projection of a window: the rows the reader never emitted are filled
 * with empty records, and the window's last row ends the pull — a row past it is never a reason to
 * read on.
 */
class StreamingSourceSpec extends CatsEffectSuite:

  private val sheet = SheetName.unsafe("S")

  List("metadata", "shared strings", "styles").foreach { part =>
    test(s"memoized $part failures are cached and reported only to their caller") {
      IO.blocking {
        val reported = new ConcurrentLinkedQueue[Throwable]()
        def report(error: Throwable): Unit =
          reported.add(error)
          ()
        // Force the memo's worker to finish before the consumer can attach its join. A normal
        // thread pool hits this ordering intermittently, leaking a handled failure to stderr.
        val immediate = new ExecutionContext:
          def execute(runnable: Runnable): Unit = runnable.run()
          def reportFailure(error: Throwable): Unit = report(error)
        val runtime = IORuntime
          .builder()
          .setCompute(immediate, () => ())
          .setFailureReporter(report)
          .build()
        val loads = new AtomicInteger()
        val error = new IllegalStateException(s"$part read failed")
        def failed[A]: IO[A] = IO(loads.incrementAndGet()) *> IO.raiseError[A](error)
        val excel = new ExcelIO[IO](_ => IO.unit):
          override private[xl] def readSheetMetadata(path: Path): IO[LightMetadata] = failed
          override private[xl] def xmlStrings(
            path: Path,
            config: ReaderConfig
          ): Resource[IO, StringLookup] =
            if part == "shared strings" then Resource.eval(failed)
            else Resource.pure(StringLookup.loaded(None))
          override def loadStyles(path: Path): IO[WorkbookStyles] = failed
        def read(source: StreamingSource): IO[Unit] =
          if part == "metadata" then source.sheets.void
          else source.occupied(sheet).compile.drain
        val check = StreamingSource.withScope(stream = true) { scope =>
          for
            source <- StreamingSource(Paths.get("unused.xlsx"), excel, ReaderConfig(), scope)
            initially <- IO(loads.get())
            first <- read(source).attempt
            second <- read(source).attempt
          yield
            assertEquals(initially, 0, "the parts remain lazy")
            assert(first.isLeft)
            assertEquals(first, second, "subsequent reads receive the cached failure")
            assertEquals(loads.get(), 1, "a failed part is not reloaded")
            assertEquals(reported.iterator().asScala.toVector, Vector.empty[Throwable])
        }
        try check.unsafeRunSync()(using runtime)
        finally runtime.shutdown()
      }
    }
  }

  test("dense: gaps are filled, a row past the window ends the pull, the tail is never read") {
    val window = CellRange(ref"A1", ref"B3")
    val streamed: Stream[IO, RowData] =
      Stream.emits(
        Vector(
          RowData(1, Map(0 -> CellValue.Number(1))),
          RowData(3, Map(1 -> CellValue.Text("x"))),
          RowData(7, Map(0 -> CellValue.Number(7)))
        )
      ) ++ Stream.raiseError[IO](new IllegalStateException("pulled past the window"))
    StreamingSource.dense(streamed, sheet, window, WorkbookStyles.default).compile.toVector.map {
      rows =>
        assertEquals(
          rows.map(_.map(_.ref.toA1)),
          Vector(Vector("A1", "B1"), Vector("A2", "B2"), Vector("A3", "B3"))
        )
        assertEquals(
          rows.flatten.map(_.value),
          Vector(
            CellValue.Number(1),
            CellValue.Empty,
            CellValue.Empty,
            CellValue.Empty,
            CellValue.Empty,
            CellValue.Text("x")
          )
        )
    }
  }

  test("dense: a window the reader leaves entirely empty is every row of it, empty") {
    val window = CellRange(ref"C2", ref"D3")
    StreamingSource
      .dense(Stream.empty, sheet, window, WorkbookStyles.default)
      .compile
      .toVector
      .map { rows =>
        assertEquals(rows.map(_.map(_.ref.toA1)), Vector(Vector("C2", "D2"), Vector("C3", "D3")))
        assertEquals(rows.flatten.map(_.value), Vector.fill(4)(CellValue.Empty: CellValue))
      }
  }

  test("dense gaps stream in bounded chunks and resume at the next occupied row") {
    val window = CellRange(ref"A1", ref"Z1000")
    val last = RowData(1000, Map(25 -> CellValue.Number(42)))
    StreamingSource
      .dense(Stream.emit(last), sheet, window, WorkbookStyles.default)
      .chunks
      .map(chunk => (chunk.size, chunk.last.flatMap(_.lastOption)))
      .compile
      .toVector
      .map { chunks =>
        assertEquals(chunks.map(_._1).sum, 1000)
        assert(chunks.forall(_._1 * window.width <= 4096))
        assertEquals(chunks.lastOption.flatMap(_._2).map(_.value), Some(CellValue.Number(42)))
      }
  }

  test("numeric folds visit stored numbers and caches in order across gaps and duplicate rows") {
    val rows: Stream[IO, RowData] =
      Stream.emits(
        Vector(
          RowData(1, Map(1 -> CellValue.Number(-1))),
          RowData(
            2,
            Map(
              4 -> CellValue.Number(5),
              2 -> CellValue.Formula("1+2", Some(CellValue.Number(3))),
              0 -> CellValue.Number(-2),
              3 -> CellValue.Text("4"),
              1 -> CellValue.Number(2)
            )
          ),
          RowData(2, Map(1 -> CellValue.Number(-3))),
          RowData(21, Map.empty),
          RowData(21, Map(1 -> CellValue.Number(-4))),
          RowData(20, Map(1 -> CellValue.Number(-5))),
          RowData(
            900000,
            Map(
              1 -> CellValue.Formula("6"),
              2 -> CellValue.Formula("7", Some(CellValue.Text("7"))),
              3 -> CellValue.Number(8)
            )
          ),
          RowData(900001, Map(1 -> CellValue.Number(-6)))
        )
      ) ++ Stream.raiseError[IO](new IllegalStateException("pulled past the window"))
    def numbers(window: CellRange) =
      StreamingSource.foldNumbers(rows, window, Vector.empty[BigDecimal])(_ :+ _)
    for
      narrow <- numbers(CellRange(ref"B2", ref"D900000"))
      wide <- numbers(CellRange(ref"B2", ref"XFD900000"))
    yield
      assertEquals(narrow, Vector[BigDecimal](2, 3, 8))
      assertEquals(wide, Vector[BigDecimal](2, 3, 5, 8))
  }

  test("numeric scans report the same style failure as dense reads") {
    val failure = new IllegalArgumentException("bad styles")
    val excel = new ExcelIO[IO](_ => IO.unit):
      override def loadStyles(path: Path): IO[WorkbookStyles] = IO.raiseError(failure)
    val window = CellRange(ref"A1", ref"A5")
    for
      source <- StreamingSource(Paths.get("unused.xlsx"), excel, ReaderConfig())
      dense <- source.rows(sheet, window).compile.drain.attempt
      numeric <- source.foldNumbers(sheet, window, BigDecimal(0))(_ + _).attempt
    yield
      assertEquals(dense.left.toOption, Some(failure))
      assertEquals(numeric.left.toOption, dense.left.toOption)
  }

  test("binary CLI sources use the spill-backed lookup for rows, occupied and details") {
    val path = com.tjclp.xl.ooxml.TestFixtures.copyToTemp("poi-sample.xlsb")
    val excel = new ExcelIO[IO](_ => IO.unit):
      override def loadSharedStrings(path: Path, config: ReaderConfig): IO[Option[SharedStrings]] =
        IO.raiseError(new AssertionError("binary CLI scan loaded the entire SST"))
      override private[xl] def xmlStrings(
        path: Path,
        config: ReaderConfig
      ): Resource[IO, StringLookup] =
        Resource.eval(IO.raiseError(new AssertionError("binary CLI scan used XML strings")))
    val sheet = SheetName.unsafe("Sheet1")
    for
      source <- StreamingSource(path, excel, ReaderConfig.default)
      rows <- source.rows(sheet, ref"A1:B1").compile.toVector
      cells <- source.occupied(sheet).take(2).compile.toVector
      detail <- source.detail(sheet, ref"A1", withStyle = false)
    yield
      assertEquals(rows.map(_.size), Vector(2))
      assertEquals(cells.size, 2)
      assertEquals(detail.record.value, CellValue.Text("Lorem"))
  }

  test("a command shares one positional string table until its last pull, including early stop") {
    import java.nio.file.Files
    import scala.util.Using

    val acquired = new AtomicInteger()
    val files = for
      scratch <- Resource.make(IO.blocking(Files.createTempDirectory("xl-table-scope-")))(dir =>
        IO.blocking(Files.delete(dir))
      )
      path <- Resource.make(IO.blocking(Files.createTempFile("xl-scope-", ".xlsx")))(p =>
        IO.blocking(Files.delete(p))
      )
    yield (scratch, path)

    files.use { (scratch, path) =>
      val excel = new ExcelIO[IO](_ => IO.unit):
        override def spillDir: Option[Path] = Some(scratch)
        override private[xl] def xmlStrings(
          p: Path,
          config: ReaderConfig
        ): Resource[IO, StringLookup] =
          super.xmlStrings(p, config).evalTap(_ => IO { acquired.incrementAndGet(); () })
      def open = IO.blocking(Using.resource(Files.list(scratch))(_.count()))
      val rows = Stream
        .fromIterator[IO]((1 to 5000).iterator, 128)
        .map(i => RowData(i, Map(0 -> CellValue.Text(s"label-$i"))))
      for
        _ <- rows.through(excel.writeStream(path, "S")).compile.drain
        _ <- StreamingSource.withScope(stream = true) { scope =>
          for
            source <- StreamingSource(path, excel, ReaderConfig.default, scope)
            before <- open
            _ <- source.occupied(sheet).take(1).compile.drain
            pending <- open
            result <- source.rows(sheet, ref"A5000:A5000").compile.lastOrError
            detail <- source.detail(sheet, ref"A1", withStyle = false)
          yield
            assertEquals(before, 0L)
            assertEquals(pending, 2L)
            assertEquals(acquired.get(), 1)
            assertEquals(result.map(_.value), Vector(CellValue.Text("label-5000")))
            assertEquals(detail.record.value, CellValue.Text("label-1"))
        }
        closed <- open
      yield assertEquals(closed, 0L)
    }
  }
