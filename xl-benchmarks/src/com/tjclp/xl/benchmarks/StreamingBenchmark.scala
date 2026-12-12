package com.tjclp.xl.benchmarks

import java.nio.file.{Files, Path}
import java.util.concurrent.TimeUnit

import cats.effect.IO
import cats.effect.unsafe.implicits.global
import fs2.Stream
import org.openjdk.jmh.annotations.*

import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.io.{ExcelIO, RowData}

/** End-to-end row streaming, including ZIP, SST and filesystem costs. No retained workbook. */
@State(Scope.Benchmark)
@BenchmarkMode(Array(Mode.AverageTime))
@OutputTimeUnit(TimeUnit.MILLISECONDS)
@Warmup(iterations = 3, time = 1)
@Measurement(iterations = 5, time = 1)
@Fork(1)
@Threads(1)
@SuppressWarnings(Array("org.wartremover.warts.Var"))
class StreamingBenchmark:
  @Param(Array("100000"))
  var rows: Int = 100000

  @Param(Array("xlsx", "xlsb"))
  var format: String = "xlsx"

  @Param(Array("numeric", "mixed", "unique"))
  var data: String = "mixed"

  private val excel = ExcelIO.instance[IO]
  private lazy val input: Path = Files.createTempFile("xl-stream-input-", s".$format")
  private lazy val output: Path = Files.createTempFile("xl-stream-output-", s".$format")

  private def source: Stream[IO, RowData] =
    Stream.fromIterator[IO]((1 to rows).iterator, 256).map { i =>
      val cells = (0 until 8).iterator.map { col =>
        val value =
          if data == "numeric" || col < 6 then CellValue.Number(BigDecimal(i * 10 + col))
          else if col == 6 then CellValue.Bool(i % 2 == 0)
          else CellValue.Text("item " + (if data == "unique" then i else i % 64))
        col -> value
      }.toMap
      RowData(i, cells)
    }

  private def write(path: Path): Unit =
    source.through(excel.writeStream(path, "Data")).compile.drain.unsafeRunSync()

  @Setup(Level.Trial)
  def setup(): Unit =
    write(input)
    require(readRows() == rows.toLong * 8)
    require(readTail() == (rows - rows * 9 / 10).toLong * 2)

  @TearDown(Level.Trial)
  def teardown(): Unit =
    Files.deleteIfExists(input)
    Files.deleteIfExists(output)
    ()

  @Benchmark
  def writeRows(): Unit = write(output)

  @Benchmark
  def readRows(): Long =
    excel.readStream(input).compile.fold(0L)(_ + _.cells.size).unsafeRunSync()

  /** Skip the first 90% of rows and select only B:C, forcing a scan up to the end. */
  @Benchmark
  def readTail(): Long =
    val range = CellRange(ARef.from0(1, rows * 9 / 10), ARef.from0(2, rows - 1))
    excel.readStreamRange(input, range).compile.fold(0L)(_ + _.cells.size).unsafeRunSync()
