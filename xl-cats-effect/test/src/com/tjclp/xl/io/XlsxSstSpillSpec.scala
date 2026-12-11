package com.tjclp.xl.io

import java.nio.charset.StandardCharsets.UTF_8
import java.nio.file.{Files, Path}
import java.util.zip.ZipFile

import scala.jdk.CollectionConverters.*
import scala.util.Using

import cats.effect.{Deferred, IO, Resource}
import cats.syntax.all.*
import fs2.Stream

import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.ooxml.{Compression, SstPolicy, WriterConfig, XmlUtil}
import com.tjclp.xl.styles.CellStyle
import munit.CatsEffectSuite

class XlsxSstSpillSpec extends CatsEffectSuite:
  private def files[A](f: (Path, Path) => IO[A]): IO[A] =
    Resource
      .make(IO.blocking(Files.createTempDirectory("xl-xml-stream-writer-")))(d =>
        IO.blocking {
          Using.resource(Files.walk(d))(
            _.iterator.asScala.toVector.reverse.foreach(Files.deleteIfExists)
          )
        }
      )
      .use { dir =>
        IO.blocking(Files.createDirectory(dir.resolve("spill")))
          .flatMap(spill => f(dir.resolve("out.xlsx"), spill))
      }

  private def spills(dir: Path): IO[Set[String]] = IO.blocking {
    Using.resource(Files.list(dir))(_.iterator.asScala.map(_.getFileName.toString).toSet)
  }

  private def hasDictionary(dir: Path): IO[Boolean] =
    spills(dir).map(_.exists(_.startsWith("xl-sst-")))

  private def rows(strings: Vector[String]): Stream[IO, RowData] =
    Stream.emits(strings).covary[IO].zipWithIndex.map { (s, i) =>
      RowData(i.toInt + 1, Map(0 -> CellValue.Text(s)))
    }

  // U+1231 and U+1312 collide under Arrays.hashCode on big-endian UTF-16. The unpaired
  // surrogates would alias each other if the dictionary applied a lossy charset encoder.
  private val labels =
    Vector("ሱ", "a  b", "=cmd()", "_x000D_", "x&y", "é", "e\u0301", 0xd800.toChar.toString, "", "ሱ")
  private val more = Vector.tabulate(4200)(i => s"item-$i") ++
    Vector("ጒ", "ሱ", "ጒ", 0xd801.toChar.toString, "🙂", "x&y", 0xd800.toChar.toString, "=cmd()")

  for compression <- List(Compression.Stored, Compression.Deflated) do
    test(s"migration preserves IDs across sheets, secure text and exact $compression bytes") {
      files { (output, spill) =>
        val excel = ExcelIO.instance[IO].withSpillDir(spill)
        val config = WriterConfig.secure.copy(compression = compression)
        val expected = new SstAccumulator
        (labels ++ more).foreach(s => expected.indexFor(CellValue.escape(s)))
        val first = rows(labels) ++ Stream.exec(hasDictionary(spill).map(found => assert(!found)))
        val second = rows(more) ++ Stream.exec(hasDictionary(spill).map(found => assert(found)))
        val write =
          excel.writeStreamsSeqWithAutoDetect(output, Seq("One" -> first, "Two" -> second), config)
        for
          _ <- write
          bytes <- IO.blocking(Files.readAllBytes(output))
          _ <- write
          _ <- IO.blocking {
            assert(bytes.sameElements(Files.readAllBytes(output)))
            Using.resource(new ZipFile(output.toFile)) { zip =>
              val part = zip.getEntry("xl/sharedStrings.xml")
              assertEquals(part.getMethod, compression.zipMethod)
              val xml =
                Using.resource(zip.getInputStream(part))(in => new String(in.readAllBytes(), UTF_8))
              assertEquals(xml, XmlUtil.compact(expected.toSharedStrings.toXml))
            }
          }
          one <- excel.readSheetStream(output, "One").map(_.cells(0)).compile.toVector
          two <- excel.readSheetStream(output, "Two").map(_.cells(0)).compile.toVector
          leftover <- spills(spill)
        yield
          assertEquals(one, labels.map(s => CellValue.Text(CellValue.escape(s))))
          assertEquals(two, more.map(s => CellValue.Text(CellValue.escape(s))))
          assertEquals(leftover, Set.empty[String])
      }
    }

  test(
    "debug and compact rendering match the original SST bytes for short labels and empty tables"
  ) {
    files { (output, spill) =>
      val excel = ExcelIO.instance[IO].withSpillDir(spill)
      val cases = List(
        Vector.empty[String],
        Vector("one", "one", " <&\"xx>", "", "multiple  spaces", "two", "🙂")
      )
      cases.traverse_ { strings =>
        val expected = new SstAccumulator
        strings.foreach(expected.indexFor)
        List(WriterConfig.debug, WriterConfig.default).traverse_ { config =>
          rows(strings).through(excel.writeStream(output, "Data", config = config)).compile.drain *>
            IO.blocking {
              val node = expected.toSharedStrings.toXml
              val rendered =
                if config.prettyPrint then XmlUtil.prettyPrint(node) else XmlUtil.compact(node)
              Using.resource(new ZipFile(output.toFile)) { zip =>
                val part = zip.getEntry("xl/sharedStrings.xml")
                val xml = Using.resource(zip.getInputStream(part))(in =>
                  new String(in.readAllBytes(), UTF_8)
                )
                assertEquals(xml, rendered)
              }
            }
        }
      }
    }
  }

  test("large labels spill by character count and retain exact whitespace in debug mode") {
    files { (output, spill) =>
      val excel = ExcelIO.instance[IO].withSpillDir(spill)
      val big = Vector.tabulate(10)(i => i.toString + ("λ" * 32760) + " \n\t ")
      val source = rows(big).map(StyledRowData.fromRowData) ++
        Stream.exec(hasDictionary(spill).map(found => assert(found)))
      for
        _ <- source
          .through(
            excel.writeStreamStyled(
              output,
              "Data",
              Vector(CellStyle.default),
              config = WriterConfig.debug
            )
          )
          .compile
          .drain
        actual <- excel.readStream(output).map(_.cells(0)).compile.toVector
        leftover <- spills(spill)
      yield
        assertEquals(actual, big.map(CellValue.Text.apply))
        assertEquals(leftover, Set.empty[String])
    }
  }

  test("inline-only writes avoid the dictionary, even for many unique labels") {
    files { (output, spill) =>
      val excel = ExcelIO.instance[IO].withSpillDir(spill)
      val source = rows(more) ++ Stream.exec(hasDictionary(spill).map(found => assert(!found)))
      source
        .through(
          excel.writeStream(output, "Data", config = WriterConfig(sstPolicy = SstPolicy.Never))
        )
        .compile
        .drain *> spills(spill).map(leftover => assertEquals(leftover, Set.empty[String]))
    }
  }

  test("the dictionary is scoped to one run and released on source failure and cancellation") {
    files { (output, spill) =>
      val excel = ExcelIO.instance[IO].withSpillDir(spill)
      def write(tail: IO[Unit]) = (rows(more) ++ Stream.exec(tail))
        .through(excel.writeStreamWithAutoDetect(output, "Data"))
        .compile
        .drain
      val error = new IllegalArgumentException("stop")
      for
        failed <- write(IO.raiseError(error)).attempt
        _ <- IO(assertEquals(failed, Left(error)))
        afterFailure <- spills(spill)
        gate <- Deferred[IO, Unit]
        fiber <- write(gate.complete(()).void *> IO.never[Unit]).start
        active <- (gate.get *> hasDictionary(spill)).guarantee(fiber.cancel)
        afterCancel <- spills(spill)
      yield
        assertEquals(afterFailure, Set.empty[String])
        assert(active)
        assertEquals(afterCancel, Set.empty[String])
        assert(!Files.exists(output))
    }
  }
