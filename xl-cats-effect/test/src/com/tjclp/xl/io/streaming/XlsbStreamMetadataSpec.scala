package com.tjclp.xl.io.streaming

import java.io.{ByteArrayInputStream, InputStream}
import java.nio.file.{Files, FileSystems, Path}

import scala.util.Using

import cats.effect.{IO, Resource}
import cats.syntax.all.*
import fs2.Stream
import munit.CatsEffectSuite

import com.tjclp.xl.cells.{CellValue, FormulaKind}
import com.tjclp.xl.error.{XLError, XLException}
import com.tjclp.xl.io.{ExcelIO, RowData, XlsbStreamEdits}
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.{Biff12Out, XlsbDynamicMetadata}

class XlsbStreamMetadataSpec extends CatsEffectSuite:
  private def directory = Resource.make(IO.blocking(Files.createTempDirectory("xl-biff-cm-test-")))(
    p => IO.blocking(Files.delete(p))
  )

  private def files(dir: Path): Long = Using.resource(Files.list(dir))(_.count())

  private def load(bytes: Array[Byte], dir: Path, config: ReaderConfig = ReaderConfig.default) =
    val in = Resource.fromAutoCloseable(IO {
      new ByteArrayInputStream(bytes) {
        override def read(b: Array[Byte], off: Int, n: Int): Int =
          assert(n <= 8192, s"requested $n bytes in one read")
          super.read(b, off, n)
      }: InputStream
    })
    XlsbStreamMetadata.load("metadata.bin", in, config, Some(dir), Some(bytes.length.toLong))

  // The cell directory precedes both dictionaries and contains groups larger than a read buffer.
  // Alternate content and non-Excel extensions may use the same IDs without changing the result.
  private def metadata(n: Int, flag: Int = 1): Array[Byte] = Biff12Out.encode { w =>
    def rec(id: Int)(fields: Biff12Out => Unit): Unit = w.record(id, Biff12Out.encode(fields))
    w.record(332)
    rec(337) { p => p.int(1); p.int(0) }
    rec(51) { p => p.int(1); p.int(2); p.int(0) }
    w.record(338)
    rec(337) { p => p.int(n); p.int(1) }
    (1 to n).foreach { cm =>
      rec(51) { p =>
        val extra = if cm == n then 5000 else 1
        p.int(1 + extra)
        (0 until extra).foreach { j =>
          p.int(Int.MaxValue); p.int(if j == 0 then cm else Int.MaxValue)
        }
        p.int(2); p.int(if cm == 2 then 1 else 0)
      }
    }
    w.record(338)
    rec(334)(_.int(2))
    List("ordinary", "XLDAPR").foreach { name =>
      rec(335) { p => p.int(0); p.int(0); p.wideString(name) }
    }
    w.record(336)
    rec(339) { p => p.int(2); p.wideString("XLDAPR") }
    List(2, 3).foreach { product =>
      w.record(52)
      rec(35) { p => p.short(2); p.short(product) }
      w.record(4096)
      rec(4097) { p => p.byte(flag); p.byte(0) }
      w.record(36)
      w.record(53)
    }
    w.record(340)
    w.record(333)
  }

  test("the streamed cell directory agrees with the model across spill pages and late types") {
    directory.use { dir =>
      val bytes = metadata(20000)
      val expected =
        XlsbDynamicMetadata.read("metadata.bin", bytes).fold(e => fail(e.message), identity)
      assertEquals(expected.size, 19999)
      assert(!expected.contains(2))
      load(bytes, dir).use { index =>
        IO.blocking {
          assert(files(dir) > 0)
          List(20000, 1, 2, 16384, 16383, 0, -1, Int.MaxValue).foreach { cm =>
            assertEquals(index.get(cm), expected.get(cm))
          }
          assertEquals(index.entries.toMap, expected)
        }
      } *> IO.blocking(assertEquals(files(dir), 0L))
    }
  }

  test("invalid BIFF framing, flags and inflation limits release partial directories") {
    directory.use { dir =>
      val bytes = metadata(4000)
      val cases = List(
        (bytes.dropRight(1), ReaderConfig.default, false),
        (bytes ++ bytes, ReaderConfig.default, false),
        (metadata(4000, 2), ReaderConfig.default, false),
        (bytes, ReaderConfig.default.copy(maxUncompressedSize = 70000), true)
      )
      cases.traverse_ { (part, config, limited) =>
        load(part, dir, config).use(_ => IO.unit).attempt.map { result =>
          result match
            case Left(e: XLException) =>
              e.error match
                case _: XLError.SecurityError => assert(limited)
                case _: XLError.ParseError => assert(!limited)
                case other => fail(other.toString)
            case other => fail(other.toString)
          assertEquals(files(dir), 0L)
        }
      }
    }
  }

  test(
    "ExcelIO resolves dynamic anchors via the temporary directory and removes spills on early stop"
  ) {
    val source = Resource.make(IO.blocking(Files.createTempFile("xl-biff-cm-", ".xlsb")))(p =>
      IO.blocking(Files.delete(p))
    )
    (source, directory).tupled.use { (path, dir) =>
      val excel = ExcelIO.instance[IO].withSpillDir(dir)
      val cell =
        CellValue.Formula("1", Some(CellValue.Number(1)), FormulaKind.dynamicArray(ref"A1:A1"))
      val row = RowData(1, Map(0 -> cell))
      for
        _ <- Stream.emit(row).covary[IO].through(excel.writeStream(path, "Data")).compile.drain
        _ <- IO.blocking {
          Using.resource(FileSystems.newFileSystem(path)) { fs =>
            Files.write(fs.getPath("/xl/metadata.bin"), metadata(20000))
          }
        }
        _ <- IO.blocking {
          val area = ref"A1:A1"
          val spills =
            XlsbStreamEdits.dynamicSpills(path, "Data", Vector(area), spillDir = Some(dir))
          assertEquals(spills, Right(Vector((area.start, area, "1"))))
          assertEquals(files(dir), 0L)
          val missing = dir.resolve("missing")
          assert(
            XlsbStreamEdits
              .dynamicSpills(path, "Data", Vector(area), spillDir = Some(missing))
              .isLeft
          )
        }
        first <- excel
          .readStream(path)
          .take(1)
          .evalTap(_ => IO.blocking(assert(files(dir) > 0)))
          .compile
          .lastOrError
      yield
        assertEquals(first.cells.get(0), Some(cell))
        assertEquals(files(dir), 0L)
    }
  }
