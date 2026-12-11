package com.tjclp.xl.io.streaming

import java.io.{ByteArrayInputStream, InputStream}
import java.nio.file.{Files, Path}
import java.util.concurrent.atomic.AtomicBoolean
import scala.util.Using
import scala.jdk.CollectionConverters.*
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.{XLError, XLException}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.{Biff12Out, XlsbRichString}
import com.tjclp.xl.richtext.{RichText, TextRun}
import com.tjclp.xl.styles.font.Font

class XlsbSharedStringIndexSpec extends CatsEffectSuite:
  private val fonts = Vector(Font.default, Font.default.copy(bold = true))
  private def sst(values: Vector[CellValue], expected: Option[Int] = None): Array[Byte] =
    Biff12Out.encode { out =>
      out.record(
        159,
        Biff12Out.encode { p => p.int(values.size); p.int(expected.getOrElse(values.size)) }
      )
      values.foreach(v =>
        out.record(19, XlsbRichString.write(v, fonts).fold(e => fail(e.message), identity))
      )
      out.record(160)
    }
  private def dir[A](use: Path => IO[A]) =
    Resource
      .make(IO.blocking(Files.createTempDirectory("xl-string-index-spec-")))(p =>
        IO.blocking(
          Using.resource(Files.walk(p))(
            _.iterator().asScala.toVector.reverse.foreach(Files.deleteIfExists)
          )
        ).void
      )
      .use(use)
  private def files(p: Path): Long = Using.resource(Files.list(p))(_.count())
  private def input(b: Array[Byte]) =
    Resource.fromAutoCloseable(IO(new ByteArrayInputStream(b): InputStream))

  test("ordered and concurrent random reads return complete Unicode and rich string values") {
    dir { path =>
      val rich =
        CellValue.RichText(RichText(Vector(TextRun("first", None), TextRun("β😀", Some(fonts(1))))))
      val data = Vector.tabulate(300)(i => if i == 117 then rich else CellValue.Text("string-" + i))
      val closed = new AtomicBoolean()
      val in = Resource.make(IO(new ByteArrayInputStream(sst(data)): InputStream))(s =>
        IO.blocking { s.close(); closed.set(true) }
      )
      for
        _ <- XlsbSharedStringIndex.load("sst", in, fonts, ReaderConfig(), Some(path)).use { index =>
          IO {
            assertEquals(index.size, 300); assert(closed.get()); assertEquals(files(path), 2L);
            assertEquals(index.get(-1), None); assertEquals(index.get(300), None)
          } *>
            (0 until 800).toList.parTraverse_(i =>
              IO.blocking { val n = (i * 37) % 300; assertEquals(index.get(n), Some(data(n))) }
            )
        }
        _ <- IO.blocking(assertEquals(files(path), 0L))
      yield ()
    }
  }

  test("read-ahead crosses offset and payload boundaries and bypasses oversized entries") {
    dir { p =>
      val values = Vector.tabulate(3000) { i =>
        CellValue.Text(if i == 1000 then "Ω" * 32767 else s"row $i 😀")
      }
      XlsbSharedStringIndex.load("sst", input(sst(values)), fonts, ReaderConfig(), Some(p)).use {
        index =>
          IO.blocking {
            values.indices.foreach(i => assertEquals(index.get(i), Some(values(i))))
          } *> List(2047, 0, 1000, 2999, 2048, 3, 999, 1001).parTraverse_ { i =>
            IO.blocking(assertEquals(index.get(i), Some(values(i))))
          }
      }
    }
  }

  test(
    "incomplete, over-counted and under-counted SSTs fail during acquisition and remove both spills"
  ) {
    dir { p =>
      val v = Vector(CellValue.Text("a"))
      List(sst(v).dropRight(2), sst(v, Some(0)), sst(v, Some(3)), Array.emptyByteArray).traverse_ {
        raw =>
          XlsbSharedStringIndex
            .load("sst", input(raw), fonts, ReaderConfig(), Some(p))
            .use(_ => IO.unit)
            .attempt
            .map { v =>
              assert(
                v.left.toOption
                  .collect { case e: XLException => e.error }
                  .exists(_.isInstanceOf[XLError.ParseError])
              )
              assertEquals(files(p), 0L)
            }
      }
    }
  }

  test("size and per-string limits apply to every SST item even when no row references it") {
    dir { p =>
      val raw = sst(Vector(CellValue.Text("long enough")))
      List(ReaderConfig(maxStringLength = 2), ReaderConfig(maxUncompressedSize = 6)).traverse_ {
        cfg =>
          XlsbSharedStringIndex
            .load("sst", input(raw), fonts, cfg, Some(p))
            .use(_ => IO.unit)
            .attempt
            .map { r =>
              assert(
                r.left.toOption
                  .collect { case e: XLException => e.error }
                  .exists(_.isInstanceOf[XLError.SecurityError])
              )
              assertEquals(files(p), 0L)
            }
      }
    }
  }

  test("empty tables need no sentinel cell") {
    dir(p =>
      XlsbSharedStringIndex
        .load("sst", input(sst(Vector.empty)), fonts, ReaderConfig(), Some(p))
        .use(s => IO(assertEquals(s.get(0), None)))
    )
  }
