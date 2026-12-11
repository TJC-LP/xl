package com.tjclp.xl.io.streaming

import java.nio.file.{FileSystems, Files, Path}
import java.util.zip.{ZipEntry, ZipFile, ZipOutputStream}

import scala.jdk.CollectionConverters.*
import scala.util.Using

import cats.effect.{IO, Resource}
import cats.syntax.all.*

import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.cells.Comment
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.io.{ExcelIO, XlsbImport}
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.style.WorkbookStyles
import com.tjclp.xl.ooxml.xlsb.{Biff12Out, XlsbSheetObjects}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.styles.font.Font
import com.tjclp.xl.workbooks.Workbook
import munit.CatsEffectSuite

class XlsbCommentReaderSpec extends CatsEffectSuite:
  private val entry = "xl/comments1.bin"
  private val styles =
    WorkbookStyles.default.copy(fonts = Vector(Font.default, Font.default.withBold()))
  private def files[A](f: (Path, Path) => IO[A]): IO[A] =
    Resource
      .make(IO.blocking(Files.createTempDirectory("xl-note-lookup-")))(dir =>
        IO.blocking {
          Using.resource(Files.walk(dir))(
            _.iterator.asScala.toVector.reverse.foreach(Files.deleteIfExists)
          )
        }
      )
      .use { dir =>
        IO.blocking(Files.createDirectory(dir.resolve("spill")))
          .flatMap(spill => f(dir.resolve("notes.xlsb"), spill))
      }

  private def start(out: Biff12Out, row: Int, author: Int): Unit =
    out.record(
      635,
      Biff12Out.encode { p =>
        p.int(author)
        p.int(row)
        p.int(row)
        p.int(0)
        p.int(0)
        p.long(0L)
        p.long(0L)
      }
    )

  private def author(out: Biff12Out, value: String): Unit =
    out.record(632, Biff12Out.encode(_.wideString(value)))

  private def text(out: Biff12Out, value: String): Unit =
    out.record(637, Biff12Out.encode { p => p.byte(0); p.wideString(value) })

  private def notes(count: Int, extra: Biff12Out => Unit): Array[Byte] =
    Biff12Out.encode { out =>
      out.record(628)
      out.record(630)
      (0 until count).foreach(i => author(out, s"author-${i % 25}"))
      out.record(631)
      out.record(633)
      (0 until count).foreach { i =>
        start(out, i, i)
        if i == 0 || i == count - 1 then text(out, s"note-$i")
        out.record(636)
      }
      extra(out)
      out.record(634)
      out.record(629)
    }

  private def read(
    file: Path,
    dir: Path,
    bytes: Array[Byte],
    cfg: ReaderConfig = ReaderConfig.default
  ): XLResult[Option[Comment]] =
    Using.resource(new ZipOutputStream(Files.newOutputStream(file))) { out =>
      out.putNextEntry(new ZipEntry(entry))
      out.write(bytes)
      out.closeEntry()
    }
    Using.resource(new ZipFile(file.toFile)) { z =>
      XlsbImport
        .forStream(z, cfg)
        .flatMap(pkg => XlsbCommentReader.select(pkg, entry, ref"A1", styles, Some(dir)))
    }

  test("streamCellDetails keeps positional authors and releases both indexes") {
    files { (path, spill) =>
      val excel = ExcelIO.instance[IO].withSpillDir(spill)
      val wb = Workbook(Sheet("Notes").comment(ref"A1", Comment.plainText("seed", Some("Ada"))))
      for
        _ <- excel.write(wb, path)
        _ <- IO.blocking(Using.resource(FileSystems.newFileSystem(path)) { z =>
          Files.write(z.getPath("/" + entry), notes(5000, _ => ()))
        })
        first <- excel.streamCellDetails(path, "Notes", ref"A1")
        last <- excel.streamCellDetails(path, "Notes", ref"A5000")
        absent <- excel.streamCellDetails(path, "Notes", ref"B5000")
      yield
        assertEquals(first.comment, Some(Comment.plainText("note-0", Some("author-0"))))
        assertEquals(last.comment, Some(Comment.plainText("note-4999", Some("author-24"))))
        assertEquals(absent.comment, None)
        Using.resource(Files.list(spill))(files => assertEquals(files.count(), 0L))
    }
  }

  test("rich runs, author cleanup, optional text and extension blocks match full reads") {
    files { (file, spill) =>
      IO.blocking {
        def sample(writer: Biff12Out => Unit, name: String): Unit =
          val data = Biff12Out.encode { out =>
            out.record(628)
            author(out, name)
            out.record(37)
            start(out, 0, 1)
            out.record(38)
            start(out, 0, 0)
            writer(out)
            out.record(636)
            out.record(629)
          }
          val expected = XlsbSheetObjects.readComments(entry, data, styles.fonts, 32768)
          assert(expected.isRight)
          assertEquals(read(file, spill, data), expected.map(_.get(ref"A1")))
        sample(
          out =>
            out.record(
              637,
              Biff12Out.encode { t =>
                t.byte(1)
                t.wideString("Ada:\nReview")
                t.int(2)
                t.short(0)
                t.short(1)
                t.short(4)
                t.short(0)
              }
            ),
          "Ada"
        )
        sample(_ => (), " ")
      }
    }
  }

  test("the entire part is checked after a match, including unselected duplicate cells") {
    files { (file, spill) =>
      IO.blocking {
        val cases = List(
          notes(5000, out => { start(out, 2, 1); out.record(636) }),
          notes(2, out => { start(out, 3, 42); out.record(636) }),
          notes(2, out => start(out, 3, 1)),
          notes(2, out => text(out, "unexpected")),
          notes(2, _.record(636)),
          notes(2, out => author(out, "z" * 55)),
          notes(2, out => { start(out, 3, 1); text(out, "too long for limit"); out.record(636) })
        )
        val cfg = ReaderConfig.default.copy(maxStringLength = 12)
        cases.foreach { bytes =>
          val expected = XlsbSheetObjects.readComments(entry, bytes, styles.fonts, 12)
          assert(expected.isLeft)
          assertEquals(read(file, spill, bytes, cfg), expected.map(_.get(ref"A1")))
        }
        val good = notes(2, _ => ())
        assert(read(file, spill, good.dropRight(1)).isLeft)
        assert(read(file, spill, good ++ good).isLeft)
        val limited = read(file, spill, good, cfg.copy(maxUncompressedSize = good.length - 1L))
        limited match
          case Left(_: XLError.SecurityError) => ()
          case other => fail(s"expected a size limit failure, got $other")
        Using.resource(Files.list(spill))(files => assertEquals(files.count(), 0L))
      }
    }
  }
