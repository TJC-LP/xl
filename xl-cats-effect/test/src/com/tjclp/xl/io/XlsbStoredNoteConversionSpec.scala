package com.tjclp.xl.io

import java.nio.charset.StandardCharsets.UTF_8
import java.nio.file.{FileSystems, Files, Path}
import java.util.zip.ZipFile
import scala.util.Using

import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite

import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.cells.Comment
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.{OoxmlComments, XmlSecurity}
import com.tjclp.xl.ooxml.xlsb.Biff12
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook
import com.tjclp.xl.macros.ref

class XlsbStoredNoteConversionSpec extends CatsEffectSuite:
  private val api = ExcelIO.instance[IO]
  private def temp(ext: String) = Resource.make(
    IO.blocking(Files.createTempFile("note-transfer-", ext))
  )(p => IO.blocking(Files.deleteIfExists(p)).void)
  private def checked[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)
  private def bytes(path: Path, name: String) = Using.resource(new ZipFile(path.toFile)) { zip =>
    Using.resource(zip.getInputStream(zip.getEntry(name)))(_.readAllBytes())
  }

  test(
    "transfer the physical author table, note runs and revision UID without synthesizing a displayed heading"
  ) {
    (temp(".xlsx"), temp(".xlsb"), temp(".xlsx")).tupled.use { (source, binary, xml) =>
      val id = "{12345678-1234-5678-ABCD-1234567890AB}"
      val body = "  actual body\n"
      val prototype =
        Workbook(Sheet("Notes").comment(ref"A1", Comment.plainText("sample", Some("Ada"))))
      for
        _ <- api.write(prototype, source)
        _ <- IO.blocking(Using.resource(FileSystems.newFileSystem(source)) { zip =>
          val raw =
            <comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:rev="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"><authors><author>Unused</author><author>Ada</author></authors><commentList><comment ref="A1" authorId="1" rev:uid={
              id
            }><text><t xml:space="preserve">{body}</t></text></comment></commentList></comments>
          Files.writeString(zip.getPath("/xl/comments1.xml"), raw.toString)
        })
        from <- api.read(source)
        _ <- api.write(from, binary)
        b <- api.read(binary)
        _ <- api.write(b, xml)
      yield
        val native = bytes(binary, "xl/comments1.bin")
        val records = checked(
          Biff12.foldFrames("notes", native, Vector.empty[Int])((xs, r) => Right(xs :+ r.kind))
        )
        assert(records.containsSlice(Vector(37, 3072, 38, 635, 637, 636)))
        val root = checked(
          XmlSecurity.parseSafe(new String(bytes(xml, "xl/comments1.xml"), UTF_8), "comments")
        )
        val notes = OoxmlComments.fromXml(root).fold(fail(_), identity)
        assertEquals(notes.authors, Vector("Unused", "Ada"))
        assertEquals(
          notes.comments.map(n => (n.ref, n.authorId, n.text.toPlainText, n.guid)),
          Vector((ARef.from0(0, 0), 1, body, Some(id)))
        )
    }
  }

  test("a comments part with unused authors and no notes remains reachable from its sheet") {
    (temp(".xlsx"), temp(".xlsb"), temp(".xlsx")).tupled.use { (source, binary, xml) =>
      val prototype =
        Workbook(Sheet("Notes").comment(ref"A1", Comment.plainText("seed", Some("Ada"))))
      for
        _ <- api.write(prototype, source)
        _ <- IO.blocking(Using.resource(FileSystems.newFileSystem(source)) { zip =>
          val raw =
            <comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Ada</author></authors><commentList/></comments>
          Files.writeString(zip.getPath("/xl/comments1.xml"), raw.toString)
        })
        from <- api.read(source)
        _ <- api.write(from, binary)
        b <- api.read(binary)
        _ <- api.write(b, xml)
      yield
        val root = checked(
          XmlSecurity.parseSafe(new String(bytes(xml, "xl/comments1.xml"), UTF_8), "comments")
        )
        assertEquals((root \ "authors" \ "author").map(_.text).toList, List("Ada"))
        assert((root \ "commentList" \ "comment").isEmpty)
    }
  }
