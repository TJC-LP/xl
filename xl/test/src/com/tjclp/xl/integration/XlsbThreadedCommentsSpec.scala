package com.tjclp.xl.integration

import java.nio.charset.StandardCharsets.UTF_8
import java.nio.file.{Files, Path}
import java.util.zip.ZipFile
import scala.jdk.CollectionConverters.*
import scala.util.Using
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.formula.eval.StructuralEditor
import com.tjclp.xl.io.Excel
import com.tjclp.xl.ooxml.{ThreadedCommentsXml, XmlSecurity}
import munit.FunSuite

class XlsbThreadedCommentsSpec extends FunSuite:
  private def ok[A](value: XLResult[A]) = value.fold(e => fail(e.message), identity)
  private def parts(path: Path) = Using.resource(new ZipFile(path.toFile))(zip =>
    zip
      .entries()
      .asScala
      .filterNot(_.isDirectory)
      .map(e => e.getName -> Using.resource(zip.getInputStream(e))(_.readAllBytes()))
      .toMap
  )
  private def xml(bytes: Array[Byte]) = ok(
    XmlSecurity.parseSafe(new String(bytes, UTF_8), "comments")
  )
  private val thread = "xl/threadedComments/threadedComment1.xml"
  private val person = "xl/persons/person.xml"

  test(
    "a genuine Excel conversation keeps its people, replies and XML byte-for-byte through both dialects"
  ) {
    val dir = Files.createTempDirectory("xl-threaded-")
    try
      val src = dir.resolve("original.xlsx")
      val data = Option(getClass.getResourceAsStream("/fixtures/lo-threaded-comment.xlsx"))
        .getOrElse(fail("missing threaded-comment fixture"))
      Using.resource(data)(Files.copy(_, src))
      val input = parts(src)
      val binary = dir.resolve("threaded.xlsb")
      val back = dir.resolve("threaded.xlsx")
      Excel.write(Excel.read(src.toString), binary.toString)
      Excel.write(Excel.read(binary.toString), back.toString)
      for file <- List(binary, back) do
        val result = parts(file)
        for name <- List(thread, person) do
          assertEquals(result(name).toVector, input(name).toVector)
        val ext = if file == binary then "bin" else "xml"
        val owner = s"xl/worksheets/_rels/sheet1.$ext.rels"
        for (p, typ) <- List(
            owner -> ThreadedCommentsXml.threadRel,
            s"xl/_rels/workbook.$ext.rels" -> ThreadedCommentsXml.peopleRel
          )
        do
          val rels = xml(result(p)) \ "Relationship"
          assertEquals(rels.count(e => (e \@ "Type") == typ), 1)

      val xmlInput = Excel.read(src.toString)
      val xmlEdit = ok(StructuralEditor.insertRowsChecked(xmlInput, xmlInput.sheets(0).name, 1, 1))
      for suffix <- List(".xlsx", ".xlsb") do
        val edited = dir.resolve("from-xml" + suffix)
        Excel.write(xmlEdit, edited.toString)
        val messages = xml(parts(edited)(thread)) \ "threadedComment"
        assertEquals(messages.map(_ \@ "ref").toVector, Vector("A3", "A3"))
      val wb = Excel.read(binary.toString)
      val shifted = ok(StructuralEditor.insertRowsChecked(wb, wb.sheets(0).name, 1, 1))
      val moved = dir.resolve("moved.xlsb")
      ok(Excel.writeXlsb(shifted, moved.toString))
      val result = parts(moved)
      val posted = xml(result(thread)) \ "threadedComment"
      assertEquals(posted.map(_ \@ "ref").toVector, Vector("A3", "A3"))
      assertEquals(posted(1) \@ "parentId", posted(0) \@ "id")
      assertEquals(result(person).toVector, input(person).toVector)
      val current = Excel.read(moved.toString)
      val erased = ok(StructuralEditor.deleteRowsChecked(current, current.sheets(0).name, 2, 1))
      ok(Excel.writeXlsb(erased, back.resolveSibling("erased.xlsb").toString))
      val remaining = parts(back.resolveSibling("erased.xlsb"))
      assertEquals((xml(remaining(thread)) \ "threadedComment").size, 0)
    finally
      Using.resource(Files.walk(dir))(
        _.iterator().asScala.toVector.reverse.foreach(Files.deleteIfExists)
      )
  }

  test("a missing conversation author fails strict conversion before destination replacement") {
    val dir = Files.createTempDirectory("xl-threaded-owner-")
    try
      val input = dir.resolve("source.xlsx")
      val dest = dir.resolve("dest.xlsb")
      val src = Option(getClass.getResourceAsStream("/fixtures/lo-threaded-comment.xlsx"))
        .getOrElse(fail("missing threaded-comment fixture"))
      Using.resource(src)(Files.copy(_, input))
      Using.resource(java.nio.file.FileSystems.newFileSystem(input)) { archive =>
        val at = archive.getPath("/" + person)
        val root = xml(Files.readAllBytes(at))
        val withoutAuthors = root.copy(child = Vector.empty)
        Files.writeString(at, withoutAuthors.toString)
      }
      Files.writeString(dest, "original destination")
      val failed = intercept[com.tjclp.xl.error.XLException] {
        Excel.write(Excel.read(input.toString), dest.toString)
      }
      assert(failed.getMessage.contains("unresolved threaded-comment author"), failed.getMessage)
      assertEquals(Files.readString(dest), "original destination")
    finally
      Using.resource(Files.walk(dir))(
        _.iterator().asScala.toVector.reverse.foreach(Files.deleteIfExists)
      )
  }
