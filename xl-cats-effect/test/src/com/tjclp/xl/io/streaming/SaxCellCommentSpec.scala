package com.tjclp.xl.io.streaming

import java.nio.file.Files
import java.util.zip.ZipFile

import scala.util.Using

import com.tjclp.xl.cells.Comment
import com.tjclp.xl.error.{XLError, XLException}
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.{DynamicArrayFixtures, OoxmlComments, XlsxReader, XmlSecurity, XmlUtil}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig

import munit.FunSuite

class SaxCellCommentSpec extends FunSuite:
  private val file = "xl/custom/notes.xml"
  private val rels = s"""<Relationships><Relationship Id="rId2" Type="${XmlUtil.relTypeComments}"
                        | Target="../custom/notes.xml"/></Relationships>""".stripMargin

  private def read(
    xml: String,
    config: ReaderConfig = ReaderConfig.default
  ): Either[Throwable, Option[Comment]] =
    val dir = Files.createTempDirectory("xl-notes-spill-")
    val path = Files.createTempFile("xl-notes-", ".xlsx")
    try
      val parts = DynamicArrayFixtures.parts() ++ Vector(
        "xl/worksheets/_rels/sheet1.xml.rels" -> rels,
        file -> xml
      )
      Files.write(path, DynamicArrayFixtures.xlsx(parts))
      val result = Using.resource(new ZipFile(path.toFile)) { zip =>
        SaxCellComment.read(zip, "xl/worksheets/sheet1.xml", ref"B1", config, Some(dir))
      }
      Using.resource(Files.list(dir))(files => assertEquals(files.count(), 0L))
      result
    finally
      Files.deleteIfExists(path)
      Files.deleteIfExists(dir)

  private val authors = (0 to 5000).iterator.map(i => s"<author>Person $i</author>").mkString
  private val target = """<comment ref="B1" authorId="5000"><text>
    |<r><rPr><b/></rPr><t>Person 5000:</t></r>
    |<r><rPr><i/></rPr><t>&#10;Body &amp; _x0001_</t></r>
    |</text></comment>""".stripMargin

  private def comments(tail: String): String =
    s"""<comments xmlns="${XmlUtil.nsSpreadsheetML}" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision">
       |<authors>$authors</authors><commentList>
       |<comment ref="B1" authorId="0"><text><t>Earlier cell</t></text></comment>
       |$target$tail</commentList></comments>""".stripMargin

  test("spilled authors, duplicate references and rich runs match the full reader") {
    val xml =
      comments("""<comment ref="C3" authorId="1"><text><t>Later cell</t></text></comment>""")
    val document = XmlSecurity.parseSafe(xml, file).fold(e => fail(e.message), identity)
    val notes = OoxmlComments.fromXml(document).fold(e => fail(e), identity)
    val full = XlsxReader.convertToDomainComments(notes, file).fold(e => fail(e.message), identity)
    assertEquals(read(xml), Right(full.get(ref"B1")))
  }

  test("the selected note cannot hide malformed records later in the part") {
    val invalid =
      comments("""<comment ref="A5" authorId="8000"><text><t>wrong</t></text></comment>""")
    assert(read(invalid).left.exists(_.getMessage.contains("Invalid authorId 8000")))
    val missing = comments("""<comment ref="A5" authorId="1"/>""")
    assert(read(missing).left.exists(_.getMessage.contains("Missing required child element: text")))
  }

  test("an entry over the byte limit returns a typed security error and removes author spills") {
    val xml = comments("")
    val config = ReaderConfig.default.copy(maxUncompressedSize = xml.length.toLong - 8L)
    read(xml, config) match
      case Left(e: XLException) =>
        e.error match
          case XLError.SecurityError(msg) => assert(msg.contains(file))
          case other => fail(s"Expected security failure, got $other")
      case other => fail(s"Expected a typed failure, got $other")
  }
