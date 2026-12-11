package com.tjclp.xl.io.streaming

import java.nio.file.Files
import java.util.zip.ZipFile

import scala.util.Using

import com.tjclp.xl.error.XLError
import com.tjclp.xl.io.XlsbImport
import com.tjclp.xl.ooxml.{DynamicArrayFixtures, XmlUtil}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig

import munit.FunSuite

class XlsbSheetRelationshipsSpec extends FunSuite:
  private val owner = "xl/worksheets/sheet1.bin"
  private val path = XlsbImport.relsPath(owner)
  private val comment =
    s"""<Relationship Id="Note" Type="${XmlUtil.relTypeComments}" Target="../comments1.bin"/>"""
  private val table =
    s"""<Relationship Id="Table" Type="${XmlUtil.relTypeTable}" Target="../tables/table1.bin"/>"""
  private lazy val links = (1 to 5100).iterator
    .map(i =>
      s"""<Relationship Id="Link$i" Type="${XmlUtil.relTypeHyperlink}" Target="https://example.invalid/$i" TargetMode="External"/>"""
    )
    .mkString

  private def withPart(body: String, config: ReaderConfig = ReaderConfig.default)(
    testPart: (XlsbImport.Package, java.nio.file.Path) => Unit
  ): Unit =
    val dir = Files.createTempDirectory("xl-rels-spill-")
    val source = Files.createTempFile("xl-rels-", ".xlsb")
    try
      val xml = s"""<Relationships xmlns="${XmlUtil.nsPackageRels}">$body</Relationships>"""
      Files.write(source, DynamicArrayFixtures.xlsx(Vector(path -> xml)))
      Using.resource(new ZipFile(source.toFile)) { zip =>
        testPart(new XlsbImport.Package(zip, config), dir)
      }
      Using.resource(Files.list(dir))(items => assertEquals(items.count(), 0L))
    finally
      Files.deleteIfExists(source)
      Files.deleteIfExists(dir)

  test("an overflow of hyperlink IDs preserves the requested types and their source order") {
    val another = table.replace("Table", "table").replace("table1.bin", "table2.bin")
    val later = comment.replace("Note", "note").replace("comments1.bin", "comments2.bin")
    withPart(table + links + comment + another + later) { (pkg, dir) =>
      val all = pkg.relationships(path).fold(e => fail(e.message), identity)
      val tables = XlsbSheetRelationships.select(pkg, path, XmlUtil.relTypeTable, Some(dir))
      val notes = XlsbSheetRelationships.select(
        pkg,
        path,
        XmlUtil.relTypeComments,
        Some(dir),
        firstOnly = true
      )
      assertEquals(tables.map(_.relationships), Right(all.findAllByType(XmlUtil.relTypeTable)))
      assertEquals(
        notes.map(_.relationships),
        Right(all.findByType(XmlUtil.relTypeComments).toList)
      )
    }
  }

  test("invalid or duplicate IDs after the selected note still fail the complete read") {
    val duplicate = """<Relationship Id="Link1" Type="other" Target="unused.bin"/>"""
    val missing = """<Relationship Type="other" Target="unused.bin"/>"""
    for tail <- List(duplicate, missing) do
      withPart(comment + links + tail) { (pkg, dir) =>
        val actual = XlsbSheetRelationships.select(
          pkg,
          path,
          XmlUtil.relTypeComments,
          Some(dir),
          firstOnly = true
        )
        assert(actual.isLeft)
        assertEquals(actual, pkg.relationships(path))
      }
  }

  test("an external comment target cannot resolve to an internal part") {
    val external = comment.replace("""Id="Note"""", """Id="Note" TargetMode="External"""")
    withPart(external) { (pkg, dir) =>
      val selected = XlsbSheetRelationships.select(pkg, path, XmlUtil.relTypeComments, Some(dir))
      val result = selected.flatMap(rels =>
        pkg.optionalPart(owner, rels, XmlUtil.relTypeComments)(p => Right(p))
      )
      assert(result.left.exists(_.message.contains("invalid internal relationship target")))
    }
  }

  test("a selected comment cannot bypass the entry limit on the remaining hyperlinks") {
    withPart(comment + links, ReaderConfig.default.copy(maxUncompressedSize = 256)) { (pkg, dir) =>
      XlsbSheetRelationships.select(
        pkg,
        path,
        XmlUtil.relTypeComments,
        Some(dir),
        firstOnly = true
      ) match
        case Left(XLError.SecurityError(message)) => assert(message.contains(path))
        case other => fail(s"Expected a typed security failure, got $other")
    }
  }
