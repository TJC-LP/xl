package com.tjclp.xl.io.streaming

import java.io.ByteArrayInputStream
import java.nio.charset.StandardCharsets.UTF_8
import java.nio.file.Files
import java.util.zip.ZipEntry
import scala.util.Using

import munit.FunSuite

import com.tjclp.xl.cells.ArrayMode
import com.tjclp.xl.ooxml.{CellMetadataIndex, SheetMetadataPart}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig

class SaxCellMetadataSpec extends FunSuite:
  private val types =
    """<metadataTypes><metadataType name="other"/><metadataType name="XLDAPR"/></metadataTypes>"""
  private val future =
    """<futureMetadata name="XLDAPR">
      | <bk><dynamicArrayProperties fDynamic="0"/></bk>
      | <bk><dynamicArrayProperties fDynamic="true"/></bk>
      | <bk><ext><dynamicArrayProperties fDynamic="1" fCollapsed="1"/></ext></bk>
      |</futureMetadata>""".stripMargin
  private val block =
    """<bk><rc t="1" v="2"/><rc t="2" v="0"/><rc t=" 2" v="2 "/><rc t="2" v="1"/></bk>"""
  private def input(s: String) = new ByteArrayInputStream(s.getBytes(UTF_8))

  test("preserve the first valid dynamic record, independently of physical section order") {
    val cells = s"""<cellMetadata><bk/><bk><rc t="2" v="2147483647"/></bk>$block</cellMetadata>"""
    for parts <- Seq(cells, types, future).permutations do
      val xml = parts.mkString("<metadata>", "", s"$cells$types$future</metadata>")
      Using.resource(new DynamicCellIndex(None)) { index =>
        SaxCellMetadata.read(input(xml), index)
        assertEquals(CellMetadataIndex(index.entries.toMap), SheetMetadataPart.parse(xml))
        assertEquals(index.get(3), Some[ArrayMode.Dynamic](ArrayMode.Dynamic(collapsed = true)))
      }
  }

  test("disk-backed tables support holes, cross-page seeks, invalid indices, and cleanup") {
    val dir = Files.createTempDirectory("xl-cm-test-")
    try
      Using.resource(new DynamicCellIndex(Some(dir))) { index =>
        val xml = "<metadata><cellMetadata>" + block * 50001 +
          s"</cellMetadata>$types$future</metadata>"
        SaxCellMetadata.read(input(xml), index)
        assert(Using.resource(Files.list(dir))(_.count()) >= 2)
        List(1, 50001, 16384, 16383, 32768, 7, 32767, 50000, 1).foreach { cm =>
          assertEquals(index.get(cm), Some[ArrayMode.Dynamic](ArrayMode.Dynamic(collapsed = true)))
        }
        List(-1, 0, 50002, Int.MaxValue).foreach(cm => assertEquals(index.get(cm), None))
      }
      assertEquals(Using.resource(Files.list(dir))(_.count()), 0L)
    finally Files.delete(dir)
  }

  test("an invalid part publishes no partial results and its tail still counts for ZIP limits") {
    val xml = s"<metadata>$types$future<cellMetadata>$block</cellMetadata></broken>" + " " * 100000
    Using.resource(new DynamicCellIndex(None)) { index =>
      SaxCellMetadata.read(input(xml), index)
      assert(index.isEmpty)
      val capped = ZipEntryGuard.wrap(
        input(xml),
        new ZipEntry("xl/metadata.xml"),
        ReaderConfig.default.copy(maxUncompressedSize = 65536)
      )
      intercept[ZipEntryGuard.LimitExceeded](SaxCellMetadata.read(capped, index))
      assert(index.isEmpty)
    }
  }

  test("an unsupported optional XML encoding leaves the metadata index empty") {
    val xml = """<?xml version="1.0" encoding="UNKNOWN-ENCODING"?><metadata/>"""
    Using.resource(new DynamicCellIndex(None)) { index =>
      SaxCellMetadata.read(input(xml), index)
      assert(index.isEmpty)
    }
  }
