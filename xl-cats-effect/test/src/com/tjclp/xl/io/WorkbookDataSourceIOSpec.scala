package com.tjclp.xl.io

import java.nio.charset.StandardCharsets.UTF_8
import java.nio.file.{Files, Path}
import java.util.zip.{ZipEntry, ZipFile, ZipOutputStream}
import scala.jdk.CollectionConverters.*
import scala.util.Using
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite

import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.{Relationship, Relationships, XmlUtil}
import com.tjclp.xl.ooxml.xlsb.{Biff12Out, XlsbWriter}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.{DataSourceCatalog, Workbook}

class WorkbookDataSourceIOSpec extends CatsEffectSuite:
  private val sheet = SheetName.unsafe("Data")
  private val base = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
  private val cache = "xl/pivotCache/pivotCacheDefinition1.bin"
  private val pivot = "xl/pivotTables/pivotTable1.bin"
  private val connection = "xl/connections.bin"
  private def checked[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)
  private def fixture(path: Path) =
    val initial = checked(XlsbWriter.parts(Workbook(Sheet(sheet)))).toMap
    def xml(rs: Relationship*) = XmlUtil.compact(Relationships(rs).toXml).getBytes(UTF_8)
    def b(f: Biff12Out => Unit) = Biff12Out.encode(f)
    def range(p: Biff12Out) = Vector(0, 3, 0, 1).foreach(p.int)
    val main = initial("xl/workbook.bin")
    val wr = new String(initial("xl/_rels/workbook.bin.rels"), UTF_8).replace(
      "</Relationships>",
      s"""<Relationship Id="cache" Type="${base}pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.bin"/><Relationship Id="connections" Type="${base}connections" Target="connections.bin"/></Relationships>"""
    )
    val cacheId = b { o =>
      o.record(384); o.record(386, b { p => p.int(42); p.wideString("cache") }); o.record(387);
      o.record(385)
    }
    val fields = Vector("Region", "Revenue")
    val cacheBytes = b { o =>
      o.record(
        179,
        b { p =>
          p.byte(6); p.byte(3); p.byte(6); p.byte(17); p.int(0); p.double(0); p.byte(2); p.int(3);
          p.wideString("records")
        }
      )
      o.record(185, b { p => p.int(0); p.int(0) })
      o.record(187, b { p => p.byte(0); p.byte(0); p.byte(2); p.wideString("Data"); range(p) })
      o.record(188); o.record(186); o.record(181, b(_.int(2)))
      fields.foreach(n => {
        o.record(
          183,
          b { p => p.short(4); p.int(0); p.short(0); p.int(0); p.int(0); p.int(0); p.wideString(n) }
        );
        o.record(184)
      })
      o.record(182); o.record(180)
    }
    val pivotBytes = b { o =>
      o.record(280, b { p => p.bytes(new Array[Byte](28)); p.int(42); p.wideString("ByRegion") })
      o.record(314, b { p => range(p); p.bytes(new Array[Byte](20)) }); o.record(313); o.record(315)
    }
    val connBytes = b { o =>
      o.record(429);
      o.record(
        201,
        b { p =>
          p.byte(6); p.byte(3); p.short(0); p.short(30); p.short(16); p.short(8); p.int(5);
          p.int(1); p.int(7); p.byte(0); p.wideString("Warehouse")
        }
      )
      o.record(202); o.record(430)
    }
    val entries = initial ++ Map(
      "xl/workbook.bin" -> (main.dropRight(3) ++ cacheId ++ main.takeRight(3)),
      "xl/_rels/workbook.bin.rels" -> wr.getBytes(UTF_8),
      cache -> cacheBytes,
      pivot -> pivotBytes,
      connection -> connBytes,
      "xl/worksheets/_rels/sheet1.bin.rels" -> xml(
        Relationship("pivot", base + "pivotTable", "../pivotTables/pivotTable1.bin")
      ),
      "xl/pivotCache/_rels/pivotCacheDefinition1.bin.rels" -> xml(
        Relationship("records", base + "pivotCacheRecords", "pivotCacheRecords1.bin")
      ),
      "xl/pivotCache/pivotCacheRecords1.bin" -> b(o => {
        o.record(193, b(_.int(0))); o.record(194)
      })
    )
    Using.resource(new ZipOutputStream(Files.newOutputStream(path))) { z =>
      entries.foreach { (k, v) => z.putNextEntry(new ZipEntry(k)); z.write(v); z.closeEntry() }
    }
  private def bytes(p: Path) = Using.resource(new ZipFile(p.toFile))(z =>
    z.entries()
      .asScala
      .map(e => e.getName -> Using.resource(z.getInputStream(e))(_.readAllBytes().toVector))
      .toMap
  )
  private def tmp = Resource.make(IO.blocking(Files.createTempFile("xl-data-source-", ".xlsb")))(
    p => IO.blocking(Files.deleteIfExists(p)).void
  )

  test(
    "inspection and settings edits preserve worksheet data and every unrelated pivot/cache record"
  ) {
    (tmp, tmp).tupled.use { (src, dst) =>
      for
        _ <- IO.blocking(fixture(src))
        before <- WorkbookDataSourceIO.inspect[IO](src).map(checked)
        _ = assertEquals(before.pivotCaches.map(_.fields), Vector(Vector("Region", "Revenue")))
        _ = assertEquals(before.pivotCaches(0).source.range.map(_.toA1), Some("A1:B4"))
        _ = assertEquals(before.pivotTables.map(_.name), Vector("ByRegion"))
        _ = assertEquals(
          before.connections.map(c => (c.id, c.name, c.intervalMinutes)),
          Vector((7L, "Warehouse", 30))
        )
        changes = Vector(
          DataSourceCatalog.Edit.CacheRefreshOnOpen(42, true),
          DataSourceCatalog.Edit.ConnectionRefreshOnOpen(7, true),
          DataSourceCatalog.Edit.PivotFieldList(sheet, "ByRegion", false)
        )
        r <- WorkbookDataSourceIO.edit[IO](src, dst, changes)
        _ = checked(r)
        after <- WorkbookDataSourceIO.inspect[IO](dst).map(checked)
      yield
        assert(after.pivotCaches(0).refreshOnOpen)
        assert(after.connections(0).refreshOnOpen)
        assert(!after.pivotTables(0).fieldListEnabled)
        val old = bytes(src); val now = bytes(dst)
        assertEquals(old.keySet, now.keySet)
        val changed = old.keys.filter(k => old(k) != now(k)).toSet
        assertEquals(changed, Set(cache, pivot, connection))
        changed.foreach(k => assertEquals(old(k).zip(now(k)).count(_ != _), 1))
    }
  }

  test(
    "an unknown object ID leaves the existing target intact and a no-op reproduces the archive bytes"
  ) {
    (tmp, tmp).tupled.use { (src, dst) =>
      for
        _ <- IO.blocking { fixture(src); Files.writeString(dst, "sentinel") }
        err <- WorkbookDataSourceIO
          .edit[IO](src, dst, Vector(DataSourceCatalog.Edit.CacheRefreshOnOpen(2, true)))
        _ = assert(err.isLeft)
        _ = assertEquals(Files.readString(dst), "sentinel")
        copy <- WorkbookDataSourceIO
          .edit[IO](src, dst, Vector(DataSourceCatalog.Edit.CacheRefreshOnOpen(42, false)))
      yield { checked(copy); assertEquals(Files.mismatch(src, dst), -1L) }
    }
  }

  test("XML connections retain their provider-specific child settings through a refresh edit") {
    (tmp, tmp).tupled.use { (seed, target) =>
      val src = seed.resolveSibling(seed.getFileName.toString + ".xlsx")
      val dst = target.resolveSibling(target.getFileName.toString + ".xlsx")
      (for
        _ <- IO.blocking {
          val raw = checked(com.tjclp.xl.ooxml.XlsxWriter.writeToBytes(Workbook(Sheet(sheet))))
          val original = ConversionPackage.unzip(raw).toMap
          val modified = original ++ Map(
            "xl/_rels/workbook.xml.rels" -> new String(
              original("xl/_rels/workbook.xml.rels"),
              UTF_8
            )
              .replace(
                "</Relationships>",
                s"""<Relationship Id="rIdDb" Type="${base}connections" Target="connections.xml"/></Relationships>"""
              )
              .getBytes(UTF_8),
            "xl/connections.xml" -> """<connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><connection id="14" name="Monthly data" type="1" refreshedVersion="6"><dbPr connection="DSN=Test" command="SELECT 1"/></connection></connections>"""
              .getBytes(UTF_8)
          )
          Using.resource(new ZipOutputStream(Files.newOutputStream(src)))(z =>
            modified.foreach((n, b) => {
              z.putNextEntry(new ZipEntry(n)); z.write(b); z.closeEntry()
            })
          )
        }
        before <- WorkbookDataSourceIO.inspect[IO](src).map(checked)
        _ = assertEquals(before.connections.map(c => c.id -> c.refreshOnOpen), Vector(14L -> false))
        r <- WorkbookDataSourceIO.edit[IO](
          src,
          dst,
          Vector(DataSourceCatalog.Edit.ConnectionRefreshOnOpen(14, true))
        )
        _ = checked(r)
        after <- WorkbookDataSourceIO.inspect[IO](dst).map(checked)
      yield
        assert(after.connections(0).refreshOnOpen)
        val changed = bytes(dst)
        assert(
          new String(changed("xl/connections.xml").toArray, UTF_8)
            .contains("""command="SELECT 1"""")
        )
        assertEquals(
          bytes(src).filterNot(_._1 == "xl/connections.xml"),
          changed.filterNot(_._1 == "xl/connections.xml")
        )
      ).guarantee(IO.blocking { Files.deleteIfExists(src); Files.deleteIfExists(dst); () })
    }
  }
