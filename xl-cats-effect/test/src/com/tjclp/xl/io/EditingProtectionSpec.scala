package com.tjclp.xl.io

import java.nio.file.{Files, Path}
import java.util.zip.ZipFile
import scala.util.Using
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import com.tjclp.xl.{*, given}
import munit.CatsEffectSuite
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.{ProtectionXml, XmlSecurity}
import com.tjclp.xl.protection.*
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.workbooks.Workbook

class EditingProtectionSpec extends CatsEffectSuite:
  private val api = ExcelIO.instance[IO]
  private def tmp(ext: String) = Resource.make(
    IO.blocking(Files.createTempFile("xl-protection-", "." + ext))
  )(p => IO.blocking(Files.deleteIfExists(p)).void)
  private def ok[A](v: XLResult[A]): A = v.fold(e => fail(e.message), identity)
  private val iso = ok(ProtectionHash.derive("audit", Vector[Byte](0, 1, 2, 3, 4, 5, 6, 7), 3))
  private val secret =
    ProtectionPassword(Some(ok(LegacyProtectionHash.fromAsciiPassword("password"))), Some(iso))
  private val wp = WorkbookProtection(
    lockStructure = true,
    workbook = ProtectionPassword(iso = Some(iso)),
    revisions = ProtectionPassword(iso = Some(iso.copyForTest))
  )
  extension (x: ProtectionHash)
    private def copyForTest: ProtectionHash = ok(
      ProtectionHash.fromStored(x.algorithm, x.hash.reverse, x.salt, 7)
    )
  private val sp =
    SheetProtection(password = secret.copy(iso = None))
      .allow(SheetAction.Sort)
      .deny(SheetAction.SelectLockedCells)
  private val unlocked = CellProtection(locked = false, hidden = true)
  private val tab = Sheet("Input")
    .put("A1" -> 2)
    .style("A1", CellStyle.default.withProtection(unlocked))
    .withProtection(sp)
  private val book = Workbook(tab).withProtection(wp)

  test(
    "known MS-OFFCRYPTO write verifier and supplied ISO salt round-trip without hashing during read"
  ) {
    assertEquals(secret.legacy.map(_.hex), Some("83AF"))
    assertEquals(
      java.util.HexFormat.of.formatHex(iso.hash.toArray),
      "11bda59d04206d8d1a0644e39a91ae8831a36f58b94a2ac6a66048ab713081e2da20e8f6f598af08b1a99bc986f89332afbd8ce81fc4b3318c71c94bf676e690"
    )
    assert(LegacyProtectionHash.fromHex("-1").isLeft)
  }

  for extension <- Vector("xlsb", "xlsx") do
    test(
      s"$extension fresh and preserving saves round-trip book/sheet restrictions, both verifiers and an unlocked hidden-formula XF"
    ) {
      (tmp(extension), tmp(extension), tmp(extension), tmp(extension)).tupled.use {
        (source, unchanged, edited, cleared) =>
          for
            w <- api.writeR(book, source); _ = ok(w)
            loaded <- api.read(source)
            _ = assertEquals(loaded.metadata.protection, Some(wp))
            s = loaded.sheets(0)
            _ = assertEquals(s.protection, Some(sp))
            style = s(ref"A1").styleId.flatMap(s.styleRegistry.get)
            _ = assertEquals(style.flatMap(_.protection), Some(unlocked))
            _ = assertEquals(s.cellProtectionAt(ref"A1"), unlocked)
            cp <- api.writeR(loaded, unchanged); _ = ok(cp)
            _ = assertEquals(Files.mismatch(source, unchanged), -1L)
            modified = loaded
              .put(
                s.withProtection(sp.deny(SheetAction.Sort))
                  .style("A1", style.getOrElse(CellStyle.default).withProtection(CellProtection()))
              )
              .withProtection(wp.copy(lockWindows = true))
            write <- api.writeR(modified, edited); _ = ok(write)
            reopened <- api.read(edited)
            _ = assertEquals(reopened.metadata.protection, Some(wp.copy(lockWindows = true)))
            v = reopened.sheets(0)
            _ = assertEquals(v.protection, Some(sp.deny(SheetAction.Sort)))
            _ = assertEquals(
              v(ref"A1").styleId.flatMap(v.styleRegistry.get).flatMap(_.protection),
              Some(CellProtection())
            )
            rem <- api.writeR(reopened.put(v.withoutProtection).withoutProtection, cleared);
            _ = ok(rem)
            reread <- api.read(cleared)
          yield
            assert(reread.metadata.protection.isEmpty)
            assert(reread.sheets(0).protection.isEmpty)
      }
    }

  test(
    "changing one sheet XML permission preserves unrelated attributes and source verifier spelling"
  ) {
    val original = ok(
      XmlSecurity.parseSafe(
        """<sheetProtection xmlns:x="urn:vendor" sheet="true" password="83af" x:vendor="yes"><x:future/></sheetProtection>""",
        "source"
      )
    )
    val p = ok(ProtectionXml.sheet(original))
    assert(ProtectionXml.sheetElement(Some(original), Some(p)).contains(original))
    val changed = ProtectionXml
      .sheetElement(Some(original), Some(p.allow(SheetAction.Sort)))
      .getOrElse(fail("missing XML"))
    assertEquals(changed \@ "password", "83af"); assertEquals(changed \@ "sort", "0")
    assertEquals(changed.attribute("urn:vendor", "vendor").map(_.text), Some("yes"))
    assert((changed \ "future").nonEmpty)
  }

  test(
    "dormant cell XF protection uses the named master and an explicit override uses its own flags"
  ) {
    val master = <xf><protection locked="false" hidden="true"/></xf>
    val dormant =
      <xf xfId="0" applyProtection="false"><protection locked="true" hidden="false"/></xf>
    val own = <xf xfId="0" applyProtection="true"/>
    assertEquals(ProtectionXml.cell(dormant, Vector(master)), Some(unlocked))
    assertEquals(ProtectionXml.cell(dormant, Vector.empty), None)
    assertEquals(ProtectionXml.cell(own, Vector(master)), Some(CellProtection()))
  }

  /** A package with one part's text rewritten; every other part as it was. */
  private def rewrite(bytes: Array[Byte], edits: Map[String, String => String]): Array[Byte] =
    import java.io.{ByteArrayInputStream, ByteArrayOutputStream}
    import java.nio.charset.StandardCharsets.UTF_8
    import java.util.zip.{ZipEntry, ZipInputStream, ZipOutputStream}
    val in = new ZipInputStream(new ByteArrayInputStream(bytes))
    val buffer = new ByteArrayOutputStream(); val out = new ZipOutputStream(buffer)
    Iterator.continually(in.getNextEntry).takeWhile(_ != null).foreach { e =>
      val content = in.readAllBytes()
      out.putNextEntry(new ZipEntry(e.getName))
      out.write(
        edits.get(e.getName).fold(content)(f => f(new String(content, UTF_8)).getBytes(UTF_8))
      )
      out.closeEntry()
    }
    out.close(); buffer.toByteArray
  private def part(bytes: Array[Byte], name: String): String =
    import java.util.zip.ZipInputStream
    val in = new ZipInputStream(new java.io.ByteArrayInputStream(bytes))
    Iterator
      .continually(in.getNextEntry)
      .takeWhile(_ != null)
      .find(_.getName == name)
      .map(_ => new String(in.readAllBytes(), java.nio.charset.StandardCharsets.UTF_8))
      .getOrElse(fail(s"missing $name"))

  test("unrepresentable protection fields degrade on read and ride verbatim through a rewrite") {
    import com.tjclp.xl.ooxml.{XlsxReader, XlsxWriter}
    val source = ok(XlsxWriter.writeToBytes(Workbook(Sheet("Input").put("A1" -> 2))))
    def inject(at: String, xml: String)(text: String): String = {
      assert(text.contains(at), s"missing $at")
      text.replaceFirst(
        java.util.regex.Pattern.quote(at),
        java.util.regex.Matcher.quoteReplacement(xml + at)
      )
    }
    val sheetTag = """<sheetProtection sheet="1" password="" formatCells="yes"/>"""
    val sharing = """<fileSharing readOnlyRecommended="1" reservationPassword="zz"/>"""
    val bookTag =
      """<workbookProtection lockStructure="1" workbookAlgorithmName="SHA-512" workbookHashValue="AAAA"/>"""
    val bytes = rewrite(
      source,
      Map(
        "xl/worksheets/sheet1.xml" -> inject("</sheetData>", "")
          .andThen(_.replace("</sheetData>", "</sheetData>" + sheetTag)),
        "xl/workbook.xml" -> { s =>
          val withSharing =
            if s.contains("<workbookPr") then inject("<workbookPr", sharing)(s)
            else inject("<bookViews", sharing)(s)
          inject("<bookViews", bookTag)(withSharing)
        }
      )
    )
    val wb = ok(XlsxReader.readFromBytes(bytes))
    val sheet = ok(wb("Input"))
    assertEquals(sheet.protection.map(_.enabled), Some(true))
    assertEquals(sheet.protection.map(_.password), Some(ProtectionPassword()))
    assertEquals(wb.metadata.protection.map(_.lockStructure), Some(true))
    assertEquals(wb.metadata.fileSharing.map(_.readOnlyRecommended), Some(true))
    // Regenerate the sheet: the unparseable verifier and the non-boolean flag stay as written.
    // A new tab regenerates workbook.xml as well.
    val edited = ok(wb.updateAt(0, _.put("B1" -> 3))).put(Sheet("Extra"))
    val written = ok(XlsxWriter.writeToBytes(edited))
    val sheetXml = part(written, "xl/worksheets/sheet1.xml")
    assert(sheetXml.contains("password=\"\""), sheetXml)
    assert(sheetXml.contains("formatCells=\"yes\""), sheetXml)
    val bookXml = part(written, "xl/workbook.xml")
    assert(bookXml.contains("reservationPassword=\"zz\""), bookXml)
    assert(bookXml.contains("workbookHashValue=\"AAAA\""), bookXml)
    assert(bookXml.contains("Extra"), bookXml)
  }
