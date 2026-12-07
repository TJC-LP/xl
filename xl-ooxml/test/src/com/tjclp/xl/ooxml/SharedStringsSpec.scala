package com.tjclp.xl.ooxml

import munit.FunSuite
import com.tjclp.xl.api.*
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.codec.CellCodec.given
import com.tjclp.xl.macros.ref

/** Tests for SharedStrings count vs uniqueCount */
class SharedStringsSpec extends FunSuite:

  test("fromWorkbook counts total instances correctly") {
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Text("Hello"))
      .put(ref"A2", CellValue.Text("World"))
      .put(ref"A3", CellValue.Text("Hello")) // Duplicate
      .put(ref"A4", CellValue.Text("Hello")) // Another duplicate

    val wb = Workbook(Vector(sheet))
    val sst = SharedStrings.fromWorkbook(wb)

    // Should have 4 total instances (including duplicates)
    assertEquals(sst.totalCount, 4, "totalCount should count all instances")

    // Should have 2 unique strings
    assertEquals(sst.strings.size, 2, "uniqueCount should be 2")
  }

  test("fromWorkbook numbers strings in row-major first-reference order (#891)") {
    // 40 x 30 distinct strings put in reverse; the table must not follow the cell map's hash order
    val refs = for
      row <- 0 until 40
      col <- 0 until 30
    yield com.tjclp.xl.addressing.ARef.from0(col, row)
    val sheet = refs.reverse.foldLeft(Sheet("Test")) { (acc, r) =>
      acc.put(r, CellValue.Text(r.toA1))
    }
    val sst = SharedStrings.fromWorkbook(Workbook(Vector(sheet)))
    assertEquals(sst.strings.toVector, refs.map(r => Left(r.toA1)).toVector)
  }

  test("toXml emits correct count and uniqueCount") {
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Text("Alpha"))
      .put(ref"A2", CellValue.Text("Beta"))
      .put(ref"A3", CellValue.Text("Alpha")) // Duplicate

    val wb = Workbook(Vector(sheet))
    val sst = SharedStrings.fromWorkbook(wb)
    val xml = sst.toXml

    // Check count attribute (total instances)
    val count = (xml \ "@count").text.toInt
    assertEquals(count, 3, "count attribute should be 3 (total instances)")

    // Check uniqueCount attribute (unique strings)
    val uniqueCount = (xml \ "@uniqueCount").text.toInt
    assertEquals(uniqueCount, 2, "uniqueCount attribute should be 2 (unique strings)")
  }

  test("workbook with duplicate strings has count > uniqueCount") {
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Text("Duplicate"))
      .put(ref"A2", CellValue.Text("Duplicate"))
      .put(ref"A3", CellValue.Text("Duplicate"))
      .put(ref"A4", CellValue.Text("Unique"))

    val wb = Workbook(Vector(sheet))
    val sst = SharedStrings.fromWorkbook(wb)

    assert(
      sst.totalCount > sst.strings.size,
      s"count (${sst.totalCount}) should be > uniqueCount (${sst.strings.size})"
    )
    assertEquals(sst.totalCount, 4)
    assertEquals(sst.strings.size, 2)
  }

  test("workbook with no duplicates has count == uniqueCount") {
    val sheet = Sheet("Test")
      .put(ref"A1", CellValue.Text("One"))
      .put(ref"A2", CellValue.Text("Two"))
      .put(ref"A3", CellValue.Text("Three"))

    val wb = Workbook(Vector(sheet))
    val sst = SharedStrings.fromWorkbook(wb)

    assertEquals(
      sst.totalCount,
      sst.strings.size,
      "count should equal uniqueCount when no duplicates"
    )
    assertEquals(sst.totalCount, 3)
    assertEquals(sst.strings.size, 3)
  }

  test("empty SharedStrings has count and uniqueCount of 0") {
    val sst = SharedStrings.empty
    val xml = sst.toXml

    val count = (xml \ "@count").text.toInt
    val uniqueCount = (xml \ "@uniqueCount").text.toInt

    assertEquals(count, 0, "empty SST should have count=0")
    assertEquals(uniqueCount, 0, "empty SST should have uniqueCount=0")
  }

  test("fromStrings with explicit totalCount") {
    val strings = Vector("A", "B", "A", "C", "A") // 5 total, 3 unique
    val sst = SharedStrings.fromStrings(strings, Some(5))

    assertEquals(sst.totalCount, 5, "totalCount should match explicit value")
    assertEquals(sst.strings.size, 3, "uniqueCount should be 3")
  }

  test("fromStrings without totalCount defaults to input size") {
    val strings = Vector("X", "Y", "Z")
    val sst = SharedStrings.fromStrings(strings)

    // Without explicit totalCount, defaults to strings.size (3 in this case)
    assertEquals(sst.totalCount, 3)
    assertEquals(sst.strings.size, 3)
  }

  test("GH-383: freshly-authored rich text emits <rFont val=> in DOM toXml, never <name val=>") {
    // No rawRPrXml here (fresh authoring), so the rPr is built from the Font model:
    // CT_RPrElt spells the font element <rFont val=…/>, not the CT_Font <name val=…/>.
    val sst = SharedStrings.fromEntries(Vector(Right(freshRichText("Arial")): SSTEntry))
    val xml = sst.toXml.toString

    assert(xml.contains("<rFont val=\"Arial\""), s"Expected <rFont val=\"Arial\"> in: $xml")
    assert(!xml.contains("<name val="), s"CT_RPrElt forbids <name val=…> inside <rPr>: $xml")
  }

  test("GH-383: freshly-authored rich text emits <rFont val=> in SAX writeSax, never <name val=>") {
    val sst = SharedStrings.fromEntries(Vector(Right(freshRichText("Georgia")): SSTEntry))
    val writer = ScalaXmlSaxWriter()
    sst.writeSax(writer)
    val root = writer.result.getOrElse(fail("Expected <sst> root from SAX emission"))

    val rPr = (root \\ "rPr").headOption.getOrElse(fail(s"Expected <rPr> in: $root"))
    assertEquals((rPr \ "rFont" \ "@val").text, "Georgia", s"rPr was: $rPr")
    assert((rPr \ "name").isEmpty, s"CT_RPrElt forbids <name> inside <rPr>: $rPr")
  }

  private def freshRichText(fontName: String): com.tjclp.xl.richtext.RichText =
    com.tjclp.xl.richtext.RichText(
      Vector(
        com.tjclp.xl.richtext.TextRun(
          "Styled",
          Some(com.tjclp.xl.styles.font.Font(name = fontName, sizePt = 10.0))
        )
      )
    )

  test("GH-423: rich-text run underline variants round-trip typed through SST") {
    import com.tjclp.xl.styles.font.{Font, Underline}
    val accounting = com.tjclp.xl.richtext.RichText(
      Vector(
        com.tjclp.xl.richtext.TextRun(
          "Actual",
          Some(
            Font(name = "Times New Roman", sizePt = 10.0, underline = Underline.SingleAccounting)
          )
        )
      )
    )
    val sst = SharedStrings.fromEntries(Vector(Right(accounting): SSTEntry))
    val xml = sst.toXml
    assert(
      xml.toString.contains("""<u val="singleAccounting"/>"""),
      s"SST rPr lost the accounting underline: $xml"
    )

    val parsed = SharedStrings.fromXml(xml).fold(e => fail(s"fromXml failed: $e"), identity)
    parsed.strings.headOption match
      case Some(Right(rt)) =>
        assertEquals(
          rt.runs.headOption.flatMap(_.font).map(_.underline),
          Some(Underline.SingleAccounting)
        )
      case other => fail(s"expected rich text entry, got: $other")
  }

  // Stale ruby (base text edited without regenerating its readings) is display data. It must not
  // refuse the workbook: origin/main ignored <rPh> entirely and opened these files.
  private val staleRuby = Vector(
    """<si><t>AB</t><rPh sb="2" eb="3"><t>エー</t></rPh></si>""",
    """<si><t>AB</t><rPh sb="0" eb="1"><t>エー</t></rPh><rPh sb="0" eb="2"><t>ビー</t></rPh></si>""",
    """<si><t>AB</t><rPh sb="0" eb="1"></rPh><phoneticPr fontId="0"/></si>"""
  )

  test("stale or out-of-range rPh spans degrade instead of failing the shared-string table") {
    staleRuby.foreach { si =>
      val xml = scala.xml.XML.loadString(
        s"""<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">$si</sst>"""
      )
      val sst = SharedStrings.fromXml(xml).fold(e => fail(s"$si: $e"), identity)
      assertEquals(sst.strings.map(_.fold(identity, _.toPlainText)).toVector, Vector("AB"), si)
      sst.strings.foreach(_.foreach(t => assert(t.phonetics.forall(_.runs.isEmpty), si)))
    }
  }

  test("a workbook with a stale rPh span reads and writes again") {
    import java.io.{ByteArrayInputStream, ByteArrayOutputStream}
    import java.nio.charset.StandardCharsets.UTF_8
    import java.util.zip.{ZipEntry, ZipInputStream, ZipOutputStream}
    def rewrite(bytes: Array[Byte], name: String, f: String => String): Array[Byte] =
      val in = new ZipInputStream(new ByteArrayInputStream(bytes))
      val buffer = new ByteArrayOutputStream(); val out = new ZipOutputStream(buffer)
      Iterator.continually(in.getNextEntry).takeWhile(_ != null).foreach { e =>
        val content = in.readAllBytes()
        out.putNextEntry(new ZipEntry(e.getName))
        out.write(
          if e.getName == name then f(new String(content, UTF_8)).getBytes(UTF_8) else content
        )
        out.closeEntry()
      }
      out.close(); buffer.toByteArray
    val source = XlsxWriter
      .writeToBytes(
        // Repeated text so the writer chooses a shared-string table over inline strings.
        Workbook(
          Vector(
            (1 to 12).foldLeft(Sheet("S"))((s, r) =>
              s.put(com.tjclp.xl.addressing.ARef.from1(1, r), CellValue.Text("AB"))
            )
          )
        )
      )
      .fold(e => fail(e.message), identity)
    staleRuby.foreach { si =>
      val bytes = rewrite(
        source,
        "xl/sharedStrings.xml",
        x => {
          assert(x.contains(">AB</t>"), "fixture shared string not found")
          x.replaceFirst("<si>.*?</si>", java.util.regex.Matcher.quoteReplacement(si))
        }
      )
      val wb = XlsxReader.readFromBytes(bytes).fold(e => fail(s"$si: ${e.message}"), identity)
      val sheet = wb.sheets.headOption.getOrElse(fail("no sheet"))
      assertEquals(
        sheet(ref"A1").value match
          case CellValue.RichText(t) => t.toPlainText
          case CellValue.Text(t) => t
          case other => fail(s"unexpected $other")
        ,
        "AB"
      )
      val edited = wb.updateAt(0, _.put(ref"B1", CellValue.Number(1)))
      assert(XlsxWriter.writeToBytes(edited.fold(e => fail(e.message), identity)).isRight, si)
    }
  }
