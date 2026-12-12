package com.tjclp.xl.ooxml.xlsb

import java.nio.charset.StandardCharsets
import java.util.zip.ZipFile
import scala.util.Using
import scala.xml.Elem
import munit.FunSuite
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.{TestFixtures, XmlSecurity}
import com.tjclp.xl.ooxml.style.StyleIndex

class XlsbNamedStylesSpec extends FunSuite:
  private def ok[A](v: XLResult[A]): A = v.fold(e => fail(e.message), identity)
  private def part(name: String, path: String) = Using.resource(
    new ZipFile(TestFixtures.copyToTemp(name).toFile)
  )(z => Using.resource(z.getInputStream(z.getEntry(path)))(_.readAllBytes()))
  private val plain = part("small-values.xlsx", "xl/styles.xml")
  private val native = ok(XlsbStyles.write(StyleIndex.empty))
  private def xml(b: Array[Byte]) = ok(
    XmlSecurity.parseSafe(new String(b, StandardCharsets.UTF_8), "styles")
  )
  private def styleNames(e: Elem) =
    (e \ "cellStyles" \ "cellStyle").map(n => (n \@ "name") -> (n \@ "xfId").toInt).toMap

  test(
    "Excel named styles and source XF ancestry survive both formats without moving existing destination slots"
  ) {
    val bytes = part("named-styles-excel.xlsx", "xl/styles.xml")
    val initial = xml(bytes); val srcNames = styleNames(initial)
    val encoded = ok(XlsbNamedStyles.transcode("Excel styles", bytes, false, native))
    assertEquals(encoded.losses, Vector.empty)
    val binary = ok(XlsbStyles.read("transferred styles", encoded.bytes))
    val sourceXfs = (initial \ "cellXfs" \ "xf").toVector
    val decoded = ok(XlsbNamedStyles.transcode("styles.bin", encoded.bytes, true, plain))
    assertEquals(decoded.losses, Vector.empty)
    val transformed = xml(decoded.bytes)
    val names = styleNames(transformed)
    assert(srcNames.keySet.subsetOf(names.keySet))
    val xfs = (transformed \ "cellXfs" \ "xf").toVector
    sourceXfs.indices.foreach { i =>
      val p = (sourceXfs(i) \@ "xfId").toInt
      val n = srcNames
        .collectFirst { case (name, level) if p == level => name }
        .getOrElse(fail(s"no master $p"))
      val target = decoded.cellXfForSource(encoded.cellXfForSource(i))
      assertEquals((xfs(target) \@ "xfId").toInt, names(n))
    }
    assertNotEquals(encoded.cellXfForSource(6), encoded.cellXfForSource(8))
    val expected = initial \\ "cellStyle"
    val actual = transformed \\ "cellStyle"
    expected.foreach { e =>
      e.attribute(XlsbStyleUids.ns, "uid").foreach { id =>
        val n =
          actual.find(x => (x \@ "name") == (e \@ "name")).getOrElse(fail("missing named style"))
        assertEquals(n.attribute(XlsbStyleUids.ns, "uid").map(_.text), Some(id.text))
      }
    }
    assertEquals(binary.fonts(0), ok(XlsbStyles.read("fresh", native)).fonts(0))
    assertEquals(binary.cellStyles(0), ok(XlsbStyles.read("fresh", native)).cellStyles(0))
    assertEquals(encoded.fontForSource.size, (initial \ "fonts" \ "font").size)
  }

  test("new component slots preserve font scheme, full border sides and XF protection") {
    val src = part("poi-sample.xlsb", "xl/styles.bin")
    val dst = ok(XlsbNamedStyles.transcode("source", src, true, plain))
    val original = xml(plain)
    val generated = xml(dst.bytes)
    val pre = (original \ "fonts" \ "font").toVector
    assertEquals(
      (generated \ "fonts" \ "font").take(pre.size).map(_.toString).toVector,
      pre.map(_.toString)
    )
    val font = (generated \ "fonts" \ "font")(dst.fontForSource(0))
    assertEquals((font \ "name" \@ "val"), "Calibri")
    assertEquals((font \ "scheme" \@ "val"), "minor")
    assertEquals((font \ "family" \@ "val"), "2")
    assertEquals(dst.cellXfForSource.size, 3)
  }

  test(
    "named master fields outside CellStyle retain gradients, diagonals, charset and protection"
  ) {
    val complete =
      """<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><name val="Consolas"/><charset val="128"/><family val="3"/><sz val="10"/><strike/><vertAlign val="superscript"/><scheme val="major"/></font></fonts><fills count="1"><fill><gradientFill type="linear" degree="60"><stop position="0"><color rgb="FF112233"/></stop><stop position="1"><color theme="5" tint="-0.5"/></stop></gradientFill></fill></fills><borders count="1"><border diagonalDown="1"><diagonal style="thin"><color rgb="FF223344"/></diagonal></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"><alignment wrapText="1" readingOrder="2"/><protection locked="0" hidden="1"/></xf></cellStyleXfs><cellXfs count="1"><xf xfId="0" numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Forecast" xfId="0" hidden="1"/></cellStyles></styleSheet>"""
    val binary = ok(
      XlsbNamedStyles.transcode(
        "formatted",
        complete.getBytes(StandardCharsets.UTF_8),
        false,
        native
      )
    )
    assertEquals(binary.losses, Vector.empty)
    val result = ok(XlsbNamedStyles.transcode("binary", binary.bytes, true, plain))
    val doc = xml(result.bytes)
    val master = (doc \ "cellStyleXfs" \ "xf")(styleNames(doc)("Forecast"))
    assertEquals(master \ "alignment" \@ "readingOrder", "2")
    assertEquals(master \ "protection" \@ "hidden", "1")
    val font = (doc \ "fonts" \ "font")((master \@ "fontId").toInt)
    assertEquals(font \ "charset" \@ "val", "128")
    assertEquals(font \ "vertAlign" \@ "val", "superscript")
    assert((font \ "strike").nonEmpty)
    val fill = (doc \ "fills" \ "fill")((master \@ "fillId").toInt)
    assertEquals((fill \ "gradientFill" \ "stop").size, 2)
    val border = (doc \ "borders" \ "border")((master \@ "borderId").toInt)
    assertEquals(border \@ "diagonalDown", "1")
    assertEquals(border \ "diagonal" \@ "style", "thin")
  }

  test(
    "undeclared XLSB XF format 65535 reports General fallback; a declared code keeps its format"
  ) {
    val source = native.clone()
    val frames = ok(
      Biff12.foldFrames("styles", source, Vector.empty[Biff12.Record])((acc, r) => Right(acc :+ r))
    )
    val xf = frames.reverseIterator.find(_.kind == 47).getOrElse(fail("missing XF"))
    source(xf.payloadOffset + 2) = (-1).toByte; source(xf.payloadOffset + 3) = (-1).toByte
    val missing = ok(XlsbNamedStyles.transcode("styles", source, true, plain))
    assertEquals(missing.numFmtForSource(65535), 0)
    assert(missing.losses.exists(_.contains("65535 was replaced with General")))
    val definitions = Biff12Out.encode { o =>
      o.record(615, Biff12Out.encode(_.int(1)))
      o.record(44, Biff12Out.encode(p => { p.short(65535); p.wideString("0.00000") }))
      o.record(616)
    }
    val insertion = frames.find(_.kind == 278).getOrElse(fail("missing stylesheet")).endOffset
    val declared = ok(
      XlsbNamedStyles.transcode(
        "styles",
        source.take(insertion) ++ definitions ++ source.drop(insertion),
        true,
        plain
      )
    )
    assert(!declared.losses.exists(_.contains("65535"))); val id = declared.numFmtForSource(65535)
    assert(
      (xml(declared.bytes) \ "numFmts" \ "numFmt").exists(e =>
        (e \@ "numFmtId") == id.toString && (e \@ "formatCode") == "0.00000"
      )
    )
  }

  test(
    "explicit built-in slots stay distinct from identical custom declarations when style tables merge"
  ) {
    val src = part("named-styles-excel.xlsx", "xl/styles.xml")
    val doc = xml(src)
    val code = """[$€-407]#,##0.00"""
    val defs = <numFmts count="3"><numFmt numFmtId="44" formatCode={
      code
    }/><numFmt numFmtId="43" formatCode={code}/><numFmt numFmtId="195" formatCode={code}/></numFmts>
    val source = doc
      .copy(child = doc.child.map { case e: Elem if e.label == "numFmts" => defs; case n => n })
      .toString
      .getBytes(StandardCharsets.UTF_8)
    val initial = native
    val out = ok(XlsbNamedStyles.transcode("mixed", source, false, initial));
    assertEquals(out.losses, Vector.empty)
    assertEquals(out.numFmtForSource(43), 43); assertEquals(out.numFmtForSource(44), 44);
    assert(out.numFmtForSource(195) >= 164)
    val fmt = ok(XlsbStyles.read("styles", out.bytes)).customNumFmts.toMap
    assertEquals(fmt.get(43), fmt.get(44));
    assertEquals(fmt.get(44), fmt.get(out.numFmtForSource(195)))
  }

  test(
    "LibreOffice's 56 indexed colors keep their positions and BIFF12 fills the implicit standard tail"
  ) {
    val src = part("styled-lo.xlsx", "xl/styles.xml")
    val source = (xml(src) \ "colors" \ "indexedColors" \ "rgbColor").map(_ \@ "rgb").toVector
    assertEquals(source.size, 56)
    val out = ok(XlsbNamedStyles.transcode("palette", src, false, native))
    val records = ok(XlsbStyleXml.records("styles", out.bytes)).rows(XlsbStyleXml.indexed)
    val actual =
      records.map(r => ok(XlsbStyleXml.row(XlsbStyleXml.indexed, r)) \@ "rgb").map(_.takeRight(6))
    val defaults = (56 until 64).toVector.map(i =>
      com.tjclp.xl.ooxml.style.ColorHelpers
        .indexedColorToRgb(i)
        .collect { case com.tjclp.xl.styles.color.Color.Rgb(v) =>
          f"${v & 0xffffff}%06X"
        }
        .getOrElse(fail("missing default palette"))
    )
    assertEquals(actual, source.map(_.takeRight(6)) ++ defaults)
  }

  test(
    "a conflicting target low-slot definition survives and the conversion reports the source ID relocation"
  ) {
    val src = Using.resource(getClass.getResourceAsStream("/fixtures/poi-testVarious-styles.bin"))(
      _.readAllBytes()
    )
    val root = xml(plain)
    val numFmts = <numFmts count="1"><numFmt numFmtId="44" formatCode="0.00000"/></numFmts>
    val target = root
      .copy(child = numFmts +: root.child.filterNot(_.label == "numFmts"))
      .toString
      .getBytes(StandardCharsets.UTF_8)
    val merged = ok(XlsbNamedStyles.transcode("source", src, true, target))
    val slot = merged.numFmtForSource(44)
    assert(slot >= 164)
    assert(merged.losses.exists(_.contains("different code for built-in number format 44")))
    val codes = (xml(merged.bytes) \ "numFmts" \ "numFmt")
      .map(n => (n \@ "numFmtId").toInt -> (n \@ "formatCode"))
      .toMap
    assertEquals(codes(44), "0.00000")
    assertEquals(
      codes(slot),
      com.tjclp.xl.styles.numfmt.NumFmt
        .formatCode(ok(XlsbStyles.read("source", src)).cellStyles(1).numFmt)
    )
  }

  test(
    "calamine's native format 56 is reported once and its code survives a strict return to XLSB"
  ) {
    val src = Using.resource(
      getClass.getResourceAsStream("/fixtures/calamine-short-cell-styles.bin")
    )(_.readAllBytes())
    val original = ok(XlsbStyles.read("calamine styles", src))
    val code = original.customNumFmts.toMap.apply(56)
    assert(original.cellStyles.forall(!_.numFmtId.contains(56)))
    val fresh = xml(plain)
    val declaration = <numFmts count="1"><numFmt numFmtId="56" formatCode={
      com.tjclp.xl.styles.numfmt.NumFmt.formatCode(code)
    }/></numFmts>
    val touched =
      fresh.copy(child = declaration +: fresh.child.filterNot(_.label == "numFmts").map {
        case xs: Elem if xs.label == "cellXfs" || xs.label == "cellStyleXfs" =>
          xs.copy(child = xs.child.map {
            case x: Elem if x.label == "xf" =>
              x % new scala.xml.UnprefixedAttribute("numFmtId", "56", scala.xml.Null);
            case other => other
          })
        case e => e
      })
    Vector(plain, touched.toString.getBytes(StandardCharsets.UTF_8)).foreach { target =>
      val out = ok(XlsbNamedStyles.transcode("calamine styles", src, true, target))
      val slot = out.numFmtForSource(56); assert(slot >= 164 && slot <= 382)
      assert(
        out.losses.exists(_.contains("source XLSB declares nonstandard built-in number format 56"))
      )
      val transferred = xml(out.bytes)
      assert(!(transferred \\ "xf").exists(x => (x \@ "numFmtId") == "56"))
      assert(!(transferred \ "numFmts" \ "numFmt").exists(x => (x \@ "numFmtId") == "56"))
      val back = ok(XlsbNamedStyles.transcode("XML", out.bytes, false, native))
      assertEquals(back.losses, Vector.empty)
      assertEquals(
        ok(XlsbStyles.read("returned native styles", back.bytes)).customNumFmts.toMap
          .get(back.numFmtForSource(slot)),
        Some(code)
      )
    }
  }

  test("named style names containing forbidden XML characters and literal escapes round-trip") {
    val nonXml = "Forecast" + 0xffff.toChar + "_x000D_"
    val encodedName = com.tjclp.xl.ooxml.XmlUtil.escapeXstringAttr(nonXml)
    val source = new String(plain, StandardCharsets.UTF_8)
      .replace("name=\"Normal\"", s"""name="$encodedName"""")
    val bin = ok(
      XlsbNamedStyles.transcode("styles", source.getBytes(StandardCharsets.UTF_8), false, native)
    ).bytes
    val nativeNames = ok(Biff12.foldFrames("styles", bin, Vector.empty[String]) { (v, r) =>
      if r.kind == 48 then r.string(8, 255).map(v :+ _) else Right(v)
    })
    assert(nativeNames.contains(nonXml), nativeNames.toString)
    val round = xml(ok(XlsbNamedStyles.transcode("styles", bin, true, plain)).bytes)
    assert(styleNames(round).contains(encodedName))
  }

  test("identical-looking named styles retain separate masters for independent edits in Excel") {
    val doc = xml(plain)
    val master = (doc \ "cellStyleXfs" \ "xf").head
    val xfs = <cellStyleXfs count="3">{Vector.fill(3)(master)}</cellStyleXfs>
    val names =
      <cellStyles count="3"><cellStyle name="Normal" builtinId="0" xfId="0"/><cellStyle name="Actuals" xfId="1"/><cellStyle name="Budget" xfId="2"/></cellStyles>
    val source = doc.copy(child = doc.child.map {
      case e: Elem if e.label == "cellStyleXfs" => xfs
      case e: Elem if e.label == "cellStyles" => names
      case n => n
    })
    val bytes = ok(
      XlsbNamedStyles.transcode(
        "source",
        source.toString.getBytes(StandardCharsets.UTF_8),
        false,
        native
      )
    ).bytes
    val round = xml(ok(XlsbNamedStyles.transcode("styles", bytes, true, plain)).bytes)
    val ids = styleNames(round)
    assertEquals(Set(ids("Actuals"), ids("Budget"), ids("Normal")).size, 3)
  }
