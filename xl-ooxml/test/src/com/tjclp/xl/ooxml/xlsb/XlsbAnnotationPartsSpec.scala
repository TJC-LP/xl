package com.tjclp.xl.ooxml.xlsb

import java.nio.charset.StandardCharsets

import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.{Comment, Hyperlink}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{ContentTypes, Relationship, Relationships, XmlUtil}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.styles.font.Font

class XlsbAnnotationPartsSpec extends FunSuite:
  private val base = Sheet(SheetName.unsafe("Notes"))
  private val path = "xl/worksheets/custom.bin"
  private val original = Biff12Out.encode { p =>
    p.record(129); p.record(145); p.record(146); p.record(130)
  }
  private val reserved = Relationships(
    Seq(Relationship("rIdXlAnnotation1", "urn:unrelated", "untouched.xml"))
  )
  private val fonts = Vector(Font.default)
  private val a = ARef.from0(1, 2)
  private def expect[A](v: XLResult[A]): A = v.fold(e => fail(e.message), identity)
  private def target(owner: String, r: Relationship): String =
    java.net.URI.create("/" + owner).resolve(r.target).getPath.stripPrefix("/")
  private def access(parts: Map[String, Array[Byte]]) = XlsbObjectReader.Access(
    name => parts.get(name).toRight(XLError.ParseError(name, "missing test part")),
    _ => Right(Relationships.empty),
    _ => false,
    (owner, r) => Right(target(owner, r))
  )

  test(
    "first notes and external links allocate collision-free parts/relationships; editing only text preserves VML and note identity"
  ) {
    val s = base
      .comment(a, Comment.plainText("First", Some("Pat")))
      .setHyperlink(CellRange(a, a), Hyperlink("https://example.org/query#retained"))
    val created = expect(
      XlsbAnnotationParts.patch(
        path,
        original,
        base,
        s,
        0,
        reserved,
        access(Map.empty),
        _.endsWith("1.bin"),
        fonts
      )
    )
    val c = created.relationships
      .findByType(XmlUtil.relTypeComments)
      .getOrElse(fail("no comments relationship"))
    val v = created.relationships
      .findByType(XmlUtil.relTypeVmlDrawing)
      .getOrElse(fail("missing VML relationship"))
    val cp = target(path, c); val vp = target(path, v)
    assertEquals(cp, "xl/comments2.bin")
    assert(created.relationships.findById("rIdXlAnnotation1").contains(reserved.relationships(0)))
    assertEquals(
      created.contentTypes(ContentTypes(Map.empty, Map.empty)).overrides("/" + cp),
      "application/vnd.ms-excel.comments"
    )
    val first = expect(XlsbSheetObjects.readComments(cp, created.parts(cp), fonts, 100))
    assertEquals(first(a).text.toPlainText, "First")
    val oldBytes = created.parts(cp).clone()
    // Future source note metadata (GUID) must be unchanged by a text or author update.
    expect(Biff12.foldFrames(cp, oldBytes, ()) { (_, r) =>
      if r.kind == 635 then
        java.util.Arrays.fill(oldBytes, r.payloadOffset + 20, r.payloadOffset + 36, 73.toByte)
      Right(())
    })
    val src = created.parts.updated(cp, oldBytes)
    val changed = s.comment(a, Comment.plainText("Reviewed", Some("Alex")))
    val updated = expect(
      XlsbAnnotationParts.patch(
        path,
        created.sheet,
        s,
        changed,
        0,
        created.relationships,
        access(src),
        src.contains,
        fonts
      )
    )
    assertEquals(updated.parts.keySet, Set(cp))
    assertEquals(updated.sheet.toVector, created.sheet.toVector)
    assertEquals(updated.relationships, created.relationships)
    val note = expect(XlsbSheetObjects.readComments(cp, updated.parts(cp), fonts, 100))(a)
    assertEquals(note.text.toPlainText, "Reviewed")
    assertEquals(note.author, Some("Alex"))
    val guid = expect(
      Biff12.foldFrames(cp, updated.parts(cp), Vector.empty[Byte])((v, r) =>
        Right(if r.kind == 635 then r.payloadBytes.drop(20).toVector else v)
      )
    )
    assertEquals(guid, Vector.fill(16)(73.toByte))
    assert(src(vp).nonEmpty)
  }

  test("removing the final note preserves VML controls and unrelated sheet relationships") {
    val s = base.comment(a, Comment.plainText("Only"))
    val added = expect(
      XlsbAnnotationParts.patch(
        path,
        original,
        base,
        s,
        0,
        reserved,
        access(Map.empty),
        _ => false,
        fonts
      )
    )
    val c = added.relationships.findByType(XmlUtil.relTypeComments).getOrElse(fail("no comments"))
    val v =
      added.relationships.findByType(XmlUtil.relTypeVmlDrawing).getOrElse(fail("no legacy drawing"))
    val vp = target(path, v); val cp = target(path, c)
    val control = """<v:shape id="Control42"><x:ClientData ObjectType="Button"/></v:shape>"""
    val edited = new String(added.parts(vp), StandardCharsets.UTF_8)
      .replace("</xml>", control + "</xml>")
      .getBytes(StandardCharsets.UTF_8)
    val parts = added.parts.updated(vp, edited)
    val cleared = expect(
      XlsbAnnotationParts.patch(
        path,
        added.sheet,
        s,
        base,
        0,
        added.relationships,
        access(parts),
        parts.contains,
        fonts
      )
    )
    assert(cleared.removed(cp)); assert(!cleared.removed(vp))
    val vml = new String(cleared.parts(vp), StandardCharsets.UTF_8)
    assert(vml.contains("Control42")); assert(!vml.contains("""ObjectType="Note""""))
    assert(cleared.relationships.findByType(XmlUtil.relTypeComments).isEmpty)
    assert(cleared.relationships.findById(v.id).contains(v))
    val noteOnly = expect(
      XlsbAnnotationParts.patch(
        path,
        added.sheet,
        s,
        base,
        0,
        added.relationships,
        access(added.parts),
        added.parts.contains,
        fonts
      )
    )
    assertEquals(noteOnly.removed, Set(cp, vp)); assertEquals(noteOnly.relationships, reserved)
  }

  test("hyperlink deletion removes only a revision UID with an Excel producer selector") {
    def envelope(selector: Array[Byte]) = Biff12Out.encode { p =>
      p.record(37, selector); p.record(3072, new Array[Byte](16)); p.record(38)
    }
    def sheet(prefix: Array[Byte], link: Boolean) = Biff12Out.encode { p =>
      p.record(129); p.record(145); p.record(146); p.bytes(prefix)
      if link then
        p.record(
          494,
          Biff12Out.encode { q =>
            Vector(2, 2, 1, 1).foreach(q.int)
            Vector("", "A1", "tip", "display").foreach(q.wideString)
          }
        )
      p.record(130)
    }
    val withLink = base.setHyperlink(CellRange(a, a), Hyperlink("A1"))
    // The six-byte selector is present before BrtHLink in ExcelDataReader's Hyperlinks.xlsb.
    val excel = Array[Byte](1, 0, 0, 16, 0, -128)
    for (selector, owned) <- Vector(
        excel -> true,
        Array[Byte](1, 0, 0, 16, 1, -128) -> false,
        new Array[Byte](4) -> false
      )
    do
      val prefix = envelope(selector)
      val result = expect(
        XlsbHyperlinkOverlay.patch(path, sheet(prefix, true), withLink, base, Relationships.empty)
      )
      assertEquals(
        result.bytes.toVector,
        sheet(if owned then Array.emptyByteArray else prefix, false).toVector
      )
  }
