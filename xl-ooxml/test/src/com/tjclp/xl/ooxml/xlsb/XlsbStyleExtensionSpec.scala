package com.tjclp.xl.ooxml.xlsb

import java.util.zip.ZipFile

import scala.util.Using

import munit.FunSuite
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.TestFixtures
import com.tjclp.xl.styles.font.Font
import com.tjclp.xl.styles.numfmt.NumFmt

class XlsbStyleExtensionSpec extends FunSuite:
  private def expect[A](v: XLResult[A]): A = v.fold(e => fail(e.message), identity)
  private lazy val source =
    Using.resource(new ZipFile(TestFixtures.copyToTemp("poi-sample.xlsb").toFile)) { z =>
      Using.resource(z.getInputStream(z.getEntry("xl/styles.bin")))(_.readAllBytes())
    }

  private def frames(bytes: Array[Byte]): Vector[(Int, Vector[Byte])] =
    expect(Biff12.foldFrames("styles", bytes, Vector.empty[(Int, Vector[Byte])]) { (acc, r) =>
      Right(acc :+ (r.kind -> r.payloadBytes.toVector))
    })

  test("edits append a custom format, cloned XF and source font with charset/scheme intact") {
    val before = expect(XlsbStyles.read("styles", source))
    val existing = before.cellStyles(2)
    val edited =
      existing.withFont(existing.font.copy(italic = true)).withNumFmt(NumFmt.Custom("[Green]0.00"))
    val changed =
      expect(XlsbStyles.extend("styles", source, Vector(Some(2) -> edited, Some(2) -> edited)))
    assertEquals(changed.styleIds, Vector(3, 3))
    val after = expect(XlsbStyles.read("styles", changed.bytes))
    assertEquals(after.cellStyles.take(3), before.cellStyles)
    assertEquals(after.cellStyles(3), edited.copy(numFmtId = Some(164)))
    val oldFrames = frames(source)
    val newFrames = frames(changed.bytes)
    val newFont = newFrames.filter(_._1 == 43).last._2
    val oldFont = oldFrames.filter(_._1 == 43)(3)._2
    assertEquals(newFont.updated(2, oldFont(2)), oldFont)
    assertEquals(newFont(2), (oldFont(2) | 2).toByte)
    // All original record payloads remain, including opaque extension sections. Only the
    // declared collection counts of sections we extended may differ.
    val expected = oldFrames.filterNot((t, _) => t == 611 || t == 617)
    val actual = newFrames.filterNot((t, _) => t == 611 || t == 617)
    assertEquals(
      actual.foldLeft(expected)((tail, r) =>
        if tail.headOption.contains(r) then tail.drop(1) else tail
      ),
      Vector.empty
    )
    val keep = expect(XlsbStyles.extend("styles", source, Vector(Some(2) -> existing)))
    assertEquals(keep.bytes.toVector, source.toVector)
  }

  test("new rich-text fonts receive stable IDs and cannot overwrite existing fonts") {
    val font = Font(name = "Aptos Narrow", sizePt = 8.5)
    val changed = expect(XlsbStyles.extend("styles", source, Vector.empty, Vector(font, font)))
    assertEquals(changed.fontIds(font), 11)
    assertEquals(changed.fontCount, 12)
    assertEquals(expect(XlsbStyles.read("styles", changed.bytes)).fonts(11), font)
    assert(
      XlsbStyles
        .extend("styles", source, Vector(Some(99) -> com.tjclp.xl.styles.CellStyle.default))
        .isLeft
    )
  }
