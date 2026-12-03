package com.tjclp.xl.ooxml.xlsb

import java.util.zip.ZipFile

import scala.util.Using

import munit.FunSuite
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.TestFixtures
import com.tjclp.xl.richtext.{RichText, TextRun}
import com.tjclp.xl.styles.font.Font

class XlsbRichStringSpec extends FunSuite:
  private def expect[A](result: XLResult[A]): A = result.fold(e => fail(e.message), identity)

  private def decode(payload: Array[Byte], fonts: Vector[Font]) =
    val sst = Biff12Out.encode { out =>
      out.record(159, Biff12Out.encode(p => { p.int(1); p.int(1) }))
      out.record(19, payload)
      out.record(160)
    }
    decodeSst(sst, fonts)

  private def decodeSst(
    sst: Array[Byte],
    fonts: Vector[Font]
  ): XLResult[Vector[XlsbRichString.Decoded]] =
    Biff12.fold("sharedStrings.bin", sst, 159, 160, Vector.empty[XlsbRichString.Decoded]) {
      (v, r) =>
        if r.kind == 19 then XlsbRichString.read(r, 0, fonts, 32767).map(v :+ _) else Right(v)
    }

  test("real Excel shared strings resolve repeated text with different run fonts") {
    val source = TestFixtures.copyToTemp("poi-sample.xlsb")
    Using.resource(new ZipFile(source.toFile)) { zip =>
      def bytes(part: String) =
        Using.resource(zip.getInputStream(zip.getEntry(part)))(_.readAllBytes())
      val styles = expect(XlsbStyles.read("styles.bin", bytes("xl/styles.bin")))
      val sst = expect(decodeSst(bytes("xl/sharedStrings.bin"), styles.fonts))
      assertEquals(sst(10).value, CellValue.Text("hello, xssf"))
      assertEquals(
        sst(11).value,
        CellValue.RichText(
          RichText(
            Vector(
              TextRun("hello", Some(styles.fonts(3))),
              TextRun(", xssf", Some(styles.fonts(0)))
            )
          )
        )
      )
      assertEquals(
        sst(12).value,
        CellValue.RichText(
          RichText(Vector(TextRun("hello, "), TextRun("xssf", Some(styles.fonts(3)))))
        )
      )
    }
  }

  test("UTF-16 run starts and phonetic properties survive encoding") {
    val fonts = Vector(Font.default, Font.default.withBold())
    val value = CellValue.RichText(
      RichText(Vector(TextRun("😀"), TextRun("A", Some(fonts(1))), TextRun("x")))
    )
    val extra = XlsbRichString.Phonetics("え", Vector(XlsbRichString.PhoneticRun(0, 2, 1, 0, 3)))
    val payload = expect(XlsbRichString.write(value, fonts, 0, Some(extra)))
    val result = expect(decode(payload, fonts))(0)
    val inherited = TextRun("x", Some(fonts(0)))
    assertEquals(
      result.value match
        case CellValue.RichText(t) => CellValue.RichText(t.withoutPhonetics)
        case v => v,
      CellValue.RichText(RichText(Vector(TextRun("😀"), TextRun("A", Some(fonts(1))), inherited)))
    )
    assertEquals(result.phonetics, Some(extra))
  }

  test("missing rich font and truncated phonetics produce typed errors") {
    val fonts = Vector(Font.default)
    assert(
      XlsbRichString
        .write(
          CellValue.RichText(RichText(Vector(TextRun("x", Some(Font.default.withBold()))))),
          fonts
        )
        .isLeft
    )
    val truncated = Biff12Out.encode { p =>
      p.byte(2)
      p.wideString("a")
      p.wideString("b")
      p.int(1)
    }
    assert(decode(truncated, fonts).isLeft)
  }

  test("Excel phonetic runs use six-byte coordinates and one trailing shared format") {
    val p = Biff12Out.encode { o =>
      o.byte(2)
      o.wideString("豊田")
      o.wideString("トヨタ")
      o.int(2)
      Vector(0, 0, 1, 2, 1, 1, 1, 53).foreach(o.short)
    }
    val fonts = Vector(Font.default, Font.default.withBold())
    val d = expect(decode(p, fonts))(0)
    assert(d.value match
      case CellValue.RichText(t) => t.toPlainText == "豊田" && t.phonetics.exists(_.reading == "トヨタ")
      case _ => false)
    assertEquals(d.phonetics.flatMap(_.sharedFormat), Some(1 -> 53))
    assertEquals(d.phonetics.map(_.runs.map(_.start)), Some(Vector(0, 2)))
    assertEquals(expect(XlsbRichString.write(d.value, fonts, 0, d.phonetics)).toVector, p.toVector)
  }

  test("adjacent inherited and equal-font runs retain their UTF-16 boundaries") {
    val runs = Vector(
      TextRun("A"),
      TextRun("🌱"),
      TextRun("B", Some(Font.default)),
      TextRun("C", Some(Font.default))
    )
    val bytes =
      expect(XlsbRichString.write(CellValue.RichText(RichText(runs)), Vector(Font.default)))
    expect(decode(bytes, Vector(Font.default)))(0).value match
      case CellValue.RichText(t) => assertEquals(t.runs.map(_.text), runs.map(_.text))
      case other => fail(s"lost rich run boundaries: $other")
  }

  test("a terminal Excel run is a zero-width typed run and never reads past the text") {
    val fonts = Vector(Font.default, Font.default.withBold())
    def payload(positions: Vector[(Int, Int)]) = Biff12Out.encode { p =>
      p.byte(1); p.wideString("😀"); p.int(positions.size);
      positions.foreach((i, f) => { p.short(i); p.short(f) })
    }
    val valid =
      decode(payload(Vector(0 -> 0, 2 -> 1)), fonts).fold(e => fail(e.message), _.head.value)
    val expected = CellValue.RichText(
      RichText(Vector(TextRun("😀", Some(fonts(0))), TextRun("", Some(fonts(1)))))
    )
    assertEquals(valid, expected)
    assert(decode(payload(Vector(0 -> 0, 3 -> 1)), fonts).isLeft)
    assert(decode(payload(Vector(2 -> 0, 2 -> 1)), fonts).isLeft)
    assert(decode(payload(Vector(0 -> 0, 2 -> 2)), fonts).isLeft)
    val stripped = decode(
      XlsbRichString.write(valid, fonts).fold(e => fail(e.message), identity),
      fonts
    ).fold(e => fail(e.message), _.head.value)
    assertEquals(stripped, CellValue.RichText(RichText(Vector(TextRun("😀", Some(fonts(0)))))))
  }
