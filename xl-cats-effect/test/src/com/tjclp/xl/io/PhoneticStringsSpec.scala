package com.tjclp.xl.io

import java.nio.file.{Files, Path}
import java.util.zip.ZipFile
import scala.jdk.CollectionConverters.*
import scala.util.Using
import scala.xml.Elem
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.{TestFixtures, XmlSecurity, WriterConfig, XlsxWriter}
import com.tjclp.xl.richtext.*
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.styles.font.Font
import com.tjclp.xl.workbooks.Workbook

class PhoneticStringsSpec extends CatsEffectSuite:
  private val api = ExcelIO.instance[IO]
  private def ok[A](v: XLResult[A]): A = v.fold(e => fail(e.message), identity)
  private def resource(create: => Path) =
    Resource.make(IO.blocking(create))(p => IO.blocking(Files.deleteIfExists(p)).void)
  private def temp(s: String) = resource(Files.createTempFile("xl-ruby-", s))
  private def rich(w: Workbook) = w.sheets.flatMap(s =>
    s.cells.iterator.flatMap(c =>
      c.value match
        case CellValue.RichText(t) if t.phonetics.isDefined => Some((s.name, c.ref, t))
        case _ => None
    )
  )
  private def appearance(s: PhoneticStyle) = (s.kind, s.alignment, s.font)
  private def snapshot(w: Workbook) = rich(w).map { (sheet, ref, t) =>
    val p = t.phonetics.getOrElse(fail("missing ruby"))
    val effective = p.explicit(t.toPlainText.length)
    val ranges = effective.runs.zipWithIndex.map((r, i) =>
      (
        r.baseStart,
        r.baseLength,
        effective.readingAt(i),
        r.style.orElse(effective.style).map(appearance)
      )
    )
    (sheet, ref, t.toPlainText, p.reading, ranges, p.style.map(appearance))
  }
  private def part(p: Path, name: String): Array[Byte] = Using.resource(new ZipFile(p.toFile))(z =>
    Using.resource(z.getInputStream(z.getEntry(name)))(_.readAllBytes())
  )
  private def nodes(path: Path): Vector[Elem] = Using.resource(new ZipFile(path.toFile)) { z =>
    z.entries.asScala
      .collect {
        case e
            if e.getName == "xl/sharedStrings.xml" || (e.getName.startsWith(
              "xl/worksheets/sheet"
            ) && e.getName.endsWith(".xml")) =>
          val root = ok(
            XmlSecurity.parseSafe(
              Using.resource(z.getInputStream(e))(in =>
                new String(in.readAllBytes(), java.nio.charset.StandardCharsets.UTF_8)
              ),
              e.getName
            )
          )
          ((root \\ "si") ++ (root \\ "is")).collect { case e: Elem => e }
      }
      .flatten
      .toVector
  }

  test(
    "POI 51519 round-trips every pronunciation, UTF-16 range and phonetic font through XML and BIFF12"
  ) {
    (
      resource(TestFixtures.copyToTemp("poi-51519.xlsb")),
      temp(".xlsb"),
      temp(".xlsx"),
      temp(".xlsb")
    ).tupled.use { (src, unchanged, xml, back) =>
      for
        wb <- api.read(src)
        expected = rich(wb).map(_._3).distinct
        _ = assertEquals(expected.size, 49)
        _ = assertEquals(expected.count(_.phonetics.exists(_.reading.nonEmpty)), 22)
        _ = assert(
          expected.exists(t =>
            t.toPlainText == "豊田" && t.phonetics.exists(p =>
              p.reading == "トヨタ" && p.runs.map(_.baseStart) == Vector(0, 1)
            )
          )
        )
        verbatim <- api.writeR(wb, unchanged); _ = ok(verbatim)
        _ = assertEquals(Files.mismatch(src, unchanged), -1L)
        original = rich(wb)
          .find(_._3.toPlainText == "豊田")
          .getOrElse(fail("missing annotated source cell"))
        (tab, ref, value) = original
        sheet = wb.sheets.find(_.name == tab).getOrElse(fail("missing source sheet"))
        modified = value.withPhonetics(
          value.phonetics.getOrElse(fail("no pronunciation")).copy(reading = "とよた")
        )
        saved <- api.writeR(wb.put(sheet.put(ref, CellValue.RichText(modified))), unchanged);
        _ = ok(saved)
        owner <- api.read(unchanged)
        _ = assert(
          rich(owner).exists((n, a, t) =>
            n == tab && a == ref && t.phonetics.exists(_.reading == "とよた")
          )
        )
        _ = assertEquals(
          part(unchanged, "xl/styles.bin").toVector,
          part(src, "xl/styles.bin").toVector
        )
        report <- WorkbookConversion.convert[IO](src, xml, WorkbookConversion.Policy.AllowLoss)
        _ = assert(!ok(report).losses.exists(_.feature.toLowerCase.contains("phonetic")))
        all <- IO.blocking(nodes(xml))
        _ = assertEquals(all.flatMap(_ \ "rPh").size, 41)
        _ = assertEquals(all.flatMap(_ \ "phoneticPr").size, 55)
        target <- api.read(xml)
        _ = assertEquals(snapshot(target), snapshot(wb))
        result <- WorkbookConversion.convert[IO](xml, back);
        _ = assertEquals(ok(result).losses, Vector.empty)
        again <- api.read(back)
      yield assertEquals(snapshot(again), snapshot(wb))
    }
  }

  private val style = PhoneticStyle(
    kind = PhoneticType.Hiragana,
    alignment = PhoneticAlignment.Distributed,
    font = Some(Font.default.withName("Verdana").withSize(8))
  )
  private def entry(reading: String) =
    RichText.plain("🌱A").withPhonetics(PhoneticText.ruby(0, 2, reading, Some(style)))
  private val book = Workbook(
    Sheet(SheetName.unsafe("Ruby"))
      .put(ARef.from0(0, 0), CellValue.RichText(entry("め")))
      .put(ARef.from0(0, 1), CellValue.RichText(entry("芽")))
  )

  for ext <- Vector(".xlsx", ".xlsb") do
    test(
      s"$ext fresh and tracked writes preserve distinct readings for identical visible strings"
    ) {
      (temp(ext), temp(ext)).tupled.use { (src, dst) =>
        for
          w <- api.writeR(book, src); _ = ok(w)
          loaded <- api.read(src)
          _ = assertEquals(
            rich(loaded).map(_._3.phonetics.map(_.reading)),
            Vector(Some("め"), Some("芽"))
          )
          change = loaded.put(
            loaded.sheets(0).put(ARef.from0(0, 1), CellValue.RichText(entry("たね")))
          )
          u <- api.writeR(change, dst); _ = ok(u)
          reread <- api.read(dst)
        yield
          assertEquals(
            rich(reread).map(_._3.phonetics.map(_.reading)),
            Vector(Some("め"), Some("たね"))
          )
          assert(
            rich(reread).forall(
              _._3.phonetics
                .flatMap(_.style)
                .flatMap(_.font)
                .contains(style.font.getOrElse(fail("font")))
            )
          )
      }
    }

  test("native per-run styles survive native writes and receive an explicit XML loss report") {
    val p = PhoneticText(
      "あい",
      Vector(
        PhoneticRun(0, 0, 1, Some(style)),
        PhoneticRun(1, 1, 1, Some(style.copy(kind = PhoneticType.NoConversion)))
      )
    )
    val w = Workbook(
      Sheet(SheetName.unsafe("Data"))
        .put(ARef.from0(0, 0), CellValue.RichText(RichText.plain("AB").withPhonetics(p)))
    )
    (temp(".xlsb"), temp(".xlsx")).tupled.use { (src, dst) =>
      for
        written <- api.writeR(w, src); _ = ok(written)
        from <- api.read(src);
        _ = assertEquals(
          rich(from)(0)._3.phonetics.toList.flatMap(_.runs.flatMap(_.style.map(_.kind))),
          List(PhoneticType.Hiragana, PhoneticType.NoConversion)
        )
        strict <- WorkbookConversion.convert[IO](src, dst); _ = assert(strict.isLeft)
        report <- WorkbookConversion.convert[IO](src, dst, WorkbookConversion.Policy.AllowLoss)
        _ = assert(
          ok(report).losses.exists(l =>
            l.part.contains("A1") && l.feature.contains("per-run phonetic")
          )
        )
        converted <- api.read(dst)
      yield assertEquals(rich(converted)(0)._3.phonetics.map(_.reading), Some("あい"))
    }
  }

  test(
    "worksheet streaming keeps ruby separate from the base for both shared and inline XML strings"
  ) {
    import com.tjclp.xl.ooxml.SstPolicy
    List(SstPolicy.Always, SstPolicy.Never).traverse_ { policy =>
      temp(".xlsx").use { p =>
        for
          _ <- IO.blocking(ok(XlsxWriter.writeWith(book, p, WriterConfig(sstPolicy = policy))))
          rows <- api.readStream(p).compile.toVector
          _ <- IO.blocking {
            if policy == SstPolicy.Never then
              Using.resource(new ZipFile(p.toFile)) { z =>
                val part = z.getEntry("xl/worksheets/sheet1.xml")
                val cell = Using.resource(z.getInputStream(part))(in =>
                  com.tjclp.xl.io.streaming.SaxSingleCellReader
                    .extractCell(in, ARef.from0(0, 0), None)
                )
                assert(cell.exists(_.value match
                  case CellValue.RichText(t) =>
                    t.toPlainText == "🌱A" && t.phonetics.exists(_.reading == "め")
                  case _ => false))
              }
          }
        yield
          val readings = rows.flatMap(_.cells.valuesIterator.collect { case CellValue.RichText(t) =>
            t.toPlainText -> t.phonetics.map(_.reading)
          })
          assertEquals(readings, Vector("🌱A" -> Some("め"), "🌱A" -> Some("芽")))
          assert(
            rows
              .flatMap(_.cells.valuesIterator)
              .collect { case CellValue.RichText(t) => t }
              .forall(_.phonetics.flatMap(_.style).flatMap(_.font) == style.font)
          )
      }
    }
  }

  test(
    "concatenation shifts ruby ranges and projects a whole-string reading onto its original base"
  ) {
    val whole = RichText.plain("日本").withPhonetics(PhoneticText("ニホン", Vector.empty, Some(style)))
    val joined = RichText.plain("🌱") + whole + "!"
    assertEquals(joined.toPlainText, "🌱日本!")
    assertEquals(
      joined.phonetics.toList.flatMap(_.runs.map(r => (r.baseStart, r.baseLength))).toVector,
      Vector(2 -> 2)
    )
  }

  test("missing phonetic fonts and out-of-range base positions fail before writing") {
    val s = Sheet(SheetName.unsafe("Data"))
    val bad = PhoneticText.ruby(0, 1, "よ", Some(PhoneticStyle(fontId = 65000)))
    val f =
      Workbook(s.put(ARef.from0(0, 0), CellValue.RichText(RichText.plain("世").withPhonetics(bad))))
    assert(XlsxWriter.writeToBytes(f).isLeft)
    assert(com.tjclp.xl.ooxml.xlsb.XlsbWriter.writeToBytes(f).isLeft)
    val pos = bad.copy(runs = Vector(PhoneticRun(0, 2, 1)))
    assert(pos.validate("世").isLeft)
  }

  test("one-pass binary streams index the phonetic font and recover its typed reading") {
    import com.tjclp.xl.io.streaming.XlsbRowWriter
    val v = CellValue.RichText(entry("め"))
    val rows = fs2.Stream.emit[IO, RowData](RowData(1, Map(0 -> v)))
    temp(".xlsb").use { p =>
      for
        _ <- XlsbRowWriter.write(
          p,
          Vector(XlsbRowWriter.Input("Ruby", 1, rows, None)),
          Vector.empty,
          WriterConfig.default,
          None
        )
        saved <- api.readStream(p).compile.toVector
      yield saved.flatMap(_.cells.get(0)) match
        case Vector(CellValue.RichText(t)) =>
          assertEquals(t.phonetics.map(_.reading), Some("め"))
          assertEquals(t.phonetics.flatMap(_.style).flatMap(_.font), style.font)
        case other => fail(s"missing streamed ruby: $other")
    }
  }

  test("a string without local display settings takes the owning worksheet's phonetic defaults") {
    val v = RichText.plain("新").withPhonetics(PhoneticText.ruby(0, 1, "しん"))
    val w =
      Workbook(Sheet(SheetName.unsafe("Default")).put(ARef.from0(0, 0), CellValue.RichText(v)))
    (temp(".xlsx"), temp(".xlsx"), temp(".xlsb")).tupled.use { (fresh, xml, bin) =>
      for
        saved <- api.writeR(w, fresh); _ = ok(saved)
        _ <- IO.blocking {
          Using.resource(new ZipFile(fresh.toFile)) { src =>
            Using.resource(new java.util.zip.ZipOutputStream(Files.newOutputStream(xml))) { dst =>
              src.entries.asScala.foreach { e =>
                val bytes = Using.resource(src.getInputStream(e))(_.readAllBytes())
                dst.putNextEntry(new java.util.zip.ZipEntry(e.getName))
                if e.getName == "xl/worksheets/sheet1.xml" then
                  val text = new String(bytes, java.nio.charset.StandardCharsets.UTF_8).replace(
                    "</worksheet>",
                    """<phoneticPr fontId="0" type="Hiragana" alignment="center"/></worksheet>"""
                  )
                  dst.write(text.getBytes(java.nio.charset.StandardCharsets.UTF_8))
                else dst.write(bytes)
                dst.closeEntry()
              }
            }
          }
        }
        read <- api.read(xml)
        _ = assert(
          rich(read)(0)._3.phonetics.flatMap(_.style).exists(_.kind == PhoneticType.Hiragana)
        )
        converted <- WorkbookConversion.convert[IO](xml, bin); _ = ok(converted)
        reread <- api.read(bin)
      yield assert(
        rich(reread)(0)._3.phonetics
          .flatMap(_.style)
          .exists(s => s.kind == PhoneticType.Hiragana && s.alignment == PhoneticAlignment.Center)
      )
    }
  }

  test(
    "empty XML ruby segments can be read and are reported when lowered to native character offsets"
  ) {
    val p = PhoneticText("い", Vector(PhoneticRun(0, 0, 1), PhoneticRun(0, 1, 1)), Some(style))
    val w = Workbook(
      Sheet(SheetName.unsafe("Ruby"))
        .put(ARef.from0(0, 0), CellValue.RichText(RichText.plain("AB").withPhonetics(p)))
    )
    (temp(".xlsx"), temp(".xlsb")).tupled.use { (xml, bin) =>
      for
        written <- api.writeR(w, xml); _ = ok(written)
        loaded <- api.read(xml)
        _ = assertEquals(rich(loaded)(0)._3.phonetics.flatMap(_.readingAt(0)), Some(""))
        strict <- WorkbookConversion.convert[IO](xml, bin); _ = assert(strict.isLeft)
        lossy <- WorkbookConversion.convert[IO](xml, bin, WorkbookConversion.Policy.AllowLoss)
        _ = assert(ok(lossy).losses.exists(_.feature.contains("empty XML phonetic")))
        result <- api.read(bin)
      yield assertEquals(
        rich(result)(0)._3.phonetics.toList.flatMap(_.runs.map(_.baseStart)),
        List(1)
      )
    }
  }

  test(
    "the staged note body keeps its original author heading, ruby base offset and indexed font through both formats"
  ) {
    val note = com.tjclp.xl.cells.Comment(
      RichText.plain("新").withPhonetics(PhoneticText.ruby(0, 1, "しん", Some(style))),
      Some("Author")
    )
    val w = Workbook(
      Sheet(SheetName.unsafe("Notes"))
        .put(ARef.from0(0, 0), CellValue.Text("A"))
        .comment(ARef.from0(0, 0), note)
    )
    (temp(".xlsx"), temp(".xlsb"), temp(".xlsx")).tupled.use { (source, bin, returned) =>
      for
        written <- api.writeR(w, source); _ = ok(written)
        toBinary <- WorkbookConversion.convert[IO](source, bin); _ = ok(toBinary)
        fromNative <- api.read(bin)
        _ = assertEquals(
          fromNative
            .sheets(0)
            .comments(ARef.from0(0, 0))
            .text
            .phonetics
            .flatMap(_.style)
            .flatMap(_.font),
          style.font
        )
        toXml <- WorkbookConversion.convert[IO](bin, returned); _ = ok(toXml)
        fromXml <- api.read(returned)
      yield
        val parsed = fromXml.sheets(0).comments(ARef.from0(0, 0))
        assertEquals(parsed.author, note.author)
        assertEquals(parsed.text.toPlainText, "新")
        assertEquals(
          parsed.text.phonetics.map(_.runs.map(r => r.baseStart -> r.baseLength)),
          Some(Vector(0 -> 1))
        )
        assertEquals(parsed.text.phonetics.flatMap(_.style).flatMap(_.font), style.font)
    }
  }

  test("a stale rPh span degrades in the streaming and in-memory readers instead of failing") {
    import java.io.{ByteArrayInputStream, ByteArrayOutputStream}
    import java.nio.charset.StandardCharsets.UTF_8
    import java.util.zip.{ZipEntry, ZipInputStream, ZipOutputStream}
    import com.tjclp.xl.ooxml.SstPolicy
    val stale = """<si><t>AB</t><rPh sb="2" eb="3"><t>エー</t></rPh></si>"""
    temp(".xlsx").use { p =>
      for
        _ <- IO.blocking {
          val plain = Workbook(Sheet("S").put(ARef.from0(0, 0), CellValue.Text("AB")))
          val source =
            ok(XlsxWriter.writeToBytes(plain, WriterConfig(sstPolicy = SstPolicy.Always)))
          val in = new ZipInputStream(new ByteArrayInputStream(source))
          val buffer = new ByteArrayOutputStream(); val out = new ZipOutputStream(buffer)
          Iterator.continually(in.getNextEntry).takeWhile(_ != null).foreach { e =>
            val content = in.readAllBytes()
            out.putNextEntry(new ZipEntry(e.getName))
            out.write(
              if e.getName != "xl/sharedStrings.xml" then content
              else
                val text = new String(content, UTF_8)
                assert(text.contains(">AB</t>"), text)
                text
                  .replaceFirst("<si>.*?</si>", java.util.regex.Matcher.quoteReplacement(stale))
                  .getBytes(UTF_8)
            )
            out.closeEntry()
          }
          out.close(); Files.write(p, buffer.toByteArray)
        }
        rows <- api.readStream(p).compile.toVector
        loaded <- api.read(p)
      yield
        assertEquals(rows.flatMap(_.cells.valuesIterator).toVector, Vector(CellValue.Text("AB")))
        assertEquals(ok(loaded("S"))(ARef.from0(0, 0)).value, CellValue.Text("AB"))
    }
  }
