package com.tjclp.xl.io

import java.nio.file.{Files, Path, StandardCopyOption}
import scala.util.Using
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.render.HtmlRenderer
import com.tjclp.xl.sheets.styleSyntax.withCellStyle
import com.tjclp.xl.styles.color.{Color, ThemeSlot}
import com.tjclp.xl.workbooks.Workbook

class HyperlinkThemeSpec extends CatsEffectSuite:
  private val api = ExcelIO.instance[IO]
  private def ok[A](result: XLResult[A]): A = result.fold(e => fail(e.message), identity)
  private def temp(ext: String) =
    Resource.make(IO.blocking(Files.createTempFile("xl-hyperlink-theme-", ext)))(p =>
      IO.blocking(Files.deleteIfExists(p)).void
    )
  private def fixture = temp(".xlsx").evalTap(p =>
    IO.blocking(
      Using.resource(getClass.getResourceAsStream("/theme-links/Themes.xlsx"))(in =>
        Files.copy(in, p, StandardCopyOption.REPLACE_EXISTING)
      )
    ).void
  )
  private val link = ARef.from0(0, 10)
  private val visited = ARef.from0(0, 11)
  private def style(w: Workbook, ref: ARef) =
    val s = w.sheets(0)
    s(ref).styleId.flatMap(s.styleRegistry.get).getOrElse(fail("missing cell style"))
  private def inspect(w: Workbook): Unit =
    assertEquals(style(w, link).font.color, Some(Color.Theme(ThemeSlot.Hyperlink, 0.0)))
    assertEquals(style(w, visited).font.color, Some(Color.Theme(ThemeSlot.FollowedHyperlink, 0.0)))
    val html = HtmlRenderer
      .toHtml(w.sheets(0), CellRange(link, visited), theme = w.metadata.theme)
      .toLowerCase(java.util.Locale.ROOT)
    assert(html.contains("#0000ff") && html.contains("#800080"))

  test(
    "Apache POI theme links retain their native color slots and resolve against their source theme"
  ) {
    (fixture, temp(".xlsb"), temp(".xlsx")).tupled.use { (src, bin, xml) =>
      for
        original <- api.read(src)
        _ = inspect(original)
        forward <- WorkbookConversion.convert[IO](src, bin, WorkbookConversion.Policy.AllowLoss)
        _ = ok(forward)
        native <- api.read(bin)
        _ = inspect(native)
        reverse <- WorkbookConversion.convert[IO](bin, xml, WorkbookConversion.Policy.AllowLoss)
        _ = ok(reverse)
        back <- api.read(xml)
      yield inspect(back)
    }
  }

  for ext <- List(".xlsx", ".xlsb") do
    test(s"$ext edits preserve followed hyperlink theme tints") {
      (fixture, temp(ext), temp(ext)).tupled.use { (src, source, dest) =>
        for
          _ <-
            if ext == ".xlsb" then
              WorkbookConversion
                .convert[IO](src, source, WorkbookConversion.Policy.AllowLoss)
                .map(ok)
                .void
            else IO.blocking(Files.copy(src, source, StandardCopyOption.REPLACE_EXISTING)).void
          w <- api.read(source)
          original = style(w, link)
          s = w
            .sheets(0)
            .withCellStyle(
              link,
              original.withFont(
                original.font.copy(color = Some(Color.Theme(ThemeSlot.FollowedHyperlink, -0.5)))
              )
            )
          out <- api.writeR(w.put(s), dest)
          _ = ok(out)
          back <- api.read(dest)
        yield style(back, link).font.color match
          case Some(Color.Theme(ThemeSlot.FollowedHyperlink, tint)) =>
            assertEqualsDouble(tint, -0.5, 1.0 / 32767)
          case c => fail(s"unexpected edited color: $c")
      }
    }

  test("streamed rich-text writes use the file's slot order for dark, light and hyperlink colors") {
    import java.io.{ByteArrayInputStream, ByteArrayOutputStream}
    import java.nio.charset.StandardCharsets.UTF_8
    import com.tjclp.xl.cells.CellValue
    import com.tjclp.xl.io.streaming.StreamingTransform
    import com.tjclp.xl.ooxml.XmlSecurity
    import com.tjclp.xl.richtext.{RichText, TextRun}
    import com.tjclp.xl.styles.font.Font
    val slots =
      Vector(ThemeSlot.Dark1, ThemeSlot.Light1, ThemeSlot.Hyperlink, ThemeSlot.FollowedHyperlink)
    val value = CellValue.RichText(
      RichText(
        slots.map(s =>
          TextRun(s.toString, Some(Font.default.copy(color = Some(Color.Theme(s, 0.25)))))
        )
      )
    )
    val input =
      """<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"""
    val output = new ByteArrayOutputStream()
    StreamingTransform.transformWorksheet(
      new ByteArrayInputStream(input.getBytes(UTF_8)),
      output,
      Map(ARef.from0(0, 0) -> StreamingTransform.CellPatch.SetValue(value))
    )
    val parsed = ok(XmlSecurity.parseSafe(output.toString(UTF_8), "transformed worksheet"))
    assertEquals((parsed \\ "color").map(_ \@ "theme").toVector, Vector("1", "0", "10", "11"))
  }
