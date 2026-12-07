package com.tjclp.xl.io

import java.nio.file.{Files, StandardCopyOption}
import scala.util.Using
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.render.{HtmlRenderer, SvgRenderer}
import com.tjclp.xl.richtext.{RichText, TextRun}
import com.tjclp.xl.sheets.{Sheet, styleSyntax}
import styleSyntax.withCellStyle
import com.tjclp.xl.styles.{CellStyle}
import com.tjclp.xl.styles.font.{Font, FontScript}
import com.tjclp.xl.workbooks.Workbook

class FontScriptSpec extends CatsEffectSuite:
  private val api = ExcelIO.instance[IO]
  private def ok[A](x: XLResult[A]): A = x.fold(e => fail(e.message), identity)
  private def temp(ext: String) = Resource.make(
    IO.blocking(Files.createTempFile("xl-fontscript-", ext))
  )(p => IO.blocking(Files.deleteIfExists(p)).void)
  private def fixture(ext: String) = temp(ext).evalTap(p =>
    IO.blocking(
      Using.resource(getClass.getResourceAsStream("/font-script/script-samples" + ext))(in =>
        Files.copy(in, p, StandardCopyOption.REPLACE_EXISTING)
      )
    ).void
  )
  private val a = ARef.from0(0, 0); private val b = ARef.from0(1, 0);
  private val c = ARef.from0(2, 0); private val d = ARef.from0(3, 0)
  private def style(sheet: Sheet, ref: ARef) =
    sheet(ref).styleId.flatMap(sheet.styleRegistry.get).getOrElse(CellStyle.default)
  private val scripts = Vector(FontScript.Baseline, FontScript.Superscript, FontScript.Subscript)
  for ext <- List(".xlsx", ".xlsb") do
    test(
      s"$ext reads independent subscript and superscript cells, edits them, and retains separate style-only and rich-text settings"
    ) {
      (fixture(ext), temp(ext), temp(ext)).tupled.use { (src, edited, fresh) =>
        for
          w <- api.read(src); s = w.sheets(0)
          _ = assertEquals(Vector(a, b, c).map(r => style(s, r).font.script), scripts)
          html = HtmlRenderer.toHtml(s, CellRange(a, c));
          svg = SvgRenderer.toSvg(s, CellRange(a, c))
          _ = assert(html.contains("<sup>") && html.contains("<sub>"))
          _ = assert(
            svg.contains("""baseline-shift="super"""") && svg.contains("""baseline-shift="sub"""")
          )
          upper = style(s, b); lower = upper.withFont(upper.font.withScript(FontScript.Subscript))
          changed <- api.writeR(w.put(s.withCellStyle(b, lower)), edited); _ = ok(changed)
          back <- api.read(edited);
          _ = assertEquals(
            Vector(a, b, c).map(r => style(back.sheets(0), r).font.script),
            Vector(FontScript.Baseline, FontScript.Subscript, FontScript.Subscript)
          )
          rich = RichText(
            scripts.map(script => TextRun(script.token, Some(Font.default.withScript(script))))
          )
          sample = Sheet(s.name)
            .withCellStyle(b, upper)
            .withCellStyle(c, lower)
            .put(d, CellValue.RichText(rich))
          out <- api.writeR(Workbook(sample), fresh); _ = ok(out); again <- api.read(fresh)
        yield
          val sheet = again.sheets(0)
          assertEquals(Vector(b, c).map(r => style(sheet, r).font.script), scripts.tail)
          sheet(d).value match
            case CellValue.RichText(t) =>
              assertEquals(t.runs.map(_.font.fold(FontScript.Baseline)(_.script)), scripts)
            case other => fail(s"missing rich text: $other")
      }
    }

  test("strict package conversion retains script formatting in direct styles and text runs") {
    import com.tjclp.xl.addressing.SheetName
    val rich =
      RichText(scripts.map(script => TextRun(script.token, Some(Font.default.withScript(script)))))
    val sheet = Sheet(SheetName.unsafe("Conversion"))
      .put(a, CellValue.RichText(rich))
      .withCellStyle(b, CellStyle.default.withFont(Font.default.withScript(FontScript.Superscript)))
      .withCellStyle(c, CellStyle.default.withFont(Font.default.withScript(FontScript.Subscript)))
    (temp(".xlsx"), temp(".xlsb"), temp(".xlsx")).tupled.use { (xml, bin, back) =>
      for
        saved <- api.writeR(Workbook(sheet), xml); _ = ok(saved)
        native <- WorkbookConversion.convert[IO](xml, bin);
        _ = assertEquals(ok(native).losses, Vector.empty)
        again <- WorkbookConversion.convert[IO](bin, back);
        _ = assertEquals(ok(again).losses, Vector.empty)
        result <- api.read(back)
      yield
        val finalSheet = result.sheets(0)
        assertEquals(Vector(b, c).map(r => style(finalSheet, r).font.script), scripts.tail)
        assert(finalSheet(a).value match
          case CellValue.RichText(v) =>
            v.runs.map(_.font.fold(FontScript.Baseline)(_.script)) == scripts
          case _ => false)
    }
  }
