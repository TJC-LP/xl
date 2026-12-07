package com.tjclp.xl.io

import java.nio.file.{Files, Path, StandardCopyOption}
import scala.util.Using
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.render.{HtmlRenderer, SvgRenderer}
import com.tjclp.xl.sheets.{Sheet, styleSyntax}
import styleSyntax.withCellStyle
import com.tjclp.xl.styles.{Dxf, DxfFont, CellStyle}
import com.tjclp.xl.workbooks.Workbook

class CellStrikeSpec extends CatsEffectSuite:
  private val api = ExcelIO.instance[IO]
  private val b7 = ARef.from0(1, 6); private val c7 = ARef.from0(2, 6)
  private def ok[A](x: XLResult[A]): A = x.fold(e => fail(e.message), identity)
  private def temp(ext: String) = Resource.make(
    IO.blocking(Files.createTempFile("xl-strike-", ext))
  )(p => IO.blocking(Files.deleteIfExists(p)).void)
  private def fixture(name: String) =
    temp(if name.endsWith(".xlsb") then ".xlsb" else ".xlsx").evalTap(p =>
      IO.blocking(
        Using.resource(getClass.getResourceAsStream("/cell-strike/" + name))(in =>
          Files.copy(in, p, StandardCopyOption.REPLACE_EXISTING)
        )
      ).void
    )
  private def style(s: Sheet, r: ARef): CellStyle =
    s(r).styleId.flatMap(s.styleRegistry.get).getOrElse(fail(r.toA1))

  for (ext, srcName) <- List(".xlsx" -> "48962.xlsx", ".xlsb" -> "aspose-48962.xlsb") do
    test(
      s"$ext edits a struck Apache POI cell while retaining independent decoration and adjacent cell formatting"
    ) {
      (fixture(srcName), temp(ext), temp(ext)).tupled.use { (src, edit, fresh) =>
        for
          w <- api.read(src); s = w.sheets(0); b = style(s, b7); c = style(s, c7)
          _ = assert(b.font.strike && b.font.italic && c.font.strike && !c.font.italic)
          _ = assert(
            HtmlRenderer
              .toHtml(s, CellRange(b7, b7), theme = w.metadata.theme)
              .contains("line-through")
          )
          _ = assert(
            SvgRenderer
              .toSvg(s, CellRange(b7, b7), theme = w.metadata.theme)
              .contains("line-through")
          )
          _ = assert(!Dxf.font(DxfFont(strike = Some(false))).applyTo(b).font.strike)
          target = b.withFont(b.font.withStrike(false))
          cleared <- api.writeR(w.put(s.withCellStyle(b7, target)), edit); _ = ok(cleared)
          read <- api.read(edit);
          _ = assertEquals(style(read.sheets(0), b7).font, b.font.withStrike(false));
          _ = assertEquals(style(read.sheets(0), c7).font, c.font)
          sample = Sheet(s.name).withCellStyle(b7, b).withCellStyle(c7, target)
          saved <- api.writeR(Workbook(sample), fresh); _ = ok(saved); restored <- api.read(fresh)
        yield
          assertEquals(style(restored.sheets(0), b7).font, b.font)
          assertEquals(style(restored.sheets(0), c7).font, target.font)
          assertNotEquals(b.canonicalKey, target.canonicalKey)
      }
    }

  for ext <- List(".xlsx", ".xlsb") do
    test(s"$ext preserves a direct strike independently on freshly authored rich text runs") {
      import com.tjclp.xl.addressing.SheetName
      import com.tjclp.xl.cells.CellValue
      import com.tjclp.xl.richtext.{RichText, TextRun}
      import com.tjclp.xl.styles.font.Font
      val runs = Vector(
        TextRun("deleted", Some(Font.default.withStrike())),
        TextRun(" current", Some(Font.default.withItalic()))
      )
      val tab = Sheet(SheetName.unsafe("Notes")).put(b7, CellValue.RichText(RichText(runs)))
      temp(ext).use { p =>
        for
          saved <- api.writeR(Workbook(tab), p)
          _ = ok(saved)
          result <- api.read(p)
        yield result.sheets(0)(b7).value match
          case CellValue.RichText(t) =>
            assertEquals(
              t.runs.map(r => r.text -> r.font.exists(_.strike)),
              Vector("deleted" -> true, " current" -> false)
            )
          case other => fail(s"unexpected text value $other")
      }
    }
