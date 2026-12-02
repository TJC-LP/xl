package com.tjclp.xl.io

import java.nio.file.{Files, Path, StandardCopyOption}
import scala.util.Using
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.sheets.styleSyntax.withCellStyle
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.sheets.styleSyntax.withCellStyle
import com.tjclp.xl.workbooks.Workbook
import com.tjclp.xl.io.streaming.StylePatcher

class ExplicitFontFlagsSpec extends CatsEffectSuite:
  private val api = ExcelIO.instance[IO]
  private def ok[A](x: XLResult[A]): A = x.fold(e => fail(e.message), identity)
  private def temp(ext: String) = Resource.make(
    IO.blocking(Files.createTempFile("xl-fontflags-", ext))
  )(p => IO.blocking(Files.deleteIfExists(p)).void)
  private val c2 = ARef.from0(2, 1); private val c4 = ARef.from0(2, 3)
  private def check(w: Workbook): Unit =
    val s = w.sheets(0)
    def flags(ref: ARef) =
      val style = s(ref).styleId.flatMap(s.styleRegistry.get).getOrElse(fail(ref.toA1))
      (style.font.bold, style.font.italic)
    assertEquals(flags(c2), (true, false)); assertEquals(flags(c4), (false, false))

  test(
    "false bold and italic stay disabled in a POI workbook, a detached sheet, and native conversion"
  ) {
    (temp(".xlsx"), temp(".xlsx"), temp(".xlsb")).tupled.use { (src, detached, bin) =>
      for
        _ <- IO.blocking(
          Using.resource(getClass.getResourceAsStream("/font-flags/52348.xlsx"))(in =>
            Files.copy(in, src, StandardCopyOption.REPLACE_EXISTING)
          )
        )
        w <- api.read(src); _ = check(w)
        source = w.sheets(0)
        // The source also has a 627-point row, beyond the native format's height range.
        // The source also overrides format 0. Exercise the original fonts on ordinary cells.
        copied = Vector(c2, c4).foldLeft(Sheet(source.name)) { (s, r) =>
          val style = source(r).styleId.flatMap(source.styleRegistry.get).getOrElse(fail(r.toA1))
          s.put(r, source(r).value).withCellStyle(r, CellStyle.default.withFont(style.font))
        }
        saved <- api.writeR(Workbook(copied), detached); _ = ok(saved)
        fresh <- api.read(detached); _ = check(fresh)
        converted <- WorkbookConversion.convert[IO](detached, bin);
        _ = ok(converted)
        native <- api.read(bin)
      yield check(native)
    }
  }
  test("the streaming patcher matches flag defaults and both OOXML boolean spellings") {
    for (token, enabled) <- Vector(
        "0" -> false,
        "false" -> false,
        " 0 " -> false,
        "1" -> true,
        "true" -> true
      )
    do
      val xml = <styleSheet><fonts><font><b val={token}/><i val={
        token
      }/></font></fonts><cellXfs><xf fontId="0"/></cellXfs></styleSheet>
      val style = ok(StylePatcher.getStyle(xml.toString, 0)).getOrElse(fail(token))
      assertEquals(style.font.bold, enabled); assertEquals(style.font.italic, enabled)
    val bare =
      <styleSheet><fonts><font><i/></font></fonts><cellXfs><xf fontId="0"/></cellXfs></styleSheet>
    val style = ok(StylePatcher.getStyle(bare.toString, 0)).getOrElse(fail("font"))
    assertEquals(style.font.bold, false); assertEquals(style.font.italic, true)
  }
