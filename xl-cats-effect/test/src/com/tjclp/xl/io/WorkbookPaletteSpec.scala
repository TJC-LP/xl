package com.tjclp.xl.io

import java.nio.charset.StandardCharsets.UTF_8
import java.nio.file.{Files, Path, StandardCopyOption}
import java.util.zip.ZipFile
import scala.util.Using
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.XmlSecurity
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.sheets.styleSyntax.withCellStyle
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.color.Color
import com.tjclp.xl.styles.fill.Fill
import com.tjclp.xl.workbooks.Workbook

class WorkbookPaletteSpec extends CatsEffectSuite:
  private val api = ExcelIO.instance[IO]
  private val a1 = ARef.from0(0, 0)
  private val darkBlue = Color.Rgb(0xff094a74)
  private val gray = Fill.Solid(Color.Rgb(0xffe8e8e8))
  private def ok[A](x: XLResult[A]): A = x.fold(e => fail(e.message), identity)
  private def temp(ext: String) = Resource.make(
    IO.blocking(Files.createTempFile("xl-palette-", ext))
  )(p => IO.blocking(Files.deleteIfExists(p)).void)
  private def fixture = temp(".xlsx").evalTap(p =>
    IO.blocking(
      Using.resource(getClass.getResourceAsStream("/indexed-palette/customIndexedColors.xlsx"))(
        in => Files.copy(in, p, StandardCopyOption.REPLACE_EXISTING)
      )
    ).void
  )
  private def sheet(w: Workbook) =
    w.sheets.find(_.name.value == "1").getOrElse(fail("missing sheet"))
  private def style(w: Workbook) =
    val s = sheet(w)
    s(a1).styleId.flatMap(s.styleRegistry.get).getOrElse(fail("missing cell style"))
  private def inspect(w: Workbook): Unit =
    assertEquals(style(w).font.color, Some(darkBlue))
    assertEquals(style(w).fill, gray)

  test("POI's live workbook colors survive style edits, source detachment, and both file formats") {
    (fixture, temp(".xlsx"), temp(".xlsx"), temp(".xlsb"), temp(".xlsx")).tupled.use {
      (src, edited, detached, bin, back) =>
        for
          w <- api.read(src)
          _ = inspect(w)
          updated = sheet(w).withCellStyle(
            ARef.from0(3, 5),
            CellStyle.default.withFill(Fill.Solid(Color.Rgb(0xff556677)))
          )
          save <- api.writeR(w.put(updated), edited)
          _ = ok(save)
          round <- api.read(edited)
          _ = inspect(round)
          _ <- IO.blocking {
            val root = Using.resource(new ZipFile(edited.toFile))(z =>
              Using.resource(z.getInputStream(z.getEntry("xl/styles.xml")))(in =>
                ok(XmlSecurity.parseSafe(new String(in.readAllBytes(), UTF_8), "xl/styles.xml"))
              )
            )
            val streamed = ok(com.tjclp.xl.io.streaming.StylePatcher.getStyle(root.toString, 3))
              .getOrElse(fail("missing XF 3"))
            assertEquals(streamed.font.color, Some(darkBlue))
            assertEquals(streamed.fill, gray)
            assertEquals((root \ "fonts" \ "font")(2) \ "color" \@ "indexed", "18")
            assertEquals(
              (root \ "fills" \ "fill")(2) \ "patternFill" \ "fgColor" \@ "indexed",
              "61"
            )
          }
          fresh <- api.writeR(Workbook(Sheet(sheet(w).name).withCellStyle(a1, style(w))), detached)
          _ = ok(fresh)
          newBook <- api.read(detached)
          _ = inspect(newBook)
          forward <- WorkbookConversion.convert[IO](src, bin, WorkbookConversion.Policy.AllowLoss)
          _ = ok(forward)
          native <- api.read(bin)
          _ = inspect(native)
          reverse <- WorkbookConversion.convert[IO](bin, back, WorkbookConversion.Policy.AllowLoss)
          _ = ok(reverse)
          xml <- api.read(back)
        yield inspect(xml)
    }
  }
