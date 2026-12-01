package com.tjclp.xl.cli

import java.nio.charset.StandardCharsets
import java.nio.file.{Files, Path}
import java.util.zip.ZipFile

import cats.effect.IO
import munit.CatsEffectSuite

import com.tjclp.xl.{Sheet, Workbook, given}
import com.tjclp.xl.addressing.{ARef, Column, Row}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.cli.commands.WriteCommands
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.XlsxReader
import com.tjclp.xl.ooxml.writer.WriterConfig
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.color.Color
import com.tjclp.xl.styles.fill.Fill
import com.tjclp.xl.styles.font.Font

/**
 * GH-1000: `style` on a whole row (`5:5`) or a whole column (`C:C`) sets the row's
 * `<row s customFormat>` or the column's `<col style>` default, as Excel does, instead of writing
 * 16,384 or 1,048,576 empty styled cells. Cells already in the row or column are restyled, and an
 * empty position whose look comes from the other axis is written as a cell so it keeps that look.
 */
class StyleWholeRowColumnSpec extends CatsEffectSuite:

  private val italic = CellStyle.default.withFont(Font.default.withItalic(true))
  private val red = Fill.Solid(Color.Rgb(0xffff0000))

  private def tempXlsx(prefix: String): IO[Path] =
    IO.blocking {
      val p = Files.createTempFile(prefix, ".xlsx")
      p.toFile.deleteOnExit()
      p
    }

  /** Run `style <range>` (bold unless `bg` is given) and return the sheet read back + its XML. */
  private def runStyle(
    sheet: Sheet,
    range: String,
    boldFlag: Boolean = true,
    bg: Option[String] = None,
    replace: Boolean = false
  ): IO[(Sheet, String)] =
    tempXlsx("xl-gh1000-").flatMap { out =>
      val book = Workbook(Vector(sheet))
      WriteCommands
        .style(
          book,
          book.sheets.headOption,
          range,
          bold = boldFlag,
          italic = false,
          underline = false,
          bg = bg,
          fg = None,
          fontSize = None,
          fontName = None,
          align = None,
          valign = None,
          wrap = false,
          numFormat = None,
          border = None,
          borderTop = None,
          borderRight = None,
          borderBottom = None,
          borderLeft = None,
          borderColor = None,
          replace = replace,
          outputPath = out,
          config = WriterConfig.default
        )
        .flatMap { _ =>
          IO.blocking {
            val zip = new ZipFile(out.toFile)
            val xml =
              try
                new String(
                  zip.getInputStream(zip.getEntry("xl/worksheets/sheet1.xml")).readAllBytes(),
                  StandardCharsets.UTF_8
                )
              finally zip.close()
            val read = XlsxReader.read(out).fold(e => fail(e.message), identity)
            (read.sheets.headOption.getOrElse(fail("no sheet")), xml)
          }
        }
    }

  private def cellCount(xml: String): Int = "<c ".r.findAllMatchIn(xml).size

  private def styleAt(sheet: Sheet, ref: ARef): Option[CellStyle] =
    sheet.cells.get(ref).flatMap(_.styleId).flatMap(sheet.styleRegistry.get)

  private def colStyle(sheet: Sheet, col: Column): Option[CellStyle] =
    sheet.columnProperties.get(col).flatMap(_.styleId).flatMap(sheet.styleRegistry.get)

  private def rowStyle(sheet: Sheet, row: Row): Option[CellStyle] =
    sheet.rowProperties.get(row).flatMap(_.styleId).flatMap(sheet.styleRegistry.get)

  private def fontOf(style: Option[CellStyle]): Option[(Boolean, Boolean)] =
    style.map(s => (s.font.bold, s.font.italic))

  private val base = Sheet("Sheet1")
    .put(ref"A1", CellValue.Text("label"))
    .put(ref"C2", CellValue.Number(BigDecimal(5)))
    .put(ref"B5", CellValue.Number(BigDecimal(7)))

  test("GH-1000: style C:C sets the column default and restyles only the cells already in C") {
    runStyle(base, "C:C").map { case (sheet, xml) =>
      assertEquals(cellCount(xml), 3, "only A1, C2 and B5 are written")
      assert(xml.contains("<dimension ref=\"A1:C5\"/>"), xml.take(400))
      assert(xml.contains("<col min=\"3\" max=\"3\""), xml.take(600))
      // with no width Excel would open the styled column hidden (#1004)
      assert(
        """<col [^>]*min="3"[^>]*width="9.140625"""".r.findFirstIn(xml).isDefined ||
          """<col [^>]*width="9.140625"[^>]*min="3"""".r.findFirstIn(xml).isDefined,
        xml.take(600)
      )
      assertEquals(fontOf(colStyle(sheet, Column.from0(2))), Some((true, false)))
      assertEquals(fontOf(styleAt(sheet, ref"C2")), Some((true, false)))
      assertEquals(styleAt(sheet, ref"A1"), None, "a cell outside the column keeps no style")
    }
  }

  test("GH-1000: style 5:5 sets the row default and restyles only the cells already in row 5") {
    runStyle(base, "5:5").map { case (sheet, xml) =>
      assertEquals(cellCount(xml), 3)
      assert(xml.contains("<dimension ref=\"A1:C5\"/>"), xml.take(400))
      assert(xml.contains("customFormat=\"1\""), xml.take(800))
      assertEquals(fontOf(rowStyle(sheet, Row.from1(5))), Some((true, false)))
      assertEquals(fontOf(styleAt(sheet, ref"B5")), Some((true, false)))
      assertEquals(styleAt(sheet, ref"C2"), None)
    }
  }

  test("GH-1000: a range of whole columns or rows sets each one's default") {
    for
      (cols, colXml) <- runStyle(base, "D:F")
      (rows, rowXml) <- runStyle(base, "7:9")
    yield
      assertEquals(cellCount(colXml), 3)
      assertEquals(cellCount(rowXml), 3)
      (3 to 5).foreach(c =>
        assertEquals(fontOf(colStyle(cols, Column.from0(c))), Some((true, false)))
      )
      (7 to 9).foreach(r => assertEquals(fontOf(rowStyle(rows, Row.from1(r))), Some((true, false))))
  }

  test("GH-1000: merge mode adds to the column's existing default; replace mode swaps it") {
    val styled = base.withColumnStyle(Column.from0(2), italic)
    for
      (merged, _) <- runStyle(styled, "C:C")
      (replaced, _) <- runStyle(
        styled,
        "C:C",
        boldFlag = false,
        bg = Some("#FF0000"),
        replace = true
      )
    yield
      assertEquals(fontOf(colStyle(merged, Column.from0(2))), Some((true, true)))
      val r = colStyle(replaced, Column.from0(2)).getOrElse(fail("no column style"))
      assertEquals((r.font.bold, r.font.italic), (false, false), "replace drops the old italic")
      assertEquals(r.fill, red)
  }

  test("GH-1000: a styled row crossing the column keeps its look and gains the new format") {
    // row 3 is italic: an empty C3 shows italic (a row default wins over a column default), so
    // Excel writes C3 as italic + bold rather than letting the bold column take it over
    val styled = base.withRowStyle(Row.from1(3), italic)
    runStyle(styled, "C:C").map { case (sheet, xml) =>
      assertEquals(cellCount(xml), 4, "A1, C2, B5 and the crossing C3")
      assertEquals(fontOf(styleAt(sheet, ref"C3")), Some((true, true)))
      assertEquals(fontOf(rowStyle(sheet, Row.from1(3))), Some((false, true)), "row 3 unchanged")
      assertEquals(sheet.cells.get(ref"D3"), None)
    }
  }

  test("GH-1000: a styled column crossing a newly styled row keeps its look") {
    // column B is red: an empty B6 shows red until row 6 gets a default, so B6 becomes red + bold
    val styled = Sheet("Sheet1").withColumnStyle(Column.from0(1), CellStyle.default.withFill(red))
    runStyle(styled, "6:6").map { case (sheet, xml) =>
      assertEquals(cellCount(xml), 1)
      val b6 = styleAt(sheet, ref"B6").getOrElse(fail("B6 not written"))
      assertEquals((b6.font.bold, b6.fill), (true, red))
      assertEquals(fontOf(rowStyle(sheet, Row.from1(6))), Some((true, false)))
      assertEquals(rowStyle(sheet, Row.from1(6)).map(_.fill), Some(Fill.None))
    }
  }

  test("GH-1000: a row that already has a default needs no crossing cells") {
    // row 6 already shows italic everywhere (it overrides the red column), so bold on top of it
    // is the row's new default and B6 stays empty
    val styled = Sheet("Sheet1")
      .withColumnStyle(Column.from0(1), CellStyle.default.withFill(red))
      .withRowStyle(Row.from1(6), italic)
    runStyle(styled, "6:6").map { case (sheet, xml) =>
      assertEquals(cellCount(xml), 0)
      assertEquals(fontOf(rowStyle(sheet, Row.from1(6))), Some((true, true)))
    }
  }

  test("GH-1000: the whole sheet sets every column's default and restyles the row defaults") {
    val styled = base.withRowStyle(Row.from1(3), italic)
    runStyle(styled, "A:XFD").map { case (sheet, xml) =>
      assertEquals(cellCount(xml), 3)
      assert(xml.contains("<col min=\"1\" max=\"16384\""), xml.take(600))
      assertEquals(fontOf(colStyle(sheet, Column.from0(16383))), Some((true, false)))
      assertEquals(fontOf(rowStyle(sheet, Row.from1(3))), Some((true, true)))
      assertEquals(fontOf(styleAt(sheet, ref"A1")), Some((true, false)))
    }
  }

  test("GH-1000: styling an empty cell in a styled column merges into the column's look") {
    // C:C is italic and C5 has no record: `style C5 --bold` must give bold AND italic, as Excel
    // merges into what the position shows, not into the default style
    val styled = base.withColumnStyle(Column.from0(2), italic)
    runStyle(styled, "C5").map { case (sheet, _) =>
      assertEquals(fontOf(styleAt(sheet, ref"C5")), Some((true, true)))
    }
  }

  test("GH-1000: styling an empty cell in a styled row merges into the row's look") {
    val styled = base.withRowStyle(Row.from1(7), italic)
    runStyle(styled, "D7").map { case (sheet, _) =>
      assertEquals(fontOf(styleAt(sheet, ref"D7")), Some((true, true)))
    }
  }

  test("GH-1000: a partial range still styles every cell in it") {
    runStyle(base, "A1:B2").map { case (sheet, xml) =>
      assertEquals(cellCount(xml), 6, "A1, B1, A2, B2 plus C2 and B5")
      assertEquals(fontOf(styleAt(sheet, ref"B2")), Some((true, false)))
      assertEquals(sheet.columnProperties.get(Column.from0(0)), None)
    }
  }
