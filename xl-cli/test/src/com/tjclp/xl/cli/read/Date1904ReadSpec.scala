package com.tjclp.xl.cli.read

import cats.syntax.all.*
import munit.CatsEffectSuite

import com.tjclp.xl.{*, given}
import com.tjclp.xl.addressing.{Column, SheetName}
import com.tjclp.xl.cells.{CellValue, DateSystem}
import com.tjclp.xl.cli.ViewFormat
import com.tjclp.xl.sheets.ColumnProperties
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.numfmt.NumFmt
import com.tjclp.xl.workbooks.WorkbookMetadata

/**
 * #970: a date-formatted serial in a 1904 book displays as its 1904 date in every read, from the
 * loaded workbook and from the streaming reader alike. 45656 is 2028-12-31 in the 1904 system and
 * 2024-12-30 in the 1900 system. A1 is the file's serial, A2 a formula whose cached value
 * `recalculate()` computed as a 1904 serial.
 */
class Date1904ReadSpec extends CatsEffectSuite:

  private val dateFmt = CellStyle.default.withNumFmt(NumFmt.Custom("yyyy-mm-dd"))

  private def book(date1904: Boolean): Workbook =
    val sheet = Sheet(SheetName.unsafe("S"))
      .put(ref"A1", CellValue.Number(BigDecimal(45656)))
      .put(ref"A2", CellValue.Formula("A1+1", Some(CellValue.Number(BigDecimal(45657)))))
      .withCellStyle(ref"A1", dateFmt)
      .withCellStyle(ref"A2", dateFmt)
      // wide enough for a full date: a render draws `####` in the default column
      .setColumnProperties(Column.from0(0), ColumnProperties(width = Some(20.0)))
    Workbook(sheet).copy(metadata = WorkbookMetadata(date1904 = date1904))

  private val window = ReadTestKit.view(Some("A1:A2"))

  test("the loaded workbook shows a 1904 book's serials as 1904 dates") {
    ReadTestKit.readText(book(date1904 = true), Some("S"), window).map { text =>
      assert(text.contains("2028-12-31"), text)
      assert(text.contains("2029-01-01"), text)
    }
  }

  test("the streaming reader shows them as 1904 dates too") {
    ReadTestKit.withTempWorkbook(book(date1904 = true)) { path =>
      ReadTestKit.streaming(path, Some("S"), window).map(ReadTestKit.text).map { text =>
        assert(text.contains("2028-12-31"), text)
        assert(text.contains("2029-01-01"), text)
      }
    }
  }

  test("a cell's detail and the HTML render read the book's system") {
    val wb = book(date1904 = true)
    val detail = SheetSource.inMemory(wb).detail(SheetName.unsafe("S"), ref"A2", withStyle = true)
    val html = ReadTestKit.readText(wb, Some("S"), ReadTestKit.view(Some("A1:A2"), ViewFormat.Html))
    (detail, html).tupled.map { (d, h) =>
      assertEquals(d.record.formatted, "2029-01-01")
      assert(h.contains(">2028-12-31<") && h.contains(">2029-01-01<"), h)
    }
  }

  test("a 1900 book keeps the 1900 reading") {
    ReadTestKit.readText(book(date1904 = false), Some("S"), window).map { text =>
      assert(text.contains("2024-12-30"), text)
      assert(text.contains("2024-12-31"), text)
    }
  }

  test("CellRecord formats in the system it is given") {
    val record = (system: DateSystem) =>
      CellRecord.of(
        SheetName.unsafe("S"),
        ref"A1",
        CellValue.Number(BigDecimal(45656)),
        Some(dateFmt),
        hidden = None,
        mergedInto = None,
        dateSystem = system
      )
    assertEquals(record(DateSystem.Excel1904).formatted, "2028-12-31")
    assertEquals(record(DateSystem.Excel1900).formatted, "2024-12-30")
  }
