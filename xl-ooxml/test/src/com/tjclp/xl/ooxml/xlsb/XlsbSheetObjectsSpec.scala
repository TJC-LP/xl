package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite

import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.{Relationship, Relationships, XmlUtil}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.styles.font.Font
import com.tjclp.xl.tables.{TableStyle, TotalsRowFunction}

class XlsbSheetObjectsSpec extends FunSuite:
  private def expect[A](v: XLResult[A]): A = v.fold(e => fail(e.message), identity)
  private def rect(p: Biff12Out, r0: Int, r1: Int, c0: Int, c1: Int): Unit =
    Vector(r0, r1, c0, c1).foreach(p.int)

  test("worksheet range and external links resolve their relationship-target fragment") {
    val bytes = Biff12Out.encode { out =>
      out.record(129)
      out.record(
        494,
        Biff12Out.encode { p =>
          rect(p, 0, 2, 0, 1)
          Vector("target9", "tab", "tip", "click").foreach(p.wideString)
        }
      )
      out.record(550, Biff12Out.encode(_.wideString("drawing1")))
      out.record(661, Biff12Out.encode(_.wideString("table9")))
      out.record(130)
    }
    val refs = expect(XlsbSheetObjects.references("s", bytes))
    assertEquals(refs.drawing, Some("drawing1"))
    assertEquals(refs.tables, Vector("table9"))
    assertEquals(refs.links.map(l => (l.tooltip, l.display)), Vector("tip" -> "click"))
    val rels = Relationships(
      Vector(
        Relationship(
          "target9",
          XmlUtil.relTypeHyperlink,
          "https://example.org/book",
          Some("External")
        )
      )
    )
    val sheet =
      expect(XlsbSheetObjects.withHyperlinks("s", Sheet(SheetName.unsafe("S")), refs, rels))
    assertEquals(
      sheet.hyperlinkAt(ARef.from0(1, 2)).map(_.target),
      Some("https://example.org/book#tab")
    )
    assert(XlsbSheetObjects.withHyperlinks("s", sheet, refs, Relationships.empty).isLeft)
  }

  test("comments preserve authors, rich runs and addressed cells") {
    val font = Font.default.withBold()
    val bytes = Biff12Out.encode { p =>
      p.record(628)
      p.record(630)
      p.record(632, Biff12Out.encode(_.wideString("Reviewer")))
      p.record(631)
      p.record(633)
      p.record(
        635,
        Biff12Out.encode { q =>
          q.int(0)
          rect(q, 8, 8, 2, 2)
          q.bytes(new Array[Byte](16))
        }
      )
      p.record(
        637,
        Biff12Out.encode { q =>
          q.byte(1)
          q.wideString("Note")
          q.int(1)
          q.short(0)
          q.short(1)
        }
      )
      p.record(636)
      p.record(634)
      p.record(629)
    }
    val comment = expect(
      XlsbSheetObjects.readComments("c", bytes, Vector(Font.default, font), 100)
    )(ARef.from0(2, 8))
    assertEquals(comment.author, Some("Reviewer"))
    assertEquals(comment.text.toPlainText, "Note")
    assertEquals(comment.text.runs.map(_.font), Vector(Some(font)))
  }

  test(
    "table part accepts a leading Excel revision ID, null programmatic name and positional columns"
  ) {
    val bytes = Biff12Out.encode { p =>
      p.record(37, Biff12Out.encode(_.int(0)))
      p.record(3072, new Array[Byte](16))
      p.record(38)
      p.record(
        343,
        Biff12Out.encode { q =>
          rect(q, 0, 12, 0, 1)
          Vector(0, 9, 1, 1, 1, -1, -1, -1, -1, -1, -1, 0).foreach(q.int)
          q.int(-1)
          q.wideString("Sales")
          (0 until 4).foreach(_ => q.int(-1))
        }
      )
      p.record(161, Biff12Out.encode(rect(_, 0, 11, 0, 1)))
      p.record(162)
      p.record(345, Biff12Out.encode(_.int(2)))
      for (id, name, function) <- Vector((1, "Region", 0), (2, "Revenue", 6)) do
        p.record(
          347,
          Biff12Out.encode { q =>
            Vector(id, function, -1, -1, -1, 0, -1).foreach(q.int)
            q.wideString(name)
            (0 until 4).foreach(_ => q.int(-1))
          }
        )
        p.record(348)
      p.record(346)
      p.record(
        513,
        Biff12Out.encode { q =>
          q.short(4)
          q.wideString("TableStyleMedium9")
        }
      )
      p.record(344)
    }
    val parsed = expect(XlsbTableReader.read("t", bytes, (_, _) => Right(None)))
    assertEquals(parsed.id, 9L)
    assertEquals(parsed.table.name, "Sales")
    assertEquals(parsed.table.displayName, "Sales")
    assertEquals(parsed.table.style, TableStyle.Medium(9))
    assertEquals(parsed.table.columns.map(_.name), Vector("Region", "Revenue"))
    assertEquals(parsed.table.columns(1).totalsRowFunction, Some(TotalsRowFunction.Sum))
    assert(parsed.table.showTotalsRow)
  }

  test("native local hyperlinks accept the producer's null ID only with a destination") {
    // These are the location, label and null ID of the financial controlbook's Sheet2!L2 link.
    def source(location: String) = Biff12Out.encode { out =>
      out.record(129)
      out.record(
        494,
        Biff12Out.encode { p =>
          rect(p, 1, 1, 11, 11); p.int(-1)
          p.wideString(location); p.wideString(""); p.wideString("🏠  Summary")
        }
      )
      out.record(130)
    }
    val input = source("Summary!A1")
    val refs = expect(XlsbSheetObjects.references("s", input))
    assertEquals(refs.links.map(r => (r.relId, r.location)), Vector(("", "Summary!A1")))
    val sheet = expect(
      XlsbSheetObjects.withHyperlinks(
        "s",
        Sheet(SheetName.unsafe("Detail")),
        refs,
        Relationships.empty
      )
    )
    val cell = ARef.from0(11, 1)
    assertEquals(sheet.hyperlinkAt(cell).map(_.target), Some("Summary!A1"))
    val untouched =
      expect(XlsbHyperlinkOverlay.patch("s", input, sheet, sheet, Relationships.empty))
    assert(untouched.bytes.sameElements(input))
    val changed =
      sheet.setHyperlink(CellRange(cell, cell), com.tjclp.xl.cells.Hyperlink("Summary!B1"))
    val edited = expect(XlsbHyperlinkOverlay.patch("s", input, sheet, changed, Relationships.empty))
    assertEquals(
      expect(XlsbSheetObjects.references("s", edited.bytes)).links.map(_.location),
      Vector("Summary!B1")
    )
    val id = expect(
      Biff12.fold("s", edited.bytes, 129, 130, 0)((old, r) =>
        if r.kind == 494 then r.int(16) else Right(old)
      )
    )
    assertEquals(id, 0)
    assert(XlsbSheetObjects.references("s", source("")).isLeft)
  }
