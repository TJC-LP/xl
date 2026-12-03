package com.tjclp.xl.io

import java.nio.{ByteBuffer, ByteOrder}
import java.nio.file.{Files, Path}
import java.util.zip.{ZipEntry, ZipFile}
import scala.jdk.CollectionConverters.*
import scala.util.Using
import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row, SheetName}
import com.tjclp.xl.cells.{Cell, CellValue, FormulaKind}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.io.streaming.StreamingTransform.{CellPatch, WorksheetMetadata}
import com.tjclp.xl.ooxml.{TestFixtures, XlsxReader}
import com.tjclp.xl.ooxml.xlsb.{Biff12, Biff12Out, XlsbFormula, XlsbParts, XlsbWriter}
import com.tjclp.xl.sheets.{CellStore, ColumnProperties, RowProperties, Sheet}
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.numfmt.NumFmt
import com.tjclp.xl.workbooks.Workbook

class XlsbStreamEditsSpec extends FunSuite:
  import XlsbStreamEdits.SheetPatch
  private def ok[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)
  private def a(c: Int, r: Int) = ARef.from1(c, r)
  private def inZip[A](file: Path)(f: ZipFile => A): A = Using.resource(new ZipFile(file.toFile))(f)
  private def entry(z: ZipFile, p: String) =
    Using.resource(z.getInputStream(z.getEntry(p)))(_.readAllBytes())
  private def temp[A](f: (Path, Path) => A): A =
    val dir = Files.createTempDirectory("xlsb-edit-spec-");
    val spill = Files.createDirectory(dir.resolve("spill")); val target = dir.resolve("out.xlsb")
    try f(target, spill)
    finally
      Using.resource(Files.walk(dir))(
        _.iterator().asScala.toVector.reverse.foreach(Files.deleteIfExists)
      )
  private lazy val sample = TestFixtures.copyToTemp("poi-sample.xlsb")
  private def read(p: Path) = ok(Excel.readXlsbValues(p.toString))

  test(
    "patch a sparse worksheet without rewriting unrelated parts; the genuine binary index points to new cell frames"
  ) {
    temp { (out, spill) =>
      val r = a(4, 4); val after = a(2, 35)
      val patch = SheetPatch(
        "Sheet1",
        Map(
          r -> CellPatch.SetValue(CellValue.Text("inserted")),
          after -> CellPatch.SetValue(CellValue.Number(1800))
        )
      )
      ok(XlsbStreamEdits(sample, out, Vector(patch), spillDir = Some(spill)))
      val wb = read(out)
      assertEquals(wb.sheets(0)(r).value, CellValue.Text("inserted"))
      assertEquals(wb.sheets(0)(after).value, CellValue.Number(1800))
      inZip(sample) { orig =>
        inZip(out) { dest =>
          List(
            "xl/worksheets/sheet2.bin",
            "xl/worksheets/sheet3.bin",
            "xl/styles.bin",
            "xl/theme/theme1.xml",
            "xl/sharedStrings.bin",
            "xl/calcChain.bin"
          )
            .foreach(p => assert(entry(orig, p).sameElements(entry(dest, p)), p))
          val sh = entry(dest, "xl/worksheets/sheet1.bin");
          val group = entry(dest, "xl/worksheets/binaryIndex1.bin")
          val frames = ok(Biff12.foldFrames("sheet", sh, Map.empty[Int, (Int, Int)]) { (acc, f) =>
            if f.kind >= 1 && f.kind <= 11 then
              f.int(0).map(col => acc.updated(f.frameOffset, (col, f.kind)))
            else Right(acc)
          })
          val referenced = ok(Biff12.foldFrames("index", group, Vector.empty[Int]) { (v, f) =>
            if f.kind != 40 then Right(v)
            else
              val b = ByteBuffer.wrap(f.payloadBytes).order(ByteOrder.LITTLE_ENDIAN)
              val rows = Integer.bitCount(b.getInt()); val base = b.getLong()
              val groups = (0 until rows).map(_ => Integer.bitCount(b.getShort() & 65535)).sum
              Right(v ++ Vector.fill(groups)((base + Integer.toUnsignedLong(b.getInt())).toInt))
          })
          assertEquals(referenced.size, 11)
          assert(referenced.forall(frames.contains))
        }
      }
      Using.resource(Files.list(spill))(s => assertEquals(s.count(), 0L))
    }
  }

  test("a style-only edit keeps the complete formula token bytes and flags") {
    temp { (out, spill) =>
      val at = a(2, 10)
      def sourceStyle(z: ZipFile) =
        ok(XlsbParts.workbook("book", entry(z, "xl/workbook.bin"))).tabs.size
      val style = CellStyle.default.withNumFmt(NumFmt.Percent)
      val oldCount = inZip(sample)(z =>
        ok(
          com.tjclp.xl.ooxml.xlsb.XlsbStyles.read("styles", entry(z, "xl/styles.bin"))
        ).cellStyles.size
      )
      ok(
        XlsbStreamEdits(
          sample,
          out,
          Vector(SheetPatch("xl/worksheets/sheet1.bin", Map(at -> CellPatch.SetStyle(oldCount)))),
          Vector(None -> style),
          spillDir = Some(spill)
        )
      )
      def formula(p: Path) = inZip(p)(z =>
        ok(
          Biff12.foldFrames("sheet", entry(z, "xl/worksheets/sheet1.bin"), Vector.empty[Byte])(
            (v, r) => if r.kind == 9 then Right(r.payloadBytes.drop(8).toVector) else Right(v)
          )
        )
      )
      assertEquals(formula(out), formula(sample))
      val found = ok(XlsbStreamEdits.scanStyles(out, "Sheet1", Set(at, a(8, 100))))
      assertEquals(found.keySet, Set(at))
      inZip(out)(z =>
        assertEquals(
          ok(com.tjclp.xl.ooxml.xlsb.XlsbStyles.read("styles", entry(z, "xl/styles.bin")))
            .styleAt(found(at))
            .map(_.numFmt),
          Some(NumFmt.Percent)
        )
      )
    }
  }

  test(
    "when a unique shared string disappears, compact every dependent sheet with stable unchanged record lengths"
  ) {
    temp { (out, spill) =>
      val src = out.resolveSibling("stock.xlsb")
      val l = Sheet(
        SheetName.unsafe("First"),
        CellStore.from(Vector(Cell(a(1, 1), CellValue.Text("drop"))))
      )
      val r = Sheet(
        SheetName.unsafe("Second"),
        CellStore.from(Vector(Cell(a(1, 1), CellValue.Text("keep"))))
      )
      Files.write(src, ok(XlsbWriter.writeToBytes(Workbook(l, r))))
      ok(
        XlsbStreamEdits(
          src,
          out,
          Vector(SheetPatch("First", Map(a(1, 1) -> CellPatch.SetValue(CellValue.Number(7))))),
          spillDir = Some(spill)
        )
      )
      assertEquals(read(out).sheets(1)(a(1, 1)).value, CellValue.Text("keep"))
      inZip(out)(z =>
        assertEquals(
          ok(XlsbParts.strings("sst", entry(z, "xl/sharedStrings.bin"), 32767)),
          Vector("keep")
        )
      )
      inZip(src)(s =>
        inZip(out)(d =>
          assertEquals(
            entry(s, "xl/worksheets/sheet2.bin").length,
            entry(d, "xl/worksheets/sheet2.bin").length
          )
        )
      )
    }
  }

  test(
    "insert, overwrite, format and metadata operations compose, including an absent row and merge block"
  ) {
    temp { (out, spill) =>
      val merged = CellRange(a(6, 6), a(7, 7))
      val meta = WorksheetMetadata(
        columns = Map(Column.from0(4) -> ColumnProperties(width = Some(31))),
        rowProps = Map(Row.from0(20) -> RowProperties(height = Some(32))),
        addMerges = Set(merged)
      )
      ok(
        XlsbStreamEdits(
          sample,
          out,
          Vector(
            SheetPatch("Sheet3", Map(a(5, 21) -> CellPatch.SetValue(CellValue.Number(8))), meta)
          ),
          spillDir = Some(spill)
        )
      )
      val b = inZip(out)(z => entry(z, "xl/worksheets/sheet3.bin"))
      val s =
        ok(com.tjclp.xl.ooxml.xlsb.XlsbSheetLayout.read("s", b, Sheet(SheetName.unsafe("Sheet3"))))
      assertEquals(s.rowProperties.get(Row.from0(20)).flatMap(_.height), Some(32d))
      assertEquals(s.columnProperties.get(Column.from0(4)).flatMap(_.width), Some(31d))
      assert(s.mergedRanges(merged))
      assertEquals(read(out).sheets(2)(a(5, 21)).value, CellValue.Number(8))
    }
  }

  test("failed validation preserves source and destination; a no-op copy is byte-identical") {
    temp { (out, spill) =>
      val orig = Files.readAllBytes(sample)
      ok(XlsbStreamEdits(sample, out, Vector.empty, spillDir = Some(spill)))
      assert(orig.sameElements(Files.readAllBytes(out)))
      assert(
        XlsbStreamEdits(
          sample,
          out,
          Vector(SheetPatch("Sheet1", Map(a(1, 1) -> CellPatch.SetStyle(Int.MaxValue)))),
          spillDir = Some(spill)
        ).isLeft
      )
      assert(orig.sameElements(Files.readAllBytes(out)));
      assert(orig.sameElements(Files.readAllBytes(sample)))
      Using.resource(Files.list(spill))(s => assertEquals(s.count(), 0L))
    }
  }

  test(
    "bounded planning returns source styles, transitive merge context and dynamic spill metadata"
  ) {
    temp { (dst, spill) =>
      val name = SheetName.unsafe("Grid")
      val extent = CellRange(a(5, 1), a(5, 3))
      val first = CellRange(a(1, 1), a(2, 1))
      val second = CellRange(a(3, 1), a(3, 2))
      val values = CellStore.from(
        Vector(
          Cell(
            a(5, 1),
            CellValue
              .Formula("SEQUENCE(3)", Some(CellValue.Number(1)), FormulaKind.dynamicArray(extent))
          ),
          Cell(a(5, 2), CellValue.Number(2)),
          Cell(a(5, 3), CellValue.Number(3)),
          Cell(a(2, 2), CellValue.Text("filled"))
        )
      )
      val s = Sheet(
        name,
        values,
        mergedRanges = Set(first, second),
        columnProperties = Map(Column.from0(1) -> ColumnProperties(width = Some(25))),
        rowProperties = Map(Row.from0(17) -> RowProperties(height = Some(30)))
      )
      Files.write(dst, ok(XlsbWriter.writeToBytes(Workbook(s))))
      val region = Vector(CellRange(a(2, 2), a(3, 2)))
      val layout = ok(XlsbStreamEdits.scanLayout(dst, "Grid", true, Set(Row.from0(17)), region))
      assertEquals(layout.merges, Set(first, second))
      assertEquals(layout.rows.get(Row.from0(17)).flatMap(_.height), Some(30d))
      assertEquals(layout.columns.get(Column.from0(1)).flatMap(_.width), Some(25d))
      val mid = Vector(CellRange(a(5, 2), a(5, 2)))
      val merge = ok(XlsbStreamEdits.mergeContext(dst, "Grid", mid))
      assertEquals(merge.filled, Set(a(5, 2))); assertEquals(merge.arrays, Vector(extent))
      assertEquals(
        ok(XlsbStreamEdits.dynamicSpills(dst, "Grid", mid)),
        Vector((extent.start, extent, "SEQUENCE(3)"))
      )
      val saved = Files.readAllBytes(dst)
      assert(
        XlsbStreamEdits(
          dst,
          dst,
          Vector(SheetPatch("Grid", Map(a(5, 2) -> CellPatch.SetValue(CellValue.Number(9)))))
        ).isLeft
      )
      assert(saved.sameElements(Files.readAllBytes(dst)))
      ok(
        XlsbStreamEdits(
          dst,
          dst,
          Vector(
            SheetPatch(
              "Grid",
              Map(a(5, 1) -> CellPatch.SetValue(CellValue.Number(42))),
              WorksheetMetadata(clearContents = Vector(extent))
            )
          ),
          spillDir = Some(spill)
        )
      )
      assertEquals(ok(XlsbStreamEdits.dynamicSpills(dst, "Grid", mid)), Vector.empty)
      assertEquals(read(dst).sheets(0)(a(5, 1)).value, CellValue.Number(42))
      assertEquals(read(dst).sheets(0)(a(5, 2)).value, CellValue.Empty)
    }
  }

  test("streamed formula creation appends future symbols without renumbering existing names") {
    temp { (out, spill) =>
      val formula =
        CellValue.Formula("""LET(x,MAXIFS(B1:B9,B1:B9,">0"),x+1)""", Some(CellValue.Number(1000)))
      ok(
        XlsbStreamEdits(
          sample,
          out,
          Vector(SheetPatch("Sheet1", Map(a(3, 5) -> CellPatch.SetValue(formula)))),
          spillDir = Some(spill)
        )
      )
      inZip(out) { z =>
        assert(!z.entries.asScala.exists(_.getName == "xl/calcChain.bin"))
        val b = ok(XlsbParts.workbook("book", entry(z, "xl/workbook.bin"), model = true))
        assert(b.tables.names.exists(_.name.equalsIgnoreCase("_xlfn.LET")))
        assert(b.tables.names.exists(_.name.equalsIgnoreCase("_xlpm.x")))
        assert(b.tables.names.exists(_.name.equalsIgnoreCase("_xlfn.MAXIFS")))
      }
    }
  }

  test(
    "short cell headers retain coordinates, styles and shared string identity during streaming edits"
  ) {
    temp { (out, spill) =>
      val src = TestFixtures.copyToTemp("compact-cells.xlsb")
      val old = read(src).sheets(0)
      val before = ok(XlsbStreamEdits.scanStyles(src, "Grid", Set(a(2, 1), a(3, 1), a(4, 1))))
      assertEquals(before.keySet, Set(a(2, 1), a(3, 1), a(4, 1)))
      val ctx = ok(XlsbStreamEdits.mergeContext(src, "Grid", Vector(CellRange(a(2, 1), a(4, 1)))))
      assertEquals(ctx.filled, Set(a(2, 1), a(3, 1), a(4, 1)))
      val patch = SheetPatch(
        "Grid",
        Map(
          a(2, 1) -> CellPatch.SetStyle(0),
          a(3, 1) -> CellPatch.SetValue(CellValue.Number(23)),
          a(3, 2) -> CellPatch.SetValue(CellValue.Number(7))
        )
      )
      ok(XlsbStreamEdits(src, out, Vector(patch), spillDir = Some(spill)))
      val current = read(out).sheets(0)
      assertEquals(current(a(2, 1)).value, old(a(2, 1)).value)
      assertEquals(current(a(3, 1)).value, CellValue.Number(23))
      assertEquals(current(a(4, 1)).value, old(a(4, 1)).value)
      assertEquals(current(a(5, 1)).value, old(a(5, 1)).value)
      assertEquals(current(a(2, 2)).value, old(a(2, 2)).value)
      assertEquals(current(a(3, 2)).value, CellValue.Number(7))
    }
  }

  test("unrelated archive/entry comments and vendor extra fields survive a streamed edit") {
    temp { (out, spill) =>
      val src = out.resolveSibling("decorated.xlsb")
      val data = Array[Byte](0xda.toByte, 0xbc.toByte, 3, 0, 1, 2, 3)
      Using.resource(new java.util.zip.ZipOutputStream(Files.newOutputStream(src))) { z =>
        z.setComment("archive comment")
        inZip(sample) { old =>
          old.entries.asScala.foreach { e =>
            val fresh = new ZipEntry(e.getName)
            if e.getName == "xl/theme/theme1.xml" then {
              fresh.setComment("vendor"); fresh.setExtra(data)
            }
            z.putNextEntry(fresh); Using.resource(old.getInputStream(e))(_.transferTo(z));
            z.closeEntry()
          }
        }
      }
      ok(
        XlsbStreamEdits(
          src,
          out,
          Vector(SheetPatch("Sheet1", Map(a(7, 2) -> CellPatch.SetValue(CellValue.Number(2))))),
          spillDir = Some(spill)
        )
      )
      inZip(out) { z =>
        assertEquals(z.getComment, "archive comment")
        val theme = z.getEntry("xl/theme/theme1.xml")
        assertEquals(theme.getComment, "vendor");
        assert(theme.getExtra.toVector.containsSlice(data.toVector))
      }
    }
  }

  test("untouched parts are copied without the size and ratio limits; parsed parts keep them") {
    // theme1.xml inflates to 8,733 bytes and printerSettings2.bin compresses ~6:1. Neither is
    // read by the edit, so neither limit may refuse it (the XLSX transformer copies verbatim too).
    val tight = com.tjclp.xl.ooxml.XlsxReader.ReaderConfig.default
      .copy(maxUncompressedSize = 5000L, maxCompressionRatio = 5)
    val patch = SheetPatch("Sheet1", Map(a(4, 4) -> CellPatch.SetValue(CellValue.Number(7))))
    temp { (out, spill) =>
      ok(XlsbStreamEdits(sample, out, Vector(patch), config = tight, spillDir = Some(spill)))
      assertEquals(read(out).sheets(0)(a(4, 4)).value, CellValue.Number(7))
      inZip(sample) { orig =>
        inZip(out) { dest =>
          Vector("xl/theme/theme1.xml", "xl/printerSettings/printerSettings2.bin").foreach(p =>
            assert(entry(orig, p).sameElements(entry(dest, p)), p)
          )
        }
      }
    }
    // The edited worksheet is parsed, so its own limit still applies.
    temp { (out, spill) =>
      val parsed = tight.copy(maxUncompressedSize = 500L)
      val result =
        XlsbStreamEdits(sample, out, Vector(patch), config = parsed, spillDir = Some(spill))
      assert(result.left.exists(_.isInstanceOf[XLError.SecurityError]), result.toString)
    }
  }
