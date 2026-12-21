package com.tjclp.xl.integration

import java.nio.{ByteBuffer, ByteOrder}
import java.nio.file.{Files, Path, FileSystems}
import java.util.zip.ZipFile
import scala.util.Using
import scala.jdk.CollectionConverters.*
import munit.FunSuite
import com.tjclp.xl.syntax.given
import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.{Cell, CellValue, FormulaKind}
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.formula.eval.{StructuralEditor, StructuralCachePolicy}
import com.tjclp.xl.io.Excel
import com.tjclp.xl.ooxml.xlsb.{Biff12, Biff12Out, XlsbFormula}
import com.tjclp.xl.sheets.{CellStore, Sheet}
import com.tjclp.xl.workbooks.{Workbook, WorkbookMetadata, DefinedName}

class XlsbAxisEditSpec extends FunSuite:
  private val data = SheetName.unsafe("Data")
  private val summary = SheetName.unsafe("Summary")
  private def a(c: Int, r: Int) = ARef.from1(c, r)
  private def ok[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)
  private def cell(c: Int, r: Int, value: CellValue) = Cell(a(c, r), value)
  private def sheet(n: SheetName, xs: Cell*) = Sheet(n, CellStore.from(xs))
  private def temp(f: (Path, Path) => Unit): Unit =
    val dir = Files.createTempDirectory("xlsb-axis-")
    try f(dir.resolve("from.xlsb"), dir.resolve("to.xlsb"))
    finally
      Using.resource(Files.walk(dir))(
        _.iterator.asScala.toVector.reverse.foreach(Files.deleteIfExists)
      )
  private def dataRef(w: Workbook, i: Int, col: Int, row: Int) = w.sheets(i)(a(col, row)).value
  private def form(s: String, n: Int) = CellValue.Formula(s, Some(CellValue.Number(n)))
  private def rewrite(p: Path, sheet: Int)(f: (Biff12.Record, Biff12Out) => Unit): Unit =
    Using.resource(FileSystems.newFileSystem(p)) { fs =>
      val path = fs.getPath(s"/xl/worksheets/sheet$sheet.bin")
      val old = Files.readAllBytes(path)
      Files.write(
        path,
        Biff12Out.encode(o =>
          ok(Biff12.foldFrames("sheet", old, ()) { (_, r) => f(r, o); Right(()) })
        )
      )
    }
  private def count(p: Path, sheet: Int, kind: Int): Int =
    Using.resource(new ZipFile(p.toFile)) { z =>
      val bytes = Using.resource(z.getInputStream(z.getEntry(s"xl/worksheets/sheet$sheet.bin")))(
        _.readAllBytes()
      )
      ok(
        Biff12.foldFrames("sheet", bytes, 0)((n, r) => Right(n + (if r.kind == kind then 1 else 0)))
      )
    }
  private def initial(p: Path): Unit =
    val d = sheet(
      data,
      cell(1, 1, CellValue.Number(1)),
      cell(1, 3, CellValue.Number(3)),
      cell(1, 4, CellValue.Number(4)),
      cell(2, 3, form("A3+$A$1", 4)),
      cell(2, 4, form("A4+$A$1", 5))
    )
    val s = sheet(summary, cell(1, 1, form("Data!$A3", 3)))
    val name = DefinedName("FirstValue", "Data!$A$3")
    Excel.write(Workbook(Vector(d, s), WorkbookMetadata(definedNames = Vector(name))), p.toString)
    var row = -1
    rewrite(p, 1) { (r, o) =>
      if r.kind == 0 then row = ok(r.int(0))
      if r.kind == 9 && ok(r.int(0)) == 1 then
        val pointer = Biff12Out.encode(w => { w.int(5); w.byte(1); w.int(2); w.int(4); w.int(1) })
        o.record(9, r.payloadBytes.take(18) ++ pointer)
        if row == 2 then
          o.record(
            427,
            Biff12Out.encode(w => {
              w.int(2); w.int(3); w.int(1); w.int(1);
              w.bytes(ok(XlsbFormula.encode("A3+$A$1", a(2, 3), shared = true)))
            })
          )
      else o.record(r.kind, r.payloadBytes)
    }

  test(
    "checked row insertion preserves an intact native shared group, cross-sheet links and defined names"
  ) {
    temp { (src, out) =>
      initial(src)
      val wb = Excel.read(src.toString)
      val next =
        ok(StructuralEditor.insertRowsChecked(wb, data, 0, 1, StructuralCachePolicy.CarryForward))
      assert(next.sourceContext.flatMap(_.xlsb).exists(_.axisSteps.size == 1))
      Excel.write(next, out.toString)
      val reopened = Excel.read(out.toString)
      assertEquals(count(out, 1, 427), 1)
      assertEquals(dataRef(reopened, 0, 2, 4), form("A4+$A$2", 4))
      assertEquals(dataRef(reopened, 0, 2, 5), form("A5+$A$2", 5))
      assertEquals(dataRef(reopened, 1, 1, 1), form("Data!$A4", 3))
      assertEquals(reopened.metadata.definedNames.map(_.formula), Vector("Data!$A$4"))
    }
  }

  test(
    "inserting inside a shared group expands just that group and leaves the inserted row blank"
  ) {
    temp { (src, out) =>
      initial(src)
      val wb = Excel.read(src.toString)
      val next =
        ok(StructuralEditor.insertRowsChecked(wb, data, 3, 1, StructuralCachePolicy.CarryForward))
      Excel.write(next, out.toString)
      val x = Excel.read(out.toString)
      assertEquals(count(out, 1, 427), 0)
      assertEquals(dataRef(x, 0, 2, 3), form("A3+$A$1", 4))
      assertEquals(dataRef(x, 0, 2, 4), CellValue.Empty)
      assertEquals(dataRef(x, 0, 2, 5), form("A5+$A$1", 5))
    }
  }

  test(
    "sequential row and column insertion carries an array and a what-if table with their cached interiors"
  ) {
    temp { (src, out) =>
      val arr = CellRange(a(2, 3), a(3, 3))
      val dt: FormulaKind.DataTable =
        FormulaKind.DataTable(CellRange(a(2, 6), a(3, 6)), false, true, Some(a(5, 2)), None)
      val initial = sheet(
        data,
        cell(
          2,
          3,
          CellValue.Formula("1+2", Some(CellValue.Number(3)), FormulaKind.ArrayFormula(arr))
        ),
        cell(3, 3, CellValue.Number(9)),
        cell(
          2,
          6,
          CellValue.Formula(FormulaKind.displayExpression(dt), Some(CellValue.Number(12)), dt)
        ),
        cell(3, 6, CellValue.Number(11))
      )
      Excel.write(Workbook(initial), src.toString)
      val first = ok(
        StructuralEditor.insertRowsChecked(
          Excel.read(src.toString),
          data,
          0,
          1,
          StructuralCachePolicy.CarryForward
        )
      )
      val next = ok(
        StructuralEditor.insertColumnsChecked(first, data, 0, 2, StructuralCachePolicy.CarryForward)
      )
      Excel.write(next, out.toString)
      val x = Excel.read(out.toString)
      assertEquals(count(out, 1, 426), 1); assertEquals(count(out, 1, 428), 1)
      val extent = CellRange(a(4, 4), a(5, 4))
      assertEquals(
        dataRef(x, 0, 4, 4),
        CellValue.Formula("1+2", Some(CellValue.Number(3)), FormulaKind.ArrayFormula(extent))
      )
      val table = dt.copy(ref = CellRange(a(4, 7), a(5, 7)), r1 = Some(a(7, 3)))
      assertEquals(
        dataRef(x, 0, 4, 7),
        CellValue.Formula(FormulaKind.displayExpression(table), Some(CellValue.Number(12)), table)
      )
      assertEquals(dataRef(x, 0, 5, 7), CellValue.Number(11))
    }
  }

  test(
    "opaque but traversable 3-D formula token survives a grid edit with its reference translated"
  ) {
    temp { (src, out) =>
      val wb = Workbook(
        sheet(data, cell(1, 3, CellValue.Number(3))),
        sheet(summary, cell(1, 1, form("ABS(Data!A3)", 3)))
      )
      Excel.write(wb, src.toString)
      rewrite(src, 2) { (r, o) =>
        if r.kind != 9 then o.record(r.kind, r.payloadBytes)
        else
          val b = r.payloadBytes;
          val n = ByteBuffer.wrap(b).order(ByteOrder.LITTLE_ENDIAN).getInt(18)
          b(18 + 4 + n - 2) = 0xee.toByte; b(18 + 4 + n - 1) = 0x7e; o.record(9, b)
      }
      val s = Excel.read(src.toString)
      val changed =
        ok(StructuralEditor.insertRowsChecked(s, data, 1, 2, StructuralCachePolicy.CarryForward))
      Excel.write(changed, out.toString)
      dataRef(Excel.read(out.toString), 1, 1, 1) match
        case CellValue.Formula(_, _, FormulaKind.OpaqueBinary(_, raw, _)) =>
          assertEquals(ByteBuffer.wrap(raw.toArray).order(ByteOrder.LITTLE_ENDIAN).getInt(7), 4)
          assertEquals(raw(raw.size - 6), 0xee.toByte)
        case other => fail(other.toString)
    }
  }

  test(
    "deleting a shared master expands the surviving members, with a deleted cross-sheet target staying an Excel error"
  ) {
    temp { (src, out) =>
      initial(src)
      val wb = Excel.read(src.toString)
      val next =
        ok(StructuralEditor.deleteRowsChecked(wb, data, 2, 1, StructuralCachePolicy.CarryForward))
      Excel.write(next, out.toString)
      val result = Excel.read(out.toString)
      assertEquals(count(out, 1, 427), 0)
      assertEquals(dataRef(result, 0, 2, 3), form("A3+$A$1", 5))
      assert(result.metadata.definedNames.forall(_.formula.contains("#REF!")))
      dataRef(result, 1, 1, 1) match
        case f: CellValue.Formula => assert(f.expression.contains("#REF!"))
        case other => fail(other.toString)
    }
  }

  List("Data!$1:$2", "Data!$1:$2,Data!$A:$B").foreach { formula =>
    test(s"GH-685: a lifted title $formula before a deleted reference preserves its qualifier") {
      temp { (src, out) =>
        val title = DefinedName(DefinedName.PrintTitles, formula, Some(0))
        val value = DefinedName("FirstValue", "Data!$A$3")
        val initial = Workbook(
          Vector(sheet(data, cell(1, 3, CellValue.Number(9)))),
          WorkbookMetadata(definedNames = Vector(title, value))
        )
        Excel.write(initial, src.toString)
        val wb = Excel.read(src.toString)
        assertEquals(wb.sheets(0).pageSetup.flatMap(_.repeatRows), Some((1, 2)))
        assertEquals(wb.metadata.definedNames, Vector(value))
        val next =
          ok(StructuralEditor.deleteRowsChecked(wb, data, 2, 1, StructuralCachePolicy.CarryForward))
        Excel.write(next, out.toString)
        val result = Excel.read(out.toString)
        assertEquals(result.sheets(0).pageSetup.flatMap(_.repeatRows), Some((1, 2)))
        assertEquals(
          result.sheets(0).pageSetup.flatMap(_.repeatColumns),
          wb.sheets(0).pageSetup.flatMap(_.repeatColumns)
        )
        assertEquals(result.metadata.definedNames, Vector(value.copy(formula = "Data!#REF!")))
      }
    }
  }

  test("GH-685: deleting a reference keeps other qualified errors in the same XLSB name") {
    temp { (src, out) =>
      val names = Vector(
        DefinedName("NewFirst", "Data!$A$3,Summary!#REF!"),
        DefinedName("OldFirst", "Summary!#REF!,Data!$A$3"),
        DefinedName("AsArguments", "SUM(Data!$A$3,Summary!#REF!)")
      )
      val initial = Workbook(
        Vector(sheet(data, cell(1, 3, CellValue.Number(9))), sheet(summary)),
        WorkbookMetadata(definedNames = names)
      )
      Excel.write(initial, src.toString)
      val next = ok(
        StructuralEditor.deleteRowsChecked(
          Excel.read(src.toString),
          data,
          2,
          1,
          StructuralCachePolicy.CarryForward
        )
      )
      Excel.write(next, out.toString)
      assertEquals(
        Excel.read(out.toString).metadata.definedNames,
        names.map(n => n.copy(formula = n.formula.replace("Data!$A$3", "Data!#REF!")))
      )
    }
  }

  test("GH-685: a caller can replace the sheet of a dead reference after a deletion") {
    temp { (src, out) =>
      val value = DefinedName("FirstValue", "Data!$A$3")
      val rate = DefinedName("Rate", "0.5")
      val initial = Workbook(
        Vector(sheet(data, cell(1, 3, CellValue.Number(9))), sheet(summary)),
        WorkbookMetadata(definedNames = Vector(value, rate))
      )
      Excel.write(initial, src.toString)
      val next = ok(
        StructuralEditor.deleteRowsChecked(
          Excel.read(src.toString),
          data,
          2,
          1,
          StructuralCachePolicy.CarryForward
        )
      )
      Excel.write(next.withDefinedName("FirstValue", "Summary!#REF!"), out.toString)
      assertEquals(
        Excel.read(out.toString).metadata.definedNames,
        Vector(value.copy(formula = "Summary!#REF!"), rate)
      )
    }
  }

  test("explicit edits on either side of a coordinated grid operation survive rebasing") {
    temp { (src, out) =>
      initial(src)
      val b = Excel.read(src.toString)
      val before = b.put(b.sheets(0).put(a(2, 3), CellValue.Text("replace one member")))
      val moved = ok(
        StructuralEditor.insertColumnsChecked(
          before,
          data,
          0,
          1,
          StructuralCachePolicy.CarryForward
        )
      )
      val after = moved.put(moved.sheets(0).put(a(8, 8), CellValue.Number(123)))
      Excel.write(after, out.toString)
      val finalBook = Excel.read(out.toString)
      assertEquals(dataRef(finalBook, 0, 3, 3), CellValue.Text("replace one member"))
      assertEquals(dataRef(finalBook, 0, 3, 4), form("B4+$B$1", 5))
      assertEquals(dataRef(finalBook, 0, 8, 8), CellValue.Number(123))
    }
  }

  test(
    "standalone sheet operations preserve native local formulas through overwrites and append puts"
  ) {
    temp { (src, out) =>
      val original = sheet(data, cell(1, 2, CellValue.Number(4)), cell(2, 2, form("A2", 4)))
      Excel.write(Workbook(Vector(original)), src.toString)
      val w = Excel.read(src.toString)
      val moved = w
        .sheets(0)
        .insertRows(1, 2)
        .put(a(1, 4), CellValue.Number(14))
        .put("A7" -> "appended", "C7" -> false)
      val target = w.put(moved)
      Excel.write(target, out.toString)
      val result = Excel.read(out.toString)
      assertEquals(dataRef(result, 0, 2, 4), form("A4", 4))
      assertEquals(dataRef(result, 0, 1, 4), CellValue.Number(14))
      assertEquals(dataRef(result, 0, 1, 7), CellValue.Text("appended"))
      assertEquals(w.sheets(0).cells, original.cells)
      assertEquals(w.sheets(0).cells.hashCode, original.cells.hashCode)
      val restored = target.put(w.sheets(0))
      Excel.write(restored, out.toString)
      assert(java.util.Arrays.equals(Files.readAllBytes(src), Files.readAllBytes(out)))
    }
  }

  test(
    "standalone shift of an empty source sheet diagnoses dependent external sheet formulas atomically"
  ) {
    temp { (src, out) =>
      Excel.write(
        Workbook(Vector(sheet(data), sheet(summary, cell(1, 1, form("Data!A4", 0))))),
        src.toString
      )
      val w = Excel.read(src.toString)
      val change = w.put(w.sheets(0).insertRows(0, 1))
      val error = Excel.writeXlsb(change, out.toString).swap.toOption.map(_.message).getOrElse("")
      assert(error.contains("Summary") && error.contains("StructuralEditor"), error)
      assert(!Files.exists(out))
      // An unrelated insert changes no exterior reference.
      Excel.write(w.put(w.sheets(0).insertRows(20, 1)), out.toString)
      assertEquals(dataRef(Excel.read(out.toString), 1, 1, 1), form("Data!A4", 0))
    }
  }

  test(
    "checked and independent source sheet shifts retain chronological order around a regular write"
  ) {
    temp { (src, out) =>
      Excel.write(
        Workbook(Vector(sheet(data, cell(1, 2, CellValue.Number(9)), cell(2, 2, form("A2", 9))))),
        src.toString
      )
      val w = Excel.read(src.toString)
      val first = w.put(w.sheets(0).insertRows(0, 1))
      val checked = ok(
        StructuralEditor.deleteRowsChecked(first, data, 0, 1, StructuralCachePolicy.CarryForward)
      )
      val last =
        checked.put(checked.sheets(0).insertColumns(0, 1).put(a(3, 6), CellValue.Bool(true)))
      Excel.write(last, out.toString)
      val r = Excel.read(out.toString)
      assertEquals(dataRef(r, 0, 2, 2), CellValue.Number(9))
      val expr = dataRef(r, 0, 3, 2)
      assertEquals(expr, form("B2", 9))
    }
  }

  test(
    "pandas chartsheet formulas follow a checked row insertion in memory and in the native scalar and shared tokens"
  ) {
    temp { (src, out) =>
      Using.resource(
        Option(getClass.getResourceAsStream("/fixtures/pandas-chartsheet.xlsb"))
          .getOrElse(fail("missing pandas fixture"))
      )(in => Files.copy(in, src))
      val original = Excel.read(src.toString)
      val s = original.sheets.find(_.name.value == "Sheet1").getOrElse(fail("missing source grid"))
      val next = ok(
        StructuralEditor.insertRowsChecked(
          original,
          s.name,
          0,
          1,
          StructuralCachePolicy.CarryForward
        )
      )
      val formulaRows = s.cells.iterator.collect {
        case Cell(at, f: CellValue.Formula, _, _) if f.expression.startsWith("SIN(") =>
          at.row.index1
      }.toVector
      assertEquals(formulaRows.size, 101)
      def checkExpressions(w: Workbook): Unit =
        val ws = w.sheets.find(_.name == s.name).getOrElse(fail("missing edited worksheet"))
        formulaRows.foreach { old =>
          val r = old + 1
          ws.cells.valueAt(a(2, r)) match
            case f: CellValue.Formula => assertEquals(f.expression, s"SIN(A$r)*EXP(-A$r/2)")
            case v => fail(s"missing moved formula in B$r: $v")
        }
      checkExpressions(next)
      Excel.write(next, out.toString)
      checkExpressions(Excel.read(out.toString))
      val expected = java.util.HexFormat
        .of()
        .parseHex("1a000000440200000000c0410f00440200000000c0131e0200064115000500000000")
        .toVector
      def wire(p: Path): (Vector[Byte], Vector[(Int, Int, Vector[Byte])]) =
        Using.resource(new ZipFile(p.toFile)) { z =>
          val bytes = Using.resource(z.getInputStream(z.getEntry("xl/worksheets/sheet1.bin")))(
            _.readAllBytes()
          )
          var row = -1; var scalar = Vector.empty[Byte];
          val groups = Vector.newBuilder[(Int, Int, Vector[Byte])]
          ok(Biff12.foldFrames("sheet", bytes, ()) { (_, r) =>
            if r.kind == 0 then row = ok(r.int(0))
            if 8 <= r.kind && r.kind <= 11 && ok(r.int(0)) == 1 && row == 2 then
              scalar = r.payloadBytes.takeRight(expected.size).toVector
            if r.kind == 427 then
              groups += ((ok(r.int(0)), ok(r.int(4)), r.payloadBytes.drop(16).toVector))
            Right(())
          })
          (scalar, groups.result())
        }
      val (scalar, newGroups) = wire(out)
      assertEquals(scalar, expected)
      val oldGroups = wire(src)._2
      assertEquals(oldGroups.size, 2)
      assertEquals(
        newGroups,
        oldGroups.map((first, last, definition) => (first + 1, last + 1, definition))
      )
    }
  }

  test(
    "checked grid fallback uses actual authored text and respects a later explicit restore of an old formula"
  ) {
    temp { (src, out) =>
      val base = Workbook(
        Vector(
          sheet(
            data,
            cell(1, 2, CellValue.Number(2)),
            cell(2, 2, form("SIN(A2)", 1)),
            cell(3, 2, form("SIN(A2)+1", 2))
          ),
          sheet(summary, cell(1, 1, form("SIN(Data!$A$2)", 1)))
        )
      )
      Excel.write(base, src.toString)
      val read = Excel.read(src.toString)
      val prior = read.put(read.sheets(0).put(a(2, 2), form("SIN(A7)", 4)))
      val moved = ok(
        StructuralEditor.insertRowsChecked(prior, data, 0, 1, StructuralCachePolicy.CarryForward)
      )
      def expr(w: Workbook, s: Int, c: Int, r: Int) = dataRef(w, s, c, r) match
        case f: CellValue.Formula => f.expression
        case v => fail(s"missing formula, got $v")
      assertEquals(expr(moved, 0, 2, 3), "SIN(A8)")
      assertEquals(expr(moved, 0, 3, 3), "SIN(A3)+1")
      assertEquals(expr(moved, 1, 1, 1), "SIN(Data!$A$3)")
      val finalEdit = moved.put(moved.sheets(0).put(a(3, 3), form("SIN(A2)+1", 2)))
      Excel.write(finalEdit, out.toString)
      val reopened = Excel.read(out.toString)
      assertEquals(expr(reopened, 0, 2, 3), "SIN(A8)")
      assertEquals(expr(reopened, 0, 3, 3), "SIN(A2)+1")
      assertEquals(expr(reopened, 1, 1, 1), "SIN(Data!$A$3)")
    }
  }

  test(
    "checked native edits move error-check exclusions with their cells and drop an empty exclusion"
  ) {
    import com.tjclp.xl.ooxml.xlsb.XlsbSheetSettings
    temp { (src, dst) =>
      Excel.write(
        Workbook(Vector(sheet(data, cell(1, 1, CellValue.Number(8))), Sheet(summary))),
        src.toString
      )
      val rule = XlsbSheetSettings.Rule(Vector(CellRange(a(1, 2), a(2, 3))), 4)
      val original = XlsbSheetSettings.Values(ignored = Vector(rule))
      Using.resource(FileSystems.newFileSystem(src)) { fs =>
        val path = fs.getPath("/xl/worksheets/sheet1.bin")
        Files.write(
          path,
          ok(XlsbSheetSettings.toBinary(path.toString, Files.readAllBytes(path), original))
        )
      }
      def settings(path: Path) = Using.resource(new ZipFile(path.toFile)) { z =>
        val part = "xl/worksheets/sheet1.bin"
        Using.resource(z.getInputStream(z.getEntry(part)))(in =>
          ok(XlsbSheetSettings.fromBinary(part, in.readAllBytes()))
        )
      }
      val moved = ok(StructuralEditor.insertRowsChecked(Excel.read(src.toString), data, 1, 2))
      ok(Excel.writeXlsb(moved, dst.toString))
      assertEquals(
        settings(dst).ignored,
        Vector(rule.copy(ranges = Vector(CellRange(a(1, 4), a(2, 5)))))
      )
      val cleared = ok(StructuralEditor.deleteRowsChecked(Excel.read(dst.toString), data, 3, 2))
      ok(Excel.writeXlsb(cleared, src.toString))
      assertEquals(settings(src).ignored, Vector.empty)
    }
  }

  test("checked source edits keep the extent, tooltip and display of each native range hyperlink") {
    import com.tjclp.xl.cells.Hyperlink
    import com.tjclp.xl.sheets.{RangeHyperlink, RangeHyperlinks}
    val tab = SheetName.unsafe("Linked")
    val dest = Hyperlink("https://example.test/reports")
    val ranges = Vector(
      RangeHyperlink(CellRange(a(2, 7), a(2, 8)), dest, Some("First"), Some("First report")),
      RangeHyperlink(CellRange(a(3, 7), a(3, 8)), dest, Some("Second"), Some("Second report"))
    )
    val sheet = Sheet(tab)
      .copy(rangeHyperlinks = RangeHyperlinks.from(ranges))
      .setHyperlink(CellRange(a(2, 6), a(2, 6)), dest)
    temp { (base, _) =>
      for ext <- Vector("xlsb", "xlsx") do
        val source = base.resolveSibling(s"hyperlinks-source.$ext")
        val edited = base.resolveSibling(s"hyperlinks-edited.$ext")
        Excel.write(Workbook(Vector(sheet)), source.toString)
        val original = Excel.read(source.toString)
        assertEquals(original.sheets(0).rangeHyperlinks.toVector, ranges)
        val moved = ok(StructuralEditor.insertRowsChecked(original, tab, 0, 3))
        Excel.write(moved, edited.toString)
        val back = Excel.read(edited.toString).sheets(0)
        assertEquals(
          back.rangeHyperlinks.toVector,
          ranges.zipWithIndex.map((v, i) => v.copy(range = CellRange(a(2 + i, 10), a(2 + i, 11))))
        )
        assertEquals(back.hyperlinkAt(a(2, 9)), Some(dest))
        assertEquals(back.hyperlinkAt(a(2, 8)), None)
        if ext == "xlsb" then
          def native(p: Path, delta: Int) = Using.resource(new ZipFile(p.toFile)) { z =>
            val raw = Using.resource(z.getInputStream(z.getEntry("xl/worksheets/sheet1.bin")))(
              _.readAllBytes()
            )
            ok(Biff12.foldFrames("sheet", raw, Vector.empty[(Int, Int, Int, Vector[Byte])]) {
              (acc, r) =>
                if r.kind != 494 then Right(acc)
                else
                  for a <- r.int(0); b <- r.int(4); col <- r.int(8)
                  yield acc :+ ((a + delta, b + delta, col, r.payloadBytes.drop(16).toVector))
            }).sortBy(t => (t._1, t._3))
          }
          assertEquals(native(edited, 0), native(source, 3))
    }
  }
