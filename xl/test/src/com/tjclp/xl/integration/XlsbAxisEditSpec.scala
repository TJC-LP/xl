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
