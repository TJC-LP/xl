package com.tjclp.xl.ooxml.xlsb
import munit.FunSuite
import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.error.XLResult

class XlsbAxisWorksheetSpec extends FunSuite:
  private def ok[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)
  test("deleting a source row drops its preceding descent envelope and keeps the successor's") {
    val bytes = Biff12Out.encode { out =>
      out.record(129); out.record(145)
      Vector(9, 18, 7).zipWithIndex.foreach { (descent, row) =>
        out.record(37, Array[Byte](1, 0, 2, 14, 0, -128));
        out.record(1024, Biff12Out.encode(_.short(descent))); out.record(38)
        out.record(
          0,
          Biff12Out.encode { p =>
            p.int(row); p.int(0); p.short(300); p.short(0); p.byte(0); p.int(1); p.int(0); p.int(0)
          }
        )
        out.record(5, Biff12Out.encode { p => p.int(0); p.int(0); p.double(row + 1) })
      }
      out.record(146); out.record(130)
    }
    val res = ok(
      XlsbAxisWorksheet(
        "sheet",
        bytes,
        SheetName.unsafe("S"),
        XlsbFormulaGridEdit.Edit("S", XlsbFormulaGridEdit.Axis.Rows, 1, -1),
        XlsbFormula.Context()
      )
    )
    val events = ok(Biff12.foldFrames("sheet", res.bytes, Vector.empty[(Int, Int)]) { (s, r) =>
      r.kind match
        case 0 => r.int(0).map(i => s :+ (0 -> i))
        case 1024 => r.byte(0).map(i => s :+ (1024 -> i))
        case _ => Right(s)
    })
    assertEquals(events, Vector(1024 -> 9, 0 -> 0, 1024 -> 7, 0 -> 1))
  }
