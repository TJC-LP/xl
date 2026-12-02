package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.error.XLResult

class XlsbAxisGeometrySpec extends FunSuite:
  private def ok[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)
  private def rect(first: Int, last: Int, c: Int = 0) =
    CellRange(ARef.from0(c, first), ARef.from0(c, last))
  private def sheet(metadata: Biff12Out => Unit) = Biff12Out.encode { o =>
    o.record(129); o.record(145); o.record(146); metadata(o); o.record(130)
  }
  private def shift(src: Array[Byte], axis: XlsbFormulaGridEdit.Axis, start: Int, delta: Int) =
    ok(XlsbAxisGeometry("sheet", src, XlsbFormulaGridEdit.Edit("S", axis, start, delta)))
  private def records(bytes: Array[Byte]) =
    ok(Biff12.foldFrames("sheet", bytes, Vector.empty[Biff12.Record])((s, r) => Right(s :+ r)))

  test(
    "range protection contracts multiple regions without modifying verifier, security descriptor or ISO hash"
  ) {
    val tail = Array[Byte](2, 0, 0, 0, 65, 0, 66, 0, 0, 0, 0, 0)
    val native = sheet { o =>
      Vector(680, 536).foreach { k =>
        o.record(
          k,
          Biff12Out.encode { p =>
            if k == 680 then p.int(100000) else p.short(0)
            XlsbRuleFields.sqref(p, Vector(rect(1, 4), rect(2, 2, 2))); p.bytes(tail)
          }
        )
      }
    }
    val updated = records(shift(native, XlsbFormulaGridEdit.Axis.Rows, 2, -1))
    updated.filter(r => r.kind == 680 || r.kind == 536).foreach { r =>
      val offset = if r.kind == 680 then 4 else 2
      val (ranges, at) = ok(XlsbRuleFields.sqref(r, offset))
      assertEquals(ranges, Vector(rect(1, 3)))
      assertEquals(r.payloadBytes.drop(at).toVector, tail.toVector)
    }
    val gone = records(shift(native, XlsbFormulaGridEdit.Axis.Rows, 0, -5))
    assert(!gone.exists(r => r.kind == 680 || r.kind == 536))
  }

  test(
    "extended 8192-region protection downgrades both verifiers in the original sheet-order slot"
  ) {
    val ranges = Vector.tabulate(8192)(r => rect(r, r))
    val tail = Array[Byte](1, 0, 0, 0, 84, 0, 0, 0, 0, 0)
    val native = sheet { o =>
      o.record(535, Array.fill[Byte](66)(0)); o.record(476, Array[Byte](42))
      o.record(35, Array.fill[Byte](4)(0))
      Vector(1104, 1103).foreach { k =>
        o.record(
          k,
          Biff12Out.encode { p =>
            p.int(2); p.int(1); p.int(2); XlsbRuleFields.sqref(p, ranges)
            if k == 1104 then p.int(800) else p.short(0)
            p.bytes(tail)
          }
        )
      }
      o.record(36)
    }
    val result = records(shift(native, XlsbFormulaGridEdit.Axis.Rows, 1000, -2))
    assertEquals(result.map(_.kind), Vector(129, 145, 146, 535, 680, 536, 476, 130))
    result.filter(r => r.kind == 680 || r.kind == 536).foreach { r =>
      val offset = if r.kind == 680 then 4 else 2
      val (regions, end) = ok(XlsbRuleFields.sqref(r, offset))
      assertEquals(regions.size, 8190)
      assertEquals(regions.last, rect(8189, 8189))
      assertEquals(r.payloadBytes.drop(end).toVector, tail.toVector)
    }
  }

  test(
    "physical page-break axes and sorted keys translate independently; empty collections disappear"
  ) {
    def fields(p: Biff12Out, xs: Int*) = xs.foreach(p.int)
    val native = sheet { o =>
      o.record(
        530,
        Biff12Out.encode(p => {
          p.short(0); XlsbWriter.writeRange(p, CellRange(ARef.from0(0, 3), ARef.from0(2, 5)))
        })
      )
      (0 to 1).foreach { c =>
        o.record(
          532,
          Biff12Out.encode(p => {
            p.short(0); XlsbWriter.writeRange(p, rect(3, 5, c)); p.int(123); p.int(0)
          })
        )
        o.record(533)
      }
      o.record(531); o.record(392, Biff12Out.encode(p => fields(p, 2, 2)))
      Vector(3, 4).foreach(r => o.record(396, Biff12Out.encode(p => fields(p, r, 1, 4, 1, 0))))
      o.record(393)
    }
    val cols = records(shift(native, XlsbFormulaGridEdit.Axis.Columns, 0, -1))
    assertEquals(
      cols.filter(_.kind == 532).map(r => ok(XlsbSheetObjects.range(r, 2))),
      Vector(rect(3, 5))
    )
    assert(cols.filter(_.kind == 396).forall(r => ok(r.int(4)) == 0 && ok(r.int(8)) == 3))
    val shifted = shift(native, XlsbFormulaGridEdit.Axis.Rows, 3, -1)
    val out = records(shifted)
    assertEquals(out.filter(_.kind == 396).map(r => ok(r.int(0))), Vector(3))
    val header = out.find(_.kind == 392).getOrElse(fail("missing horizontal breaks"))
    assertEquals((ok(header.int(0)), ok(header.int(4))), (1, 1))
    assertEquals(
      records(shift(shifted, XlsbFormulaGridEdit.Axis.Rows, 3, -2)).map(_.kind),
      Vector(129, 145, 146, 130)
    )
  }

  test("an existing extended vertical page break follows the source edit and retains its flags") {
    // Excel 2013 conversion of Apache POI 15556.xls, worksheet 2, direct BrtBrk body.
    val body = java.util.HexFormat.of().parseHex("ffff000000000000480000000100000000000000")
    val source = sheet { o =>
      o.record(394, Biff12Out.encode(p => { p.int(1); p.int(1) }))
      o.record(396, body); o.record(395)
    }
    def br(bytes: Array[Byte]) =
      records(bytes).find(_.kind == 396).getOrElse(fail("missing original break"))
    val inserted = shift(source, XlsbFormulaGridEdit.Axis.Columns, 44, 1)
    assertEquals(ok(br(inserted).int(0)), 65536)
    val deleted = shift(source, XlsbFormulaGridEdit.Axis.Columns, 44, -1)
    assertEquals(ok(br(deleted).int(0)), 65534)
    assertEquals(br(deleted).payloadBytes.drop(4).toVector, body.drop(4).toVector)
    val rows = br(shift(source, XlsbFormulaGridEdit.Axis.Rows, 0, 2))
    assertEquals((ok(rows.int(0)), ok(rows.int(4)), ok(rows.int(8))), (65535, 2, 74))
    assertEquals(
      br(shift(inserted, XlsbFormulaGridEdit.Axis.Columns, 44, -1)).payloadBytes.toVector,
      body.toVector
    )
  }
