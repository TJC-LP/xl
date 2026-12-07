package com.tjclp.xl.ooxml.xlsb

import java.util.Arrays
import munit.FunSuite
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.ProtectionXml
import com.tjclp.xl.protection.*

class XlsbProtectionEditsSpec extends FunSuite:
  private def ok[A](x: XLResult[A]): A = x.fold(e => fail(e.message), identity)
  private def records(bytes: Array[Byte]) = ok(
    Biff12.foldFrames("test", bytes, Vector.empty[Biff12.Record])((a, r) => Right(a :+ r))
  )
  private val legacy = ProtectionPassword(Some(ok(LegacyProtectionHash.fromHex("A45F"))))
  test(
    "changing one book lock retains dormant ISO verifier slots, reserved bits and unknown frames"
  ) {
    val before = WorkbookProtection(workbook = legacy)
    val bytes = Biff12Out.encode { out =>
      out.record(131)
      out.record(
        677,
        Biff12Out.encode { p =>
          p.int(9); p.int(33); p.short(0x8000)
          (0 until 2).foreach(_ => { p.int(0); p.int(0); p.int(-1) })
        }
      )
      out.record(534, Biff12Out.encode { p => p.short(0xa45f); p.short(0); p.short(0x4000) })
      out.record(135); out.record(136); out.record(37); out.record(2222, Array[Byte](5, 4, 3));
      out.record(38); out.record(132)
    }
    val raw = ok(XlsbProtection.fromPart("book", bytes, XlsbProtection.Owner.Book))
      .getOrElse(fail("missing book protection"))
    assertEquals(ok(ProtectionXml.book(raw)), before)
    val next = before.copy(lockWindows = true)
    val changed = ok(XlsbProtectionEdits.book("book", bytes, Some(before), Some(next)))
    val a = records(bytes); val b = records(changed)
    assertEquals(a.map(_.kind), b.map(_.kind))
    val differences = changed.indices.filter(i => changed(i) != bytes(i)).toVector
    assertEquals(differences, Vector(a(1).payloadOffset + 8, a(2).payloadOffset + 4))
    assertEquals(
      ok(XlsbProtectionEdits.book("book", changed, Some(next), Some(next))).toVector,
      changed.toVector
    )
    val rm = ok(XlsbProtectionEdits.book("book", changed, Some(next), None))
    assert(!records(rm).exists(r => r.kind == 534 || r.kind == 677))
  }

  test(
    "conversion replaces a typed protection group once and coexisting verifiers remain independent"
  ) {
    val strong =
      ok(ProtectionHash.fromStored("SHA-512", Vector.fill(64)(8.toByte), Vector[Byte](4, 7), 5))
    val before = WorkbookProtection(
      lockStructure = true,
      workbook = ProtectionPassword(iso = Some(strong)),
      revisions = ProtectionPassword(iso = Some(strong))
    )
    val e = ProtectionXml.bookElement(None, Some(before)).getOrElse(fail("no element"))
    val raw = ok(XlsbProtection.binary(e, XlsbProtection.Owner.Book))
    val book = Biff12Out.encode(p => {
      p.record(131); p.bytes(raw); p.record(135); p.record(136); p.record(132)
    })
    val install = ok(XlsbProtectionEdits.setElement("book", book, XlsbProtection.Owner.Book, e))
    assertEquals(records(install).count(_.kind == 677), 1);
    assertEquals(records(install).count(_.kind == 534), 1)
    val after = before.copy(workbook = ProtectionPassword())
    val modified = ok(XlsbProtectionEdits.book("book", install, Some(before), Some(after)))
    assertEquals(
      ok(
        ProtectionXml.book(
          ok(XlsbProtection.fromPart("book", modified, XlsbProtection.Owner.Book))
            .getOrElse(fail("missing protection"))
        )
      ),
      after
    )
  }

  test("editing a disabled sheet keeps each dormant permission byte unchanged") {
    val source = Biff12Out.encode { out =>
      out.record(129); out.record(145); out.record(146)
      out.record(
        535,
        Biff12Out.encode { p =>
          p.short(0); (0 until 16).foreach(i => p.int(if i % 3 == 2 then 1 else 0))
        }
      );
      out.record(130)
    }
    val original = ok(
      ProtectionXml.sheet(
        ok(XlsbProtection.fromPart("sheet", source, XlsbProtection.Owner.Sheet))
          .getOrElse(fail("missing protection"))
      )
    )
    assert(!original.enabled)
    val changed = ok(
      XlsbProtectionEdits.sheet(
        "sheet",
        source,
        Some(original),
        Some(original.copy(password = legacy))
      )
    )
    val prior = records(source).find(_.kind == 535).getOrElse(fail("missing source record"))
    val next = records(changed).find(_.kind == 535).getOrElse(fail("missing updated record"))
    assertEquals(next.payloadBytes.drop(2).toVector, prior.payloadBytes.drop(2).toVector)
  }

  test("a changed worksheet suffix retains opaque records in the source binary index") {
    val grid = Biff12Out.encode(p => { p.record(129); p.record(145); p.record(146); p.record(130) })
    val sheet = new XlsbRecordEdits.Worksheet(grid, 0, Vector.empty, grid.length, false)
    val index = Biff12Out.encode(p => {
      p.record(42, Array.fill[Byte](24)(0)); p.record(277); p.record(777, Array[Byte](1, 2, 3))
    })
    val suffix = Biff12Out.encode(p => {
      p.record(129); p.record(145); p.record(146); p.record(535, Array.fill[Byte](66)(0));
      p.record(130)
    })
    assertEquals(
      ok(sheet.indexAfterFeatures("sheet", "index", index, suffix)).toVector,
      index.toVector
    )
    val prefix = Biff12Out.encode(p => {
      p.record(129); p.record(147, Array[Byte](0)); p.record(145); p.record(146); p.record(130)
    })
    assertEquals(
      ok(sheet.indexAfterFeatures("sheet", "index", index, prefix)).toVector,
      ok(XlsbCellTable.index("sheet", prefix)).toVector
    )
  }
