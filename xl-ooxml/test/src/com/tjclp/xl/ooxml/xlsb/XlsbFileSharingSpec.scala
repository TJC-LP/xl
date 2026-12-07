package com.tjclp.xl.ooxml.xlsb

import com.tjclp.xl.error.XLResult
import com.tjclp.xl.protection.*
import munit.FunSuite

class XlsbFileSharingSpec extends FunSuite:
  private def ok[A](x: XLResult[A]): A = x.fold(e => fail(e.message), identity)
  private def records(bytes: Array[Byte]) = ok(
    Biff12.foldFrames("book", bytes, Vector.empty[Biff12.Record])((rs, r) => Right(rs :+ r))
  )
  test(
    "recommendation edits preserve source workbook records, nullable username and raw verifier data"
  ) {
    val strong = ok(ProtectionHash.fromStored("Any", Vector[Byte](4, 1, 2), Vector[Byte](3, 0), 13))
    val original = FileSharing(reservation = ProtectionPassword(iso = Some(strong)))
    val pair = records(ok(XlsbFileSharing.records(original)))
    assertEquals(pair.map(_.kind), Vector(676, 548))
    assert(pair.forall(r => !ok(XlsbFileSharing.hasTrailingData(r))))
    assertEquals(ok(pair(1).int(0)), 0)
    val source = Biff12Out.encode { p =>
      p.record(131); p.record(128, Array[Byte](9))
      pair.foreach(r => p.record(r.kind, r.payloadBytes ++ Array[Byte](5, 3, 1)))
      p.record(153, Array[Byte](1, 0, 0, 0)); p.record(132)
    }
    val result = ok(
      XlsbFileSharing.overlay(
        "book",
        source,
        Some(original),
        Some(original.copy(readOnlyRecommended = true))
      )
    )
    val changed = result.indices.filter(i => result(i) != source(i)).toVector
    val prior = records(source)
    assert(prior.slice(2, 4).forall(r => ok(XlsbFileSharing.hasTrailingData(r))))
    assertEquals(changed, Vector(prior(2).payloadOffset + 4, prior(3).payloadOffset))
    val blank = Biff12Out.encode(p => {
      p.record(131); p.record(128, Array[Byte](9)); p.record(153, Array[Byte](1)); p.record(132)
    })
    assertEquals(
      records(ok(XlsbFileSharing.overlay("book", blank, None, Some(original)))).map(_.kind),
      Vector(131, 128, 676, 548, 153, 132)
    )
    assert(XlsbFileSharing.records(original.copy(userName = Some("u" * 55))).isLeft)
    assert(
      XlsbFileSharing
        .records(
          original.copy(reservation =
            original.reservation.copy(legacy = Some(ok(LegacyProtectionHash.fromHex("4000"))))
          )
        )
        .isLeft
    )
  }

  test("truncated native ownership and oversized verifier fields return a parsing error") {
    val malformed = Biff12Out.encode { out =>
      out.record(548, Biff12Out.encode { p => p.short(1); p.short(1); p.int(10) })
      out.record(
        676,
        Biff12Out.encode { p => p.int(3); p.short(1); p.int(-1); p.int(Int.MaxValue) }
      )
    }
    records(malformed).foreach(r => assert(XlsbFileSharing.read(None, r).isLeft))
  }
