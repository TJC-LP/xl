package com.tjclp.xl.io

import java.nio.file.Files
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.{ProtectionXml, XmlSecurity}
import com.tjclp.xl.protection.*
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook

class FileSharingSpec extends CatsEffectSuite:
  private val api = ExcelIO.instance[IO]
  private def ok[A](v: XLResult[A]): A = v.fold(e => fail(e.message), identity)
  private def temp(ext: String) = Resource.make(
    IO.blocking(Files.createTempFile("xl-sharing-", "." + ext))
  )(p => IO.blocking(Files.deleteIfExists(p)).void)
  private val weak =
    ProtectionPassword(legacy = Some(ok(LegacyProtectionHash.fromAsciiPassword("write"))))
  private val strong =
    ProtectionPassword(iso = Some(ok(ProtectionHash.derive("edit", Vector[Byte](7, 0, 3), 5))))

  for ext <- List("xlsx", "xlsb") do
    test(
      s"$ext saves read-only recommendation and write-reservation ownership, rotates both verifier formats, and removes reservation"
    ) {
      (temp(ext), temp(ext), temp(ext), temp(ext)).tupled.use { (first, copy, edited, cleared) =>
        val original = FileSharing(true, Some("Owner"), weak)
        val next = FileSharing(false, Some("Élodie 🌱"), strong)
        for
          w <- api.writeR(Workbook(Sheet("Input")).withFileSharing(original), first); _ = ok(w)
          model <- api.read(first)
          _ = assertEquals(model.metadata.fileSharing, Some(original))
          c <- api.writeR(model, copy); _ = ok(c)
          _ = assertEquals(Files.mismatch(first, copy), -1L)
          u <- api.writeR(
            model.copy(metadata = model.metadata.copy(fileSharing = Some(next))),
            edited
          );
          _ = ok(u)
          reread <- api.read(edited)
          _ = assertEquals(reread.metadata.fileSharing, Some(next))
          back <- api.writeR(reread.withFileSharing(original), copy); _ = ok(back)
          rotated <- api.read(copy)
          _ = assertEquals(rotated.metadata.fileSharing, Some(original))
          d <- api.writeR(reread.withoutFileSharing, cleared); _ = ok(d)
          empty <- api.read(cleared)
        yield assertEquals(empty.metadata.fileSharing, None)
      }
    }

  test("fileSharing XML overlays retain source spelling and vendor attributes and children") {
    val e = ok(
      XmlSecurity.parseSafe(
        """<fileSharing xmlns:v="urn:vendor" userName="Me" reservationPassword="ab01" v:extra="y"><v:future/></fileSharing>""",
        "sharing"
      )
    )
    val original = ok(ProtectionXml.fileSharing(e))
    val change = ProtectionXml
      .fileSharingElement(Some(e), Some(original.copy(readOnlyRecommended = true)))
      .getOrElse(fail("missing fileSharing"))
    assertEquals(change \@ "reservationPassword", "ab01")
    assertEquals(change \@ "readOnlyRecommended", "1")
    assertEquals(change.attribute("urn:vendor", "extra").map(_.text), Some("y"));
    assert((change \ "future").nonEmpty)
  }

  test("strict XLSX and XLSB conversion retains write reservation metadata in both directions") {
    val sharing = FileSharing(true, Some("Review"), strong)
    (temp("xlsx"), temp("xlsb"), temp("xlsx")).tupled.use { (initial, binary, xml) =>
      for
        created <- api.writeR(Workbook(Sheet("Data")).withFileSharing(sharing), initial);
        _ = ok(created)
        toBinary <- WorkbookConversion.convert[IO](initial, binary)
        _ = assertEquals(ok(toBinary).losses, Vector.empty)
        b <- api.read(binary); _ = assertEquals(b.metadata.fileSharing, Some(sharing))
        toXml <- WorkbookConversion.convert[IO](binary, xml)
        _ = assertEquals(ok(toXml).losses, Vector.empty)
        x <- api.read(xml)
      yield assertEquals(x.metadata.fileSharing, Some(sharing))
    }
  }
