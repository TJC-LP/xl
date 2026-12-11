package com.tjclp.xl.io

import java.nio.{ByteBuffer, ByteOrder}
import java.nio.file.{FileSystems, Files}
import java.util.zip.ZipFile
import scala.util.Using
import munit.FunSuite
import com.tjclp.xl.ooxml.TestFixtures
import com.tjclp.xl.ooxml.lint.{LintCategory, LintSeverity}
import com.tjclp.xl.ooxml.xlsb.{Biff12, Biff12Out}

class XlsbLintSpec extends FunSuite:
  test("the foreign Excel fixture has consistent source indexes and cell tables") {
    val path = TestFixtures.copyToTemp("poi-sample.xlsb")
    val fs = XlsbPackageLint.lint(path).fold(e => fail(e.message), identity)
    assertEquals(fs.filter(_.severity == LintSeverity.Repair), Vector.empty)
  }

  test("an off-by-one worksheet index target is identified at its cell") {
    val path = TestFixtures.copyToTemp("poi-sample.xlsb")
    Using.resource(FileSystems.newFileSystem(path)) { zip =>
      val part = zip.getPath("/xl/worksheets/binaryIndex1.bin")
      val b = Files.readAllBytes(part)
      Biff12
        .foldFrames(part.toString, b, ()) { (_, r) =>
          if r.kind == 40 then
            val v = ByteBuffer.wrap(b).order(ByteOrder.LITTLE_ENDIAN)
            val at = r.payloadOffset + 4; v.putLong(at, v.getLong(at) + 1)
          Right(())
        }
        .fold(e => fail(e.message), identity)
      Files.write(part, b)
    }
    val findings = XlsbPackageLint.lint(path).fold(e => fail(e.message), identity)
    assert(
      findings.exists(f =>
        f.category == LintCategory.WorksheetIndex && f.part.endsWith("/sheet1.bin")
      )
    )
  }

  test("lint identifies the Excel repair condition on a what-if table starting in column A") {
    val path = TestFixtures.copyToTemp("poi-sample.xlsb")
    Using.resource(FileSystems.newFileSystem(path)) { zip =>
      val part = zip.getPath("/xl/worksheets/sheet3.bin")
      val b = Files.readAllBytes(part)
      val at = Biff12
        .fold(part.toString, b, 129, 130, 0)((n, r) =>
          Right(if r.kind == 146 then r.frameOffset else n)
        )
        .fold(e => fail(e.message), identity)
      val record = Biff12Out.encode(
        _.record(
          428,
          Biff12Out.encode { f =>
            f.int(1); f.int(1); f.int(0); f.int(2); f.int(0); f.int(0); f.int(0); f.int(0);
            f.byte(0)
          }
        )
      )
      Files.write(part, b.take(at) ++ record ++ b.drop(at))
    }
    val findings = XlsbPackageLint.lint(path).fold(e => fail(e.message), identity)
    assert(
      findings.exists(f =>
        f.category == LintCategory.DataTableTorn && f.message.contains(
          "preceding input row and column"
        )
      )
    )
  }

  test("worksheet indexes point at the first metadata prefix of each column segment") {
    import java.io.{ByteArrayInputStream, ByteArrayOutputStream}
    import com.tjclp.xl.io.streaming.{XlsbSheetAudit, XlsbStreamIndex}
    import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
    import com.tjclp.xl.ooxml.xlsb.XlsbCellTable
    val config = ReaderConfig.default
    val body = Biff12Out.encode { o =>
      o.record(129); o.record(145); o.record(0, Biff12Out.encode(_.int(0)))
      for col <- Vector(0, 1, 1024) do
        o.record(49, Biff12Out.encode(_.int(1)))
        o.record(50, Biff12Out.encode(_.int(1)))
        o.record(
          9,
          Biff12Out.encode { p =>
            p.int(col); p.int(0); p.double(1); p.short(0); p.int(0); p.int(0)
          }
        )
      o.record(146); o.record(130)
    }
    val offsets = Biff12
      .foldFrames("sheet", body, Vector.empty[Int])((v, r) =>
        Right(if r.kind == 49 then v :+ r.frameOffset else v)
      )
      .fold(e => fail(e.message), identity)
    val sink = new ByteArrayOutputStream()
    XlsbStreamIndex.scan("sheet", new ByteArrayInputStream(body), sink, config)
    val rebuilt = XlsbCellTable.index("sheet", body).fold(e => fail(e.message), identity)
    for index <- Vector(sink.toByteArray, rebuilt) do
      val positions = Biff12
        .foldFrames("index", index, Vector.empty[Long]) { (v, r) =>
          if r.kind != 40 then Right(v)
          else
            val data = ByteBuffer.wrap(r.payloadBytes).order(ByteOrder.LITTLE_ENDIAN)
            val base = data.getLong(4)
            Right(Vector(base + data.getInt(14), base + data.getInt(18)))
        }
        .fold(e => fail(e.message), identity)
      assertEquals(positions, Vector(offsets(0).toLong, offsets(2).toLong))
      val findings = XlsbSheetAudit.run(
        "sheet",
        new ByteArrayInputStream(body),
        Some("index" -> new ByteArrayInputStream(index)),
        0,
        1,
        config
      )
      assertEquals(findings, Right(Vector.empty))
  }
