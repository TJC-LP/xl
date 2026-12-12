package com.tjclp.xl.io.streaming

import java.io.{ByteArrayInputStream, InputStream}
import java.nio.{ByteBuffer, ByteOrder}
import java.nio.file.{Files, Path}

import scala.util.Using

import cats.effect.{IO, Resource}
import munit.CatsEffectSuite

import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.cells.{ArrayMode, CellValue, FormulaKind}
import com.tjclp.xl.error.XLException
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.{
  Biff12,
  Biff12Out,
  XlsbFormula,
  XlsbRichString,
  XlsbRunFonts,
  XlsbSheetFormulas
}
import com.tjclp.xl.ooxml.xlsb.XlsbSheetFormulas.Group
import com.tjclp.xl.richtext.{RichText, TextRun}
import com.tjclp.xl.styles.font.Font

class XlsbFormulaIndexSpec extends CatsEffectSuite:
  private def directory =
    Resource.make(IO.blocking(Files.createTempDirectory("xl-biff-group-spec-")))(dir =>
      IO.blocking { Files.delete(dir) }
    )

  private def files(dir: Path): Long = Using.resource(Files.list(dir))(_.count())

  test(
    "spilled BIFF groups retain all 34 address bits, array flags, table inputs and opaque bytes"
  ) {
    directory.use { dir =>
      IO.blocking {
        Using.resource(new XlsbFormulaIndex(Some(dir), maxGroups = 0)) { index =>
          val raw = Array.tabulate[Byte](5000)(_.toByte)
          val mode = ArrayMode.Dynamic(collapsed = true)
          def add(kind: Int, row: Int)(fields: Biff12Out => Unit): ARef =
            val bytes = Biff12Out.encode { p =>
              p.int(row); p.int(1048575); p.int(16383); p.int(16383)
              fields(p)
            }
            val payload = ByteBuffer.wrap(bytes).order(ByteOrder.LITTLE_ENDIAN)
            val record = new Biff12.Record(kind, "test", 0, payload, 0, bytes.length)
            val group =
              XlsbSheetFormulas.readGroup(record, mode).fold(e => fail(e.message), identity)
            val ref = group.range.start
            index.insert(ref, group, record)
            ref
          val a = add(427, 0)(_.bytes(raw))
          val b = add(426, 262144)(p => { p.byte(1); p.bytes(raw) })
          val c = add(428, 524288)(p => { p.int(2); p.int(3); p.int(4); p.int(5); p.byte(18) })
          def read(at: ARef): Group =
            index.get(at).fold(e => fail(e.message), _.getOrElse(fail("missing group")))
          assertEquals(files(dir), 1L)
          read(a) match
            case Group.Shared(_, formula) => assert(formula.sameElements(raw))
            case other => fail(other.toString)
          read(b) match
            case Group.ArrayGroup(_, formula, always, actualMode) =>
              assert(formula.sameElements(raw))
              assert(always)
              assertEquals(actualMode, mode)
            case other => fail(other.toString)
          read(c) match
            case Group.Table(_, table) =>
              assertEquals(table.r1, Some(ARef.from0(3, 2)))
              assertEquals(table.r2, Some(ARef.from0(5, 4)))
              assert(table.ca && table.dt2D)
            case other => fail(other.toString)
        }
        assertEquals(files(dir), 0L)
      }
    }
  }

  test(
    "overlapping groups resolve after skipped rows, expire, reject duplicate anchors and clean up"
  ) {
    directory.use { dir =>
      val code = XlsbFormula
        .encode("B1*2", ARef.from0(0, 0), shared = true)
        .fold(e => fail(e.message), identity)
      def worksheet(duplicate: Boolean) = Biff12Out.encode { out =>
        def row(i: Int): Unit = out.record(0, Biff12Out.encode(_.int(i)))
        def cached(master: Int): Unit = out.record(
          9,
          Biff12Out.encode { p =>
            p.int(0); p.int(0); p.double(14); p.short(0)
            p.int(5); p.byte(1); p.int(master); p.int(4); p.int(0)
          }
        )
        def definition(master: Int): Unit = out.record(
          427,
          Biff12Out.encode { p =>
            p.int(master); p.int(1100); p.int(0); p.int(0); p.bytes(code)
          }
        )
        out.record(129); out.record(145)
        (0 to 1024).foreach { i =>
          row(i); cached(i); definition(i)
        }
        if duplicate then definition(1024)
        row(1100); cached(1024)
        row(1101); cached(1024)
        out.record(146); out.record(130)
      }
      def rows(duplicate: Boolean) = XlsbRowReader.rows[IO](
        "sheet.bin",
        Resource.fromAutoCloseable(IO(new ByteArrayInputStream(worksheet(duplicate)): InputStream)),
        _ => None,
        XlsbFormula.Context(),
        Vector(Font.default),
        1,
        ReaderConfig(),
        range = Some(CellRange(ARef.from0(0, 1100), ARef.from0(0, 1101))),
        spillDir = Some(dir)
      )
      for
        result <- rows(false).compile.toVector
        _ <- IO.blocking {
          assertEquals(result.map(_.rowIndex), Vector(1101, 1102))
          assertEquals(result(0).cells(0), CellValue.Formula("B1101*2", Some(CellValue.Number(14))))
          result(1).cells(0) match
            case CellValue.Formula(_, _, FormulaKind.OpaqueBinary(_, bytes, anchor)) =>
              assert(bytes.nonEmpty)
              assertEquals(anchor, Some(ARef.from0(0, 1024)))
            case other => fail(s"expired group was reused: $other")
          assertEquals(files(dir), 0L)
        }
        _ <- rows(false)
          .take(1)
          .evalMap(_ => IO.blocking(assertEquals(files(dir), 1L)))
          .compile
          .drain
        _ <- IO.blocking(assertEquals(files(dir), 0L))
        malformed <- rows(true).compile.drain.attempt
        _ <- IO.blocking {
          assert(malformed.left.toOption.exists {
            case e: XLException => e.error.message.contains("duplicate formula group master")
            case _ => false
          })
          assertEquals(files(dir), 0L)
        }
      yield ()
    }
  }

  test("evicting equivalent font spellings preserves their native IDs and the current cell") {
    IO {
      val registry = new XlsbRunFonts.StreamRegistry(Vector(Font.default))
      val font = Font.default.withBold()
      def text(extra: Int) =
        val xml = "<rPr" + (" " * extra) + """><rFont val="Arial"/><family val="2"/></rPr>"""
        RichText(Vector(TextRun("one", None, Some(xml)), TextRun("two", Some(font))))
      def encode(extra: Int) =
        val t = text(extra)
        registry.register(t).fold(e => fail(e.message), identity)
        XlsbRichString
          .write(CellValue.RichText(t), registry.fontIds, 0, registry.count, None, registry.rawIds)
          .fold(e => fail(e.message), identity)
      val expected = encode(1)
      val records = registry.appended
      List(100000, 100001, 100002, 2).foreach(n => assert(encode(n).sameElements(expected)))
      assertEquals(registry.rawIds.size, 1)
      assertEquals(registry.appended, records)
      assert(encode(1).sameElements(expected))
    }
  }
