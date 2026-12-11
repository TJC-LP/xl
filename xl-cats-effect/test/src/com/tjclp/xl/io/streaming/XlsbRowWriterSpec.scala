package com.tjclp.xl.io.streaming

import java.io.{ByteArrayOutputStream, RandomAccessFile}
import java.nio.file.{Files, Path}
import java.time.LocalDateTime
import java.util.concurrent.atomic.AtomicInteger
import java.util.zip.{ZipEntry, ZipFile}
import scala.jdk.CollectionConverters.*
import scala.util.Using
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import fs2.Stream
import munit.CatsEffectSuite
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.cells.{CellError, CellValue, FormulaKind}
import com.tjclp.xl.error.{XLError, XLException}
import com.tjclp.xl.io.{ExcelIO, RowData}
import com.tjclp.xl.ooxml.{Compression, SstPolicy, WriterConfig}
import com.tjclp.xl.ooxml.xlsb.{Biff12, Biff12Out, XlsbFormula, XlsbParts, XlsbStyles}
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.numfmt.NumFmt

class XlsbRowWriterSpec extends CatsEffectSuite:
  import XlsbRowWriter.Input
  private val cfg = WriterConfig()
  private val excel = ExcelIO.instance[IO]
  private def files[A](f: (Path, Path) => IO[A]): IO[A] = Resource
    .make(IO.blocking {
      val d = Files.createTempDirectory("xl-binary-stream-writer-")
      Files.createDirectory(d.resolve("spill"))
      d
    })(d =>
      IO.blocking {
        Using.resource(Files.walk(d))(
          _.iterator.asScala.toVector.reverse.foreach(Files.deleteIfExists)
        )
      }
    )
    .use(d => f(d.resolve("out.xlsb"), d.resolve("spill")))

  private def entries[A](p: Path)(f: ZipFile => A) = Using.resource(new ZipFile(p.toFile))(f)
  private def part(z: ZipFile, p: String) =
    Using.resource(z.getInputStream(z.getEntry(p)))(_.readAllBytes())
  private def small(values: (Int, CellValue)*) = RowData(1, values.toMap)

  test("cross-sheet formulas, sparse part indices, styled cells, dimensions and STORED archives") {
    files { (path, spill) =>
      val data = Input(
        "Input",
        4,
        Stream
          .emit(
            RowData(3, Map(1 -> CellValue.Number(5), 2 -> CellValue.Text("hello")), Map(1 -> 0))
          )
          .covary[IO],
        None
      )
      val formula = CellValue.Formula("Input!B3+2", Some(CellValue.Number(7)))
      val totals = Input("Totals", 8, Stream.emit(small(0 -> formula)).covary[IO], Some(None))
      val c = cfg.copy(compression = Compression.Stored, sstPolicy = SstPolicy.Always)
      val st = Vector(CellStyle.default.withNumFmt(NumFmt.Percent))
      val emit = XlsbRowWriter.write(path, Vector(data, totals), st, c, Some(spill))
      for
        _ <- emit
        first <- IO.blocking(Files.readAllBytes(path))
        _ <- emit
        _ <- IO.blocking {
          assert(first.sameElements(Files.readAllBytes(path)))
          entries(path) { z =>
            assert(z.entries.asScala.forall(_.getMethod == ZipEntry.STORED))
            val rels = new String(
              part(z, "xl/_rels/workbook.bin.rels"),
              java.nio.charset.StandardCharsets.UTF_8
            )
            assert(rels.contains("worksheets/sheet4.bin"));
            assert(rels.contains("worksheets/sheet8.bin"))
            val sheet4 = part(z, "xl/worksheets/sheet4.bin")
            val summary = Biff12
              .fold("s", sheet4, 129, 130, (false, -1)) { (s, r) =>
                r.kind match
                  case 148 => r.int(0).map(i => (i == 2, s._2))
                  case 5 => r.int(4).map(i => (s._1, i & 0xffffff))
                  case _ => Right(s)
              }
              .fold(e => fail(e.message), identity)
            assert(summary._1)
            assertEquals(
              XlsbStyles
                .read("styles", part(z, "xl/styles.bin"))
                .toOption
                .flatMap(_.styleAt(summary._2))
                .map(_.numFmt),
              Some(NumFmt.Percent)
            )
            val ctx = XlsbFormula.Context(sheets = Map(0 -> "Input", 1 -> "Totals"))
            val f = Biff12.fold(
              "s",
              part(z, "xl/worksheets/sheet8.bin"),
              129,
              130,
              Option.empty[String]
            ) { (s, r) =>
              if r.kind == 9 then
                XlsbFormula.decode(r.payloadBytes.drop(18), ARef.from0(0, 0), ctx).map {
                  case XlsbFormula.Decoded.Expression(t, _) => Some(t)
                  case _ => None
                }
              else { assert(r.kind != 148); Right(s) }
            }
            assertEquals(f, Right(Some("Input!B3+2")))
          }
          Using.resource(Files.list(spill))(s => assertEquals(s.count(), 0L))
        }
        result <- excel.readXlsbValues(path)
      yield
        val wb = result.fold(e => fail(e.message), identity)
        assertEquals(wb.sheets.map(_.name.value), Vector("Input", "Totals"))
        assertEquals(wb.sheets(1)(ARef.from0(0, 0)).value, CellValue.Number(7))
    }
  }

  test("scalar records and column spans match BIFF12 bytes across sparse style-only cells") {
    files { (path, spill) =>
      val label = "🧮" * 40
      val row = RowData(
        2,
        Map(
          16383 -> CellValue.Error(CellError.NA),
          1024 -> CellValue.Bool(true),
          1023 -> CellValue.Number(BigDecimal("12.5")),
          1070 -> CellValue.Text(label)
        ),
        Map(1023 -> 0, 2 -> 0, 9000 -> 1)
      )
      val expected = Biff12Out.encode { w =>
        w.record(129)
        w.record(145)
        w.record(
          0,
          Biff12Out.encode { h =>
            h.int(1); h.int(0); h.short(300); h.short(0); h.byte(0)
            h.int(3); h.int(2); h.int(1023); h.int(1024); h.int(1070); h.int(16383); h.int(16383)
          }
        )
        w.record(1, Biff12Out.encode { p => p.int(2); p.int(1) })
        w.record(5, Biff12Out.encode { p => p.int(1023); p.int(1); p.double(12.5) })
        w.record(4, Biff12Out.encode { p => p.int(1024); p.int(0); p.byte(1) })
        w.record(6, Biff12Out.encode { p => p.int(1070); p.int(0); p.wideString(label) })
        w.record(3, Biff12Out.encode { p => p.int(16383); p.int(0); p.byte(42) })
        w.record(146)
        w.record(130)
      }
      XlsbRowWriter.write(
        path,
        Vector(Input("Data", 1, Stream.emit[IO, RowData](row), Some(None))),
        Vector(CellStyle.default.withNumFmt(NumFmt.Percent)),
        cfg.copy(sstPolicy = SstPolicy.Never),
        Some(spill)
      ) *> IO.blocking(entries(path) { z =>
        assertEquals(part(z, "xl/worksheets/sheet1.bin").toVector, expected.toVector)
      })
    }
  }

  test("streamed SST deduplicates complete payloads, compares collisions, and Never emits inline") {
    files { (path, spill) =>
      // These two UTF-16LE payloads have the same Arrays.hashCode.
      assertEquals(
        java.util.Arrays.hashCode("⁁".getBytes(java.nio.charset.StandardCharsets.UTF_16LE)),
        java.util.Arrays.hashCode("ł".getBytes(java.nio.charset.StandardCharsets.UTF_16LE))
      )
      val rows = Stream
        .emits(List("⁁", "ł", "⁁", "ł", "⁁").zipWithIndex.map { (s, i) =>
          RowData(i + 1, Map(0 -> CellValue.Text(s)))
        })
        .covary[IO]
      val input = Vector(Input("Data", 1, rows, None))
      for
        _ <- XlsbRowWriter.write(path, input, Vector.empty, cfg, Some(spill))
        _ <- IO.blocking(entries(path) { z =>
          assertEquals(
            XlsbParts.strings("sst", part(z, "xl/sharedStrings.bin"), 32767),
            Right(Vector("⁁", "ł"))
          )
        })
        _ <- XlsbRowWriter.write(
          path,
          input,
          Vector.empty,
          cfg.copy(sstPolicy = SstPolicy.Never),
          Some(spill)
        )
        _ <- IO.blocking(entries(path) { z =>
          assert(!z.entries.asScala.exists(_.getName.endsWith("sharedStrings.bin")))
        })
        wb <- excel.readXlsbValues(path)
      yield assertEquals(
        wb.fold(e => fail(e.message), identity).sheets(0).cells.iterator.map(_.value).toVector,
        Vector("⁁", "ł", "⁁", "ł", "⁁").map(CellValue.Text.apply)
      )
    }
  }

  test("SST collisions span buffered and flushed entries, including an oversized string") {
    files { (_, spill) =>
      IO.blocking {
        Using.resource(new RandomAccessFile(spill.resolve("dictionary").toFile, "rw")) { file =>
          val dict = new XlsbDiskStrings(file)
          val large = "Ω" * 32767
          val unique = Vector("⁁", large, "ł") ++ Vector.tabulate(2400)(i => s"item $i")
          def check(i: Int): Unit =
            val payload = Biff12Out.encode { w => w.byte(0); w.wideString(unique(i)) }
            assertEquals(dict.intern(payload), Right(i))
          // The two short labels have identical hashes. The large record forces the first
          // onto disk before the second enters the write buffer.
          List(0, 1, 2, 0, 2, 1).foreach(check)
          unique.indices.drop(3).foreach(check)
          List(0, 2, 0, 1, 3, 1500).foreach(check)
          val out = new ByteArrayOutputStream()
          dict.emit(out)
          assertEquals(XlsbParts.strings("sst", out.toByteArray, 32767), Right(unique))
        }
      }
    }
  }

  test("failures keep the prior archive intact and remove scratch files") {
    files { (path, spill) =>
      val prior = Array[Byte](7, 6, 5, 4)
      val repeated = small(0 -> CellValue.Text("duplicate"))
      val rows = Stream.emits(List(repeated, repeated)).covary[IO]
      for
        _ <- IO.blocking(Files.write(path, prior))
        result <- XlsbRowWriter
          .write(path, Vector(Input("Data", 1, rows, None)), Vector.empty, cfg, Some(spill))
          .attempt
        _ <- IO.blocking {
          assert(
            result.left.toOption
              .collect { case e: XLException => e.error }
              .exists(_.isInstanceOf[XLError.InvalidRow])
          )
          assert(prior.sameElements(Files.readAllBytes(path)))
          Using.resource(Files.list(spill))(s => assertEquals(s.count(), 0L))
          Using.resource(Files.list(path.getParent))(s => assertEquals(s.count(), 2L))
        }
      yield ()
    }
  }

  test("single-pass generator streams one hundred thousand rows without retaining a workbook") {
    files { (path, spill) =>
      val n = 100000
      val calls = new AtomicInteger()
      val rows = Stream.range(0, n).covary[IO].map { i =>
        assertEquals(calls.getAndIncrement(), i)
        RowData(i + 1, Map(0 -> CellValue.Number(i), 1 -> CellValue.Text("row")))
      }
      for
        _ <- XlsbRowWriter.write(
          path,
          Vector(Input("Data", 1, rows, None)),
          Vector.empty,
          cfg,
          Some(spill)
        )
        _ <- IO.blocking(entries(path) { z =>
          assertEquals(calls.get(), n)
          assert(z.getEntry("xl/worksheets/sheet1.bin").getSize >= n.toLong * 30)
          assertEquals(
            XlsbParts.strings("sst", part(z, "xl/sharedStrings.bin"), 32767),
            Right(Vector("row"))
          )
        })
      yield ()
    }
  }

  test(
    "array groups synthesize omitted member rows including the final row; dynamic metadata and table anchors are emitted"
  ) {
    files { (p, spill) =>
      val first = ARef.from0(1, 0)
      val range = CellRange(first, ARef.from0(2, 3))
      val dyn = CellValue.Formula("1+2", Some(CellValue.Number(3)), FormulaKind.dynamicArray(range))
      val table: FormulaKind.DataTable = FormulaKind.DataTable(
        CellRange(ARef.from0(1, 2), ARef.from0(2, 2)),
        false,
        true,
        Some(ARef.from0(4, 0)),
        None
      )
      val atEnd = Stream.emit(RowData(1, Map(1 -> dyn))).covary[IO] ++ Stream.emit(
        RowData(3, Map(1 -> CellValue.Number(7)))
      )
      val tableRows = Stream
        .emit(
          RowData(
            3,
            Map(
              1 -> CellValue
                .Formula(FormulaKind.displayExpression(table), Some(CellValue.Number(12)), table),
              2 -> CellValue.Number(14)
            )
          )
        )
        .covary[IO]
      for
        _ <- XlsbRowWriter.write(
          p,
          Vector(Input("Spill", 1, atEnd, None), Input("What-if", 2, tableRows, None)),
          Vector.empty,
          cfg,
          Some(spill)
        )
        _ <- IO.blocking(entries(p) { z =>
          assert(z.entries.asScala.exists(_.getName == "xl/metadata.bin"))
          val kinds = Biff12
            .fold("sheet", part(z, "xl/worksheets/sheet1.bin"), 129, 130, Vector.empty[Int])(
              (acc, r) => Right(acc :+ r.kind)
            )
            .toOption
            .toList
            .flatten
          assertEquals(kinds.count(_ == 0), 4)
          assertEquals(kinds.count(_ == 426), 1)
          assertEquals(kinds.count(_ == 49), 1)
          assertEquals(kinds.count(k => k >= 8 && k <= 11), 8)
          val count = Biff12.fold("sheet", part(z, "xl/worksheets/sheet2.bin"), 129, 130, 0)(
            (n, r) => Right(n + (if r.kind == 428 then 1 else 0))
          )
          assertEquals(count, Right(1))
        })
      yield ()
    }
  }

  test("cancelling the source stream preserves the destination and releases all spills") {
    files { (p, spill) =>
      val prior = Array[Byte](1, 2, 3)
      for
        gate <- cats.effect.Deferred[IO, Unit]
        rows = Stream.emit(small(0 -> CellValue.Text("in progress"))).covary[IO] ++ Stream.exec(
          gate.complete(()) *> IO.never[Unit]
        )
        _ <- IO.blocking(Files.write(p, prior))
        writer <- XlsbRowWriter
          .write(p, Vector(Input("Data", 1, rows, None)), Vector.empty, cfg, Some(spill))
          .start
        _ <- gate.get *> writer.cancel
        _ <- IO.blocking {
          assert(prior.sameElements(Files.readAllBytes(p)))
          Using.resource(Files.list(spill))(s => assertEquals(s.count(), 0L))
        }
      yield ()
    }
  }

  test("multiple streamed sheets share stable function and LET parameter name IDs") {
    files { (path, spill) =>
      val a = small(0 -> CellValue.Formula("LET(n,2,n+1)"))
      val b = small(0 -> CellValue.Formula("LET(n,5,n+2)"), 1 -> CellValue.Formula("SEQUENCE(3)"))
      val specs = Vector(
        Input("A", 1, Stream.emit(a).covary[IO], None),
        Input("B", 2, Stream.emit(b).covary[IO], None)
      )
      XlsbRowWriter
        .write(path, specs, Vector.empty, cfg, Some(spill))
        .flatMap(_ =>
          IO.blocking(entries(path) { z =>
            val names = Biff12
              .fold("book", part(z, "xl/workbook.bin"), 131, 132, Vector.empty[String]) {
                (acc, r) =>
                  if r.kind == 39 then r.string(9, 255).map(acc :+ _) else Right(acc)
              }
              .fold(e => fail(e.message), identity)
            assertEquals(names, Vector("_xlfn.LET", "_xlpm.n", "_xlfn.SEQUENCE"))
            val ctx =
              XlsbFormula.Context(names = names.zipWithIndex.map((n, i) => (i + 1) -> n).toMap)
            val f = Biff12
              .fold("sheet", part(z, "xl/worksheets/sheet2.bin"), 129, 130, Vector.empty[String]) {
                (acc, r) =>
                  if r.kind != 8 then Right(acc)
                  else
                    r.string(8, 32767).flatMap { s =>
                      XlsbFormula
                        .decode(r.payloadBytes.drop(14 + s.length * 2), ARef.from0(0, 0), ctx)
                        .map {
                          case XlsbFormula.Decoded.Expression(t, _) => acc :+ t
                          case other => fail(other.toString)
                        }
                    }
              }
            assertEquals(f, Right(Vector("LET(n,5,n+2)", "SEQUENCE(3)")))
          })
        )
    }
  }

  test(
    "streaming rich strings keep their discovered native font indices when typed and raw fonts interleave"
  ) {
    files { (path, spill) =>
      import com.tjclp.xl.richtext.{RichText, TextRun}
      import com.tjclp.xl.styles.font.Font
      val raw = """<rPr><rFont val="Arial"/><family val="2"/><vertAlign val="subscript"/></rPr>"""
      val rt = RichText(
        Vector(
          TextRun("a", Some(Font.default.withBold())),
          TextRun("b", None, Some(raw)),
          TextRun("c", Some(Font.default.withItalic(true)))
        )
      )
      val rows = Stream.emit[IO, RowData](RowData(1, Map(0 -> CellValue.RichText(rt))))
      for
        _ <- XlsbRowWriter.write(
          path,
          Vector(Input("Data", 1, rows, None)),
          Vector.empty,
          WriterConfig.default,
          Some(spill)
        )
        model <- excel.read(path)
      yield model.sheets(0)(com.tjclp.xl.addressing.ARef.from0(0, 0)).value match
        case CellValue.RichText(t) =>
          assertEquals(t.runs.map(_.text), Vector("a", "b", "c"))
          assert(t.runs(0).font.exists(_.bold));
          assert(t.runs(1).rawRPrXml.exists(_.contains("subscript")));
          assert(t.runs(2).font.exists(_.italic))
        case v => fail(s"expected rich text, got $v")
    }
  }
