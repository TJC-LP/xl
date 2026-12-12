package com.tjclp.xl.io.streaming

import java.io.{ByteArrayInputStream, ByteArrayOutputStream, FilterInputStream, InputStream}
import java.nio.file.Files
import java.util.concurrent.atomic.{AtomicBoolean, AtomicLong}
import java.util.zip.ZipFile
import scala.util.Using
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.cells.{CellValue, FormulaKind}
import com.tjclp.xl.error.{XLError, XLException}
import com.tjclp.xl.io.RowData
import com.tjclp.xl.ooxml.TestFixtures
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.{Biff12Out, XlsbFormula, XlsbParts}
import com.tjclp.xl.styles.font.Font

class XlsbRowReaderSpec extends CatsEffectSuite:
  private val cfg = ReaderConfig()
  private def rec(id: Int)(f: Biff12Out => Unit): Array[Byte] =
    Biff12Out.encode(_.record(id, Biff12Out.encode(f)))
  private def empty(id: Int) = rec(id)(_ => ())
  private def row(r: Int) = rec(0)(_.int(r))
  private def rk(c: Int, n: Int, style: Int = 0) = rec(2) { w =>
    w.int(c); w.int(style); w.int((n << 2) | 2)
  }
  private def sheet(body: Array[Byte]) =
    empty(129) ++ empty(145) ++ body ++ empty(146) ++ empty(130)
  private def resource(bytes: Array[Byte]): Resource[IO, InputStream] =
    Resource.fromAutoCloseable(IO(new ByteArrayInputStream(bytes)))
  private def rows(
    in: Resource[IO, InputStream],
    range: Option[CellRange] = None,
    limit: ReaderConfig = cfg
  ) =
    XlsbRowReader.rows[IO](
      "sheet.bin",
      in,
      _ => None,
      XlsbFormula.Context(),
      Vector(Font.default),
      2,
      limit,
      range
    )

  test("POI sample gives the same typed values, shared strings and cached SUM via a ZIP stream") {
    val path = TestFixtures.copyToTemp("poi-sample.xlsb")
    val zip = Resource.fromAutoCloseable(IO.blocking(new ZipFile(path.toFile)))
    zip.use { z =>
      def read(p: String) = Using.resource(z.getInputStream(z.getEntry(p)))(_.readAllBytes())
      val sst = XlsbParts
        .strings("sst", read("xl/sharedStrings.bin"), 32767)
        .fold(e => fail(e.message), identity)
      val entry = Resource.fromAutoCloseable(
        IO.blocking(z.getInputStream(z.getEntry("xl/worksheets/sheet1.bin")))
      )
      XlsbRowReader
        .rows[IO](
          "sheet",
          entry,
          i => sst.lift(i).map(CellValue.Text.apply),
          XlsbFormula.Context(),
          Vector(Font.default),
          50,
          cfg
        )
        .compile
        .toVector
        .map { all =>
          assertEquals(all.length, 10)
          assertEquals(all(0).cells(0), CellValue.Text("Lorem"))
          assertEquals(
            all(9).cells(1),
            CellValue.Formula("SUM(B1:B9)", Some(CellValue.Number(4995)))
          )
        }
    }
  }

  test(
    "filters columns, preserves sparse row numbers and leaves empty selected rows in the stream"
  ) {
    val r = CellRange(ARef.from0(1, 1), ARef.from0(1, 7))
    val b = sheet(
      row(0) ++ rk(1, 1) ++ row(1) ++ rk(0, 2) ++ row(7) ++ rk(1, 3, 1) ++ row(10) ++ rk(1, 4)
    )
    rows(resource(b), Some(r)).compile.toVector.map(v =>
      assertEquals(
        v,
        Vector(RowData(2, Map.empty), RowData(8, Map(1 -> CellValue.Number(3)), Map(1 -> 1)))
      )
    )
  }

  test("range starting after a shared master still resolves the dependent") {
    val master = ARef.from0(0, 0)
    val exp = Biff12Out.encode { w => w.int(5); w.byte(1); w.int(0); w.int(4); w.int(0) }
    val code =
      XlsbFormula.encode("B1*2", master, shared = true).fold(e => fail(e.message), identity)
    val f = rec(9) { w => w.int(0); w.int(0); w.double(14); w.short(0); w.bytes(exp) }
    val group = rec(427) { w => w.int(0); w.int(2); w.int(0); w.int(0); w.bytes(code) }
    val data = sheet(row(0) ++ f ++ group ++ row(1) ++ f ++ row(2) ++ f)
    val r = CellRange(ARef.from0(0, 2), ARef.from0(0, 2))
    rows(resource(data), Some(r)).compile.toVector.map { all =>
      assertEquals(
        all.map(_.cells(0)),
        Vector(CellValue.Formula("B3*2", Some(CellValue.Number(14))))
      )
    }
  }

  test(
    "dimension probe finishes before reading the first row, including when dimensions are absent"
  ) {
    val dim = rec(148) { w => w.int(1); w.int(499); w.int(2); w.int(19) }
    val rest = sheet(row(0) ++ rk(0, 3)).drop(empty(129).length)
    def probe(prefix: Array[Byte], maxRead: Int) =
      val tracked = new ByteArrayInputStream(prefix ++ rest) {
        override def read(): Int = { assert(pos < maxRead); super.read() }
        override def read(b: Array[Byte], o: Int, n: Int): Int = {
          assert(pos + n <= maxRead); super.read(b, o, n)
        }
      }
      XlsbRowReader.dimension(
        "sheet",
        Resource.fromAutoCloseable(IO.pure(tracked: InputStream)),
        cfg
      )
    for
      d <- probe(empty(129) ++ dim, empty(129).length + dim.length)
      absent <- probe(empty(129), empty(129).length + empty(145).length)
    yield
      assertEquals(d, Right(Some(CellRange(ARef.from0(2, 1), ARef.from0(19, 499)))))
      assertEquals(absent, Right(None))
  }

  test("large worksheet is pulled lazily, closes on a partial read, and streams all rows") {
    val n = 100000
    Resource
      .make(IO.blocking {
        val p = Files.createTempFile("xl-many-biff-rows", ".bin")
        Using.resource(Files.newOutputStream(p)) { out =>
          out.write(empty(129)); out.write(empty(145))
          val cell = rk(1, 7)
          (0 until n).foreach { i => out.write(row(i)); out.write(cell) }
          out.write(empty(146)); out.write(empty(130))
        }
        p
      })(p => IO.blocking(Files.deleteIfExists(p)).void)
      .use { p =>
        val closed = new AtomicBoolean()
        val consumed = new AtomicLong()
        def input: Resource[IO, InputStream] =
          Resource.fromAutoCloseable(IO.blocking(new FilterInputStream(Files.newInputStream(p)) {
            override def read(b: Array[Byte], off: Int, len: Int): Int =
              val got = super.read(b, off, len)
              if got > 0 then consumed.addAndGet(got.toLong)
              got
            override def close(): Unit = { closed.set(true); super.close() }
          }))
        for
          first <- rows(input).take(2).compile.toList
          _ = assertEquals(first.map(_.rowIndex), List(1, 2))
          _ = assert(closed.get())
          _ = assert(consumed.get() < Files.size(p) / 10)
          summary <- rows(input).compile.fold((0, 0L)) { case ((count, total), row) =>
            (count + 1, total + row.rowIndex)
          }
        yield assertEquals(summary, (n, n.toLong * (n + 1) / 2))
      }
  }

  test("a failed batch still exposes its complete rows before the typed error") {
    val data = sheet(row(0) ++ rk(0, 1) ++ row(1) ++ rk(0, 2) ++ row(2) ++ rk(0, 3))
    val limited = rows(resource(data), limit = cfg.copy(maxCellCount = 2))
    for
      prefix <- limited.take(2).compile.toList
      all <- limited.attempt.compile.toList
    yield
      assertEquals(prefix.map(_.rowIndex), List(1, 2))
      assertEquals(all.flatMap(_.toOption), prefix)
      assertEquals(all.size, 3)
      assert(all.lastOption.exists {
        case Left(e: XLException) => e.error.isInstanceOf[XLError.SecurityError]
        case _ => false
      })
  }

  test("borrowed buffers preserve mixed compact cells and large inline text across batches") {
    val expected = Vector.tabulate(300)(i => if i == 42 then "λ" * 5000 else s"text $i")
    val body = expected.zipWithIndex.flatMap { (s, i) =>
      val text = rec(6) { w => w.int(3); w.int(0); w.wideString(s) }
      val compact = rec(13) { w => w.int(1); w.int((i << 2) | 2) }
      row(i) ++ text ++ compact
    }.toArray
    rows(resource(sheet(body))).chunks.compile.toVector.map { chunks =>
      assert(chunks.exists(_.size > 1))
      val all = chunks.flatMap(_.toVector)
      assertEquals(all.size, expected.size)
      all.zipWithIndex.foreach { (r, i) =>
        assertEquals(r.cells(3), CellValue.Text(expected(i)))
        assertEquals(r.cells(4), CellValue.Number(i))
        assertEquals(r.cellStyles, Map(4 -> 1))
      }
    }
  }

  test("small shared string references cannot accumulate a batch of large decoded strings") {
    val ref = rec(7) { w => w.int(0); w.int(0); w.int(0) }
    val data = sheet((0 until 20).flatMap(i => row(i) ++ ref).toArray)
    val long = CellValue.Text("x" * 32767)
    XlsbRowReader
      .rows[IO](
        "sheet",
        resource(data),
        _ => Some(long),
        XlsbFormula.Context(),
        Vector.empty,
        1,
        cfg
      )
      .chunks
      .compile
      .toList
      .map(chunks => assertEquals(chunks.map(_.size), List.fill(20)(1)))
  }

  test(
    "truncated framing, a stale range, physical cell-count and inflation limits surface typed errors"
  ) {
    val b = sheet(row(0) ++ rk(0, 1) ++ row(1) ++ rk(0, 2))
    val malformed = Seq(
      b.dropRight(1),
      b ++ empty(35) ++ empty(36),
      sheet(row(2) ++ row(1)),
      sheet(Array[Byte](-1, -1, 0))
    )
    for
      bad <- malformed.toList.traverse(bytes => rows(resource(bytes)).compile.drain.attempt)
      size <- rows(resource(b), limit = cfg.copy(maxUncompressedSize = 8)).compile.drain.attempt
      count <- rows(
        resource(b),
        Some(CellRange(ARef.from0(0, 1), ARef.from0(0, 1))),
        cfg.copy(maxCellCount = 1)
      ).compile.drain.attempt
    yield
      bad.foreach(v =>
        assert(
          v.left.toOption
            .collect { case e: XLException => e.error }
            .exists(_.isInstanceOf[XLError.ParseError])
        )
      )
      List(size, count).foreach(v =>
        assert(
          v.left.toOption
            .collect { case e: XLException => e.error }
            .exists(_.isInstanceOf[XLError.SecurityError])
        )
      )
  }

  test(
    "synchronous dimension probe reports malformed headers and size limits without closing the entry"
  ) {
    val bad = new ByteArrayInputStream(Array[Byte](-127, -127, 0))
    assert(
      XlsbRowReader
        .dimensionOf("sheet", bad, cfg)
        .left
        .toOption
        .exists(_.isInstanceOf[XLError.ParseError])
    )
    val dim = rec(148) { w => (0 until 4).foreach(_ => w.int(0)) }
    val guarded = new ByteArrayInputStream(empty(129) ++ dim)
    assert(
      XlsbRowReader
        .dimensionOf("sheet", guarded, cfg.copy(maxUncompressedSize = 10))
        .left
        .toOption
        .exists(_.isInstanceOf[XLError.SecurityError])
    )
  }

  test("BrtCellMeta promotes only its following array anchor to Excel's dynamic array kind") {
    val anchor = ARef.from0(0, 0)
    val code = XlsbFormula.encode("1", anchor).fold(e => fail(e.message), identity)
    val exp = Biff12Out.encode { w => w.int(5); w.byte(1); w.int(0); w.int(4); w.int(0) }
    val meta = rec(49)(_.int(3))
    val f = rec(9) { w => w.int(0); w.int(0); w.double(1); w.short(0); w.bytes(exp) }
    val group = rec(426) { w => (0 until 4).foreach(_ => w.int(0)); w.byte(0); w.bytes(code) }
    val data = sheet(row(0) ++ meta ++ f ++ group)
    XlsbRowReader
      .rows[IO](
        "sheet",
        resource(data),
        _ => None,
        XlsbFormula.Context(),
        Vector(Font.default),
        1,
        cfg,
        dynamicMetadata = Map(3 -> com.tjclp.xl.cells.ArrayMode.Dynamic())
      )
      .compile
      .toList
      .map { rows =>
        assertEquals(
          rows.map(_.cells(0)),
          List(
            CellValue.Formula(
              "1",
              Some(CellValue.Number(1)),
              FormulaKind.dynamicArray(CellRange(anchor, anchor))
            )
          )
        )
      }
  }

  test("unselected large cell payloads are discarded in bounded reads") {
    val big = rec(6) { w => w.int(0); w.int(0); w.wideString("x" * 30000) }
    val b = sheet(row(0) ++ big ++ rk(1, 123))
    val in = new FilterInputStream(new ByteArrayInputStream(b)) {
      override def read(bytes: Array[Byte], off: Int, len: Int): Int =
        assert(len <= 8192, s"requested $len bytes in one read")
        super.read(bytes, off, len)
    }
    val r = CellRange(ARef.from0(1, 0), ARef.from0(1, 0))
    rows(Resource.fromAutoCloseable(IO.pure(in: InputStream)), Some(r)).compile.toList.map(values =>
      assertEquals(values.flatMap(_.cells.values), List(CellValue.Number(123)))
    )
  }
