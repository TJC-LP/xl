package com.tjclp.xl.io.streaming
import java.io.{ByteArrayInputStream, FilterInputStream, InputStream}
import java.util.concurrent.atomic.AtomicBoolean
import cats.effect.{IO, Resource}
import munit.CatsEffectSuite
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.error.XLError
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.{Biff12Out, XlsbFormula}

class XlsbTableCatalogSpec extends CatsEffectSuite:
  private def rec(id: Int)(f: Biff12Out => Unit) =
    Biff12Out.encode(_.record(id, Biff12Out.encode(f)))
  private val header = rec(343) { p =>
    p.int(0); p.int(99); p.int(1); p.int(2); p.int(0); p.int(37); p.int(1); p.int(0)
    p.bytes(Array.fill(32)(0.toByte)); p.wideString("SalesInternal"); p.wideString("Sales")
  }
  private def column(id: Int, name: String) = rec(347) { p =>
    p.int(id); p.bytes(Array.fill(20)(0.toByte)); p.int(-1); p.wideString(name); p.int(-1)
  }
  private val preamble =
    rec(37)(_.int(0)) ++ rec(3072)(_.bytes(new Array[Byte](16))) ++ rec(38)(_ => ())
  private val prefix =
    preamble ++ header ++ rec(345)(_.int(2)) ++ column(40, "Item") ++ rec(348)(_ => ())
  test(
    "collector preserves source table ID and physical column order, stopping before table details"
  ) {
    val middle = rec(351)(_.bytes(new Array[Byte](100000)))
    val content = prefix ++ middle ++ column(3, "Gross sales")
    val closed = new AtomicBoolean()
    val stream = new FilterInputStream(new ByteArrayInputStream(content ++ Array[Byte](-1, -1))) {
      private var readSoFar = 0
      override def read(): Int = {
        assert(readSoFar < content.length); readSoFar += 1; super.read()
      }
      override def read(b: Array[Byte], off: Int, n: Int): Int = {
        assert(n <= 8192, s"bulk read $n too large");
        assert(
          n == 0 || readSoFar < content.length,
          s"read after final column: $readSoFar of ${content.length}"
        );
        val count = super.read(b, off, n);
        readSoFar += count; count
      }
      override def close(): Unit = { closed.set(true); super.close() }
    }
    XlsbTableCatalog
      .readHeader(
        "table",
        "Ledger",
        Resource.fromAutoCloseable(IO.pure(stream: InputStream)),
        ReaderConfig()
      )
      .map { r =>
        assertEquals(
          r,
          Right(
            37 -> XlsbFormula.Table(
              "Ledger",
              "SalesInternal",
              "Sales",
              CellRange(ARef.from0(1, 0), ARef.from0(2, 99)),
              Vector("Item", "Gross sales")
            )
          )
        )
        assert(closed.get())
      }
  }
  test("missing columns, duplicate captions, limits and ambiguous catalogs are reported") {
    def parse(b: Array[Byte], cfg: ReaderConfig = ReaderConfig()) =
      XlsbTableCatalog.readHeaderOf("t", "One", new ByteArrayInputStream(b), cfg)
    assert(parse(prefix ++ rec(346)(_ => ())).isLeft)
    assert(parse(prefix ++ column(99, "item")).isLeft)
    assert(
      parse(prefix, ReaderConfig(maxUncompressedSize = 3)).left.toOption
        .exists(_.isInstanceOf[XLError.SecurityError])
    )
    val built = parse(prefix ++ column(9, "col")).fold(e => fail(e.message), identity)
    assert(XlsbTableCatalog.index(Vector(built, built)).isLeft)
    assert(XlsbTableCatalog.index(Vector(built, (50, built._2))).isLeft)
  }
