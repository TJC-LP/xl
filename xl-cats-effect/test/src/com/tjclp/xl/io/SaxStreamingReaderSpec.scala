package com.tjclp.xl.io

import java.io.ByteArrayInputStream
import java.nio.charset.StandardCharsets.UTF_8

import cats.effect.IO
import munit.CatsEffectSuite

import com.tjclp.xl.cells.CellValue

class SaxStreamingReaderSpec extends CatsEffectSuite:
  private def rows(body: String) =
    val xml = s"<worksheet><sheetData>$body</sheetData></worksheet>"
    SaxStreamingReader.parseWorksheetStream[IO](new ByteArrayInputStream(xml.getBytes(UTF_8)), None)

  test("integer decoding preserves numeric scale and precision including split SAX text") {
    val numbers = List(
      "0",
      "00042",
      "999999999999999999",
      "1000000000000000000",
      "12345678901234567890123456789012345678901234",
      "123.400",
      "1.23E-8",
      "-42",
      "+001"
    )
    val body = numbers.zipWithIndex.map { (n, i) =>
      val text = n.take(1) + "<![CDATA[" + n.drop(1) + "]]>"
      s"""<row><c t="n" s="7" r="aa${i + 1}"><v>$text</v></c></row>"""
    }.mkString
    rows(body).compile.toList.map { parsed =>
      assertEquals(parsed.map(_.rowIndex), numbers.indices.map(_ + 1).toList)
      parsed.zip(numbers).foreach { (row, raw) =>
        val n = BigDecimal(raw)
        assertEquals(row.cellStyles, Map(26 -> 7))
        row.cells.get(26) match
          case Some(CellValue.Number(v)) =>
            assertEquals(v, n)
            assertEquals(v.scale, n.scale)
            assertEquals(v.mc, n.mc)
          case other => fail(s"Expected a number for $raw, found $other")
      }
    }
  }

  test("a malformed number falls back to text only for untyped cells") {
    rows("""<row r="1"><c r="A1" t="n" s="1"><v>?</v></c><c r="B1"><v>?</v></c>
      <c r="C1" t="b"><v>TrUe</v></c><c r="D1"><v>1</v></c></row>""").compile.toList.map { parsed =>
      val expected =
        Map(1 -> CellValue.Text("?"), 2 -> CellValue.Bool(true), 3 -> CellValue.Number(1))
      assertEquals(parsed, List(RowData(1, expected)))
    }
  }

  test("the first row is delivered immediately and subsequent immutable batches stay independent") {
    val body = (1 to 4096).iterator.map { i =>
      val cells = (0 until (i % 11)).iterator.map { j =>
        s"""<c r="${('A' + j).toChar}$i" s="$i"><v>$i</v></c>"""
      }.mkString
      s"""<row r="$i">$cells</row>"""
    }.mkString
    rows(body).chunks.compile.toVector.map { chunks =>
      assertEquals(chunks.headOption.map(_.size), Some(1))
      assert(chunks.exists(_.size > 1))
      val all = chunks.flatMap(_.toVector)
      assertEquals(all.size, 4096)
      all.zipWithIndex.foreach { (row, index) =>
        val i = index + 1
        val cols = 0 until (i % 11)
        assertEquals(row.rowIndex, i)
        assertEquals(row.cells, cols.map(_ -> CellValue.Number(i)).toMap)
        assertEquals(row.cellStyles, cols.map(_ -> i).toMap)
      }
    }
  }

  test("long inline strings limit the number of rows queued in a batch") {
    val text = "x" * 32767
    val body = (1 to 64).iterator.map { i =>
      s"""<row r="$i"><c r="A$i" t="inlineStr"><is><t>$text</t></is></c></row>"""
    }.mkString
    rows(body).chunks.map(_.size).compile.toList.map { sizes =>
      assertEquals(sizes.sum, 64)
      assert(sizes.forall(_ <= 9))
    }
  }

  test("stopping after the first row closes an input whose next read ignores interruption") {
    import java.util.concurrent.{CountDownLatch, TimeUnit}
    // Cover the prolog probe and at least one SAX input buffer before blocking.
    val prefix = ("""<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row>""" + " " * 65536)
      .getBytes(UTF_8)
    val blocked = new CountDownLatch(1)
    val closed = new CountDownLatch(1)
    val input = new ByteArrayInputStream(prefix):
      @scala.annotation.tailrec
      private def waitForClose(): Int =
        val ready =
          try Some(closed.await(5, TimeUnit.SECONDS))
          catch case _: InterruptedException => None
        ready match
          case None => waitForClose()
          case _ => -1
      override def read(bytes: Array[Byte], offset: Int, len: Int): Int =
        val n = super.read(bytes, offset, len)
        if n >= 0 then n
        else
          blocked.countDown()
          waitForClose()
      override def close(): Unit = closed.countDown()
    SaxStreamingReader
      .parseWorksheetStream[IO](input, None)
      .evalTap(_ => IO.blocking(assert(blocked.await(5, TimeUnit.SECONDS))))
      .take(1)
      .compile
      .drain
      .flatMap(_ => IO(assertEquals(closed.getCount, 0L)))
  }
