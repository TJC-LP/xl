package com.tjclp.xl.io

import java.nio.ByteBuffer
import java.nio.ByteOrder
import java.nio.file.{Files, Path}
import java.util.zip.ZipFile
import scala.jdk.CollectionConverters.*
import scala.util.Using

import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite

import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.TestFixtures
import com.tjclp.xl.ooxml.xlsb.Biff12

class XlsbEditSpec extends CatsEffectSuite:
  private val excel = ExcelIO.instance[IO]
  private def output = Resource.make(IO.blocking(Files.createTempFile("xl-edited-", ".xlsb")))(
    path => IO.blocking(Files.deleteIfExists(path)).void
  )
  private def entries(path: Path) = Using.resource(new ZipFile(path.toFile)) { zip =>
    zip.entries.asScala.map { e =>
      e.getName -> Using.resource(zip.getInputStream(e))(_.readAllBytes().toVector)
    }.toMap
  }

  test(
    "update an input, relocate the existing binary index, preserve formulas and every unrelated part"
  ) {
    val source = TestFixtures.copyToTemp("poi-sample.xlsb")
    (output, output).tupled.use { (dest, second) =>
      for
        result <- excel.readXlsb(source)
        wb = result.fold(e => fail(e.message), identity)
        edited = wb.put(wb.sheets(0).put(ref"B1", CellValue.Number(1000)))
        saved <- excel.writeR(edited, dest)
        repeated <- excel.writeR(edited, second)
        read <- excel.readXlsbValues(dest)
      yield
        assertEquals(saved, Right(()))
        assertEquals(repeated, Right(()))
        assertEquals(Files.mismatch(dest, second), -1L)
        assertEquals(read.map(_.sheets(0)(ref"B1").value), Right(CellValue.Number(1000)))
        val original = entries(source)
        val updated = entries(dest)
        assertEquals(updated.keySet, original.keySet)
        assertEquals(
          updated.keysIterator.filter(k => updated(k) != original(k)).toSet,
          Set("xl/worksheets/sheet1.bin", "xl/worksheets/binaryIndex1.bin", "xl/workbook.bin")
        )
        val sheet = updated("xl/worksheets/sheet1.bin").toArray
        val firstInRow = Biff12
          .fold("sheet", sheet, 129, 130, Vector.empty[Int]) { (xs, r) =>
            if r.kind == 7 then r.int(0).map(col => if col == 0 then xs :+ r.frameOffset else xs)
            else Right(xs)
          }
          .fold(e => fail(e.message), identity)
        val offsets = Biff12
          .foldFrames(
            "index",
            updated("xl/worksheets/binaryIndex1.bin").toArray,
            Vector.empty[Int]
          ) { (xs, r) =>
            if r.kind != 40 then Right(xs)
            else
              val p = ByteBuffer.wrap(r.payloadBytes).order(ByteOrder.LITTLE_ENDIAN)
              val rows = Integer.bitCount(p.getInt(0))
              val base = p.getLong(4)
              Right(Vector.tabulate(rows)(i => (base + p.getInt(12 + 2 * rows + 4 * i)).toInt))
          }
          .fold(e => fail(e.message), identity)
        assertEquals(offsets, firstInRow)
    }
  }
