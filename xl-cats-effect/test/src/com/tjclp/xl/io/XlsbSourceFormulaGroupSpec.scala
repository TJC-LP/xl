package com.tjclp.xl.io

import java.net.URI
import java.nio.file.{FileSystems, Files, Path}
import java.nio.{ByteBuffer, ByteOrder}
import java.util.zip.ZipFile
import scala.jdk.CollectionConverters.*
import scala.util.Using
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite
import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.{Cell, CellValue, FormulaKind}
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.xlsb.{Biff12, Biff12Out, XlsbFormula, XlsbWriter}
import com.tjclp.xl.sheets.{CellStore, Sheet}
import com.tjclp.xl.workbooks.Workbook

class XlsbSourceFormulaGroupSpec extends CatsEffectSuite:
  private val excel = ExcelIO.instance[IO]
  private val name = SheetName.unsafe("Data")
  private def ref(col: Int, row: Int) = ARef.from1(col, row)
  private def ok[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)
  private def temp[A](f: Path => IO[A]): IO[A] = Resource
    .make(IO.blocking(Files.createTempDirectory("xl-bin-group-")))(d =>
      IO.blocking {
        Using.resource(Files.walk(d))(
          _.iterator().asScala.toVector.reverse.foreach(Files.deleteIfExists)
        );
        ()
      }
    )
    .use(f)
  private def part(p: Path, n: String) = Using.resource(new ZipFile(p.toFile))(z =>
    Using.resource(z.getInputStream(z.getEntry(n)))(_.readAllBytes())
  )
  private def count(p: Path, k: Int) = ok(
    Biff12.fold("sheet", part(p, "xl/worksheets/sheet1.bin"), 129, 130, 0)((n, r) =>
      Right(n + (if r.kind == k then 1 else 0))
    )
  )
  private def sharedSource(file: Path): Unit =
    val rows = Vector(1, 2, 3, 8, 9)
    val cells = rows.flatMap(i =>
      Vector(
        Cell(ref(1, i), CellValue.Formula(s"B$i+2", Some(CellValue.Number(i + 2)))),
        Cell(ref(2, i), CellValue.Number(i))
      )
    )
    Files.write(file, ok(XlsbWriter.writeToBytes(Workbook(Sheet(name, CellStore.from(cells))))))
    Using.resource(FileSystems.newFileSystem(file)) { fs =>
      val p = fs.getPath("/xl/worksheets/sheet1.bin"); val input = Files.readAllBytes(p)
      var row = 0
      val output = Biff12Out.encode { out =>
        ok(Biff12.foldFrames("sheet", input, ()) { (_, r) =>
          if r.kind == 0 then row = ok(r.int(0))
          if r.kind == 9 && ok(r.int(0)) == 0 then
            val first = if row < 3 then 0 else 7
            val anchor = ref(1, first + 1)
            val pointer = Biff12Out.encode(p => {
              p.int(5); p.byte(1); p.int(first); p.int(4); p.int(0)
            })
            out.record(9, r.payloadBytes.take(18) ++ pointer)
            if first == row then
              val code = ok(XlsbFormula.encode(s"B${row + 1}+2", anchor, shared = true))
              out.record(
                427,
                Biff12Out.encode(p => {
                  p.int(first); p.int(if first == 0 then 2 else 8); p.int(0); p.int(0);
                  p.bytes(code)
                })
              )
          else out.record(r.kind, r.payloadBytes)
          Right(())
        })
      }
      Files.write(p, output); ()
    }

  test(
    "overwriting one member splits just that source shared group and preserves every other formula/cache"
  ) {
    temp { dir =>
      val src = dir.resolve("source.xlsb"); val dest = dir.resolve("edited.xlsb")
      for
        _ <- IO.blocking(sharedSource(src))
        b <- excel.read(src)
        _ = assertEquals(
          b.sheets(0)(ref(1, 2)).value,
          CellValue.Formula("B2+2", Some(CellValue.Number(4)))
        )
        _ <- excel.write(b.put(b.sheets(0).put(ref(1, 2), CellValue.Number(71))), dest)
        after <- excel.read(dest)
      yield
        assertEquals(count(src, 427), 2); assertEquals(count(dest, 427), 1)
        assertEquals(after.sheets(0)(ref(1, 2)).value, CellValue.Number(71))
        Seq(1, 3, 8, 9).foreach(i =>
          assertEquals(
            after.sheets(0)(ref(1, i)).value,
            CellValue.Formula(s"B$i+2", Some(CellValue.Number(i + 2)))
          )
        )
    }
  }

  test("create a dynamic group on a source without metadata, then release its anchor") {
    temp { dir =>
      val src = dir.resolve("source.xlsb"); val next = dir.resolve("array.xlsb");
      val last = dir.resolve("released.xlsb")
      val extent = CellRange(ref(3, 2), ref(3, 4)); val kind = FormulaKind.dynamicArray(extent)
      for
        _ <- IO.blocking(Files.write(src, ok(XlsbWriter.writeToBytes(Workbook(Sheet(name))))))
        b <- excel.read(src)
        // A legacy built-in expression tests the group/metadata layer independently of future names.
        f = CellValue.Formula("1+2", Some(CellValue.Number(3)), kind)
        _ <- excel.write(
          b.put(b.sheets(0).put(extent.start, f).put(ref(3, 3), CellValue.Number(4))),
          next
        )
        group <- excel.read(next)
        _ = assertEquals(group.sheets(0)(extent.start).value, f)
        _ = assertEquals(count(next, 426), 1)
        _ = assertEquals(count(next, 49), 1)
        _ <- excel.write(group.put(group.sheets(0).put(extent.start, CellValue.Number(22))), last)
        freed <- excel.read(last)
      yield
        assertEquals(count(last, 426), 0); assertEquals(count(last, 49), 0)
        assertEquals(freed.sheets(0)(extent.start).value, CellValue.Number(22))
        assertEquals(freed.sheets(0)(ref(3, 3)).value, CellValue.Number(4))
    }
  }
