package com.tjclp.xl.io.streaming

import java.nio.file.{FileSystems, Files, Path}
import java.util.zip.ZipFile
import scala.jdk.CollectionConverters.*
import scala.util.Using
import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.io.XlsbStreamEdits
import com.tjclp.xl.ooxml.xlsb.{Biff12, Biff12Out, XlsbStyles, XlsbWriter}
import com.tjclp.xl.sheets.{CellStore, Sheet}
import com.tjclp.xl.styles.{CellStyle, StyleRegistry}
import com.tjclp.xl.styles.font.Font
import com.tjclp.xl.workbooks.Workbook

class XlsbStreamDescentSpec extends FunSuite:
  private def ok[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)
  private def extension(t: Int, b: Array[Byte]) = Biff12Out.encode { o =>
    o.record(37, Array[Byte](1, 0, 2, 14, 0, -128)); o.record(t, b); o.record(38)
  }
  private def px(n: Int) = Biff12Out.encode(_.short(n))

  test(
    "insertions reuse available font metrics; existing before-row envelopes remain attached to their original rows"
  ) {
    val dir = Files.createTempDirectory("xl-desc-"); val source = dir.resolve("old.xlsb");
    val dest = dir.resolve("new.xlsb")
    try
      val large = CellStyle.default.withFont(Font.default.copy(sizePt = 22))
      val (reg, id) = StyleRegistry.default.register(large)
      val sheet = Sheet(
        SheetName.unsafe("Data"),
        CellStore.from(
          Vector(
            Cell(ARef.from0(0, 0), CellValue.Number(10)),
            Cell(ARef.from0(0, 2), CellValue.Number(20), Some(id))
          )
        ),
        styleRegistry = reg
      )
      Files.write(source, ok(XlsbWriter.writeToBytes(Workbook(sheet))))
      val xf = Using.resource(FileSystems.newFileSystem(source)) { fs =>
        def change(p: String)(f: (Biff12.Record, Biff12Out) => Unit): Unit =
          val file = fs.getPath(p); val input = Files.readAllBytes(file)
          Files.write(
            file,
            Biff12Out.encode { o =>
              ok(Biff12.foldFrames(p, input, ()) { (_, r) => f(r, o); Right(()) })
            }
          );
          ()
        change("/xl/styles.bin") { (r, o) =>
          if r.kind == 612 then o.bytes(extension(1025, Array.emptyByteArray));
          o.record(r.kind, r.payloadBytes)
        }
        change("/xl/worksheets/sheet1.bin") { (r, o) =>
          if r.kind == 145 then {
            o.bytes(extension(1045, px(7))); o.record(485, Array.fill[Byte](12)(0))
          }
          if r.kind == 0 then o.bytes(extension(1024, px(if ok(r.int(0)) == 0 then 7 else 13)))
          o.record(r.kind, r.payloadBytes)
        }
        ok(XlsbStyles.read("styles", Files.readAllBytes(fs.getPath("/xl/styles.bin")))).cellStyles
          .indexWhere(_.font.sizePt == 22)
      }
      assert(xf > 0)
      val patch = XlsbStreamEdits.SheetPatch(
        "Data",
        Map(
          ARef.from0(0, 1) -> StreamingTransform.CellPatch
            .SetStyleAndValue(xf, CellValue.Number(15)),
          ARef.from0(0, 3) -> StreamingTransform.CellPatch.SetValue(CellValue.Number(25))
        )
      )
      ok(XlsbStreamEdits(source, dest, Vector(patch)))
      Using.resource(new ZipFile(dest.toFile)) { z =>
        val bytes =
          Using.resource(z.getInputStream(z.getEntry("xl/worksheets/sheet1.bin")))(_.readAllBytes())
        val events = ok(Biff12.foldFrames("sheet", bytes, Vector.empty[(Int, Int)]) { (v, r) =>
          r.kind match
            case 0 => r.int(0).map(n => v :+ (0 -> n))
            case 1024 => r.byte(0).map(n => v :+ (1024 -> n))
            case _ => Right(v)
        })
        assertEquals(
          events,
          Vector(1024 -> 7, 0 -> 0, 1024 -> 13, 0 -> 1, 1024 -> 13, 0 -> 2, 1024 -> 7, 0 -> 3)
        )
      }
    finally
      Using.resource(Files.walk(dir))(
        _.iterator.asScala.toVector.reverse.foreach(Files.deleteIfExists)
      )
  }
