package com.tjclp.xl.io

import java.io.ByteArrayInputStream
import java.nio.file.{FileSystems, Files, Path}
import scala.jdk.CollectionConverters.*
import scala.util.Using
import cats.effect.IO
import cats.effect.unsafe.implicits.global
import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.{XLError, XLException, XLResult}
import com.tjclp.xl.io.streaming.XlsbRowReader
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.{Biff12, Biff12Out}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook

class XlsbDimensionValidationSpec extends FunSuite:
  private def ok[A](r: XLResult[A]) = r.fold(e => fail(e.message), identity)
  private val cases = Vector(
    "short" -> Vector(0, 0),
    "overlong" -> Vector(0, 0, 0, 0, 0),
    "inverted row" -> Vector(5, 2, 0, 0),
    "missing column" -> Vector(0, 0, 0, 16384)
  )
  cases.foreach { (testName, fields) =>
    test(s"$testName BrtWsDim is rejected consistently before any values or converted output") {
      val dir = Files.createTempDirectory("xlsb-bounds-contract-")
      try
        val src = dir.resolve("book.xlsb"); val dst = dir.resolve("converted.xlsx")
        Excel.write(
          Workbook(
            Vector(Sheet(SheetName.unsafe("Sheet1")).put(ARef.from0(0, 0), CellValue.Number(42)))
          ),
          src.toString
        )
        val sheet = Using.resource(FileSystems.newFileSystem(src)) { fs =>
          val p = fs.getPath("/xl/worksheets/sheet1.bin")
          val bytes = Biff12Out.encode(o =>
            ok(Biff12.foldFrames("sheet", Files.readAllBytes(p), ()) { (_, r) =>
              o.record(
                r.kind,
                if r.kind == 148 then Biff12Out.encode(q => fields.foreach(q.int))
                else r.payloadBytes
              )
              Right(())
            })
          )
          Files.write(p, bytes); bytes
        }
        val excel = ExcelIO.instance[IO]
        val stream = excel
          .readStreamByIndex(src, 1)
          .compile
          .toVector
          .attempt
          .unsafeRunSync()
          .left
          .toOption
          .collect { case e: XLException => e.error }
        val probe = XlsbRowReader
          .dimensionOf(
            "xl/worksheets/sheet1.bin",
            new ByteArrayInputStream(sheet),
            ReaderConfig.default
          )
          .left
          .toOption
        val failures = Vector(
          excel.readR(src).unsafeRunSync().left.toOption,
          Excel.readXlsbValues(src.toString).left.toOption,
          stream,
          probe,
          WorkbookConversion
            .convert[IO](src, dst, WorkbookConversion.Policy.Strict)
            .unsafeRunSync()
            .left
            .toOption
        )
        failures.foreach {
          case Some(XLError.ParseError(location, reason)) =>
            assert(location.contains("sheet1.bin"), location); assert(reason.nonEmpty)
          case o => fail(s"expected a worksheet parse error; got $o")
        }
        assert(!Files.exists(dst))
      finally
        Using.resource(Files.walk(dir))(
          _.iterator.asScala.toVector.reverse.foreach(Files.deleteIfExists)
        )
    }
  }
