package com.tjclp.xl.integration

import java.nio.file.{Files, Path}
import scala.jdk.CollectionConverters.*
import scala.util.Using
import cats.effect.IO
import cats.effect.unsafe.implicits.global
import munit.FunSuite
import com.tjclp.xl.cells.{CellValue, FormulaKind}
import com.tjclp.xl.io.{Excel, WorkbookConversion}

class XlsbDdeConversionSpec extends FunSuite:
  test(
    "Excel market quotes keep the item slot, spelling and stored value through strict conversion"
  ) {
    val dir = Files.createTempDirectory("xl-dde-market-")
    try
      val source = dir.resolve("source.xlsb")
      val xml = dir.resolve("converted.xlsx")
      val output = dir.resolve("restored.xlsb")
      Using.resource(
        Option(getClass.getResourceAsStream("/fixtures/sheetjs-market-data.xlsb"))
          .getOrElse(fail("missing market-data fixture"))
      )(in => Files.copy(in, source))
      def items(p: Path) =
        val sheets = Excel.read(p.toString).sheets
        sheets.flatMap { sheet =>
          sheet.cells.iterator.flatMap { cell =>
            cell.value match
              case f: CellValue.Formula =>
                assert(!f.kind.isInstanceOf[FormulaKind.OpaqueBinary])
                Option.when(f.expression.startsWith("[1]!'") || f.expression.startsWith("[2]!'"))(
                  (sheet.name, cell.ref) -> (f.expression, f.cachedValue)
                )
              case _ => None
          }
        }.toMap
      val expected = items(source)
      assertEquals(expected.size, 1399)
      for (from, to) <- Vector(source -> xml, xml -> output) do
        val report =
          WorkbookConversion.convert[IO](from, to, WorkbookConversion.Policy.Strict).unsafeRunSync()
        assert(report.isRight, report.toString)
        assertEquals(items(to), expected)
    finally
      Using.resource(Files.walk(dir))(
        _.iterator.asScala.toVector.reverse.foreach(Files.deleteIfExists)
      )
  }
