package com.tjclp.xl.io

import java.nio.file.Files
import java.util.zip.ZipFile
import scala.collection.immutable.ArraySeq
import scala.util.Using

import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite

import com.tjclp.xl.cells.{CellValue, Comment, Hyperlink}
import com.tjclp.xl.charts.{Chart, DataRef, Series}
import com.tjclp.xl.drawings.{Drawing, DrawingAnchor, ImageData, ImageFormat}
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.TestFixtures
import com.tjclp.xl.tables.{TableColumn, TableSpec}

class XlsbObjectEditsSpec extends CatsEffectSuite:
  private val excel = ExcelIO.instance[IO]
  private def dest = Resource.make(IO.blocking(Files.createTempFile("xl-objects-", ".xlsb")))(p =>
    IO.blocking(Files.deleteIfExists(p)).void
  )
  private def saved(v: com.tjclp.xl.error.XLResult[Unit]): Unit =
    v.fold(e => fail(e.message), identity)

  test(
    "normal binary saves add, edit, and remove source tables/charts/pictures in the same transaction as a cell and a note"
  ) {
    val source = TestFixtures.copyToTemp("poi-sample.xlsb")
    val image = Using.resource(new ZipFile(TestFixtures.copyToTemp("image.xlsx").toFile)) { z =>
      import scala.jdk.CollectionConverters.*
      val entry = z
        .entries()
        .asScala
        .find(_.getName.startsWith("xl/media/"))
        .getOrElse(fail("missing image fixture"))
      ImageData(
        ArraySeq.unsafeWrapArray(Using.resource(z.getInputStream(entry))(_.readAllBytes())),
        ImageFormat.Png
      )
    }
    (dest, dest, dest).tupled.use { (first, second, third) =>
      for
        sourceBook <- excel.read(source)
        original = sourceBook.sheets(0)
        base = original
          .put(ref"H1", CellValue.Text("Region"))
          .put(ref"I1", CellValue.Text("Value"))
          .put(ref"H2", CellValue.Text("East"))
          .put(ref"I2", CellValue.Number(50))
        table = TableSpec(
          "RegionalSales",
          "RegionalSales",
          ref"H1:I4",
          Vector(TableColumn(1, "Region"), TableColumn(2, "Value"))
        )
        chart = Chart
          .bar(
            Vector(
              Series(
                DataRef(base.name, ref"I2:I4"),
                categories = Some(DataRef(base.name, ref"H2:H4"))
              )
            ),
            title = Some("By region")
          )
          .fold(e => fail(e.message), identity)
        picture = Drawing.Picture(DrawingAnchor.over(ref"L12:P20"), image, "Logo", "Fixture logo")
        added = base
          .withTable(table)
          .copy(drawings =
            base.drawings ++ Vector(
              Drawing.ChartFrame(DrawingAnchor.over(ref"L1:P10"), chart, "Region chart"),
              picture
            )
          )
          .comment(ref"I2", Comment.plainText("Reviewed", Some("Sam")))
        put <- excel.writeXlsb(sourceBook.put(added), first)
        _ = saved(put)
        loaded <- excel.read(first)
        s = loaded.sheets(0)
        _ = assertEquals(s.tables(table.name), table)
        _ = assertEquals(s.charts.map(_.chart.title), Vector(Some("By region")))
        _ = assert(s.drawings.exists {
          case p: Drawing.Picture => p.image.sha256 == image.sha256; case _ => false
        })
        _ = assertEquals(s.getComment(ref"I2").map(_.text.toPlainText), Some("Reviewed"))
        newT = table.copy(
          name = "RenamedSales",
          displayName = "RenamedSales",
          columns = Vector(TableColumn(1, "Region"), TableColumn(2, "Amount"))
        )
        f = s.charts(0)
        edited = s
          .removeTable(table.name)
          .withTable(newT)
          .put(ref"I1", CellValue.Text("Amount"))
          .copy(drawings = Vector(f.copy(chart = f.chart.copy(title = Some("Reviewed sales")))))
        put2 <- excel.writeXlsb(loaded.put(edited), second)
        _ = saved(put2)
        reread <- excel.read(second)
        _ = assertEquals(reread.sheets(0).tables.keySet, Set("RenamedSales"))
        _ = assertEquals(reread.sheets(0).charts.map(_.chart.title), Vector(Some("Reviewed sales")))
        _ = assert(reread.sheets(0).drawings.forall {
          case _: Drawing.Picture => false; case _ => true
        })
        clear = reread.sheets(0).removeTable(newT.name).copy(drawings = Vector.empty)
        delete <- excel.writeXlsb(reread.put(clear), third)
        _ = saved(delete)
        finalBook <- excel.read(third)
      yield
        assert(finalBook.sheets(0).drawings.isEmpty)
        assert(finalBook.sheets(0).tables.isEmpty)
        assertEquals(
          finalBook.sheets(0).getComment(ref"I2").map(_.text.toPlainText),
          Some("Reviewed")
        )
        assertEquals(finalBook.sheets(1).cells, sourceBook.sheets(1).cells)
    }
  }
