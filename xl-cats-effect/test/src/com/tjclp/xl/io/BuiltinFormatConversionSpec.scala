package com.tjclp.xl.io

import java.nio.file.{Files, Path}
import java.nio.charset.StandardCharsets.UTF_8
import java.util.zip.{ZipFile, ZipOutputStream, ZipEntry}
import scala.util.Using
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.numfmt.NumFmt
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.sheets.styleSyntax.withCellStyle
import com.tjclp.xl.workbooks.Workbook
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.{TestFixtures, XmlSecurity}
import com.tjclp.xl.ooxml.xlsb.{Biff12, XlsbWriter, XlsbStyles}

class BuiltinFormatConversionSpec extends CatsEffectSuite:
  private def ok[A](x: XLResult[A]): A = x.fold(e => fail(e.message), identity)
  private def temp(ext: String) = Resource.make(
    IO.blocking(Files.createTempFile("xl-builtin-", ext))
  )(p => IO.blocking(Files.deleteIfExists(p)).void)
  private val api = ExcelIO.instance[IO]
  private def part(path: Path, n: String) = Using.resource(new ZipFile(path.toFile))(z =>
    Using.resource(z.getInputStream(z.getEntry(n)))(_.readAllBytes())
  )
  private def save(p: Path, parts: Vector[(String, Array[Byte])]): Unit =
    Using.resource(new ZipOutputStream(Files.newOutputStream(p))) { out =>
      parts.foreach { (n, b) => out.putNextEntry(new ZipEntry(n)); out.write(b); out.closeEntry() }
    }
  private val nativeSource = Using.resource(
    getClass.getResourceAsStream("/fixtures/poi-testVarious-styles.bin")
  )(_.readAllBytes())
  private val original = ok(XlsbStyles.read("POI testVarious styles.bin", nativeSource))
  private val accounting = original.cellStyles(1)
  private val b4 = ARef.from0(1, 3); private val c4 = ARef.from0(2, 3)
  private val d4 = ARef.from0(3, 3)

  private def shortBlank(bytes: Array[Byte]): Array[Byte] =
    val records = ok(
      Biff12.foldFrames("sheet", bytes, Vector.empty[Biff12.Record])((all, r) => Right(all :+ r))
    )
    com.tjclp.xl.ooxml.xlsb.Biff12Out.encode { out =>
      records.foreach(r =>
        if r.kind == 1 && ok(r.int(0)) == 3 then out.record(12, r.payloadBytes.drop(4))
        else out.record(r.kind, r.payloadBytes)
      )
    }

  private case class Layout(cells: Map[String, (Boolean, Int)], formats: Map[Int, String])
  private def layout(p: Path): Layout =
    if p.toString.endsWith(".xlsb") then
      val styles = ok(XlsbStyles.read("styles", part(p, "xl/styles.bin")))
      val cells = ok(
        Biff12.fold(
          "sheet",
          part(p, "xl/worksheets/sheet1.bin"),
          129,
          130,
          (-1, -1, Map.empty[String, (Boolean, Int)])
        ) { case ((row, previous, out), r) =>
          if r.kind == 0 then r.int(0).map(i => (i, -1, out))
          else if row >= 0 && ((r.kind >= 1 && r.kind <= 18) || r.kind == 62) then
            val short = r.kind >= 12 && r.kind <= 18
            for
              c <- if short then Right(previous + 1) else r.int(0)
              h <- r.int(if short then 0 else 4)
            yield (
              row,
              c,
              out.updated(
                ARef.from0(c, row).toA1,
                (r.kind == 1 || r.kind == 12, styles.cellStyles(h & 0xffffff).numFmtId.getOrElse(0))
              )
            )
          else Right((row, previous, out))
        }
      )._3
      Layout(cells, styles.customNumFmts.map((i, f) => i -> NumFmt.formatCode(f)).toMap)
    else
      def xml(n: String) = ok(XmlSecurity.parseSafe(new String(part(p, n), UTF_8), n))
      val style = xml("xl/styles.xml");
      val ids = (style \ "cellXfs" \ "xf").map(x => (x \@ "numFmtId").toInt)
      val cells = (xml("xl/worksheets/sheet1.xml") \\ "c").map { c =>
        (c \@ "r") -> (
          (c \ "v").isEmpty && (c \ "f").isEmpty && (c \ "is").isEmpty,
          ids((c \@ "s").toIntOption.getOrElse(0))
        )
      }.toMap
      Layout(
        cells,
        (style \ "numFmts" \ "numFmt")
          .map(n => (n \@ "numFmtId").toInt -> (n \@ "formatCode"))
          .toMap
      )

  test(
    "the POI localized accounting declaration keeps ID 44 on a numeric cell and a physical style-only cell in both formats"
  ) {
    val code = NumFmt.formatCode(accounting.numFmt)
    assertEquals(accounting.numFmtId, Some(44))
    val s = Sheet(SheetName.unsafe("mySheet1"))
      .put(b4, CellValue.Number(123))
      .withCellStyle(b4, accounting)
      .withCellStyle(c4, accounting)
      .withCellStyle(d4, accounting)
    (temp(".xlsb"), temp(".xlsx"), temp(".xlsb")).tupled.use { (src, xml, back) =>
      for
        _ <- IO.blocking {
          val parts = ok(XlsbWriter.parts(Workbook(s)))
          save(
            src,
            parts.map {
              case ("xl/styles.bin", _) => "xl/styles.bin" -> nativeSource
              case ("xl/worksheets/sheet1.bin", bytes) =>
                "xl/worksheets/sheet1.bin" -> shortBlank(bytes);
              case x => x
            }
          )
          assertEquals(layout(src).cells(b4.toA1), false -> 44);
          assertEquals(layout(src).cells(c4.toA1), true -> 44)
        }
        f <- WorkbookConversion.convert[IO](src, xml); _ = assertEquals(ok(f).losses, Vector.empty)
        r <- WorkbookConversion.convert[IO](xml, back); _ = assertEquals(ok(r).losses, Vector.empty)
      yield Vector(xml, back).foreach { p =>
        val seen = layout(p); assertEquals(seen.cells(b4.toA1), false -> 44);
        assertEquals(seen.cells(c4.toA1), true -> 44)
        assertEquals(seen.cells(d4.toA1), true -> 44)
        assertEquals(seen.formats.get(44), Some(code))
      }
    }
  }

  for ext <- List(".xlsx", ".xlsb") do
    test(
      s"$ext keeps undeclared built-ins distinct from a custom format with the same text and other currency built-ins"
    ) {
      val fallback = NumFmt.fromId(44).getOrElse(fail("accounting format"))
      val values = Vector(
        CellStyle.default.withNumFmtId(44, fallback),
        CellStyle.default.withNumFmt(fallback),
        CellStyle.default.withNumFmtId(5, NumFmt.Currency),
        CellStyle.default.withNumFmtId(8, NumFmt.Currency),
        CellStyle.default.withNumFmtId(81, NumFmt.General)
      )
      val s = values.zipWithIndex.foldLeft(Sheet(SheetName.unsafe("Data"))) {
        case (tab, (style, i)) =>
          val a = ARef.from0(i, 0); tab.put(a, CellValue.Number(1)).withCellStyle(a, style)
      }
      temp(ext).use { path =>
        api.writeR(Workbook(s), path).map { w =>
          ok(w); val x = layout(path)
          assertEquals(
            values.indices.map(i => x.cells(ARef.from0(i, 0).toA1)._2).toVector,
            Vector(44, 164, 5, 8, 81)
          )
          assertEquals(x.formats, Map(164 -> NumFmt.formatCode(fallback)))
        }
      }
    }

  test(
    "a physical default-XF blank overrides a nondefault row/column XF in the editable native model"
  ) {
    val currency = CellStyle.default.withNumFmtId(5, NumFmt.Currency)
    val s = Sheet(SheetName.unsafe("Defaults"))
      .withRowStyle(com.tjclp.xl.addressing.Row.from0(3), currency)
      .withColumnStyle(com.tjclp.xl.addressing.Column.from0(2), currency)
      .withCellStyle(b4, CellStyle.default)
      .withCellStyle(ARef.from0(2, 0), CellStyle.default)
      .withCellStyle(d4, currency)
    temp(".xlsb").use { path =>
      for
        w <- api.writeR(Workbook(s), path); _ = ok(w)
        b <- api.read(path)
      yield
        assertEquals(layout(path).cells("B4"), true -> 0)
        assertEquals(b.sheets(0)(b4).styleId.map(_.value), Some(0))
        assertEquals(b.sheets(0)(ARef.from0(2, 0)).styleId.map(_.value), Some(0))
    }
  }

  test(
    "LibreOffice's styled XML blanks B4 and C4 survive both encodings with their declared General format"
  ) {
    val source = Resource.make(IO.blocking(TestFixtures.copyToTemp("styled-lo.xlsx")))(p =>
      IO.blocking(Files.deleteIfExists(p)).void
    )
    (source, temp(".xlsb"), temp(".xlsx")).tupled.use { (src, bin, back) =>
      for
        first <- WorkbookConversion.convert[IO](src, bin, WorkbookConversion.Policy.AllowLoss);
        _ = ok(first)
        second <- WorkbookConversion.convert[IO](bin, back, WorkbookConversion.Policy.AllowLoss);
        _ = ok(second)
      yield Vector(src, bin, back).foreach { p =>
        val v = layout(p)
        Vector("B4", "C4").foreach { a =>
          val (blank, id) = v.cells(a); assert(blank);
          assertEquals(v.formats.get(id), Some("General"))
        }
      }
    }
  }

  test(
    "an edited source whose only declaration is 44 allocates a fresh customs slot above the reserved range"
  ) {
    val s = Sheet(SheetName.unsafe("Data")).withCellStyle(c4, accounting)
    List(".xlsb", ".xlsx").traverse_ { ext =>
      (temp(ext), temp(ext)).tupled.use { (src, dst) =>
        for
          written <- api.writeR(Workbook(s), src); _ = ok(written)
          wb <- api.read(src)
          revised = wb.put(
            wb.sheets(0).withCellStyle(b4, CellStyle.default.withNumFmt(NumFmt.Custom("0.00000")))
          )
          w <- api.writeR(revised, dst); _ = ok(w)
        yield
          val l = layout(dst); assertEquals(l.cells("C4"), true -> 44);
          val custom = l.cells("B4")._2
          assert(custom >= 164); assertEquals(l.formats.get(custom), Some("0.00000"))
      }
    }
  }

  test(
    "a reserved XML override unavailable to BIFF12 is reported and its exact locale code survives AllowLoss"
  ) {
    val code = """[$-0407]yyyy"-"mm"-"dd"""
    val date = CellStyle.default.withNumFmtId(14, NumFmt.Custom(code))
    val w = Workbook(
      Sheet(SheetName.unsafe("Locale")).put(b4, CellValue.Number(40000)).withCellStyle(b4, date)
    )
    (temp(".xlsx"), temp(".xlsb")).tupled.use { (xml, bin) =>
      for
        created <- api.writeR(w, xml); _ = ok(created)
        _ = assertEquals(layout(xml).formats.get(14), Some(code))
        strict <- WorkbookConversion.convert[IO](xml, bin); _ = assert(strict.isLeft)
        report <- WorkbookConversion.convert[IO](xml, bin, WorkbookConversion.Policy.AllowLoss)
        _ = assert(ok(report).losses.exists(l => l.feature.contains("built-in number format 14")))
      yield
        val output = layout(bin); val id = output.cells(b4.toA1)._2; assert(id >= 164);
        assertEquals(output.formats.get(id), Some(code))
    }
  }
