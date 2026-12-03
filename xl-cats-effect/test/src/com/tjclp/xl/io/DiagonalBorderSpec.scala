package com.tjclp.xl.io

import java.nio.file.{Files, Path, StandardCopyOption}
import java.nio.charset.StandardCharsets.UTF_8
import java.util.zip.{ZipEntry, ZipFile, ZipOutputStream}
import scala.jdk.CollectionConverters.*
import scala.util.Using
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.ooxml.{XmlSecurity, WriterConfig}
import com.tjclp.xl.ooxml.xlsb.{Biff12, Biff12Out}
import com.tjclp.xl.sheets.{Sheet, styleSyntax}
import styleSyntax.withCellStyle
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.border.*
import com.tjclp.xl.styles.color.Color
import com.tjclp.xl.workbooks.Workbook

class DiagonalBorderSpec extends CatsEffectSuite:
  private val api = ExcelIO.instance[IO]
  private def ok[A](x: XLResult[A]): A = x.fold(e => fail(e.message), identity)
  private def temp(ext: String) = Resource.make(IO.blocking(Files.createTempFile("xl-diag-", ext)))(
    p => IO.blocking(Files.deleteIfExists(p)).void
  )
  private def fixture(name: String) =
    temp(if name.endsWith(".xlsx") then ".xlsx" else ".xlsb").evalTap(p =>
      IO.blocking(
        Using.resource(getClass.getResourceAsStream("/diagonal-borders/" + name))(in =>
          Files.copy(in, p, StandardCopyOption.REPLACE_EXISTING)
        )
      ).void
    )
  private val b3 = ARef.from0(1, 2); private val c3 = ARef.from0(2, 2);
  private val d3 = ARef.from0(3, 2)
  private val blue = Color.Rgb(0xff287799); private val red = Color.Rgb(0xffcc4455)
  private def style(s: Sheet, r: ARef) =
    s(r).styleId.flatMap(s.styleRegistry.get).getOrElse(CellStyle.default)
  private def sheet(w: Workbook) =
    w.sheets.find(_.name.value == "Diagonal").getOrElse(fail("missing Diagonal"))
  private def part(p: Path, n: String): Array[Byte] = Using.resource(new ZipFile(p.toFile))(z =>
    Using.resource(z.getInputStream(z.getEntry(n)))(_.readAllBytes())
  )
  private def rewrite(src: Path, dst: Path, name: String, f: Array[Byte] => Array[Byte]) =
    Using.resource(new ZipFile(src.toFile)) { z =>
      Using.resource(new ZipOutputStream(Files.newOutputStream(dst))) { output =>
        z.entries.asScala.foreach { e =>
          output.putNextEntry(new ZipEntry(e.getName));
          val b = Using.resource(z.getInputStream(e))(_.readAllBytes());
          output.write(if e.getName == name then f(b) else b); output.closeEntry()
        }
      }
    }
  for (ext, name) <- List(".xlsx" -> "openpyxl.xlsx", ".xlsb" -> "aspose.xlsb") do
    test(s"$ext reads and edits an independently authored two-way diagonal and a styled blank") {
      (fixture(name), temp(ext), temp(ext)).tupled.use { (src, copy, edit) =>
        for
          w <- api.read(src); s = sheet(w); cross = style(s, b3)
          _ = assertEquals(
            cross.border.diagonal,
            DiagonalBorder.both(BorderSide(BorderStyle.DashDot, blue))
          )
          _ = assertEquals(cross.border.left.style, BorderStyle.Medium)
          _ = assertEquals(s(c3).value, CellValue.Empty);
          _ = assertEquals(
            style(s, c3).border.diagonal,
            DiagonalBorder.up(BorderSide(BorderStyle.Thin, red))
          )
          _ = if ext == ".xlsx" then
            assertEquals(
              style(s, d3).border.diagonal,
              DiagonalBorder(BorderSide(BorderStyle.Dotted, Color.Rgb(0xff995533)))
            )
          unchanged <- api.writeR(w, copy); _ = ok(unchanged);
          _ = assertEquals(Files.mismatch(src, copy), -1L)
          target = DiagonalBorder.down(BorderSide(BorderStyle.Double, Color.Rgb(0xff119944)))
          updated = s
            .withCellStyle(b3, cross.withBorder(cross.border.withDiagonal(target)))
            .withCellStyle(c3, style(s, c3).withBorder(style(s, c3).border.withoutDiagonal))
          written <- api.writeR(w.put(updated), edit); _ = ok(written)
          after <- api.read(edit)
        yield
          val changed = style(sheet(after), b3).border
          assertEquals(changed.diagonal, target); assertEquals(changed.left, cross.border.left)
          assertEquals(style(sheet(after), c3).border.diagonal, DiagonalBorder.none)
      }
    }

  test("an XML source edit retains unknown border metadata and edits just the requested line") {
    (fixture("openpyxl.xlsx"), temp(".xlsx"), temp(".xlsx")).tupled.use { (raw, src, changed) =>
      for
        _ <- IO.blocking(
          rewrite(
            raw,
            src,
            "xl/styles.xml",
            b =>
              new String(b, UTF_8)
                .replace(
                  "diagonalUp=\"1\" diagonalDown=\"1\"",
                  "diagonalUp=\"1\" diagonalDown=\"1\" xmlns:v=\"urn:diagonal-test\" v:owner=\"source\" outline=\"0\""
                )
                .replace(
                  """<diagonal style="dashDot">""",
                  """<diagonal style="dashDot" xmlns:v="urn:diagonal-test" v:note="keep">"""
                )
                .getBytes(UTF_8)
          )
        )
        model <- api.read(src); s = sheet(model); old = style(s, b3)
        result <- api.writeR(
          model.put(
            s.withCellStyle(
              b3,
              old.withBorder(
                old.border.withDiagonal(DiagonalBorder.down(BorderSide(BorderStyle.Thick, blue)))
              )
            )
          ),
          changed
        );
        _ = ok(result)
        next <- api.read(changed)
      yield
        val z =
          ok(XmlSecurity.parseSafe(new String(part(changed, "xl/styles.xml"), UTF_8), "styles"))
        val ws = ok(
          XmlSecurity.parseSafe(
            new String(part(changed, "xl/worksheets/sheet1.xml"), UTF_8),
            "worksheet"
          )
        )
        val ci = (ws \\ "c").find(n => (n \@ "r") == "B3").getOrElse(fail("missing B3"))
        val xf = (z \ "cellXfs" \ "xf")((ci \@ "s").toInt);
        val border = (z \ "borders" \ "border")((xf \@ "borderId").toInt)
        assertEquals(border.attribute("urn:diagonal-test", "owner").map(_.text), Some("source"));
        assertEquals(border \@ "outline", "0")
        assertEquals(
          (border \ "diagonal").head.attribute("urn:diagonal-test", "note").map(_.text),
          Some("keep")
        )
        assertEquals(
          style(sheet(next), b3).border.diagonal,
          DiagonalBorder.down(BorderSide(BorderStyle.Thick, blue))
        )
    }
  }

  private def borderAt(styles: Array[Byte], xf: Int): Biff12.Record =
    val frames = ok(
      Biff12.foldFrames("styles", styles, Vector.empty[Biff12.Record])((acc, r) => Right(acc :+ r))
    )
    def section(begin: Int, kind: Int) = frames
      .dropWhile(_.kind != begin)
      .drop(1)
      .takeWhile(_.kind != begin + 1)
      .filter(_.kind == kind)
    val cellXf = section(617, 47)(xf)
    val idx = ok(cellXf.byte(8)) | (ok(cellXf.byte(9)) << 8)
    section(613, 46)(idx)

  test(
    "native source diagonal changes preserve the reserved header, Blxf reserved bytes and every unchanged color byte"
  ) {
    (fixture("aspose.xlsb"), temp(".xlsb"), temp(".xlsb")).tupled.use { (base, src, dst) =>
      for
        original <- api.read(base)
        originalXf = sheet(original)(b3).styleId.getOrElse(fail("missing source XF")).value
        _ <- IO.blocking(
          rewrite(
            base,
            src,
            "xl/styles.bin",
            { b =>
              val row = borderAt(b, originalXf); val a = row.payloadOffset
              val result = b.clone(); result(a) = (result(a) | 0x80).toByte;
              result(a + 42) = 0xa7.toByte; result(a + 22) = 0xbc.toByte; result
            }
          )
        )
        loaded <- api.read(src)
        s = sheet(loaded); old = style(s, b3)
        edited = old.border.withDiagonal(
          DiagonalBorder.down(old.border.diagonal.side.copy(style = BorderStyle.Thin))
        )
        out <- api.writeR(loaded.put(s.withCellStyle(b3, old.withBorder(edited))), dst); _ = ok(out)
        after <- api.read(dst)
        id = sheet(after)(b3).styleId.getOrElse(fail("missing edited XF")).value
      yield
        val previous = borderAt(part(src, "xl/styles.bin"), originalXf).payloadBytes
        val end = part(dst, "xl/styles.bin")
        assertEquals(borderAt(end, originalXf).payloadBytes.toVector, previous.toVector)
        val expected = previous.clone(); expected(0) = (expected(0) & ~2).toByte; expected(41) = 1
        assertEquals(borderAt(end, id).payloadBytes.toVector, expected.toVector)
        assertEquals(style(sheet(after), b3).border.diagonal, edited.diagonal)
    }
  }

  test(
    "fresh Biff12 and SpreadsheetML conversion retains an authored diagonal, including its theme color"
  ) {
    val side = BorderSide(
      BorderStyle.MediumDashDot,
      Color.Theme(com.tjclp.xl.styles.color.ThemeSlot.Accent2, 0.0)
    )
    val b = Border.none.withDiagonal(DiagonalBorder.both(side))
    val w = Workbook(
      Sheet(SheetName.unsafe("Diagonal")).withCellStyle(c3, CellStyle.default.withBorder(b))
    )
    (temp(".xlsb"), temp(".xlsx"), temp(".xlsb")).tupled.use { (src, xml, back) =>
      for
        written <- api.writeR(w, src); _ = ok(written)
        forward <- WorkbookConversion.convert[IO](src, xml);
        _ = assertEquals(ok(forward).losses, Vector.empty)
        rev <- WorkbookConversion.convert[IO](xml, back);
        _ = assertEquals(ok(rev).losses, Vector.empty)
        typed <- List(src, xml, back).traverse(api.read(_))
      yield typed.foreach(x => assertEquals(style(sheet(x), c3).border.diagonal, b.diagonal))
    }
  }

  test(
    "HTML and SVG render both directions, each double diagonal as two in-cell strokes, and omit dormant lines"
  ) {
    import com.tjclp.xl.render.syntax.*
    import com.tjclp.xl.addressing.CellRange
    val range = CellRange(b3, b3)
    val side = BorderSide(BorderStyle.Double, blue)
    val on = Sheet(SheetName.unsafe("View")).withCellStyle(
      b3,
      CellStyle.default.withBorder(Border.none.withDiagonal(DiagonalBorder.both(side)))
    )
    val off = on.withCellStyle(
      b3,
      CellStyle.default.withBorder(Border.none.withDiagonal(DiagonalBorder(side)))
    )
    val svg = ok(XmlSecurity.parseSafe(on.toSvg(range), "svg"))
    val lines = (svg \\ "line").filter(x => (x \@ "stroke").equalsIgnoreCase("#287799"))
    assertEquals(lines.size, 4)
    assertEquals(lines.count(x => (x \@ "y2").toDouble > (x \@ "y1").toDouble), 2)
    assertEquals(lines.count(x => (x \@ "y2").toDouble < (x \@ "y1").toDouble), 2)
    assert(on.toHtml(range).contains("class=\"xl-diagonal\""))
    assert(!off.toSvg(range).toLowerCase.contains("#287799"))
    assert(!off.toHtml(range).contains("class=\"xl-diagonal\""))
    assert(!on.toHtml(range, includeStyles = false).contains("class=\"xl-diagonal\""))
  }

  test(
    "foreign border elements with a familiar name retain their namespace and receive a conversion loss"
  ) {
    (fixture("openpyxl.xlsx"), temp(".xlsx"), temp(".xlsb")).tupled.use { (base, xml, bin) =>
      for
        _ <- IO.blocking(
          rewrite(
            base,
            xml,
            "xl/styles.xml",
            bytes =>
              new String(bytes, UTF_8)
                .replace(
                  """<diagonal style="dashDot">""",
                  """<diagonal xmlns="urn:vendor-border" style="double"/><diagonal style="dashDot">"""
                )
                .getBytes(UTF_8)
          )
        )
        wb <- api.read(xml);
        _ = assertEquals(style(sheet(wb), b3).border.diagonal.side.style, BorderStyle.DashDot)
        strict <- WorkbookConversion.convert[IO](xml, bin); _ = assert(strict.isLeft)
        report <- WorkbookConversion.convert[IO](xml, bin, WorkbookConversion.Policy.AllowLoss)
        _ = assert(ok(report).losses.exists(_.feature.contains("urn:vendor-border")))
        read <- api.read(bin)
      yield assertEquals(style(sheet(read), b3).border.diagonal.side.style, BorderStyle.DashDot)
    }
  }
