package com.tjclp.xl.io

import java.nio.file.{Files, StandardCopyOption}
import java.util.zip.ZipFile
import scala.util.Using
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.richtext.{TextRun, RichText}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.styles.font.Font
import com.tjclp.xl.workbooks.Workbook

class XlsbTerminalRunsSpec extends CatsEffectSuite:
  private val api = ExcelIO.instance[IO]
  private def ok[A](x: XLResult[A]): A = x.fold(e => fail(e.message), identity)
  private def temp(ext: String) = Resource.make(
    IO.blocking(Files.createTempFile("xl-terminal-runs-", ext))
  )(p => IO.blocking(Files.deleteIfExists(p)).void)
  private def fixture(n: String) = temp(".xlsb").evalTap(p =>
    IO.blocking(
      Using.resource(getClass.getResourceAsStream("/xlsb-terminal-runs/" + n))(in =>
        Files.copy(in, p, StandardCopyOption.REPLACE_EXISTING)
      )
    ).void
  )
  private def terminalCells(w: Workbook) =
    w.sheets.flatMap(s =>
      s.cells.iterator.flatMap(c =>
        c.value match
          case CellValue.RichText(t)
              if t.runs.lastOption.exists(r => r.text.isEmpty && r.font.isDefined) =>
            Some((s.name.value, c.ref, t.toPlainText, t.runs.lastOption.flatMap(_.font)))
          case _ => None
      )
    )
  private def verifySourceText(w: Workbook, count: Int): Unit =
    val (ref, lengths, sha) =
      if count == 1 then
        (
          ARef.from0(5, 28),
          Vector(6, 3, 1, 0),
          "d4187931e33417a2cd25c46d3d2bee6976e4ab91b149366bd63f333f56c544a3"
        )
      else
        (
          ARef.from0(1, 42),
          Vector(1, 2, 1, 12, 0),
          "03a31a900a0dd40ac88f23f5f092c5bb091e9e81bdf3d7edad467a9082f1b9a8"
        )
    w.sheets(0)(ref).value match
      case CellValue.RichText(text) =>
        assertEquals(text.runs.map(_.text.length), lengths)
        val bytes = text.toPlainText.getBytes(java.nio.charset.StandardCharsets.UTF_8)
        assertEquals(
          java.util.HexFormat
            .of()
            .formatHex(java.security.MessageDigest.getInstance("SHA-256").digest(bytes)),
          sha
        )
      case _ => fail("missing source rich text")

  for (n, len) <- Vector("apachepoi_22742.xls.xlsb" -> 1, "apachepoi_12843-2.xls.xlsb" -> 26) do
    test(s"$n retains every terminal rich-text marker on a normal native read and save") {
      (fixture(n), temp(".xlsb"), temp(".xlsx"), temp(".xlsb")).tupled.use {
        (src, dst, xml, edited) =>
          for
            w <- api.read(src)
            marked = terminalCells(w)
            _ = assertEquals(marked.length, len)
            _ = verifySourceText(w, len)
            written <- api.writeR(w, dst)
            _ = ok(written)
            _ = assertEquals(Files.mismatch(src, dst), -1L)
            update = w.sheets(0).put(ARef.from0(75, 70), CellValue.Text("A new shared string"))
            writeEdit <- api.writeR(w.put(update), edited)
            _ = ok(writeEdit)
            afterEdit <- api.read(edited)
            _ = assertEquals(terminalCells(afterEdit), marked)
            forward <- WorkbookConversion.convert[IO](src, xml, WorkbookConversion.Policy.AllowLoss)
            _ = ok(forward)
            again <- api.read(xml)
          yield assertEquals(terminalCells(again), marked)
      }
    }
  test(
    "XML retains zero-width font metadata and conversion to a conforming native string reports its location"
  ) {
    val ref = ARef.from0(0, 0)
    val marker = TextRun("", Some(Font.default.withItalic()))
    val text = RichText(Vector(TextRun("label", Some(Font.default.withBold())), marker))
    val w = Workbook(Sheet(SheetName.unsafe("Data")).put(ref, CellValue.RichText(text)))
    (temp(".xlsx"), temp(".xlsb")).tupled.use { (src, dst) =>
      for
        initial <- api.writeR(w, src); _ = ok(initial)
        xml <- api.read(src)
        _ = assert(xml.sheets(0)(ref).value match
          case CellValue.RichText(t) =>
            t.runs.lastOption.exists(r => r.text.isEmpty && r.font.exists(_.italic))
          case _ => false)
        denied <- WorkbookConversion.convert[IO](src, dst); _ = assert(denied.isLeft)
        allowed <- WorkbookConversion.convert[IO](src, dst, WorkbookConversion.Policy.AllowLoss)
        _ = assert(
          ok(allowed).losses.exists(l => l.part == "Data!A1" && l.feature.contains("zero-width"))
        )
        back <- api.read(dst)
      yield assert(back.sheets(0)(ref).value match
        case CellValue.RichText(t) => t.toPlainText == "label" && t.runs.forall(_.text.nonEmpty)
        case _ => false)
    }
  }
