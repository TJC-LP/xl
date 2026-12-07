package com.tjclp.xl.cli

import munit.FunSuite

import java.nio.file.{Files, Path}

import cats.effect.{IO, unsafe}
import com.tjclp.xl.{Sheet, Workbook}
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.cli.commands.{StreamingWriteCommands, WriteCommands}
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.writer.WriterConfig
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.font.Font
import com.tjclp.xl.styles.numfmt.NumFmt

/**
 * GH-1002: a cell `put`, `putf` or `batch` creates in a row or column that has a default style
 * takes that style (the row's, else the column's), as Excel formats a value typed into a formatted
 * row or column. Both the in-memory and the `--stream` paths; an existing cell keeps its own.
 */
class NewCellAxisStyleSpec extends FunSuite:

  given unsafe.IORuntime = unsafe.IORuntime.global

  private val config: WriterConfig = WriterConfig.default
  private val currency = CellStyle.default.withNumFmt(NumFmt.Currency)
  private val bold = CellStyle.default.withFont(Font.default.withBold(true))

  /** Column C currency, row 5 bold, and an unstyled C2 that must stay unstyled. */
  private val sheet: Sheet =
    Sheet("Data")
      .put(com.tjclp.xl.cells.Cell(ref"C2", CellValue.Number(BigDecimal(1))))
      .withColumnStyle(ref"C1".col, currency)
      .withRowStyle(ref"A5".row, bold)

  private def withFiles[A](body: (Path, Path) => A): A =
    val src = Files.createTempFile("axis-style-src", ".xlsx")
    val out = Files.createTempFile("axis-style-out", ".xlsx")
    try
      ExcelIO.instance[IO].write(Workbook(sheet), src).unsafeRunSync()
      body(src, out)
    finally
      Files.deleteIfExists(src)
      Files.deleteIfExists(out)

  /** The cell's style as read back, without the file's numFmtId bookkeeping. */
  private def styleAt(path: Path, ref: ARef): Option[CellStyle] =
    val s =
      ExcelIO.instance[IO].read(path).unsafeRunSync().sheets.headOption.getOrElse(fail("no sheet"))
    s.cells.get(ref).flatMap(_.styleId).flatMap(s.styleRegistry.get).map(_.copy(numFmtId = None))

  private def isPlain(style: Option[CellStyle]): Boolean = style.forall(_ == CellStyle.default)

  private def assertInherited(out: Path): Unit =
    assertEquals(styleAt(out, ref"C7"), Some(currency), "C7 should take column C's currency")
    assertEquals(styleAt(out, ref"A5"), Some(bold), "A5 should take row 5's bold")
    assertEquals(styleAt(out, ref"C5"), Some(bold), "a styled row wins over a styled column")
    assert(
      isPlain(styleAt(out, ref"A7")),
      s"A7 is in no styled row or column: ${styleAt(out, ref"A7")}"
    )
    assert(isPlain(styleAt(out, ref"C2")), s"existing C2 keeps no style: ${styleAt(out, ref"C2")}")

  private def readWb(src: Path): Workbook = ExcelIO.instance[IO].read(src).unsafeRunSync()

  test("GH-1002: in-memory put gives new cells their row's or column's style") {
    withFiles { (src, out) =>
      val wb = readWb(src)
      val mid = Files.createTempFile("axis-style-mid", ".xlsx")
      try
        WriteCommands.put(wb, wb.sheets.headOption, "C7", List("100"), mid, config).unsafeRunSync()
        val wb2 = readWb(mid)
        WriteCommands.put(wb2, wb2.sheets.headOption, "A5", List("x"), out, config).unsafeRunSync()
        val wb3 = readWb(out)
        WriteCommands.put(wb3, wb3.sheets.headOption, "C5", List("1"), mid, config).unsafeRunSync()
        val wb4 = readWb(mid)
        WriteCommands.put(wb4, wb4.sheets.headOption, "A7", List("1"), out, config).unsafeRunSync()
        val wb5 = readWb(out)
        WriteCommands.put(wb5, wb5.sheets.headOption, "C2", List("2"), mid, config).unsafeRunSync()
        assertInherited(mid)
      finally Files.deleteIfExists(mid)
    }
  }

  test("GH-1002: in-memory putf gives a new formula cell its column's style") {
    withFiles { (src, out) =>
      val wb = readWb(src)
      WriteCommands
        .putFormula(wb, wb.sheets.headOption, "C7", List("=1+1"), out, config)
        .unsafeRunSync()
      assertEquals(styleAt(out, ref"C7"), Some(currency))
    }
  }

  private val batchJson =
    """[{"op":"put","ref":"C7","value":100},{"op":"put","ref":"A5","value":"x"},
      | {"op":"put","ref":"C5","value":1},{"op":"put","ref":"A7","value":1},
      | {"op":"put","ref":"C2","value":2}]""".stripMargin

  test("GH-1002: in-memory batch put gives new cells their row's or column's style") {
    withFiles { (src, out) =>
      val ops = Files.createTempFile("axis-style-ops", ".json")
      try
        Files.writeString(ops, batchJson)
        val wb = readWb(src)
        WriteCommands.batch(wb, wb.sheets.headOption, ops.toString, out, config).unsafeRunSync()
        assertInherited(out)
      finally Files.deleteIfExists(ops)
    }
  }

  test("GH-1002: --stream batch put gives new cells their row's or column's style") {
    withFiles { (src, out) =>
      StreamingWriteCommands.batch(src, out, Some("Data"), "-", IO.pure(batchJson)).unsafeRunSync()
      assertInherited(out)
    }
  }

  test("GH-1002: --stream put and putf give a new cell its column's style") {
    withFiles { (src, out) =>
      StreamingWriteCommands.put(src, out, Some("Data"), "C7", List("100")).unsafeRunSync()
      assertEquals(styleAt(out, ref"C7"), Some(currency))
      StreamingWriteCommands
        .putFormula(src, out, Some("Data"), "C8", List("=1+1"), _ => IO.unit)
        .unsafeRunSync()
      assertEquals(styleAt(out, ref"C8"), Some(currency))
      StreamingWriteCommands.put(src, out, Some("Data"), "C2", List("5")).unsafeRunSync()
      assert(
        isPlain(styleAt(out, ref"C2")),
        s"existing C2 keeps no style: ${styleAt(out, ref"C2")}"
      )
    }
  }

  test("GH-1002: a detected format merges over the column's style, in memory and streamed") {
    val boldCol =
      Sheet("Data").put(ref"A1", CellValue.Number(BigDecimal(1))).withColumnStyle(ref"C1".col, bold)
    val src = Files.createTempFile("axis-style-bold", ".xlsx")
    val out = Files.createTempFile("axis-style-bold-out", ".xlsx")
    try
      ExcelIO.instance[IO].write(Workbook(boldCol), src).unsafeRunSync()
      val wb = readWb(src)
      WriteCommands
        .put(wb, wb.sheets.headOption, "C7", List("$1,234.50"), out, config)
        .unsafeRunSync()
      val inMemory = styleAt(out, ref"C7").getOrElse(fail("no style in memory"))
      StreamingWriteCommands.put(src, out, Some("Data"), "C7", List("$1,234.50")).unsafeRunSync()
      val streamed = styleAt(out, ref"C7").getOrElse(fail("no style streamed"))
      for (label, style) <- List("in memory" -> inMemory, "streamed" -> streamed) do
        assert(style.font.bold, s"$label: column bold lost: $style")
        assert(style.numFmt != NumFmt.General, s"$label: currency lost: $style")
      assertEquals(streamed.canonicalKey, inMemory.canonicalKey)
    finally
      Files.deleteIfExists(src)
      Files.deleteIfExists(out)
  }

  test("GH-1002: a --stream style op on an empty position starts from the default, as in memory") {
    val styleJson = """[{"op":"style","range":"C9","bold":true}]"""
    withFiles { (src, out) =>
      val ops = Files.createTempFile("axis-style-style-ops", ".json")
      try
        Files.writeString(ops, styleJson)
        val wb = readWb(src)
        WriteCommands.batch(wb, wb.sheets.headOption, ops.toString, out, config).unsafeRunSync()
        val inMemory = styleAt(out, ref"C9")
        StreamingWriteCommands
          .batch(src, out, Some("Data"), "-", IO.pure(styleJson))
          .unsafeRunSync()
        val streamed = styleAt(out, ref"C9")
        assertEquals(streamed.map(_.canonicalKey), inMemory.map(_.canonicalKey))
      finally Files.deleteIfExists(ops)
    }
  }

  test("GH-1002: a date or percent put into a new cell of a currency column takes its own kind") {
    withFiles { (src, out) =>
      for (value, isKind) <- List(
          "2026-03-15" -> ((f: NumFmt) => f != NumFmt.Currency && f != NumFmt.General),
          "50%" -> ((f: NumFmt) => f == NumFmt.Percent || f == NumFmt.PercentDecimal)
        )
      do
        val wb = readWb(src)
        WriteCommands.put(wb, wb.sheets.headOption, "C7", List(value), out, config).unsafeRunSync()
        val inMemory = styleAt(out, ref"C7").getOrElse(fail(s"$value: no style in memory"))
        StreamingWriteCommands.put(src, out, Some("Data"), "C7", List(value)).unsafeRunSync()
        val streamed = styleAt(out, ref"C7").getOrElse(fail(s"$value: no style streamed"))
        for (label, style) <- List("in memory" -> inMemory, "streamed" -> streamed) do
          assert(isKind(style.numFmt), s"$value $label: kept the column's currency: $style")
        assertEquals(streamed.numFmt, inMemory.numFmt, value)
    }
  }

  test(
    "GH-1002: a currency put into a new cell of a percent column is currency, in memory and streamed"
  ) {
    val pct = CellStyle.default.withNumFmt(NumFmt.Percent)
    val src = Files.createTempFile("axis-style-pct", ".xlsx")
    val out = Files.createTempFile("axis-style-pct-out", ".xlsx")
    try
      ExcelIO
        .instance[IO]
        .write(Workbook(Sheet("Data").withColumnStyle(ref"D1".col, pct)), src)
        .unsafeRunSync()
      val wb = readWb(src)
      WriteCommands.put(wb, wb.sheets.headOption, "D7", List("$100"), out, config).unsafeRunSync()
      assertEquals(styleAt(out, ref"D7").map(_.numFmt), Some(NumFmt.Currency), "in memory")
      StreamingWriteCommands.put(src, out, Some("Data"), "D7", List("$100")).unsafeRunSync()
      assertEquals(styleAt(out, ref"D7").map(_.numFmt), Some(NumFmt.Currency), "streamed")
    finally
      Files.deleteIfExists(src)
      Files.deleteIfExists(out)
  }

  test("GH-1002: --stream batch writing one new cell twice matches in memory") {
    // The second write lands on the cell the first created (a date), not on the column's currency
    withFiles { (src, out) =>
      val json =
        """[{"op":"put","ref":"C7","value":"2026-03-15"},{"op":"put","ref":"C7","value":"$5"}]"""
      val ops = Files.createTempFile("axis-style-ops", ".json")
      try
        Files.writeString(ops, json)
        val wb = readWb(src)
        WriteCommands
          .batch(wb, wb.sheets.headOption, ops.toString, out, config)
          .unsafeRunSync()
        val inMemory = styleAt(out, ref"C7").map(_.numFmt)
        StreamingWriteCommands.batch(src, out, Some("Data"), "-", IO.pure(json)).unsafeRunSync()
        val streamed = styleAt(out, ref"C7").map(_.numFmt)
        assert(
          inMemory.exists(_ != NumFmt.Currency),
          s"in memory kept the column's currency: $inMemory"
        )
        assertEquals(streamed, inMemory)
      finally Files.deleteIfExists(ops)
    }
  }

  test("GH-1002: --stream put and putf on an XLSB source give new cells their axis style") {
    val src = Files.createTempFile("axis-style-src", ".xlsb")
    val out = Files.createTempFile("axis-style-out", ".xlsb")
    try
      ExcelIO.instance[IO].write(Workbook(sheet), src).unsafeRunSync()
      StreamingWriteCommands.put(src, out, Some("Data"), "C7", List("5")).unsafeRunSync()
      assertEquals(styleAt(out, ref"C7"), Some(currency), "put takes column C's currency")
      StreamingWriteCommands.put(src, out, Some("Data"), "C8", List("2026-03-15")).unsafeRunSync()
      assert(
        styleAt(out, ref"C8").exists(s =>
          s.numFmt != NumFmt.Currency && s.numFmt != NumFmt.General
        ),
        s"a typed date takes its own kind: ${styleAt(out, ref"C8")}"
      )
      StreamingWriteCommands
        .putFormula(src, out, Some("Data"), "A5", List("=1+1"), _ => IO.unit)
        .unsafeRunSync()
      assertEquals(styleAt(out, ref"A5"), Some(bold), "putf takes row 5's bold")
    finally
      Files.deleteIfExists(src)
      Files.deleteIfExists(out)
  }

  test("GH-1002: --stream batch keeps a style an earlier op gave a new cell, XML and XLSB") {
    // style C7 bold, then write it: in memory C7 is created bold and keeps it; the column's
    // currency must not replace it, and a formatted write must clone onto a file xf (XLSB)
    for ext <- List(".xlsx", ".xlsb") do
      val src = Files.createTempFile("axis-style-src", ext)
      val out = Files.createTempFile("axis-style-out", ext)
      try
        ExcelIO.instance[IO].write(Workbook(sheet), src).unsafeRunSync()
        val plain =
          """[{"op":"style","range":"C7","bold":true},{"op":"put","ref":"C7","value":100}]"""
        StreamingWriteCommands.batch(src, out, Some("Data"), "-", IO.pure(plain)).unsafeRunSync()
        val c7 = styleAt(out, ref"C7")
        assert(c7.exists(_.font.bold), s"$ext: plain put dropped the bold: $c7")
        assertEquals(c7.map(_.numFmt), Some(NumFmt.General), s"$ext: plain put took the axis xf")
        val formatted =
          """[{"op":"style","range":"C8","bold":true},""" +
            """{"op":"put","ref":"C8","value":0.5,"format":"percent"}]"""
        StreamingWriteCommands
          .batch(src, out, Some("Data"), "-", IO.pure(formatted))
          .unsafeRunSync()
        val c8 = styleAt(out, ref"C8")
        assert(c8.exists(_.font.bold), s"$ext: formatted put dropped the bold: $c8")
        assertEquals(c8.map(_.numFmt), Some(NumFmt.Percent), ext)
      finally
        Files.deleteIfExists(src)
        Files.deleteIfExists(out)
  }
