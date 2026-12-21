package com.tjclp.xl.cli.contract

import java.nio.charset.StandardCharsets.UTF_8
import java.nio.file.{Files, Path}

import cats.effect.{IO, Resource}
import cats.syntax.all.*

import com.tjclp.xl.{*, given}
import com.tjclp.xl.cli.read.ReadTestKit
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.XmlSecurity
import com.tjclp.xl.protection.CellProtection
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.alignment.{Align, HAlign, VAlign}
import com.tjclp.xl.styles.border.{Border, BorderSide, BorderStyle}
import com.tjclp.xl.styles.color.{Color, ThemeSlot}

import munit.CatsEffectSuite

/** GH-888: inspect a styled workbook and change indentation through the real CLI. */
class CellFormattingSpec extends CatsEffectSuite:
  private val excel = ExcelIO.instance[IO]
  private val label = CellStyle.default
    .withAlign(Align(wrapText = true, indent = 1, textRotation = 15))
    .withProtection(CellProtection(locked = false))
  private val header = CellStyle.default.withBorder(
    Border(
      top = BorderSide(BorderStyle.Thin, Color.Theme(ThemeSlot.Accent1, -0.25)),
      bottom = BorderSide(BorderStyle.Medium, Color.fromRgb(0, 0, 0)),
      left = BorderSide(BorderStyle.Thin, Color.fromRgb(255, 0, 0)),
      right = BorderSide(BorderStyle.Thin)
    )
  )
  private val book = Workbook(
    Sheet("Summary")
      .put(ref"A1", "Title")
      .merge(ref"A1:F1")
      .put(ref"B3", "Header")
      .style(ref"B3", header)
      .put(ref"A4", "Label")
      .style(ref"A4", label)
      .put(ref"A5", "Next")
      .style(ref"A5", label)
      .put(ref"A6", "Plain")
      .put(ref"A7", "Right")
      .style(ref"A7", CellStyle.default.withAlign(Align(horizontal = HAlign.Right)))
  )

  private def alignmentAt(sheet: Sheet, address: ARef): Align =
    sheet.getCellStyle(address).map(_.align).getOrElse(fail(s"missing style at ${address.toA1}"))

  private def fixture(suffix: String = ".xlsx"): Resource[IO, Path] =
    Resource
      .make(IO.blocking(Files.createTempDirectory("xl-888-")))(TestFixtures.delete)
      .map(_.resolve("in" + suffix))
      .evalTap(path => excel.write(book, path))

  private def run(args: List[String], stdin: String = ""): IO[String] =
    CliHarness.run(args, stdin).map { result =>
      assertEquals(result.exit, 0, result.stderr)
      result.stdout
    }

  test("GH-888: mergedInto already includes the anchor and a blank member, even with --no-style") {
    fixture().use { path =>
      val args = List("-f", path.toString, "--json", "cell")
      for
        anchor <- run(args ++ List("A1", "--no-style"))
        member <- run(args :+ "F1")
        outside <- run(args :+ "G1")
        streamed <- run(("--stream" :: args) :+ "A1")
      yield
        assertEquals(ujson.read(anchor)("data")("mergedInto").str, "A1:F1")
        val empty = ujson.read(member)("data")
        assertEquals(empty("mergedInto").str, "A1:F1")
        assertEquals(empty("kind").str, "empty")
        assertEquals(ujson.read(outside)("data")("mergedInto"), ujson.Null)
        assertEquals(ujson.read(streamed)("data")("mergedInto"), ujson.Null)
    }
  }

  test("GH-888: cell shows the merge on the anchor and an empty member only") {
    fixture().use { path =>
      val args = List("-f", path.toString, "cell")
      for
        anchor <- run(args :+ "A1")
        member <- run(args ++ List("F1", "--no-style"))
        outside <- run(args :+ "G1")
      yield
        assert(anchor.contains("Merged: A1:F1"), anchor)
        assert(member.contains("Merged: A1:F1"), member)
        assert(!outside.contains("Merged:"), outside)
    }
  }

  for (mode, flags) <- List("loaded" -> List.empty[String], "streamed" -> List("--stream")) do
    test(s"GH-888: $mode cell reports indent and honours --no-style") {
      fixture().use { path =>
        val args = flags ++ List("-f", path.toString, "cell", "A4")
        for
          raw <- run("--json" :: args)
          text <- run(args)
          hidden <- run(("--json" :: args) :+ "--no-style")
          plain <- run(args :+ "--no-style")
        yield
          assertEquals(ujson.read(hidden)("data")("style"), ujson.Null)
          assert(!plain.contains("Style:"), plain)
          assert(text.contains("Align: General, Bottom, wrap, indent=1"), text)
          assertEquals(ujson.read(raw)("data")("style")("align")("indent").num, 1d)
      }
    }

    test(s"GH-888: $mode cell retains border style strings and shows each side's own color") {
      fixture().use { path =>
        val args = flags ++ List("-f", path.toString, "cell", "B3")
        for
          raw <- run("--json" :: args)
          text <- run(args)
        yield
          val style = ujson.read(raw)("data")("style")
          val border = style("border")
          assertEquals(border("bottom").str, "medium")
          assert(text.contains("bottom: Medium 000000"), text)
          assert(text.contains("top: Thin Accent1 tint=-0.25"), text)
          assert(text.contains("left: Thin FF0000"), text)
          assertEquals(border("bottomColor").str, "000000")
          assertEquals(border("topColor").str, "Accent1 tint=-0.25")
          assertEquals(border("leftColor").str, "FF0000")
          assertEquals(border("rightColor"), ujson.Null)
          assertEquals(style("align")("indent").num, 0d)
      }
    }

    test(s"GH-888: $mode style sets, preserves and explicitly clears indent over a range") {
      fixture().use { path =>
        val edit = flags ++ List("-f", path.toString, "-i", "style")
        for
          result <- run(edit ++ List("A4:A7", "--indent", "250"))
          xml <- savedAlignment(path)
          _ <- run(edit ++ List("A4", "--bold"))
          _ <- run(edit ++ List("A5", "--indent", "0"))
          read <- excel.read(path)
        yield
          assert(result.contains("indent=250"), result)
          val sheet = read.sheets(0)
          val first = sheet.getCellStyle(ref"A4").getOrElse(fail("missing label style"))
          assertEquals((xml \ "@horizontal").text, "left")
          assertEquals(first.align, label.align.withHAlign(HAlign.Left).withIndent(250))
          assert(first.font.bold)
          assertEquals(first.effectiveProtection, label.effectiveProtection)
          val next = sheet.getCellStyle(ref"A5").getOrElse(fail("missing next style"))
          assertEquals(next.align, label.align.withHAlign(HAlign.Left).withIndent(0))
          assertEquals(alignmentAt(sheet, ref"A6"), Align(HAlign.Left, indent = 250))
          assertEquals(alignmentAt(sheet, ref"A7"), Align(HAlign.Right, indent = 250))
          assertEquals(sheet(ref"A5").value, CellValue.Text("Next"))
          assertEquals(sheet.getMergedRange(ref"F1"), Some(ref"A1:F1"))
      }
    }

    test(s"GH-888: $mode style respects explicit alignment, replacement and omitted indent") {
      fixture().use { path =>
        val edit = flags ++ List("-f", path.toString, "-i", "style")
        for
          _ <- run(edit ++ List("A4", "--bold"))
          _ <- run(edit ++ List("A5", "--indent", "0"))
          _ <- run(edit ++ List("A6", "--align", "right", "--indent", "1"))
          _ <- run(edit ++ List("A7", "--replace", "--indent", "3"))
          _ <- run(edit ++ List("B3", "--align", "right"))
          _ <- run(edit ++ List("B3", "--align", "general", "--indent", "2"))
          read <- excel.read(path)
        yield
          val sheet = read.sheets(0)
          assertEquals(alignmentAt(sheet, ref"A4"), label.align)
          assertEquals(alignmentAt(sheet, ref"A5"), label.align.withIndent(0))
          assertEquals(alignmentAt(sheet, ref"A6"), Align(HAlign.Right, indent = 1))
          assertEquals(alignmentAt(sheet, ref"A7"), Align(HAlign.Left, indent = 3))
          assertEquals(alignmentAt(sheet, ref"B3"), Align(indent = 2))
      }
    }

    test(s"GH-888: $mode batch applies indent in order, including zero and replacement") {
      fixture().use { path =>
        val ops = """[
          {"op":"style","range":"A4:A7","indent":2},
          {"op":"style","range":"A4","bold":true},
          {"op":"style","range":"A5","indent":0},
          {"op":"style","range":"B3","replace":true,"indent":3},
          {"op":"style","range":"B4","align":"center","indent":1},
          {"op":"style","range":"B5","align":"right"},
          {"op":"style","range":"B5","align":"general","indent":2}
        ]"""
        for
          _ <- run(flags ++ List("-f", path.toString, "-i", "batch", "-"), ops)
          xml <- savedAlignment(path)
          read <- excel.read(path)
        yield
          val sheet = read.sheets(0)
          val left = label.align.withHAlign(HAlign.Left)
          assertEquals((xml \ "@horizontal").text, "left")
          assertEquals(alignmentAt(sheet, ref"A4"), left.withIndent(2))
          assertEquals(alignmentAt(sheet, ref"A5"), left.withIndent(0))
          assertEquals(alignmentAt(sheet, ref"A6"), Align(HAlign.Left, indent = 2))
          assertEquals(alignmentAt(sheet, ref"A7"), Align(HAlign.Right, indent = 2))
          assertEquals(alignmentAt(sheet, ref"B4"), Align(HAlign.Center, indent = 1))
          assertEquals(alignmentAt(sheet, ref"B5"), Align(indent = 2))
          assertEquals(
            sheet.getCellStyle(ref"A5").map(_.effectiveProtection),
            Some(label.effectiveProtection)
          )
          val replaced = sheet.getCellStyle(ref"B3").getOrElse(fail("missing header style"))
          assertEquals(replaced.align, Align(HAlign.Left, indent = 3))
          assertEquals(replaced.border, Border.none)
      }
    }

  test(
    "GH-888: identical colored borders collapse without losing color and theme input still works"
  ) {
    fixture().use { path =>
      val args = List("-f", path.toString)
      for
        _ <- run(
          args ++ List(
            "-i",
            "style",
            "A4",
            "--border",
            "thin",
            "--border-color",
            "#112233",
            "--fg",
            "theme:accent1:-0.25"
          )
        )
        text <- run(args ++ List("cell", "A4"))
      yield
        assert(text.contains("Accent1 tint=-0.25"), text)
        assert(text.contains("Border: Thin 112233 (all sides)"), text)
    }
  }

  /** Follow A4's saved style index so a stale, unreferenced xf cannot make the check pass. */
  private def savedAlignment(path: Path): IO[scala.xml.NodeSeq] =
    def xml(name: String): IO[scala.xml.Elem] =
      ReadTestKit.zipEntry(path, name).map { text =>
        XmlSecurity.parseSafe(text, name).fold(e => fail(e.message), identity)
      }
    for
      sheet <- xml("xl/worksheets/sheet1.xml")
      styles <- xml("xl/styles.xml")
    yield
      val index = (sheet \\ "c")
        .find(c => (c \ "@r").text == "A4")
        .flatMap(c => (c \ "@s").text.toIntOption)
        .getOrElse(fail("A4 is missing its style index"))
      (styles \ "cellXfs" \ "xf")(index) \ "alignment"

  for
    (token, horizontal) <- List(
      "centerContinuous" -> HAlign.CenterContinuous,
      "distributed" -> HAlign.Distributed
    )
    (verb, args, input, level) <- List(
      ("style", List("A4", "--indent", "2"), "", 2),
      ("batch", List("-"), """[{"op":"style","range":"A4","indent":0}]""", 0)
    )
  do
    test(s"GH-888: streamed $verb preserves $token, vertical centering and literal wrapping") {
      fixture().use { path =>
        val start = label.align.withHAlign(horizontal).withVAlign(VAlign.Middle)
        for
          _ <- ReadTestKit.rewriteZip(path) { (name, bytes) =>
            if name != "xl/styles.xml" then bytes
            else
              val attributes = s"""wrapText="true" horizontal="$token" vertical="center""""
              new String(bytes, UTF_8).replace("""wrapText="1"""", attributes).getBytes(UTF_8)
          }
          before <- excel.read(path)
          _ <- run(List("--stream", "-f", path.toString, "-i", verb) ++ args, input)
          xml <- savedAlignment(path)
          after <- excel.read(path)
        yield
          assertEquals(before.sheets(0).getCellStyle(ref"A4").map(_.align), Some(start))
          assertEquals(
            ((xml \ "@horizontal").text, (xml \ "@vertical").text, (xml \ "@wrapText").text),
            (token, "center", "1")
          )
          assertEquals(
            after.sheets(0).getCellStyle(ref"A4").map(_.align),
            Some(start.withIndent(level))
          )
      }
    }

  test("GH-888: an ignored alignment in a streamed batch cannot reset Right on indent edits") {
    fixture().use { path =>
      val ops = """[
        {"op":"style","range":"A6","align":"right","indent":4},
        {"op":"style","range":"A7","align":"bogus","indent":2},
        {"op":"style","range":"A6","align":"bogus","indent":0}
      ]"""
      for
        _ <- run(List("--stream", "-f", path.toString, "-i", "batch", "-"), ops)
        read <- excel.read(path)
      yield
        val sheet = read.sheets(0)
        assertEquals(alignmentAt(sheet, ref"A7"), Align(HAlign.Right, indent = 2))
        assertEquals(alignmentAt(sheet, ref"A6"), Align(HAlign.Right))
    }
  }

  test("GH-888: streamed XLSB style and batch persist a level and a reset") {
    fixture(".xlsb").use { path =>
      val flags = List("--stream", "-f", path.toString, "-i")
      for
        _ <- run(flags ++ List("style", "A4:A5", "--indent", "4"))
        _ <- run(flags ++ List("batch", "-"), """[{"op":"style","range":"A5","indent":0}]""")
        read <- excel.read(path)
      yield
        val sheet = read.sheets(0)
        assertEquals(sheet.getCellStyle(ref"A4").map(_.align.horizontal), Some(HAlign.Left))
        assertEquals(sheet.getCellStyle(ref"A4").map(_.align.indent), Some(4))
        assertEquals(sheet.getCellStyle(ref"A5").map(_.align.indent), Some(0))
    }
  }

  test("GH-888: batch schema publishes the same integer limits as style") {
    run(List("batch", "--schema")).map { raw =>
      val ops = ujson.read(raw)("items")("oneOf").arr
      val style = ops.find(_("title").str == "style").getOrElse(fail("missing style op"))
      val indent = style("properties")("indent")
      assertEquals(indent("type").str, "integer")
      assertEquals(indent("minimum").num, 0d)
      assertEquals(indent("maximum").num, 250d)
    }
  }

  test(
    "GH-888: bad indent fails before writing, including batch dry-run with the operation index"
  ) {
    fixture().use { path =>
      val out = path.resolveSibling("out.xlsx")
      val args = List("--json", "-f", path.toString, "-o", out.toString)
      for
        _ <- List("-1", "251", "1.5", "two", "2147483648").traverse_ { value =>
          CliHarness.run(args ++ List("style", "A4", s"--indent=$value"), "").map { result =>
            assertEquals(result.exit, 2, result.stdout)
            val error = ujson.read(result.stdout)("error")
            assertEquals(error("code").str, "USAGE")
            assert(error("message").str.contains("--indent"), result.stdout)
          }
        }
        _ <- List("-1", "251", "1.5", "\"2\"", "true", "null").traverse_ { value =>
          val ops =
            s"""[{"op":"put","ref":"B3","value":7},{"op":"style","range":"A4","indent":$value}]"""
          List(List("--dry-run"), List("--stream"), Nil).traverse_ { extra =>
            CliHarness.run(args ++ List("batch", "-") ++ extra, ops).map { result =>
              assertEquals(result.exit, 2, result.stdout)
              val error = ujson.read(result.stdout)("error")
              assertEquals(error("code").str, "BATCH_OP_INVALID")
              assertEquals(error("location")("opIndex").num, 2d)
              assert(error("message").str.contains("indent"), result.stdout)
            }
          }
        }
      yield assert(!Files.exists(out))
    }
  }
