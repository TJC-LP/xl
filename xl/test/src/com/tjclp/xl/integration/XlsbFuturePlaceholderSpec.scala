package com.tjclp.xl.integration

import java.nio.file.{FileSystems, Files, Path}
import java.util.zip.ZipFile
import scala.jdk.CollectionConverters.*
import scala.util.Using
import scala.xml.XML
import cats.effect.IO
import cats.effect.unsafe.implicits.global
import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.{CellError, CellValue}
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.io.{Excel, WorkbookConversion}
import com.tjclp.xl.ooxml.xlsb.{Biff12, Biff12Out}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.{DefinedName, Workbook}

class XlsbFuturePlaceholderSpec extends FunSuite:
  private val spelling = "_xlfn.SINGLE"
  private val placeholder = DefinedName(spelling, "#NAME?", hidden = true)
  private val expr = Vector[Byte](2, 0, 0, 0, 28, 29, 0, 0, 0, 0)
  private def checked[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)
  private def temp(f: Path => Unit): Unit =
    val dir = Files.createTempDirectory("xlsb-future-name-")
    try f(dir)
    finally
      Using.resource(Files.walk(dir))(
        _.iterator.asScala.toVector.reverse.foreach(Files.deleteIfExists)
      )
  private def copyFixture(name: String, dest: Path): Unit =
    Using.resource(
      Option(getClass.getResourceAsStream("/fixtures/" + name))
        .getOrElse(fail(s"missing fixture $name"))
    )(Files.copy(_, dest));
    ()
  private def part(file: Path, name: String) = Using.resource(new ZipFile(file.toFile))(z =>
    Using.resource(z.getInputStream(z.getEntry(name)))(_.readAllBytes())
  )
  private def names(file: Path) = checked(
    Biff12.fold(
      "xl/workbook.bin",
      part(file, "xl/workbook.bin"),
      131,
      132,
      Vector.empty[(String, Int, Vector[Byte])]
    ) { (a, r) =>
      if r.kind != 39 then Right(a)
      else
        for n <- r.string(9, 255); f <- r.int(0)
        yield a :+ ((n, f, r.payloadBytes.drop(13 + 2 * n.length).toVector))
    }
  )
  private def strict(a: Path, b: Path): Unit =
    val result = checked(
      WorkbookConversion.convert[IO](a, b, WorkbookConversion.Policy.Strict).unsafeRunSync()
    )
    assertEquals(result.losses, Vector.empty)
  private val cases = Vector(
    (
      "exceldatareader-issue486.xlsb",
      0x2000b,
      "VLOOKUP",
      Vector(
        ("A2", "VALUE(#REF!)", "#REF!"),
        ("B2", "VALUE(#REF!)", "#REF!"),
        ("A3", "VLOOKUP", "#NAME?"),
        ("B3", "VLOOKUP", "#NAME?")
      )
    ),
    (
      "calamine-formula-error-values.xlsb",
      0x2001b,
      "NOSUCHFUNC",
      Vector(
        ("B1", "NA()", "#N/A"),
        ("B2", "1/0", "#DIV/0!"),
        ("B3", "\"a\"+1", "#VALUE!"),
        ("B4", "SQRT(-1)", "#NUM!"),
        ("B5", "INDEX(A1:A2,3)", "#REF!"),
        ("B6", "NOSUCHFUNC()", "#NAME?"),
        ("B7", "VLOOKUP(\"x\",A1:A6,1,FALSE)", "#N/A")
      )
    )
  )
  cases.foreach { (fixture, flags, ordinary, values) =>
    test(
      s"$fixture preserves the SINGLE declaration and the independent formulas and cached results in both strict directions"
    ) {
      temp { dir =>
        val src = dir.resolve("source.xlsb"); val xml = dir.resolve("export.xlsx");
        val bin = dir.resolve("back.xlsb")
        copyFixture(fixture, src)
        assertEquals(names(src).map(_._1), Vector(spelling, ordinary))
        assertEquals(
          names(src).take(1).map(t => (t._2, t._3)),
          Vector(flags -> (expr ++ Vector.fill[Byte](20)(-1)))
        )
        assertEquals(names(src)(1)._3, Vector.fill[Byte](8)(0) ++ Vector.fill[Byte](4)(-1))
        val loaded = Excel.read(src.toString)
        val edited = dir.resolve("edited.xlsb")
        Excel.write(
          loaded.put(loaded.sheets(0).put(ARef.from0(4, 8), CellValue.Number(42))),
          edited.toString
        )
        assertEquals(names(edited), names(src))
        strict(src, xml); strict(xml, bin)
        val xmlNames = XML.loadString(
          new String(part(xml, "xl/workbook.xml"), java.nio.charset.StandardCharsets.UTF_8)
        ) \\ "definedName"
        val future =
          xmlNames.find(n => (n \@ "name") == spelling).getOrElse(fail("missing future name"))
        assertEquals(future.attributes.asAttrMap, Map("name" -> spelling, "hidden" -> "1"));
        assertEquals(future.text, "#NAME?")
        assertEquals(names(bin).head, names(src).head.copy(_2 = 0x2000b))
        Vector(src, xml, bin).foreach { p =>
          val w = Excel.read(p.toString)
          assert(w.metadata.definedNames.contains(placeholder))
          values.foreach { (loc, text, error) =>
            w.sheets(0).cells.valueAt(ARef.parse(loc).fold(fail(_), identity)) match
              case f: CellValue.Formula =>
                assertEquals(f.expression, text);
                assertEquals(
                  f.cachedValue,
                  Some(CellValue.Error(CellError.parse(error).fold(fail(_), identity)))
                )
              case x => fail(s"lost formula $loc: $x")
          }
        }
      }
    }
  }
  test(
    "an authored implicit intersection uses the hidden SINGLE name and a real procedure remains a macro"
  ) {
    temp { dir =>
      val src = dir.resolve("test.xlsb"); val xml = dir.resolve("test.xlsx");
      val back = dir.resolve("restored.xlsb")
      val at = ARef.from0(1, 1)
      val sheet =
        Sheet(SheetName.unsafe("S"))
          .put(ARef.from0(0, 0), CellValue.Number(2))
          .put(ARef.from0(0, 1), CellValue.Number(4))
          .put(ARef.from0(0, 2), CellValue.Number(6))
          .put(at, CellValue.Formula("@A1:A3", Some(CellValue.Number(4))))
      Excel.write(Workbook(Vector(sheet)), src.toString)
      strict(src, xml); strict(xml, back)
      val original = part(xml, "xl/worksheets/sheet1.xml")
      assertEquals(
        (XML.loadString(
          new String(original, java.nio.charset.StandardCharsets.UTF_8)
        ) \\ "f").head.text,
        "_xlfn.SINGLE(A1:A3)"
      )
      assertEquals(names(src), names(back));
      assertEquals(Excel.read(back.toString).sheets(0).cells.valueAt(at), sheet.cells.valueAt(at))
      // Same reserved text and error body, but no native fFutureFunction bit.
      Using.resource(FileSystems.newFileSystem(src)) { fs =>
        val p = fs.getPath("/xl/workbook.bin"); val b = Files.readAllBytes(p)
        val changed = Biff12Out.encode { o =>
          checked(Biff12.foldFrames("book", b, ()) { (_, r) =>
            val payload = r.payloadBytes; if r.kind == 39 then payload(2) = 0
            o.record(r.kind, payload); Right(())
          })
        }
        Files.write(p, changed)
      }
      val macroName = Excel.read(src.toString).metadata.definedNames.head
      assert(macroName.xlm && macroName.function)
      val report = WorkbookConversion
        .convert[IO](src, dir.resolve("strict.xlsx"), WorkbookConversion.Policy.Strict)
        .unsafeRunSync()
      assert(report.isLeft)
    }
  }
