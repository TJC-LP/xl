package com.tjclp.xl.io

import java.io.StringWriter
import java.time.LocalDateTime

import fs2.Stream
import fs2.data.xml.render
import munit.FunSuite

import com.tjclp.xl.cells.{CellError, CellValue, FormulaKind}
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.{FormulaInjectionPolicy, XmlSecurity}
import com.tjclp.xl.richtext.{RichText, TextRun}

class StreamingRowEncoderSpec extends FunSuite:
  private val policy = FormulaInjectionPolicy.Escape
  private val rows = List(
    StyledRowData(1, Map.empty),
    StyledRowData(2, Map(26 -> CellValue.Empty)),
    StyledRowData(
      3,
      Map(
        16383 -> CellValue.Text("=1+2"),
        25 -> CellValue.Text("  repeated  "),
        26 -> CellValue.RichText(RichText(TextRun("bold").bold.red, TextRun(" normal"))),
        701 -> CellValue.DateTime(LocalDateTime.of(2024, 1, 1, 12, 0)),
        702 -> CellValue.Error(CellError.Div0),
        0 -> CellValue.Text("=1+2"),
        1 -> CellValue.Empty
      ),
      Map(0 -> 4, 25 -> 3, 26 -> 99, 702 -> 4)
    ),
    StyledRowData(
      4,
      Map(
        2 -> CellValue.Formula(
          "SEQUENCE(2)",
          Some(CellValue.Number(BigDecimal(1))),
          FormulaKind.dynamicArray(ref"C4:C5")
        ),
        1 -> CellValue.Formula(
          "TABLE(,A1)",
          Some(CellValue.Bool(true)),
          FormulaKind.DataTable(ref"B4:B4", false, false, Some(ref"A1"), None)
        ),
        0 -> CellValue.Text("  repeated  ")
      ),
      Map(2 -> 4)
    ),
    StyledRowData(5, Map(0 -> CellValue.Text("🙂" * 5000), 1 -> CellValue.Bool(false))),
    StyledRowData(6, Map(0 -> CellValue.Number(BigDecimal("1.234567890123456789"))))
  )

  for shared <- List(false, true) do
    test(s"direct row encoding matches the event renderer and accumulators, shared=$shared") {
      val remap = Map(3 -> 0, 4 -> 2)
      val expectedSst = Option.when(shared)(new SstAccumulator)
      val expectedMetadata = new StreamingCellMetadata
      val events = rows.flatMap { row =>
        val styles = row.cellStyles.flatMap((col, id) => remap.get(id).map(col -> _))
        StreamingXmlWriter.styledRowToEvents(
          row.copy(cellStyles = styles),
          policy,
          expectedSst,
          expectedMetadata.indexFor
        )
      }
      val expected = Stream.emits(events).through(render.raw[fs2.Pure]()).toList.mkString
      val sst = Option.when(shared)(new SstAccumulator)
      val metadata = new StreamingCellMetadata
      val encoder = new StreamingXmlWriter.RowEncoder(policy, sst, metadata)
      val out = new StringWriter
      rows.foreach(row => encoder.writeStyled(row, remap, out))
      assertEquals(out.toString, expected)
      assertEquals(sst.map(_.toSharedStrings), expectedSst.map(_.toSharedStrings))
      assertEquals(metadata.part, expectedMetadata.part)
    }

  test("automatic dimensions count explicit empty cells, without emitting empty rows") {
    val out = new StringWriter
    val bounds = new BoundsAccumulator
    val encoder =
      new StreamingXmlWriter.RowEncoder(policy, None, new StreamingCellMetadata, Some(bounds))
    encoder.write(RowData(1, Map.empty), out)
    encoder.write(RowData(2, Map(0 -> CellValue.Empty)), out)
    encoder.write(RowData(3, Map(1 -> CellValue.Bool(true), 2 -> CellValue.Empty)), out)
    encoder.write(RowData(4, Map.empty), out)
    assertEquals(bounds.dimension, Some(ref"A2:C3"))
    assertEquals(out.toString, "<row r=\"3\"><c r=\"B3\"\n   t=\"b\"><v>1</v></c></row>")
  }

  test("user text, formulas, caches and font names cannot inject XML markup") {
    val text = "A&B <tag> ]]> 🙂"
    val formula = """IF(A1<2,"x"&"y","")"""
    val name = """Font "A&B" <test>"""
    val row = RowData(
      1,
      Map(
        0 -> CellValue.Text(text),
        1 -> CellValue.Formula(formula, Some(CellValue.Text(text))),
        2 -> CellValue.RichText(RichText(TextRun(text).fontFamily(name)))
      ),
      Map(0 -> 4)
    )
    val out = new StringWriter
    new StreamingXmlWriter.RowEncoder(policy, None, new StreamingCellMetadata).write(row, out)
    val xml = XmlSecurity.parseSafe(out.toString, "row").fold(e => fail(e.message), identity)
    assertEquals((xml \ "c" \ "is" \ "t").text, text)
    assertEquals((xml \ "c" \ "f").text, formula)
    assertEquals((xml \ "c" \ "v").text, text)
    assertEquals((xml \ "c" \ "is" \ "r" \ "t").text, text)
    assertEquals((xml \ "c" \ "is" \ "r" \ "rPr" \ "name" \ "@val").text, name)
    assert((xml \ "c" \ "@s").isEmpty)
  }
