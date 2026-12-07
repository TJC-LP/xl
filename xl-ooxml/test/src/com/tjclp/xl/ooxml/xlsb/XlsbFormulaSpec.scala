package com.tjclp.xl.ooxml.xlsb

import java.util.HexFormat
import munit.FunSuite
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.error.XLResult

class XlsbFormulaSpec extends FunSuite:
  import XlsbFormula.{Context, Decoded}
  private val b10 = ARef.from1(2, 10)
  private def bytes(hex: String): Array[Byte] = HexFormat.of().parseHex(hex)
  private def value[A](result: XLResult[A]): A = result.fold(e => fail(e.message), identity)
  private def text(
    bytes: Array[Byte],
    at: ARef = b10,
    ctx: Context = Context(),
    shared: Boolean = false
  ): String =
    value(XlsbFormula.decode(bytes, at, ctx, shared)) match
      case Decoded.Expression(s, raw) => assertEquals(raw, bytes.toVector); s
      case other => fail(other.toString)
  private def roundtrip(s: String, ctx: Context = Context()): String =
    text(value(XlsbFormula.encode(s, b10, ctx)), b10, ctx)

  test("Excel-authored Apache POI sample.xlsb Sheet1!B10 SUM is byte-reproducible") {
    val stored = bytes("1100000025000000000800000001c001c01910000000000000")
    assertEquals(text(stored), "SUM(B1:B9)")
    assertEquals(value(XlsbFormula.encode("SUM(B1:B9)", b10)).toVector, stored.toVector)
  }

  test("Excel fixed function records for EXACT, LENB and CONVERT preserve their operand counts") {
    // SheetJS test_files ca82570e, 2013/apachepoi_FormulaEvalTestData.xls.xlsb, sheet1 D488.
    val raw = bytes("0f0000001e7b0017030031003200330041750000000000")
    val at = ARef.from1(4, 488)
    val formula = """EXACT(123,"123")"""
    assertEquals(text(raw, at), formula)
    assertEquals(value(XlsbFormula.encode(formula, at)).toVector, raw.toVector)
    assert(XlsbFormula.encode("EXACT(123)", at).isLeft)

    // Independently authored formula_stress_test.xlsb, Text!B5 and Engineering!B14.
    val examples = Vector(
      (ARef.from1(2, 5), "LENB(C4)", "0a000000440300000002c041d30000000000"),
      (
        ARef.from1(2, 14),
        "CONVERT(C14,D14,E14)",
        "18000000240d00000002c0240d00000003c0240d00000004c041d40100000000"
      )
    )
    examples.foreach { (ref, expression, hex) =>
      assertEquals(text(bytes(hex), ref), expression)
      assertEquals(value(XlsbFormula.encode(expression, ref)).toVector, bytes(hex).toVector)
    }
  }

  test("Excel self-workbook PtgNameX keeps a sheet-scoped name qualified on its owner") {
    import XlsbFormulaTables.{Name, Supplier, Xti}
    val tab = XlsbParts.Tab(com.tjclp.xl.addressing.SheetName.unsafe("Sheet1"), "rId1", None)
    val symbols = XlsbFormulaTables(
      suppliers = Vector(Supplier.Self),
      xtis = Vector(Xti(0, 0, 0), Xti(0, -2, -2)),
      names = Vector(
        Name("SHEETjs", 0, 0, 0, Vector.empty, None),
        Name("SheetJS", -1, 0, 0, Vector.empty, None)
      )
    )
    val ctx = symbols.context(Vector(tab), 0, Map.empty)
    // SheetJS defined_names_simple.xlsb B2, Excel's local name and its same-sheet qualified form.
    val raw = bytes("1500000043010000001940000159010001000000194000010400000000")
    assertEquals(text(raw, b10, ctx), "SHEETjs-Sheet1!SHEETjs")
    assertEquals(roundtrip("SHEETjs-Sheet1!SHEETjs", ctx), "SHEETjs-Sheet1!SHEETjs")
    val localMinusGlobal = bytes("1500000043010000001940000159010002000000194000010400000000")
    assertEquals(text(localMinusGlobal, b10, ctx), "SHEETjs-[0]!SheetJS")
    val encodedGlobal = value(XlsbFormula.encode("[0]!SheetJS", b10, ctx))
    assertEquals(encodedGlobal.toVector, bytes("070000005901000200000000000000").toVector)
    assertEquals(text(bytes("05000000430200000000000000"), b10, ctx), "[0]!SheetJS")
    val names = Vector(
      com.tjclp.xl.workbooks.DefinedName("SHEETjs", "1", Some(0)),
      com.tjclp.xl.workbooks.DefinedName("SheetJS", "2")
    )
    val w = com.tjclp.xl.workbooks.Workbook(
      Vector(com.tjclp.xl.sheets.Sheet(tab.name)),
      com.tjclp.xl.workbooks.WorkbookMetadata(definedNames = names)
    )
    val calc = new XlsbCalculation(w)
    val authored = value(XlsbFormula.encode("SHEETjs-Sheet1!SHEETjs", b10, calc.context(Some(0))))
    assertEquals(text(authored, b10, ctx), "SHEETjs-Sheet1!SHEETjs")
    assertEquals(
      value(XlsbFormula.encode("[0]!SheetJS", b10, calc.context(Some(0)))).toVector,
      encodedGlobal.toVector
    )
    val directory = value(
      Biff12.foldFrames("book", value(calc.workbookRecords), Vector.empty[XlsbFormulaTables.Xti]) {
        (entries, r) =>
          if r.kind == 362 then symbols.copy(xtis = Vector.empty).record(r).map(_.xtis)
          else Right(entries)
      }
    )
    assertEquals(directory, symbols.xtis)
  }

  test("Excel arithmetic and name function bytes from Apache POI testVarious.xlsb") {
    val ref = ARef.from1(2, 13)
    val mul = bytes("0b000000440c00000002c01e02000500000000")
    assertEquals(text(mul, ref), "C13*2")
    assertEquals(value(XlsbFormula.encode("=C13*2", ref)).toVector, mul.toVector)
    val sin = bytes("08000000430100000041100000000000")
    assertEquals(text(sin, ref, Context(names = Map(1 -> "Angle"))), "COS(Angle)")
    value(XlsbFormula.decode(sin, ref)) match
      case Decoded.Opaque(_, raw) => assertEquals(raw, sin.toVector)
      case other => fail(other.toString)
  }

  test("shared formula dependent retains its real master row and column from rgcb") {
    val stored =
      bytes("0500000001010000000400000000000000") // LibreOffice corpus shared_formula.xlsb A3
    value(XlsbFormula.decode(stored, ARef.from1(1, 3))) match
      case Decoded.SharedAnchor(ref, original) =>
        assertEquals(ref, ARef.from1(1, 2))
        assertEquals(original, stored.toVector)
      case other => fail(other.toString)
  }

  test("shared references keep relative column and signed row offsets with wrap at grid edges") {
    val master = ARef.from1(2, 2)
    val raw = value(XlsbFormula.encode("A1+$B1+A$1+$B$1", master, shared = true))
    assertEquals(raw.slice(4, 11).toVector, bytes("4cffffffffffff").toVector)
    assertEquals(text(raw, ARef.from1(4, 4), shared = true), "C3+$B3+C$1+$B$1")
    assertEquals(text(raw, ARef.from1(1, 1), shared = true), "XFD1048576+$B1048576+XFD$1+$B$1")
  }

  test("cross-sheet and workbook-name indices are resolved explicitly") {
    val ctx = Context(sheets = Map(11 -> "Données Q1"), names = Map(3 -> "Margin"))
    assertEquals(
      roundtrip("SUM('Données Q1'!$A4:B$5)*Margin", ctx),
      "SUM('Données Q1'!$A4:B$5)*Margin"
    )
    assert(XlsbFormula.encode("Other!A1", b10, ctx).isLeft)
    assert(XlsbFormula.encode("UnboundName+2", b10, ctx).isLeft)
  }

  test("author literals, mixed anchors, omitted arguments, fixed/variable and branching calls") {
    val formulas = Seq(
      "1-(2-3)",
      "ABS(-$C3)^2&\"é\"\"x\"",
      "A1<=1.5",
      "TRUE<>FALSE",
      "PI()*100%",
      "IF(A1>0,IFERROR(A1/#DIV/0!,0),CHOOSE(2,1,2))",
      "ROUND(A1,2)",
      "SUM(A1,2,B3)",
      "INDEX(B1:D10,2,)",
      "COUNTIFS(B1:B2,1,C1:C2,2)",
      "SUM({1,-2.5;TRUE,#N/A})",
      "CONCATENATE(\"\",\"hi\")"
    )
    formulas.foreach(s => assertEquals(roundtrip(s), s))
  }

  test("modern named functions round-trip through the special 255 function id") {
    val ctx = Context(names = Map(17 -> "_xlfn.XLOOKUP"))
    assertEquals(
      roundtrip("_xlfn.XLOOKUP(A1,B1:B10,C1:C10)", ctx),
      "XLOOKUP(A1,B1:B10,C1:C10)"
    )
  }

  test("malformed frames and stacks fail, unknown tokens preserve the exact bytes") {
    Seq(
      "",
      "01000000",
      "010000001e00000000",
      "010000000300000000",
      "010000001601000000",
      "040000001e01001e00000000"
    )
      .foreach(raw => assert(XlsbFormula.decode(bytes(raw), b10).isLeft))
    val ext = bytes("0200000018fe00000000")
    value(XlsbFormula.decode(ext, b10)) match
      case Decoded.Opaque(_, raw) => assertEquals(raw, ext.toVector)
      case other => fail(other.toString)
    assert(XlsbFormula.encode("(((((" + "(" * 200 + "1" + ")" * 205, b10).isLeft)
    assert(XlsbFormula.encode("1e99999999", b10).isLeft)
    assert(XlsbFormula.encode("1+2 trailing", b10).isLeft)
    assert(XlsbFormula.encode("COUNTIFS(A1,1,B1)", b10).isLeft)
  }

  test("modern calls and lexical parameter names are allocated once, excluding quoted strings") {
    val expressions = Vector(
      "LET(amount,2,amount*3)",
      "XLOOKUP(2,A1:A4,B1:B4)",
      "LAMBDA(x,x+1)(A1)",
      "FILTER(B1:B4,A1:A4>1)",
      "IFNA(A1,0)&\"SEQUENCE(2)\""
    )
    val cells = expressions.zipWithIndex.map { (f, i) =>
      com.tjclp.xl.cells.Cell(ARef.from0(3, i), com.tjclp.xl.cells.CellValue.Formula(f))
    }
    val sheet = com.tjclp.xl.sheets.Sheet(
      com.tjclp.xl.addressing.SheetName.unsafe("Data"),
      com.tjclp.xl.sheets.CellStore.from(cells)
    )
    val wb = com.tjclp.xl.workbooks.Workbook(sheet)
    val calc = new XlsbCalculation(wb)
    assertEquals(
      calc.generatedNames,
      Vector(
        "_xlfn.LET",
        "_xlpm.amount",
        "_xlfn.XLOOKUP",
        "_xlfn.LAMBDA",
        "_xlpm.x",
        "_xlfn._xlws.FILTER",
        "_xlfn.IFNA"
      )
    )
    assert(expressions.forall(f => roundtrip(f, calc.context(Some(0))) == f))
    val encoded = value(XlsbWriter.parts(wb)).toMap
    val stored =
      value(Biff12.fold("book", encoded("xl/workbook.bin"), 131, 132, Vector.empty[(String, Int)]) {
        (names, r) =>
          if r.kind == 39 then
            for
              name <- r.string(9, 255)
              flags <- r.int(0)
            yield names :+ (name -> flags)
          else Right(names)
      })
    assertEquals(
      stored,
      calc.generatedNames.map(s => s -> (if s.startsWith("_xlpm.") then 1 else 0x2000b))
    )
  }

  test("whole rows and columns preserve mixed anchoring and match independent workbook tokens") {
    val gold = Vector(
      "SUM(A:A)" -> "110000002500000000ffff0f00004000401910000000000000",
      "SUM(1:1)" -> "110000002500000000000000000080ffbf1910000000000000"
    )
    gold.foreach { (expr, wire) =>
      assertEquals(text(bytes(wire)), expr)
      assertEquals(value(XlsbFormula.encode(expr, b10)).toVector, bytes(wire).toVector)
    }
    val ctx = Context(sheets = Map(8 -> "Q 1"))
    Vector("SUM($A:B)", "SUM($2:4)", "SUM('Q 1'!$A:$D)", "SUM('Q 1'!2:4)").foreach(s =>
      assertEquals(roundtrip(s, ctx), s)
    )
    val master = ARef.from1(2, 2)
    val raw = value(XlsbFormula.encode("SUM(A:B)+SUM(1:2)", master, shared = true))
    assertEquals(text(raw, ARef.from1(4, 4), shared = true), "SUM(C:D)+SUM(3:4)")
  }

  test("unions, intersections and computed range ends round-trip with value/reference classes") {
    val refs = Vector(
      "SUM((A1:B1,A3:B3))",
      "SUM(A1:A3 A2:A4)",
      "SUM(A1:INDEX(A1:A4,2))",
      "SUM((A:A,C:C),B:B)",
      "SUM((A1:A3,B1:B3) B2:C3)"
    )
    refs.foreach(s => assertEquals(roundtrip(s), s))
    // MS-XLSB PtgMemArea from an independently generated workbook includes an auxiliary Ref8U list.
    val stored = bytes(
      "2600000026000000001b0025000000000200000000c000c025010000000300000000c000c00f19100000140000000100000000000000000000000000000000000000"
    )
    assertEquals(text(stored), "SUM(A1:A3 A2:A4)")
  }

  test("resident structured references match independent BIFF12 table tokens and column order") {
    val table = XlsbFormula.Table(
      "Sales sheet",
      "Sales",
      "Sales",
      com.tjclp.xl.addressing.CellRange(ARef.from0(0, 0), ARef.from0(2, 4)),
      Vector("Units", "Net amount", "Row value")
    )
    val ctx = Context(
      sheets = Map(0 -> "Sales sheet"),
      tables = Map(1 -> table),
      currentSheet = Some("Sales sheet")
    )
    val pairs = Vector(
      ("SUM(Sales[Net amount])", "1200000018190000010001000000010001001910000000000000"),
      (
        "SUM(Sales[[#Data],[Units]:[Net amount]])",
        "1200000018190000120001000000000001001910000000000000"
      ),
      ("SUM(Sales[])", "1200000018190000000001000000000000001910000000000000"),
      (
        "SUM(Sales[[#Headers],[#Data],[Units]])",
        "1200000018190000190001000000000000001910000000000000"
      )
    )
    pairs.foreach { (s, raw) =>
      assertEquals(text(bytes(raw), b10, ctx), s)
      assertEquals(value(XlsbFormula.encode(s, b10, ctx)).toVector, bytes(raw).toVector)
    }
    val at = ARef.from0(2, 1)
    val code = value(XlsbFormula.encode("[@Units]*[@[Net amount]]", at, ctx))
    assertEquals(text(code, at, ctx), "Sales[[#This Row],[Units]]*Sales[[#This Row],[Net amount]]")
    assertEquals(
      code.toVector,
      bytes("1d000000181900004104010000000000000018190000410401000000010001000500000000").toVector
    )
    assert(XlsbFormula.encode("SUM(Sales[Missing])", b10, ctx).isLeft)
    assert(XlsbFormula.encode("[@Units]", b10, ctx).isLeft)
    val escaped =
      ctx.copy(tables = Map(1 -> table.copy(columns = Vector("a]b", "#Data", "O'Brien"))))
    assertEquals(
      roundtrip("SUM(Sales[a']b],Sales['#Data],Sales[O''Brien])", escaped),
      "SUM(Sales[a']b],Sales['#Data],Sales[O''Brien])"
    )
  }

  test("deleted three-dimensional ranges retain their sheet qualifier through the XML spelling") {
    val ctx = Context(sheets = Map(1 -> "Sheet1", 2 -> "Sales Q2", 3 -> "[1]Sales Q2"))
    // Raw BrtName.MyBrokenRange from calamine tests/issues.xlsb.
    val source = java.util.HexFormat.of().parseHex("0f0000003d010006000000060000000000030000000000")
    val decoded =
      XlsbFormula.decode(source, ARef.from0(0, 0), ctx).fold(e => fail(e.message), identity)
    decoded match
      case Decoded.Expression(s, _) => assertEquals(s, "Sheet1!#REF!")
      case other => fail(s"unexpected deleted reference $other")
    Vector("Sheet1!#REF!", "'Sales Q2'!#REF!", "'[1]Sales Q2'!#REF!", "SUM(Sheet1!#REF!)").foreach {
      expr =>
        assertEquals(roundtrip(expr, ctx), expr)
    }
  }
