package com.tjclp.xl.ooxml.xlsb
import munit.FunSuite
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.error.XLResult

class XlsbExternalNamesSpec extends FunSuite:
  private def ok[A](x: XLResult[A]): A = x.fold(e => fail(e.message), identity)
  private val at = ARef.from0(0, 0)
  private val tabs = Vector("Facts", "Local Facts")
  private val hex = java.util.HexFormat.of()
  private def foreignValue(s: String) = hex.parseHex(s).drop(4).toVector
  test(
    "global and local external declarations decode as independently produced compact reference records"
  ) {
    // Direct observations from headless Aspose.Cells XLSB output. iSheet=2 is tab index 1.
    val samples = Vector(
      "0d0000003b000000000000020000000000" -> "'Facts'!$A$1:$A$3",
      "090000003a0100010003000100" -> "'Local Facts'!$B$4",
      "020000001c17" -> "#REF!"
    )
    samples.foreach { (raw, text) =>
      val b = foreignValue(raw)
      assertEquals(XlsbExternalNames.decode(b, tabs), Right(Some(text)))
      assertEquals(XlsbExternalNames.encode(text, tabs), Right(b))
    }
    assertEquals(XlsbExternalNames.decode(Vector.empty, tabs), Right(None))
    val extra = Vector("'Facts:Local Facts'!$A3:B$8", "'Facts'!#REF!", "'Facts'!$IV$65536")
    extra.foreach(t =>
      assertEquals(
        XlsbExternalNames.encode(t, tabs).flatMap(XlsbExternalNames.decode(_, tabs)),
        Right(Some(t))
      )
    )
    assert(XlsbExternalNames.encode("Facts!IW1", tabs).isLeft)
  }

  test(
    "a PtgNameX references the original supplier ordinal even when a name is undefined or scoped"
  ) {
    val symbols = XlsbExternalNames.Symbols(
      tabs,
      Vector("Budget" -> None, "Tax" -> Some(1), "Unknown" -> None, "Budget" -> Some(1))
    )
    val ctx = XlsbFormula.Context(
      sheets = Map(2 -> "[1]Local Facts"),
      externalBooks = Map(2 -> 1, 3 -> 1),
      externalDefinitions = Map(1 -> symbols),
      externalBookScopes = Set(3)
    )
    val pairs = Vector(
      "[1]!Budget" -> (3, 1),
      "'[1]Local Facts'!Tax" -> (2, 2),
      "[1]!Unknown" -> (3, 3),
      "'[1]Local Facts'!Budget" -> (2, 4)
    )
    pairs.foreach { case (text, (xti, name)) =>
      val raw = ok(XlsbFormula.encode(text, at, ctx))
      assertEquals(raw.slice(4, 11).toVector, Vector(0x59, xti, 0, name, 0, 0, 0).map(_.toByte))
      ok(XlsbFormula.decode(raw, at, ctx)) match
        case XlsbFormula.Decoded.Expression(value, _) => assertEquals(value, text)
        case other => fail(s"unexpected external name token $other")
    }
    val unresolvedScope = ctx.copy(externalBooks = ctx.externalBooks.updated(6, 1))
    assertEquals(unresolvedScope.externalName(6, 2), None)
    val callable = "[1]!Budget(1)"
    val call = ok(XlsbFormula.encode(callable, at, ctx))
    assertEquals(
      ok(XlsbFormula.decode(call, at, ctx)).asInstanceOf[XlsbFormula.Decoded.Expression].text,
      callable
    )
    assertEquals(XlsbCalculation.symbols(callable), Vector.empty)
    val unknown = hex.parseHex("070000005903000d00000000000000")
    assert(ok(XlsbFormula.decode(unknown, at, ctx)).isInstanceOf[XlsbFormula.Decoded.Opaque])
  }

  test(
    "a source-only unresolved definition retains its name position and a precisely reported cross-format loss"
  ) {
    val names = Vector(
      <definedName name="Budget" refersTo="'Facts'!$A$1:$A$3"/>,
      <definedName name="Complex" refersTo="OFFSET(Facts!A1,0,2)"/>,
      <definedName name="Tax" sheetId="1" refersTo="'Local Facts'!$B$4"/>,
      <definedName name="Missing"/>
    )
    val result = names.map(e => ok(XlsbExternalNames.fromXml(e, tabs)))
    assertEquals(result.flatMap(_._2).size, 1)
    val book = XlsbExternalBook("rId1", tabs, Vector.empty, Vector.empty, result.map(_._1))
    val read = ok(XlsbExternalBook.fromBinary("link", ok(book.binary)))
    assertEquals(
      read.symbols.names,
      Vector("Budget" -> None, "Complex" -> None, "Tax" -> Some(1), "Missing" -> None)
    )
    assertEquals(
      read.names.map(_.text),
      Vector(Some("'Facts'!$A$1:$A$3"), None, Some("'Local Facts'!$B$4"), None)
    )
  }

  test(
    "a first global external reference appends one workbook-scoped XTI without renumbering other suppliers"
  ) {
    val source = Biff12Out.encode { p =>
      p.record(131); p.record(143);
      p.record(
        156,
        Biff12Out.encode(q => { q.int(0); q.int(1); q.wideString("rId1"); q.wideString("S") })
      );
      p.record(144); p.record(353); p.record(357)
      p.record(355, Biff12Out.encode(_.wideString("rIdExt")));
      p.record(362, Biff12Out.encode(q => { q.int(1); q.int(1); q.int(0); q.int(0) }));
      p.record(354); p.record(132)
    }
    val initial = ok(XlsbParts.workbook("book", source, model = true))
    val (next, extended) = ok(XlsbFutureSymbols.append("book", source, Vector("SUM([1]!Budget)")))
    assertEquals(extended.tables.xtis.take(1), initial.tables.xtis)
    assertEquals(extended.tables.xtis.lastOption, Some(XlsbFormulaTables.Xti(1, -2, -2)))
    val metadata = Map("rIdExt" -> XlsbExternalNames.Symbols(tabs, Vector("Tax" -> Some(1))))
    val (_, local) = ok(
      XlsbFutureSymbols.appendScoped("book", source, Vector(0 -> "'[1]Local Facts'!Tax"), metadata)
    )
    assertEquals(
      local.tables.xtis,
      Vector(XlsbFormulaTables.Xti(1, 0, 0), XlsbFormulaTables.Xti(1, 1, 1))
    )
    assertEquals(local.tables.linked, metadata)
    val (again, _) = ok(XlsbFutureSymbols.append("book", next, Vector("SUM([1]!Budget)")))
    assert(java.util.Arrays.equals(again, next))
    assertEquals(
      XlsbExternalNames.qualifiers("""SUM([1]!Budget,"[7]!ignored",'[2]Local'!Tax)"""),
      Set(1 -> "", 2 -> "Local")
    )
  }

  test(
    "interleaved suppliers and per-book ordinals resolve independently, including a hidden cache-only link"
  ) {
    import XlsbFormulaTables.{Supplier, Xti}
    val one = XlsbExternalNames.Symbols(Vector("A"), Vector("OnlyFirst" -> None))
    val two = XlsbExternalNames.Symbols(
      Vector("B", "Local B"),
      Vector("Unavailable" -> None, "Rate" -> Some(1), "Rate" -> None)
    )
    val lookup = XlsbFormulaTables(
      suppliers = Vector(
        Supplier.CurrentSheet,
        Supplier.External("rId7"),
        Supplier.Addin,
        Supplier.Self,
        Supplier.External("rId3")
      ),
      xtis = Vector(Xti(3, 0, 0), Xti(4, -2, -2), Xti(2, -2, -2), Xti(1, -2, -2), Xti(4, 1, 1)),
      placeholders = Map(2 -> Vector("_xll.EXTRA")),
      linked = Map("rId3" -> two, "rId7" -> one)
    )
    val ctx = lookup.context(Vector.empty, -1, Map("rId7" -> one.tabs, "rId3" -> two.tabs))
    assertEquals(ctx.externalName(1, 1), Some("[2]!Unavailable"))
    assertEquals(ctx.externalName(1, 3), Some("[2]!Rate"))
    assertEquals(ctx.externalName(4, 2), Some("'[2]Local B'!Rate"))
    assertEquals(ctx.externalName(4, 3), Some("[2]!Rate"))
    assertEquals(ctx.externalName(3, 1), Some("[1]!OnlyFirst"))
    assertEquals(ctx.externalName(2, 1), Some("_xll.EXTRA"))
  }
