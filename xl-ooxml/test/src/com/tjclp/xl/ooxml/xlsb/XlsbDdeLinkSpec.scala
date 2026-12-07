package com.tjclp.xl.ooxml.xlsb

import munit.FunSuite
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.error.XLResult

class XlsbDdeLinkSpec extends FunSuite:
  private def ok[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)
  private val name = "Spot's Bid"
  private val sample = <externalLink><ddeLink ddeService="MarketData" ddeTopic="Quotes"><ddeItems>
    <ddeItem name={name} advise="1" preferPic="true"><values rows="2" cols="3">
      <value t="n"><val>2.25</val></value><value t="b"><val>1</val></value><value t="e"><val>#N/A</val></value>
      <value t="str"><val>Currency</val></value><value t="nil"><val></val></value><value t="str"><val>_x005F_x0009_</val></value>
    </values></ddeItem><ddeItem name="SPOT"/><ddeItem name="spot"/>
  </ddeItems></ddeLink></externalLink>

  test("passive DDE service, topic, flags, positions and typed cached matrix round-trip") {
    val parsed = ok(XlsbExternalBook.fromXml("link", sample))
    val bytes = ok(parsed.binary)
    val restored = ok(XlsbExternalBook.fromBinary("link", bytes))
    assertEquals(restored, parsed)
    val ddl = restored.dde.getOrElse(fail("missing DDE data"))
    assertEquals(ddl.service, "MarketData"); assertEquals(ddl.topic, "Quotes")
    assertEquals(ddl.items.map(_.name), Vector(name, "SPOT", "spot"))
    assertEquals(ddl.items(0).values.map(v => (v.rows, v.cols)), Some((2, 3)))
    assertEquals(ok(XlsbExternalBook.fromXml("link", restored.xml)), parsed)
    assertEquals(ok(restored.binary).toVector, bytes.toVector)
    val context = XlsbFormula.Context(
      externalBooks = Map(1 -> 1),
      externalDefinitions = Map(1 -> restored.symbols),
      externalBookScopes = Set(1)
    )
    for (target, index) <- Vector(name -> 1, "SPOT" -> 2, "spot" -> 3) do
      val text = "[1]!'" + target.replace("'", "''") + "'"
      val wire = ok(XlsbFormula.encode(text, ARef.from0(0, 0), context))
      val expected = Biff12Out.encode(q => {
        q.int(7); q.byte(0x59); q.short(1); q.int(index); q.int(0)
      })
      assertEquals(wire.toVector, expected.toVector)
      assertEquals(
        ok(XlsbFormula.decode(wire, ARef.from0(0, 0), context)),
        XlsbFormula.Decoded.Expression(text, wire.toVector)
      )
  }
  test("a DDE cache matrix must match its declared shape") {
    val bad =
      <externalLink><ddeLink ddeService="MarketData" ddeTopic="Quotes"><ddeItems><ddeItem name="Bid"><values rows="2"><value><val>2</val></value></values></ddeItem></ddeItems></ddeLink></externalLink>
    assert(XlsbExternalBook.fromXml("link", bad).isLeft)
  }
