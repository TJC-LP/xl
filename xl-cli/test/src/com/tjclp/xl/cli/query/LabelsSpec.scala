package com.tjclp.xl.cli.query

import munit.FunSuite

class LabelsSpec extends FunSuite:

  test("normalisation drops footnote marks, unit parentheticals and indents") {
    assertEquals(Labels.tokens("Revenue¹"), Vector("revenue"))
    assertEquals(Labels.tokens("EBITDA*"), Vector("ebitda"))
    assertEquals(Labels.tokens("Adjusted EBITDA (1)"), Vector("adjusted", "ebitda"))
    assertEquals(Labels.tokens("Income Statement ($ in millions)"), Vector("income", "statement"))
    assertEquals(Labels.tokens("Shipments (000s)"), Vector("shipment"))
    assertEquals(Labels.tokens("Revenue ($mm)"), Vector("revenue"))
    assertEquals(Labels.tokens("  Gross Margin %"), Vector("gross", "margin", "%"))
    assertEquals(Labels.tokens("($ in millions)"), Vector.empty[String])
    assertEquals(Labels.tokens("Total:"), Vector("total"))
  }

  test("& and hyphens inside words are deleted; / and other punctuation split") {
    assertEquals(Labels.tokens("SG&A"), Vector("sga"))
    assertEquals(Labels.tokens("P&L"), Vector("pl"))
    assertEquals(Labels.tokens("On-time delivery %"), Vector("ontime", "delivery", "%"))
    assertEquals(
      Labels.tokens("Entry EV / EBITDA multiple"),
      Vector("entry", "ev", "ebitda", "multiple")
    )
    assertEquals(Labels.tokens("EV/EBITDA"), Vector("ev", "ebitda"))
  }

  test("synonyms: phrase rules before token rules") {
    assertEquals(Labels.tokens("Net Sales"), Vector("revenue"))
    assertEquals(Labels.tokens("Sales & Marketing"), Vector("salesmarketing"))
    assertEquals(Labels.tokens("Cost of Goods Sold"), Vector("cogs"))
    assertEquals(Labels.tokens("Operating Income (EBIT)"), Vector("ebit"))
    assertEquals(Labels.tokens("Free cash flow"), Vector("fcf"))
    assertEquals(Labels.tokens("Adj. EBITDA"), Vector("adjusted", "ebitda"))
    assertEquals(Labels.tokens("Var"), Vector("variance"))
    assertEquals(Labels.tokens("Total Operating Expenses"), Vector("total", "opex"))
    // gross margin is not gross profit
    assert(!Labels.tokens("Gross Margin %").contains("grossprofit"))
  }

  test("canonical tokens are fixed points: `COGS` meets `cost of goods sold`") {
    Labels.canonicals.foreach(c => assertEquals(Labels.tokens(c), Vector(c), c))
    assert(Labels.tokens("Total COGS").contains("cogs"))
    assertEquals(Labels.tokens("Cost of Sales"), Vector("cogs"))
  }

  test("a possessive 's is dropped") {
    assertEquals(Labels.tokens("Acme's revenue"), Vector("acme", "revenue"))
    assertEquals(Labels.tokens("Acme’s EBITDA"), Vector("acme", "ebitda"))
  }

  test("plurals fold, short words and -ss endings stay") {
    assertEquals(Labels.singular("expenses"), "expense")
    assertEquals(Labels.singular("taxes"), "tax")
    assertEquals(Labels.singular("gross"), "gross")
    assertEquals(Labels.singular("ids"), "ids")
  }

  test("the four example scores") {
    def close(a: Double, b: Double) = assert(math.abs(a - b) < 0.005, s"$a != $b")
    close(Labels.score(Vector("ebitda"), Labels.tokens("EBITDA")), 1.0)
    close(Labels.score(Vector("ebitda"), Labels.tokens("Adjusted EBITDA (1)")), 0.75)
    close(Labels.score(Vector("ebitda"), Labels.tokens("EBITDA Margin %")), 0.67)
    close(Labels.score(Vector("revenue"), Labels.tokens("Total Revenue")), 0.97)
  }

  test("one edit matches tokens of five or more letters, at 0.9") {
    assertEquals(Labels.tokenMatch("revenue", "revenu"), 0.9)
    assertEquals(Labels.tokenMatch("ebit", "ebitda"), 0.0)
    assertEquals(Labels.tokenMatch("capex", "capex"), 1.0)
  }

  test("numbers: one token with trailing zeros dropped; numbers never meet by one edit") {
    assertEquals(Labels.tokens("9.0x Exit Multiple"), Vector("9x", "exit", "multiple"))
    assertEquals(Labels.tokens("9.00x"), Vector("9x"))
    assertEquals(Labels.tokens("10.0x"), Vector("10x"))
    assertEquals(Labels.tokens("7.50%"), Vector("7.5", "%"))
    assertEquals(Labels.tokens("R-4000"), Vector("r4000"))
    assertEquals(Labels.tokenMatch("10x", "9x"), 0.0)
    assertEquals(Labels.tokenMatch("12.5x", "12.6x"), 0.0)
    assertEquals(Labels.tokenMatch("revenue", "revenus"), 0.9)
  }

  test("synonyms: end and closing, opening, ex and excl, last year") {
    assertEquals(Labels.tokens("Closing balance"), Vector("ending", "balance"))
    assertEquals(Labels.tokens("Opening cash"), Vector("beginning", "cash"))
    assertEquals(Labels.tokens("Overall (ex Halberd)"), Vector("overall", "excluding", "halberd"))
    assertEquals(Labels.tokens("Revenue excl. Halberd"), Vector("revenue", "excluding", "halberd"))
    assertEquals(Labels.tokens("Revenue last year"), Vector("revenue", "prioryear"))
    assertEquals(Labels.tokens("Var vs PY"), Vector("variance", "vs", "prioryear"))
  }
