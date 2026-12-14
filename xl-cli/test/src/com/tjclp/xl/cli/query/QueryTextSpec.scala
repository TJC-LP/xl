package com.tjclp.xl.cli.query

import munit.FunSuite

class QueryTextSpec extends FunSuite:

  private val vocabulary: Set[String] =
    QueryFixtures.all.map(_._1).flatMap(QueryText.fileTokens).toSet

  /** (question, terms, period, entity, sheet hint) for every eval question. */
  private val expected
    : Vector[(String, Vector[String], Option[String], Vector[String], Option[String])] =
    Vector(
      ("Q3 EBITDA for Acme", Vector("ebitda"), Some("Q3"), Vector("acme"), None),
      (
        "Q3 EBITDA for Acme in Summary",
        Vector("ebitda"),
        Some("Q3"),
        Vector("acme"),
        Some("Summary")
      ),
      (
        "Acme revenue FY2025 in P&L",
        Vector("revenue"),
        Some("FY2025"),
        Vector("acme"),
        Some("P&L")
      ),
      ("Borealis revenue Q2 2025", Vector("revenue"), Some("Q2 2025"), Vector("borealis"), None),
      ("Cobalt EBITDA 2024", Vector("ebitda"), Some("FY2024"), Vector("cobalt"), None),
      ("Cobalt revenue 2025E", Vector("revenue"), Some("FY2025 Estimate"), Vector("cobalt"), None),
      ("Dunmore revenue March 2025", Vector("revenue"), Some("Mar 2025"), Vector("dunmore"), None),
      (
        "Everline Q4 2025 gross profit",
        Vector("grossprofit"),
        Some("Q4 2025"),
        Vector("everline"),
        None
      ),
      (
        "Acme entry EV/EBITDA multiple",
        Vector("entry", "ev", "ebitda", "multiple"),
        None,
        Vector("acme"),
        None
      ),
      ("Borealis sponsor equity", Vector("sponsor", "equity"), None, Vector("borealis"), None),
      (
        "Cobalt LBO 2028 free cash flow",
        Vector("fcf"),
        Some("FY2028"),
        Vector("cobalt", "lbo"),
        None
      ),
      ("Dunmore MOIC", Vector("moic"), None, Vector("dunmore"), None),
      (
        "Everline Q3 2026 budget revenue",
        Vector("revenue"),
        Some("Q3 2026 Budget"),
        Vector("everline"),
        None
      ),
      (
        "Everline Q3 2026 revenue variance",
        Vector("revenue", "variance"),
        Some("Q3 2026"),
        Vector("everline"),
        None
      ),
      (
        "Acme Engineering headcount Jun 2026",
        Vector("engineering", "headcount"),
        Some("Jun 2026"),
        Vector("acme"),
        None
      ),
      (
        "Dunmore on-time delivery % Q3 2025",
        Vector("ontime", "delivery", "%"),
        Some("Q3 2025"),
        Vector("dunmore"),
        None
      ),
      ("Fjord net sales West", Vector("revenue", "west"), None, Vector("fjord"), None),
      ("Everline Q3 revenue", Vector("revenue"), Some("Q3"), Vector("everline"), None),
      ("Cobalt margin 2024", Vector("margin"), Some("FY2024"), Vector("cobalt"), None),
      (
        "Acme customer churn Q3 2025",
        Vector("customer", "churn"),
        Some("Q3 2025"),
        Vector("acme"),
        None
      )
    )

  test("the eval's questions are the ones this table covers") {
    import cats.effect.unsafe.implicits.global
    val texts = QueryEval.questions().unsafeRunSync()._1.map(_("question").str)
    assertEquals(texts, expected.map(_._1))
  }

  expected.foreach { (text, terms, period, entity, hint) =>
    test(s"parse: $text") {
      val p = QueryText.parse(text, vocabulary)
      assertEquals(p.terms, terms)
      assertEquals(p.period.map(_.show), period)
      assertEquals(p.entity, entity)
      assertEquals(p.sheetHint, hint)
    }
  }

  test("a hint that is not used parses again as ordinary words") {
    val p = QueryText.parse("Acme change in NWC 2026", vocabulary, allowHint = false)
    assertEquals(p.sheetHint, None)
    assertEquals(p.terms, Vector("change", "nwc"))
    assertEquals(p.period.map(_.show), Some("FY2026"))
  }

  test("`<label> in <period> for <Entity>`: parsed without the hint, the entity is kept") {
    val revenue = QueryText.parse("revenue in Q3 2025 for Juniper", vocabulary, allowHint = false)
    assertEquals(revenue.entity, Vector("juniper"))
    assertEquals(revenue.terms, Vector("revenue"))
    assertEquals(revenue.period.map(_.show), Some("Q3 2025"))
    val heads =
      QueryText.parse("Engineering headcount in Jun 2026 for Harbor", vocabulary, allowHint = false)
    assertEquals(heads.entity, Vector("harbor"))
    assertEquals(heads.terms, Vector("engineering", "headcount"))
    assertEquals(heads.period.map(_.show), Some("Jun 2026"))
  }

  test("for/of names an entity only with words outside the finance lexicon") {
    val p = QueryText.parse("Acme cost of goods sold Q3 2025", vocabulary)
    assertEquals(p.terms, Vector("cogs"))
    assertEquals(p.entity, Vector("acme"))
  }

  test("`of <words>` names an entity only when a file name holds them; `for` always does") {
    val days = QueryText.parse("Acme days of inventory Q3 2025", vocabulary)
    assertEquals((days.terms, days.entity), (Vector("day", "inventory"), Vector("acme")))
    val of = QueryText.parse("revenue of Acme Q3 2025", vocabulary)
    assertEquals((of.terms, of.entity), (Vector("revenue"), Vector("acme")))
    assertEquals(QueryText.parse("revenue for Zeta", vocabulary).entity, Vector("zeta"))
    val sheetOf = QueryText.parse("Q3 EBITDA in Summary of Acme", vocabulary)
    assertEquals((sheetOf.sheetHint, sheetOf.entity), (Some("Summary"), Vector("acme")))
  }

  test("question words are dropped; free words are soft terms; `US` and `IT` stay") {
    val which = QueryText.parse("Which segment had the highest revenue for Acme?", Set("acme"))
    assertEquals(which.terms, Vector("segment", "highest", "revenue"))
    assertEquals(which.entity, Vector("acme"))
    val by = QueryText.parse("How much revenue did we book by region", Set.empty)
    assertEquals(by.terms, Vector("revenue", "we", "book", "by", "region"))
    assertEquals(by.optional, Vector("by"))
    assertEquals(by.scored, Vector("revenue", "we", "book", "by", "region"))
    val per = QueryText.parse("revenue per store", Set.empty)
    assertEquals((per.terms, per.optional), (Vector("revenue", "per", "store"), Vector.empty))
    assertEquals(QueryText.parse("US revenue", Set.empty).terms, Vector("us", "revenue"))
    assertEquals(QueryText.parse("IT costs", Set.empty).terms, Vector("it", "cost"))
  }
