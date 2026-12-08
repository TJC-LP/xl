package com.tjclp.xl.cli.query

import java.nio.file.Paths

import munit.CatsEffectSuite

/** The folder stand-in's picks, its cap, and how a sheet hint that names no sheet is undone. */
class LocatorSpec extends CatsEffectSuite:

  private def entry(name: String, sheets: String*): CatalogEntry =
    CatalogEntry(Paths.get("/books", name), QueryText.fileTokens(name), sheets.toVector)

  private val catalog = Vector(
    entry("acme_pnl_fy2025.xlsx", "P&L", "Summary", "Notes"),
    entry("acme_headcount_plan_2026.xlsx", "Headcount"),
    entry("harbor_headcount_plan_2026.xlsx", "Headcount"),
    entry("juniper_pnl_fy2025.xlsx", "P&L", "Summary"),
    entry("zenith_budget_2026.xlsx", "Budget vs Actual")
  )

  private def names(located: Located): Vector[String] =
    located.picks.map(_.path.getFileName.toString)

  private def parse(text: String, locator: FolderLocator): ParsedQuery =
    QueryText.parse(text, locator.vocabulary)

  test("pick: entity words keep only the best-scoring workbooks, with their sheet names") {
    val locator = new FolderLocator(catalog, 12)
    val located = locator.pick(parse("Q3 EBITDA for Acme", locator))
    assertEquals(names(located), Vector("acme_pnl_fy2025.xlsx", "acme_headcount_plan_2026.xlsx"))
    assertEquals(located.unsearched, 0)
    assert(located.picks.exists(_.sheets.contains("Summary")))
  }

  test("pick: the cap counts what it leaves out, with or without an entity") {
    val small = new FolderLocator(catalog, 2)
    val noEntity = small.pick(parse("budget revenue Q3 2026", small))
    assertEquals(noEntity.picks.size, 2)
    assertEquals(noEntity.unsearched, 3)
    val one = new FolderLocator(catalog, 1)
    assertEquals(one.pick(parse("Acme EBITDA", one)).unsearched, 1)
  }

  test("pick without an entity: workbooks named for the scenario word come first") {
    val small = new FolderLocator(catalog, 2)
    val located = small.pick(parse("budget revenue Q3 2026", small))
    // the word the question used first, then `plan`, which names a budget too
    assertEquals(
      located.picks.map(p => p.path.getFileName.toString -> p.matched),
      Vector(
        "zenith_budget_2026.xlsx" -> Vector("budget"),
        "acme_headcount_plan_2026.xlsx" -> Vector("plan")
      )
    )
    assertEquals(
      names(small.pick(parse("plan revenue Q3 2026", small))),
      Vector("acme_headcount_plan_2026.xlsx", "harbor_headcount_plan_2026.xlsx")
    )
  }

  test(
    "locate: an unmatched `in …` keeps the entity that follows it (`… in Q3 2025 for Juniper`)"
  ) {
    val locator = new FolderLocator(catalog, 12)
    for
      (revenue, revenueAt) <- CellQuery.locate("revenue in Q3 2025 for Juniper", locator)
      (heads, headsAt) <- CellQuery.locate("Engineering headcount in Jun 2026 for Harbor", locator)
      (hinted, hintedAt) <- CellQuery.locate("Q3 EBITDA for Acme in Summary", locator)
    yield
      assertEquals(revenue.entity, Vector("juniper"))
      assertEquals(revenue.sheetHint, None)
      assertEquals(revenue.terms, Vector("revenue"))
      assertEquals(revenue.period.map(_.show), Some("Q3 2025"))
      assertEquals(names(revenueAt), Vector("juniper_pnl_fy2025.xlsx"))
      assertEquals(heads.entity, Vector("harbor"))
      assertEquals(heads.terms, Vector("engineering", "headcount"))
      assertEquals(names(headsAt), Vector("harbor_headcount_plan_2026.xlsx"))
      // a hint that names a sheet of a located workbook stays a sheet filter
      assertEquals(hinted.sheetHint, Some("Summary"))
      assertEquals(hinted.entity, Vector("acme"))
      assert(names(hintedAt).contains("acme_pnl_fy2025.xlsx"))
  }
