package com.tjclp.xl.ooxml.xlsb

import java.util.Locale

import munit.ScalaCheckSuite
import org.scalacheck.{Gen, Prop}

import com.tjclp.xl.addressing.SheetName

/**
 * One workbook's formula contexts share its name and XTI dictionaries: a streamed read decodes a
 * window on each of dozens of sheets of a book with 100k+ defined names, so deriving a tab's
 * context must not rebuild them.
 */
class XlsbFormulaContextsSpec extends ScalaCheckSuite:
  import XlsbFormulaTables.{Name, Supplier, Xti}

  private def tab(name: String, i: Int) = XlsbParts.Tab(SheetName.unsafe(name), s"rId$i", None, i)
  private val tabs = Vector(tab("Data", 1), tab("Q1 Sales", 2), tab("Empty", 3), tab("Notes", 4))
  private def name(n: String, scope: Int) = Name(n, scope, 0, 0, Vector.empty, None)

  // The per-tab dictionaries as every call computed them before they were shared
  private def expectedNames(t: XlsbFormulaTables, tabIndex: Int): Map[Int, String] =
    val localNames = tabs.map(_.name.value)
    val shadowed = t.names.iterator
      .filter(n => n.scope == tabIndex && n.scope >= 0)
      .map(_.name.toLowerCase(Locale.ROOT))
      .toSet
    t.names.zipWithIndex.flatMap { (n, i) =>
      if n.scope < 0 && shadowed(n.name.toLowerCase(Locale.ROOT)) then
        Some((i + 1) -> ("[0]!" + n.name))
      else if n.scope < 0 || n.scope == tabIndex then Some((i + 1) -> n.name)
      else
        localNames.lift(n.scope).map(s => (i + 1) -> (SheetName.quoteForFormula(s) + "!" + n.name))
    }.toMap

  private def expectedSheets(t: XlsbFormulaTables, tabIndex: Int): Map[Int, String] =
    val localNames = tabs.map(_.name.value)
    def span(first: Int, last: Int) =
      for
        from <- localNames.lift(first)
        to <- localNames.lift(last)
      yield if first == last then from else from + ":" + to
    t.xtis.zipWithIndex.flatMap { (x, i) =>
      t.suppliers
        .lift(x.supplier)
        .flatMap {
          case Supplier.Self => span(x.first, x.last)
          case Supplier.CurrentSheet => localNames.lift(tabIndex)
          case _ => None
        }
        .map(i -> _)
    }.toMap

  private val genTables: Gen[XlsbFormulaTables] =
    val genName = for
      base <- Gen.oneOf("Rate", "rate", "RATE", "Total", "Growth", "Tax")
      scope <- Gen.choose(-1, tabs.size - 1)
    yield name(base, scope)
    val genXti = for
      supplier <- Gen.choose(0, 2)
      first <- Gen.choose(-2, tabs.size - 1)
      last <- Gen.choose(first, tabs.size - 1)
    yield Xti(supplier, first, last)
    for
      names <- Gen.listOfN(12, genName)
      xtis <- Gen.listOfN(6, genXti)
    yield XlsbFormulaTables(
      suppliers = Vector(Supplier.Self, Supplier.CurrentSheet, Supplier.Addin),
      xtis = xtis.toVector,
      names = names.toVector
    )

  property("each tab's context matches the per-tab dictionaries, workbook-level included") {
    Prop.forAll(genTables) { t =>
      val shared = t.contexts(tabs, Map.empty)
      (-1 until tabs.size).foreach { i =>
        assertEquals(shared(i).names, expectedNames(t, i), s"names of tab $i")
        assertEquals(shared(i).sheets, expectedSheets(t, i), s"sheets of tab $i")
      }
    }
  }

  test("a local name reads bare on its own tab and shadows the global it folds onto") {
    val t = XlsbFormulaTables(names =
      Vector(name("Rate", -1), name("rate", 1), name("Total", 0), name("Growth", -1))
    )
    val shared = t.contexts(tabs, Map.empty)
    assertEquals(
      shared(1).names,
      Map(1 -> "[0]!Rate", 2 -> "rate", 3 -> "Data!Total", 4 -> "Growth")
    )
    assertEquals(
      shared(0).names,
      Map(1 -> "Rate", 2 -> "'Q1 Sales'!rate", 3 -> "Total", 4 -> "Growth")
    )
  }

  test("tabs without local names share one name dictionary instead of rebuilding it") {
    val names = Vector.tabulate(1000)(i => name(s"N$i", if i % 3 == 0 then 0 else -1))
    val t = XlsbFormulaTables(
      suppliers = Vector(Supplier.Self, Supplier.CurrentSheet),
      xtis = Vector(Xti(0, -2, -2), Xti(1, 0, 0), Xti(0, 1, 1)),
      names = names
    )
    val shared = t.contexts(tabs, Map.empty)
    val (empty, notes, data) = (shared(2), shared(3), shared(0))
    assert(empty.names eq notes.names)
    assert(empty.selfNames eq data.selfNames)
    assertEquals(empty.sheets, Map(1 -> "Empty", 2 -> "Q1 Sales"))
    assertEquals(notes.sheets(1), "Notes")
    assertEquals(data.names(1), "N0")
    assertEquals(empty.names(1), "Data!N0")
  }
