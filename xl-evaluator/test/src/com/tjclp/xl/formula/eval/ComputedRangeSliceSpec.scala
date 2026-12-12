package com.tjclp.xl.formula.eval

import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.formula.{Clock, Rng}
import com.tjclp.xl.formula.eval.RecalcCounters.Counter
import com.tjclp.xl.formula.eval.WorkbookEvaluator.*
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook
import munit.FunSuite

/**
 * #744: a criteria call or exact lookup over a range a name, OFFSET, INDIRECT or LET computes reads
 * the pass's column slice, as a written range does, and the dynamic-bucket formula holding it reads
 * at its own slot.
 *
 * Slices were held back from both (#767, #1148) out of caution: no case was named, and the slice's
 * correctness rests on `Readiness` alone (a box is copied only when every formula in it was
 * evaluated at an earlier slot and none is stripped), which does not depend on how the range was
 * found. Each case here runs one book with every per-pass cache on and with them off, and compares
 * the workbooks, the values a reader of Excel's rules expects, and what the pass counted, for the
 * cases where a computed range could plausibly differ from a written one:
 *   - its cells are not final when it is read (the fallback scan),
 *   - its extent is decided by a formula the same pass recalculates (stale cache),
 *   - its base is on another sheet, or is volatile (INDIRECT).
 */
class ComputedRangeSliceSpec extends FunSuite:

  private val data = SheetName.unsafe("Data")
  private val out = SheetName.unsafe("Out")
  private val clock = Clock.fixedDate(java.time.LocalDate.of(2026, 1, 2))
  private val options = () =>
    RecalcOptions(clock = clock, rng = Rng.seeded(7L), iterative = IterativeMode.Off)
  // slices at every height, built on the first request
  private val eager =
    PassCache.Limits(minSliceRows = 1, sliceRowsDivisor = Int.MaxValue, boxDemand = 1)

  private def num(n: BigDecimal): CellValue = CellValue.Number(n)
  private def at(a1: String): ARef = ARef.parse(a1).fold(e => fail(e.toString), identity)

  private def run(book: Workbook): (RecalcResult, RecalcCounters.Snapshot) =
    val counters = RecalcCounters.create()
    val on =
      recalculateWithMemo(
        book,
        options(),
        new Evaluator.AggregateMemo(counters = counters, limits = eager)
      )
    val off = recalculateWithMemo(book, options(), new Evaluator.AggregateMemo(columnCache = false))
    assertEquals(on.workbook, off.workbook)
    assertEquals(on.errors, off.errors)
    (on, counters.snapshot)

  private def valueAt(result: RecalcResult, sheet: SheetName, a1: String): Option[CellValue] =
    result.evaluated.get(sheet).flatMap(_.get(at(a1)))

  test("a computed range over cells the pass has not evaluated yet falls back to the scan") {
    // C holds dynamic formulas (INDIRECT), so they and the readers share the dynamic bucket. The
    // readers sit in B1:B2 and the graph sees only OFFSET's base C1, so C2:C100 come after them in
    // the pass, their stale -1 caches stripped: the copy refuses the box and the reader scans,
    // evaluating them on demand, exactly as before #744.
    val sheet = (1 to 100)
      .foldLeft(Sheet(data)) { (s, r) =>
        s.put(ARef.from1(1, r), num(BigDecimal(r)))
          .put(ARef.from1(3, r), CellValue.Formula(s"""INDIRECT("A"&ROW())*1""", Some(num(-1))))
      }
      .put(at("B1"), CellValue.Formula("""COUNTIF(OFFSET(C1,0,0,100,1),">50")""", None))
      .put(at("B2"), CellValue.Formula("MATCH(77,OFFSET(C1,0,0,100,1),0)", None))
    val (result, snap) = run(Workbook(Vector(sheet)))
    assertEquals(valueAt(result, data, "B1"), Some(num(BigDecimal(50))))
    assertEquals(valueAt(result, data, "B2"), Some(num(BigDecimal(77))))
    // the readers were refused the unfinished box (no stale -1 was read)
    assertEquals(snap(Counter.SlicesBuilt), 0L, snap.render)
    assert(snap(Counter.CriteriaScan) > 0L, snap.render)
    assertEquals(snap(Counter.LookupIndexed), 0L, snap.render)
  }

  test("a computed name whose extent a stale formula decides reads this pass's extent") {
    // E1 caches 10 but recalculates to 60; the name's height is E1, so its readers must see 60
    // rows, from a slice (the box is final: constants only)
    val sheet = (1 to 100)
      .foldLeft(Sheet(data)) { (s, r) => s.put(ARef.from1(1, r), num(BigDecimal(r % 10))) }
      .put(at("E1"), CellValue.Formula("SUM(F1:F3)", Some(num(BigDecimal(10)))))
      .put(at("F1"), num(BigDecimal(20)))
      .put(at("F2"), num(BigDecimal(30)))
      .put(at("F3"), num(BigDecimal(10)))
    val reader = Sheet(out)
      .put(at("A1"), CellValue.Formula("COUNTIF(rows,3)", None))
      .put(at("A2"), CellValue.Formula("SUM(COUNTIF(rows,{1,2}))", None))
      .put(at("A3"), CellValue.Formula("XMATCH(9,rows,0,-1)", None))
    val book = Workbook(Vector(sheet, reader))
      .withDefinedName("rows", "OFFSET(Data!$A$1,0,0,Data!$E$1,1)")
    val (result, snap) = run(book)
    // rows 1..60 hold r % 10: six 3s, six 1s and six 2s; the last 9 is at row 59
    assertEquals(valueAt(result, out, "A1"), Some(num(BigDecimal(6))))
    assertEquals(valueAt(result, out, "A2"), Some(num(BigDecimal(12))))
    assertEquals(valueAt(result, out, "A3"), Some(num(BigDecimal(59))))
    assert(snap(Counter.SlicesBuilt) > 0L, snap.render)
  }

  test("a computed range on another sheet, and a volatile INDIRECT base, read from slices") {
    val sheet = (1 to 200).foldLeft(Sheet(data)) { (s, r) =>
      s.put(ARef.from1(2, r), num(BigDecimal(r % 7)))
    }
    val reader = Sheet(out)
      .put(at("Z1"), num(BigDecimal(140)))
      .put(at("A1"), CellValue.Formula("""COUNTIF(INDIRECT("Data!B1:B"&Z1),0)""", None))
      .put(at("A2"), CellValue.Formula("COUNTIF(OFFSET(Data!B1,0,0,Z1,1),6)", None))
      .put(at("A3"), CellValue.Formula("LET(r,OFFSET(Data!B1,0,0,Z1,1),MATCH(5,r,0))", None))
      .put(at("A4"), CellValue.Formula("COUNTIF(wide,0)", None))
    val book = Workbook(Vector(sheet, reader))
      .withDefinedName("wide", "OFFSET(Data!$B$1,0,0,COUNT(Data!$B:$B),1)")
    val (result, snap) = run(book)
    // 140 rows of r % 7: twenty of each residue; all 200 rows hold 28 zeros
    assertEquals(valueAt(result, out, "A1"), Some(num(BigDecimal(20))))
    assertEquals(valueAt(result, out, "A2"), Some(num(BigDecimal(20))))
    assertEquals(valueAt(result, out, "A3"), Some(num(BigDecimal(5))))
    assertEquals(valueAt(result, out, "A4"), Some(num(BigDecimal(28))))
    assert(snap(Counter.SlicesBuilt) > 0L, snap.render)
    assertEquals(snap(Counter.CriteriaScan), 0L, snap.render)
  }
