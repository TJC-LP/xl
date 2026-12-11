package com.tjclp.xl.formula.eval

import java.time.LocalDateTime

import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.cells.{CellError, CellValue}
import com.tjclp.xl.formula.{Clock, Rng}
import com.tjclp.xl.formula.eval.RecalcCounters.Counter
import com.tjclp.xl.formula.eval.WorkbookEvaluator.*
import com.tjclp.xl.richtext.RichText
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook
import munit.ScalaCheckSuite
import org.scalacheck.{Gen, Prop}

/**
 * #1148: answering an exact MATCH, XMATCH, XLOOKUP or VLOOKUP from the key column's equality index
 * changes no result.
 *
 * Each law runs one book three ways, as `CriteriaIndexLawSpec` does: slices with the index (every
 * range sliced, thresholds at one row), the same slices without the index, and no per-pass caches;
 * it compares every cell and every error. The key column holds case variants, numeric text,
 * logicals, errors, date-times, rich text, numbers with extreme exponents, blanks, and a helper
 * formula column whose caches are wrong or missing (a column holding an uncached formula is
 * scanned, which computes it). The lookups read windows with different first rows and whole
 * columns, forward and in reverse, with literal values, wildcard patterns, escapes, blanks and
 * values read from cells.
 */
class ExactLookupIndexLawSpec extends ScalaCheckSuite:

  override def scalaCheckTestParameters =
    super.scalaCheckTestParameters.withMinSuccessfulTests(40)

  private val data = SheetName.unsafe("Data")
  private val out = SheetName.unsafe("Out")
  private val clock = Clock.fixedDate(java.time.LocalDate.of(2026, 1, 2))

  private val Rows = 40
  private val Last = Rows + 1

  private val eager =
    PassCache.Limits(minSliceRows = 1, sliceRowsDivisor = Int.MaxValue, boxDemand = 1)

  private def indexOn(counters: RecalcCounters = RecalcCounters.disabled) =
    new Evaluator.AggregateMemo(counters = counters, limits = eager)

  private def indexOff() =
    new Evaluator.AggregateMemo(limits = eager, criteriaIndex = false)

  private def cachesOff() = new Evaluator.AggregateMemo(columnCache = false)

  private def num(n: Int): CellValue = CellValue.Number(BigDecimal(n))

  private def render(value: CellValue): String = value match
    case CellValue.Number(n) => s"N(${n.bigDecimal.toString})"
    case CellValue.Formula(text, cached, kind) => s"F($text,${cached.map(render)},$kind)"
    case other => other.toString

  private def cells(wb: Workbook): Vector[String] =
    wb.sheets.flatMap { sheet =>
      sheet.cells.iterator.toVector
        .sortBy(cell => (cell.ref.row.index0, cell.ref.col.index0))
        .map(cell => s"${sheet.name.value}!${cell.ref.toA1}=${render(cell.value)}")
    }

  private def exactlySame(a: RecalcResult, b: RecalcResult, label: String): Prop =
    val diff = cells(a.workbook).zip(cells(b.workbook)).filter(_ != _).take(3)
    Prop.all(
      Prop(diff.isEmpty && cells(a.workbook).size == cells(b.workbook).size) :|
        s"$label: cells differ $diff",
      Prop(a.errors == b.errors) :| s"$label: errors differ\n${a.errors}\n${b.errors}",
      Prop(a == b) :| s"$label: results differ"
    )

  // ---------- the keyed book ----------

  private val genKey: Gen[Option[CellValue]] = Gen.frequency(
    1 -> Gen.const(None),
    5 -> Gen
      .oneOf("a", "A", "b", "B", "1", " 1 ", "true", "İ", "i", "ß", "a*", "~*", "x?", "𐐀", "a𐐀")
      .map(s => Some(CellValue.Text(s))),
    1 -> Gen.oneOf("a", "1").map(s => Some(CellValue.RichText(RichText.plain(s)))),
    4 -> Gen.oneOf("0", "1", "1.0", "2", "2.50").map(s => Some(CellValue.Number(BigDecimal(s)))),
    1 -> Gen.oneOf(true, false).map(b => Some(CellValue.Bool(b))),
    1 -> Gen.oneOf(CellError.NA, CellError.Div0).map(e => Some(CellValue.Error(e))),
    1 -> Gen.const(Some(CellValue.DateTime(LocalDateTime.of(1900, 1, 1, 0, 0)))),
    1 -> Gen.const(Some(CellValue.Text(""))),
    // a number whose stripped scale does not fit an Int (#780): residual in the index
    1 -> Gen.const(
      Some(
        CellValue.Number(
          BigDecimal(new java.math.BigDecimal(java.math.BigInteger.valueOf(100), Int.MinValue + 1))
        )
      )
    )
  )

  /** A lookup value written into a formula, or a cell the formula reads it from. */
  private val genNeedle: Gen[String] = Gen.oneOf(
    "\"a\"",
    "\"A\"",
    "\"i\"",
    "\"İ\"",
    "\"1\"",
    "\" 1 \"",
    "1",
    "1.0",
    "2.5",
    "0",
    "TRUE",
    "FALSE",
    "\"true\"",
    "\"a*\"",
    "\"a~*\"",
    "\"~*\"",
    "\"x?\"",
    "\"𐐀\"",
    "\"𐐨\"",
    "\"?\"",
    "\"*\"",
    "\"\"",
    "DATE(1900,1,1)",
    "1+0*0",
    "Out!$Z$1",
    "Out!$Z$2"
  )

  private val genReader: Gen[String] =
    for
      rows <- Gen.choose(5, Rows)
      first <- Gen.choose(2, Last - rows + 1)
      end = first + rows - 1
      n1 <- genNeedle
      n2 <- genNeedle
      keys = s"Data!A$first:A$end"
      values = s"Data!B$first:B$end"
      table = s"Data!A$first:B$end"
      f <- Gen.oneOf(
        s"MATCH($n1,$keys,0)",
        s"MATCH($n1,Data!A:A,0)",
        s"MATCH($n1,$keys,0)+MATCH($n2,$keys,0)",
        s"IFERROR(MATCH($n1,$keys,0),-1)",
        s"XMATCH($n1,$keys)",
        s"XMATCH($n1,$keys,0,-1)",
        s"XMATCH($n1,$keys,2,1)",
        s"XMATCH($n1,Data!A:A,2,-1)",
        s"XMATCH($n1,Data!A:A,0,-1)",
        s"XLOOKUP($n1,$keys,$values,\"none\")",
        s"XLOOKUP($n1,$keys,$values,\"none\",0,-1)",
        s"XLOOKUP($n1,Data!A:A,Data!B:B,\"none\",2)",
        s"XLOOKUP($n1,Data!A:A,Data!B:B,\"none\",0,-1)",
        s"VLOOKUP($n1,$table,2,FALSE)",
        s"VLOOKUP($n1,Data!A:B,2,FALSE)",
        s"VLOOKUP($n1,Data!A:B,2,0)",
        s"INDEX(Data!B:B,MATCH($n1,Data!A:A,0))",
        // #744: computed ranges are served as written ones: an OFFSET, one over the formulas of
        // column E (uncached keys), a dynamic name, a LET reference
        s"MATCH($n1,OFFSET(Data!A$first,0,0,$rows,1),0)",
        s"XMATCH($n1,OFFSET(Data!E$first,0,0,$rows,1),0,-1)",
        s"XLOOKUP($n1,dyna,dynb,\"none\")",
        s"LET(k,OFFSET(Data!A$first,0,0,$rows,1),MATCH($n1,k,0))",
        // not served by the index: a row range and an approximate search
        s"MATCH($n1,Data!A2:E2,0)",
        s"MATCH($n1,$keys,1)",
        s"HLOOKUP($n1,Data!A2:E3,2,FALSE)"
      )
    yield f

  private def genHelper(r: Int): Gen[CellValue] =
    for
      text <- Gen.oneOf(
        s"""IF(B$r=1,"a","b")""",
        s"""A$r&"" """.trim,
        s"B$r*1",
        s"""IF(ISNUMBER(B$r),B$r,"A")"""
      )
      cache <- Gen.oneOf(None, Some(CellValue.Text("a")), Some(num(1)), Some(num(-1)))
    yield CellValue.Formula(text, cache)

  private val genBook: Gen[Workbook] =
    for
      as <- Gen.listOfN(Rows, genKey)
      bs <- Gen.listOfN(Rows, Gen.choose(-3, 9).map(n => Some(num(n))))
      cs <- Gen.listOfN(Rows, genKey)
      keyedByFormula <- Gen.oneOf(true, false)
      helpers <- Gen.sequence[List[CellValue], CellValue]((2 to Last).map(genHelper))
      readers <- Gen.listOfN(30, genReader)
      z1 <- genKey
      z2 <- genKey
      readerCache <- Gen.oneOf(None, Some(num(-7)))
    yield
      def column(sheet: Sheet, col: Int, values: List[Option[CellValue]]): Sheet =
        values.zipWithIndex.foldLeft(sheet) {
          case (s, (Some(v), i)) => s.put(ARef.from0(col, 1 + i), v)
          case (s, (None, _)) => s
        }
      val withData = column(column(column(Sheet(data), 0, as), 1, bs), 2, cs)
      // column D holds formulas, some uncached; column E mirrors A, so a lookup over a column of
      // formulas whose cache is missing must compute it as the scan does
      val withHelpers = helpers.zipWithIndex.foldLeft(withData) { case (s, (f, i)) =>
        s.put(ARef.from0(3, i + 1), f)
      }
      val dataSheet =
        if keyedByFormula then
          (2 to Last).foldLeft(withHelpers) { (s, r) =>
            s.put(ARef.from0(4, r - 1), CellValue.Formula(s"A$r", as(r - 2)))
          }
        else withHelpers
      val withReaders = readers.zipWithIndex.foldLeft(Sheet(out)) { case (s, (f, i)) =>
        s.put(ARef.from0(0, i), CellValue.Formula(f, readerCache))
      }
      val outSheet = Vector(z1, z2).zipWithIndex.foldLeft(withReaders) {
        case (s, (Some(v), i)) => s.put(ARef.from0(25, i), v)
        case (s, (None, _)) => s
      }
      Workbook(Vector(dataSheet, outSheet))
        // #744: names that compute their range (at least one row)
        .withDefinedName("dyna", s"OFFSET(Data!$$A$$2,0,0,MAX(1,COUNTA(Data!$$B$$2:$$B$$$Last)),1)")
        .withDefinedName("dynb", s"OFFSET(Data!$$B$$2,0,0,MAX(1,COUNTA(Data!$$B$$2:$$B$$$Last)),1)")

  private val sequential =
    () => RecalcOptions(clock = clock, rng = Rng.seeded(5L), iterative = IterativeMode.Off)
  private val parallel =
    () => RecalcOptions(clock = clock, iterative = IterativeMode.Off, parallelism = 4)

  property("index law: recalculate with the lookup index equals without it and without any cache") {
    Prop.forAll(genBook) { book =>
      Prop.all(
        exactlySame(
          recalculateWithMemo(book, sequential(), indexOn()),
          recalculateWithMemo(book, sequential(), indexOff()),
          "sequential on/off"
        ),
        exactlySame(
          recalculateWithMemo(book, sequential(), indexOn()),
          recalculateWithMemo(book, sequential(), cachesOff()),
          "sequential on/no caches"
        ),
        exactlySame(
          recalculateWithMemo(book, parallel(), indexOn()),
          recalculateWithMemo(book, parallel(), indexOff()),
          "parallel on/off"
        )
      )
    }
  }

  property("index law: recalculateUncached and after-edit with the lookup index equal without it") {
    Prop.forAll(genBook, Gen.choose(2, Last), genKey) { (book, row, value) =>
      val ref = ARef.from0(0, row - 1)
      val edited = book
        .update(data, s => value.fold(s.remove(ref))(s.put(ref, _)))
        .fold(e => fail(e.toString), identity)
      Prop.all(
        exactlySame(
          recalculateUncachedWithMemo(book, sequential(), indexOn()),
          recalculateUncachedWithMemo(book, sequential(), indexOff()),
          "uncached"
        ),
        exactlySame(
          DependentRecalculation.recalculateAfterEdit(edited, data, Set(ref), clock, indexOn()),
          DependentRecalculation.recalculateAfterEdit(edited, data, Set(ref), clock, indexOff()),
          "after-edit"
        ),
        // #744: computed ranges take slices on these paths too; check them against no caches
        exactlySame(
          recalculateUncachedWithMemo(book, sequential(), indexOn()),
          recalculateUncachedWithMemo(book, sequential(), cachesOff()),
          "uncached on/no caches"
        ),
        exactlySame(
          DependentRecalculation.recalculateAfterEdit(edited, data, Set(ref), clock, indexOn()),
          DependentRecalculation.recalculateAfterEdit(edited, data, Set(ref), clock, cachesOff()),
          "after-edit on/no caches"
        )
      )
    }
  }

  property("the law is not vacuous: lookups are indexed with the index on, never with it off") {
    Prop.forAll(genBook) { book =>
      val on = RecalcCounters.create()
      val off = RecalcCounters.create()
      recalculateWithMemo(book, sequential(), indexOn(on))
      recalculateWithMemo(
        book,
        sequential(),
        new Evaluator.AggregateMemo(
          counters = off,
          limits = eager,
          criteriaIndex = false
        )
      )
      Prop(on.snapshot(Counter.LookupIndexed) > 0L) :| s"nothing indexed\n${on.snapshot.render}" &&
      Prop(off.snapshot(Counter.LookupIndexed) == 0L) :| "indexed with the index off"
    }
  }

  // ---------- fixed cases ----------

  /** 600 keyed rows: `K0`..`K299` twice, numbers beside them, then a formula column. */
  private val keyed: Workbook =
    val sheet = (2 to 601).foldLeft(Sheet(data)) { (s, r) =>
      s.put(ARef.from0(0, r - 1), CellValue.Text(s"K${(r - 2) % 300}"))
        .put(ARef.from0(1, r - 1), num(r))
        .put(ARef.from0(2, r - 1), num((r - 2) % 300))
    }
    val formulas = Vector(
      """MATCH("k7",Data!A:A,0)""",
      """MATCH("K7",Data!A2:A601,0)""",
      """XMATCH("K7",Data!A:A,0,-1)""",
      """XLOOKUP("K7",Data!A:A,Data!B:B,"none",0,-1)""",
      """VLOOKUP("k299",Data!A:B,2,FALSE)""",
      """MATCH(7,Data!C:C,0)""",
      """MATCH("zzz",Data!A:A,0)""",
      """MATCH("K*",Data!A:A,0)"""
    )
    val book = Workbook(
      Vector(
        sheet,
        formulas.zipWithIndex.foldLeft(Sheet(out)) { case (s, (f, i)) =>
          s.put(ARef.from0(0, i), CellValue.Formula(f, Some(num(-1))))
        }
      )
    )
    book

  private def valueOf(result: RecalcResult, a1: String): CellValue =
    ARef
      .parse(a1)
      .toOption
      .flatMap(ref => result.workbook(out).toOption.flatMap(_.cells.get(ref))) match
      case Some(cell) =>
        cell.value match
          case CellValue.Formula(_, Some(cached), _) => cached
          case other => other
      case None => CellValue.Empty

  test("fixed book: indexed lookups answer as the scan and count one index use each") {
    val counters = RecalcCounters.create()
    val on = recalculateWithMemo(keyed, sequential(), indexOn(counters))
    val off = recalculateWithMemo(keyed, sequential(), indexOff())
    assertEquals(on, off)
    // MATCH over A:A counts from row 1: the first K7 is row 9; XMATCH/XLOOKUP in reverse find the
    // second copy at row 309; a window starting at row 2 shifts the position by one
    assertEquals(valueOf(on, "A1"), num(9))
    assertEquals(valueOf(on, "A2"), num(8))
    assertEquals(valueOf(on, "A3"), num(309))
    assertEquals(valueOf(on, "A4"), num(309))
    assertEquals(valueOf(on, "A5"), num(301))
    assertEquals(valueOf(on, "A6"), num(9))
    // the miss is #N/A either way; the wildcard pattern finds the first text key
    assertEquals(valueOf(on, "A7"), CellValue.Error(CellError.NA))
    assertEquals(valueOf(on, "A8"), num(2))
    // seven literal lookups indexed (the miss included); the wildcard lookup scanned
    assertEquals(counters.snapshot(Counter.LookupIndexed), 7L, counters.snapshot.render)
  }

  // ---------- Excel's exact-match rules, each answered from the index ----------

  /** Keys: row 2 "Apple", 3 "apple", 4 the number 5, 5 the text "5", 6 TRUE, 7 "a*b", 8 "axb". */
  private val rules: (Workbook, Vector[(String, CellValue)]) =
    val keysSheet = Vector[CellValue](
      CellValue.Text("Apple"),
      CellValue.Text("apple"),
      num(5),
      CellValue.Text("5"),
      CellValue.Bool(true),
      CellValue.Text("a*b"),
      CellValue.Text("axb")
    ).zipWithIndex.foldLeft(Sheet(data)) { case (s, (v, i)) => s.put(ARef.from0(0, 1 + i), v) }
    val cases = Vector(
      // first match wins, case-insensitive text
      """MATCH("APPLE",Data!A:A,0)""" -> num(2),
      """XMATCH("apple",Data!A:A,0,-1)""" -> num(3),
      """XLOOKUP("aPpLe",Data!A:A,Data!A:A,"none",0,-1)""" -> CellValue.Text("apple"),
      """VLOOKUP("APPLE",Data!A:A,1,FALSE)""" -> CellValue.Text("Apple"),
      // a number never equals text, and text never equals a number or a logical
      """MATCH(5,Data!A:A,0)""" -> num(4),
      """MATCH("5",Data!A:A,0)""" -> num(5),
      """MATCH(TRUE,Data!A:A,0)""" -> num(6),
      """MATCH("TRUE",Data!A:A,0)""" -> CellValue.Error(CellError.NA),
      """MATCH(1,Data!A:A,0)""" -> CellValue.Error(CellError.NA),
      // MATCH type 0 reads ? and * as wildcards (scanned); ~ makes them literal (indexed)
      """MATCH("a?b",Data!A:A,0)""" -> num(7),
      """MATCH("a*",Data!A:A,0)""" -> num(2),
      """MATCH("a~*b",Data!A:A,0)""" -> num(7),
      // XMATCH/XLOOKUP match_mode 0 compares the text as written
      """XMATCH("a?b",Data!A:A,0)""" -> CellValue.Error(CellError.NA),
      """XMATCH("a*b",Data!A:A,0)""" -> num(7)
    )
    val book = Workbook(
      Vector(
        keysSheet,
        cases.zipWithIndex.foldLeft(Sheet(out)) { case (s, ((f, _), i)) =>
          s.put(ARef.from0(0, i), CellValue.Formula(f, Some(num(-1))))
        }
      )
    )
    (book, cases.zipWithIndex.map { case ((_, v), i) => (s"A${i + 1}", v) })

  test("Excel's exact-match rules hold with the lookup index, as without it") {
    val (book, expected) = rules
    val on = recalculateWithMemo(book, sequential(), indexOn())
    val off = recalculateWithMemo(book, sequential(), indexOff())
    assertEquals(on, off)
    expected.foreach((a1, value) => assertEquals(valueOf(on, a1), value, a1))
  }

  // ---------- lookups share the pass budgets, but only up to half ----------

  private def keyed(name: SheetName, rows: Int): Sheet =
    (0 until rows).foldLeft(Sheet(name)) { (s, r) =>
      s.put(ARef.from0(0, r), CellValue.Text(s"k${r % 30}"))
    }

  private def pass(limits: PassCache.Limits): PassCache =
    val cache = new PassCache(limits, RecalcCounters.disabled, true)
    cache.begin(Readiness.build(Map.empty, Set.empty))
    cache

  test("lookups stop building slices at half of maxCachedCells; a criteria call still gets one") {
    val limits = eager.copy(maxCachedCells = 100L)
    val cache = pass(limits)
    val at = EvalPosition.at(0)
    def lookup(sheet: Sheet) = cache.lookupSlice(sheet, 0, 0, sheet.usedRange.get.rowEnd.index0, at)
    // 40 rows fit in the lookup half (50 cells); the next 40 would pass it
    assert(lookup(keyed(SheetName.unsafe("L1"), 40)).isInstanceOf[PassCache.SliceAnswer.Use])
    assertEquals(lookup(keyed(SheetName.unsafe("L2"), 40)), PassCache.SliceAnswer.Refused)
    // the refusal was not remembered: a criteria call over the same column builds its slice
    val l2 = keyed(SheetName.unsafe("L2"), 40)
    assert(cache.slice(l2, 0, 0, 39, at).isInstanceOf[PassCache.SliceAnswer.Use])
  }

  test("lookups stop building indexes at half of maxIndexBytes; a criteria call still gets one") {
    val sheet = keyed(SheetName.unsafe("K"), 600)
    def sliceOn(cache: PassCache, sh: Sheet): ColumnSlice =
      cache.slice(sh, 0, 0, 599, EvalPosition.at(0)) match
        case PassCache.SliceAnswer.Use(slice) => slice
        case other => fail(other.toString)
    val bytes = EqIndex.build(sliceOn(pass(eager), sheet)).bytes
    // room for one index in the lookup half, and for a second only in the criteria half
    val cache = pass(eager.copy(maxIndexBytes = bytes * 3))
    val first = sliceOn(cache, sheet)
    val second = sliceOn(cache, keyed(SheetName.unsafe("K2"), 600))
    assert(cache.lookupEqIndex(first).isDefined, "the first lookup index fits")
    assertEquals(cache.lookupEqIndex(second), None)
    assert(cache.eqIndex(second).isDefined, "the criteria call still gets its index")
    // a lookup reuses an index a criteria call built
    assert(cache.lookupEqIndex(second).isDefined)
  }

  test("concurrent lookups of one column build its index once, and none waits for it (#1155)") {
    val sheet = keyed(SheetName.unsafe("R"), 2000)
    val cache = pass(eager)
    val slice = cache.slice(sheet, 0, 0, 1999, EvalPosition.at(0)) match
      case PassCache.SliceAnswer.Use(s) => s
      case other => fail(other.toString)
    val workers = 16
    val start = new java.util.concurrent.CountDownLatch(1)
    val pool = java.util.concurrent.Executors.newFixedThreadPool(workers)
    try
      val answers = (1 to workers).map { _ =>
        pool.submit(
          new java.util.concurrent.Callable[Option[EqIndex]]:
            def call(): Option[EqIndex] =
              start.await()
              cache.lookupEqIndex(slice)
        )
      }
      start.countDown()
      val results = answers.map(_.get())
      // the builder answers with the index; a lookup that met the build under way got None (scan)
      val built = results.flatten
      assert(built.nonEmpty, "one caller built the index")
      assert(built.forall(_ eq built.head), "every answer is the one index")
      assertEquals(cache.equalityIndexBuilds, 1L)
      // once built, every later lookup uses it
      assert(cache.lookupEqIndex(slice).exists(_ eq built.head))
    finally pool.shutdownNow()
  }

  test("a lookup refused by its half budget leaves the full budget to a criteria call (#1155)") {
    val sheet = keyed(SheetName.unsafe("H"), 600)
    def sliceOn(cache: PassCache): ColumnSlice =
      cache.slice(sheet, 0, 0, 599, EvalPosition.at(0)) match
        case PassCache.SliceAnswer.Use(slice) => slice
        case other => fail(other.toString)
    val bytes = EqIndex.build(sliceOn(pass(eager))).bytes
    val cache = pass(eager.copy(maxIndexBytes = bytes + bytes / 2))
    val slice = sliceOn(cache)
    assertEquals(cache.lookupEqIndex(slice), None)
    assertEquals(cache.lookupEqIndex(slice), None, "the refusal is remembered for lookups")
    assertEquals(cache.equalityIndexBuilds, 1L, "a refused column is not built again")
    assert(cache.eqIndex(slice).isDefined, "a criteria call still builds under the full budget")
  }

  test("a column read by one lookup stays a lazy scan; the second lookup builds the slice (#692)") {
    val cache = pass(eager.copy(boxDemand = 2))
    val sheet = keyed(SheetName.unsafe("D"), 40)
    val at = EvalPosition.at(0)
    assertEquals(cache.lookupSlice(sheet, 0, 0, 39, at), PassCache.SliceAnswer.Refused)
    assert(cache.lookupSlice(sheet, 0, 0, 39, at).isInstanceOf[PassCache.SliceAnswer.Use])
    // another column of the same sheet counts on its own
    assertEquals(cache.lookupSlice(sheet, 1, 0, 39, at), PassCache.SliceAnswer.Refused)
  }

  test("a box slice of the column does not exempt a later lookup from the half cap") {
    val name = SheetName.unsafe("Bx")
    val sheet = keyed(name, 40)
    val at = EvalPosition.at(0)
    val cache = new PassCache(eager.copy(maxCachedCells = 60L), RecalcCounters.disabled, true)
    // row 36 is not ready, so the whole column is refused and only boxes can be built
    cache.begin(
      Readiness.build(
        Map.empty,
        Set(com.tjclp.xl.formula.graph.DependencyGraph.QualifiedRef(name, ARef.from0(0, 35)))
      )
    )
    assert(cache.slice(sheet, 0, 0, 19, at).isInstanceOf[PassCache.SliceAnswer.Use])
    // 20 cells are held; another box of 25 would pass half of 60, so a lookup scans
    assertEquals(cache.lookupSlice(sheet, 0, 0, 24, at), PassCache.SliceAnswer.Refused)
    // a lookup the held box covers is served from it
    assert(cache.lookupSlice(sheet, 0, 0, 19, at).isInstanceOf[PassCache.SliceAnswer.Use])
    // a criteria call still builds its own box from the other half
    assert(cache.slice(sheet, 0, 0, 24, at).isInstanceOf[PassCache.SliceAnswer.Use])
  }
