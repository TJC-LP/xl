package com.tjclp.xl.formula.functions

import munit.FunSuite

/** The IRR/XIRR fallback's bracket scan and its sign-safe sample (#954, #971). */
class RateSolverSpec extends FunSuite:

  test("#954: a crossing below the guess is bracketed by samples below the guess") {
    // Unsigned (0.0) above the guess, as an underflowed sample was before #971; a root at -0.8
    // below it. The bracket must end at the last signed sample below the guess, not at the
    // mirrored grid point above it (0.0, so refine would see no sign change).
    val f: Double => Double = r => if r > 0.1 then 0.0 else -(r + 0.8)
    RateSolver.brackets(0.1, f).nextOption() match
      case Some((lo, hi)) =>
        assert(lo < -0.8 && -0.8 < hi, s"($lo, $hi) does not hold -0.8")
        assert(hi < 0.1, s"bracket end $hi is above the guess")
      case None => fail("no bracket found")
  }

  test("#971: signSafe keeps the sign of a sample that underflowed to 0.0") {
    // 1100 zero periods, then -1, 3: NPV = x^1100 · (-1 + 3x), x = 1/(1+rate), root at rate 2.0
    val flows = Array.fill(1100)(0.0) ++ Array(-1.0, 3.0)
    val times = Array.tabulate(flows.length)(_.toDouble)
    val plain: Double => Double = rate =>
      val x = 1.0 / (1.0 + rate)
      flows.reverseIterator.foldLeft(0.0)((acc, cf) => cf + x * acc)
    val sample = RateSolver.signSafe(plain, flows, times)
    assertEquals(plain(1.5), 0.0)
    assert(sample(1.5) > 0.0, s"rate 1.5: ${sample(1.5)}")
    assertEquals(plain(2.5), 0.0)
    assert(sample(2.5) < 0.0, s"rate 2.5: ${sample(2.5)}")
  }

  test("#971: signSafe returns a finite non-zero or infinite sample unchanged") {
    val plain: Double => Double = rate => if rate > 0 then Double.NegativeInfinity else -3.5
    val sample = RateSolver.signSafe(plain, Array(1.0), Array(0.0))
    assertEquals(sample(-0.5), -3.5)
    assertEquals(sample(0.5), Double.NegativeInfinity)
  }
