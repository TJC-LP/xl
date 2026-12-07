package com.tjclp.xl.cells

import munit.FunSuite

/**
 * #797: `NumberText.canonical` is the bounded number-to-text conversion every non-format path
 * shares (RowCodec headers, the CLI's JSON lexemes and formula literals, the criteria keys).
 */
class NumberTextSpec extends FunSuite:

  private def text(s: String) = NumberText.canonical(BigDecimal(s))

  test("ordinary numbers are plain, without trailing zeros; value-equal numbers share a text") {
    assertEquals(text("4.20"), "4.2")
    assertEquals(text("4.2"), "4.2")
    assertEquals(text("1E+3"), "1000")
    assertEquals(text("1000.00"), "1000")
    assertEquals(text("2024"), "2024")
    assertEquals(text("-0.50"), "-0.5")
    assertEquals(text("0.000"), "0")
    assertEquals(text("123456789012345678901234567890"), "123456789012345678901234567890")
    assertEquals(text("1E+300"), "1" + "0" * 300)
    assertEquals(text("1E-300"), "0." + "0" * 299 + "1")
  }

  test("past a scale of ±400 the text is scientific, never billions of digits") {
    assertEquals(text("1E+999999999"), "1E+999999999")
    assertEquals(text("12.5E+999999999"), "1.25E+1000000000")
    assertEquals(text("1E-999999999"), "1E-999999999")
    assertEquals(text("-3E+401"), "-3E+401")
  }

  test("where stripTrailingZeros throws, value-equal forms still give one text") {
    val huge =
      BigDecimal(new java.math.BigDecimal(java.math.BigInteger.valueOf(100), Int.MinValue + 1))
    val sameValue =
      BigDecimal(new java.math.BigDecimal(java.math.BigInteger.valueOf(1000), Int.MinValue + 2))
    assertEquals(NumberText.canonical(huge), "1E+2147483649")
    assertEquals(NumberText.canonical(sameValue), "1E+2147483649")
    assertEquals(NumberText.canonical(-huge), "-1E+2147483649")
    assertEquals(text("100E+2147483647"), "1E+2147483649")
    assertEquals(NumberText.stripped(huge), None)
  }
