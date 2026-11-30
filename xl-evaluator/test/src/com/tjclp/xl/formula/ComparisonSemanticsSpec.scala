package com.tjclp.xl.formula

import munit.FunSuite
import com.tjclp.xl.*
import com.tjclp.xl.unsafe.*
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.sheets.Sheet

/**
 * GH-335: Excel semantics for the ordered comparison operators (< <= > >=).
 *
 * Excel compares polymorphically, in both scalar and array/broadcast positions:
 *   - text vs text: case-insensitive, lexicographic
 *   - number vs number: numeric order (dates ARE numbers via their Excel serial)
 *   - boolean vs boolean: FALSE < TRUE
 *   - cross-type: number < text < logical (no numeric parsing of text under comparison)
 *   - empty cells coerce relative to the other operand: 0 vs numbers, "" vs text, FALSE vs booleans
 *
 * The dogfooding repro: SUMPRODUCT over a text column raised TypeMismatch(numeric
 * argument,number,z) instead of comparing lexicographically.
 */
@SuppressWarnings(Array("org.wartremover.warts.OptionPartial"))
class ComparisonSemanticsSpec extends FunSuite:

  private def sheetWith(entries: (ARef, Any)*): Sheet =
    entries.foldLeft(Sheet("Test")) { case (s, (ref, value)) =>
      val cv = value match
        case cv: CellValue => cv
        case str: String => CellValue.Text(str)
        case n: Int => CellValue.Number(BigDecimal(n))
        case n: BigDecimal => CellValue.Number(n)
        case b: Boolean => CellValue.Bool(b)
        case d: java.time.LocalDate => CellValue.DateTime(d.atStartOfDay())
        case _ => CellValue.Text(value.toString)
      s.put(ref, cv)
    }

  private def evalAs[A](formula: String, sheet: Sheet): Either[String, A] =
    FormulaParser.parse(formula) match
      case Right(expr) =>
        Evaluator.eval(expr, sheet) match
          case Right(value) => Right(value.asInstanceOf[A])
          case Left(err) => Left(s"Eval error: $err")
      case Left(err) => Left(s"Parse error: $err")

  private def assertBool(formula: String, expected: Boolean, sheet: Sheet = Sheet("Test"))(implicit
    loc: munit.Location
  ): Unit =
    evalAs[Any](formula, sheet) match
      case Right(b: Boolean) => assertEquals(b, expected, s"$formula")
      case Right(other) => fail(s"$formula: expected Boolean, got $other")
      case Left(err) => fail(s"$formula failed: $err")

  private def assertNum(formula: String, expected: Int, sheet: Sheet)(implicit
    loc: munit.Location
  ): Unit =
    evalAs[Any](formula, sheet) match
      case Right(n: BigDecimal) => assertEquals(n, BigDecimal(expected), s"$formula")
      case Right(other) => fail(s"$formula: expected BigDecimal, got $other")
      case Left(err) => fail(s"$formula failed: $err")

  // ===== Issue repro (a): text range < text literal inside SUMPRODUCT =====

  test("GH-335: SUMPRODUCT((B1:B2<\"z\")*1) counts text below z") {
    val sheet = sheetWith(ref"B1" -> "apple", ref"B2" -> "banana")
    assertNum("=SUMPRODUCT((B1:B2<\"z\")*1)", 2, sheet)
  }

  // ===== Issue repro (b): dates-as-text column compared to a text anchor =====

  test("GH-335: SUMPRODUCT over dates-as-text compares lexicographically") {
    val sheet = sheetWith(
      ref"F2" -> "15/07/20",
      ref"F3" -> "05/08/20",
      ref"F4" -> "01/01/21",
      ref"F5" -> "20/06/20"
    )
    // Lexicographic: only "01/01/21" < "05/08/20"
    assertNum("=SUMPRODUCT(($F$2:$F$5<$F$3)*1)", 1, sheet)
  }

  // ===== Scalar text comparisons =====

  test("text vs text compares case-insensitively, lexicographically") {
    assertBool("=\"apple\"<\"BANANA\"", true)
    assertBool("=\"B\">\"a\"", true)
    assertBool("=\"apple\"<=\"APPLE\"", true)
    assertBool("=\"apple\">=\"APPLE\"", true)
    assertBool("=\"zebra\"<\"apple\"", false)
  }

  test("text cell vs text cell comparison") {
    val sheet = sheetWith(ref"A1" -> "apple", ref"A2" -> "Banana")
    assertBool("=A1<A2", true, sheet)
    assertBool("=A2<A1", false, sheet)
  }

  // ===== Cross-type ordering: number < text < logical =====

  test("number < text (even numeric-looking text)") {
    assertBool("=5<\"5\"", true)
    assertBool("=\"2\">100", true)
    assertBool("=100<\"2\"", true)
  }

  test("text < logical") {
    assertBool("=\"zzz\"<TRUE", true)
    assertBool("=\"zzz\"<FALSE", true)
    assertBool("=FALSE>\"zzz\"", true)
  }

  test("number < logical, FALSE < TRUE") {
    assertBool("=TRUE>100", true)
    assertBool("=FALSE>100", true)
    assertBool("=FALSE<TRUE", true)
    assertBool("=TRUE<=TRUE", true)
    assertBool("=TRUE<FALSE", false)
  }

  // ===== Empty-cell coercion =====

  test("empty cell compares as 0 against numbers") {
    val sheet = Sheet("Test")
    assertBool("=A1<5", true, sheet)
    assertBool("=A1>-1", true, sheet)
    assertBool("=A1>0", false, sheet)
  }

  test("empty cell compares as empty string against text") {
    val sheet = Sheet("Test")
    assertBool("=A1<\"a\"", true, sheet)
    assertBool("=A1>\"a\"", false, sheet)
  }

  test("empty cell compares as FALSE against booleans") {
    val sheet = Sheet("Test")
    assertBool("=A1<TRUE", true, sheet)
    assertBool("=A1<FALSE", false, sheet)
    assertBool("=A1>=FALSE", true, sheet)
  }

  test("empty cell equals 0 and empty string (scalar and array)") {
    val sheet = sheetWith(ref"A2" -> 5)
    assertBool("=A1=0", true, sheet)
    assertBool("=A1=\"\"", true, sheet)
    assertNum("=SUMPRODUCT((A1:A2=0)*1)", 1, sheet)
  }

  // ===== Numbers and dates =====

  test("numeric comparisons unchanged") {
    assertBool("=1<2", true)
    assertBool("=2<=2", true)
    assertBool("=3>4", false)
  }

  test("date cells compare as serial numbers") {
    val sheet = sheetWith(
      ref"A1" -> java.time.LocalDate.of(2020, 1, 1),
      ref"A2" -> java.time.LocalDate.of(2021, 1, 1)
    )
    assertBool("=A1<A2", true, sheet)
    assertBool("=A1<DATE(2020,6,1)", true, sheet)
    assertBool("=A2<DATE(2020,6,1)", false, sheet)
    assertNum("=SUMPRODUCT((A1:A2<DATE(2020,6,1))*1)", 1, sheet)
  }

  // ===== Array/broadcast paths =====

  test("mixed-type array vs number scalar uses type ranks elementwise") {
    val sheet = sheetWith(ref"A1" -> 1, ref"A2" -> "apple", ref"A3" -> true)
    // 1>100 FALSE; "apple">100 TRUE (text>number); TRUE>100 TRUE (logical>number)
    assertNum("=SUMPRODUCT((A1:A3>100)*1)", 2, sheet)
  }

  test("text array vs text cell anchor broadcasts") {
    val sheet = sheetWith(ref"A1" -> "apple", ref"A2" -> "banana", ref"B1" -> "b")
    // case-insensitive lexicographic: "apple"<"b" TRUE, "banana">"b" (prefix) -> not < "b"
    assertNum("=SUMPRODUCT((A1:A2<B1)*1)", 1, sheet)
  }

  test("empty cells in range compare as 0 against numeric scalar") {
    val sheet = sheetWith(ref"A2" -> 5)
    // A1 empty -> 0<3 TRUE; 5<3 FALSE
    assertNum("=SUMPRODUCT((A1:A2<3)*1)", 1, sheet)
  }

  test("array comparison feeds boolean arithmetic (issue shape)") {
    val sheet = sheetWith(ref"A1" -> "x", ref"A2" -> "y", ref"B1" -> 10, ref"B2" -> 20)
    // (text<"y") -> [TRUE, FALSE]; * B gives [10, 0]
    assertNum("=SUMPRODUCT((A1:A2<\"y\")*B1:B2)", 10, sheet)
  }

  // ===== #960: numbers compare to 15 significant digits =====
  // Excel's comparison operators treat two numbers as equal when they agree after rounding to 15
  // significant digits; it is a rounding, not a tolerance (−1 vs −0.9999999999999991 differ by
  // 9e-16 yet are unequal, 1 vs 1.0000000000000044 differ by 4.4e-15 yet are equal). Every
  // expected value below was observed in Excel 16.115 (Mac) on 2026-11-30.

  private def num(s: String): BigDecimal = BigDecimal(s)

  test("#960: a computed value equals the typed double Excel computes for it") {
    val sheet = sheetWith(
      ref"B1" -> num("0.10756634324829006"),
      ref"B2" -> num("0.18466445254224406"),
      ref"B3" -> num("0.6666666666666667"),
      ref"B4" -> num("1.4142135623730951")
    )
    assertBool("=(5/3)^(1/5)-1=B1", true, sheet)
    assertBool("=(7/3)^0.2-1=B2", true, sheet)
    assertBool("=5/3-1=B3", true, sheet)
    assertBool("=SQRT(2)=B4", true, sheet)
    assertBool("=(5/3)^(1/5)-1<>B1", false, sheet)
    assertBool("=5/3-1<>B3", false, sheet)
  }

  test("#960: 0.1+0.2=0.3 is TRUE") {
    assertBool("=0.1+0.2=0.3", true)
    assertBool("=0.1+0.2<>0.3", false)
    assertBool("=0.1+0.2>0.3", false)
  }

  test("#960: equal when the 15-digit roundings agree, ordered when they don't") {
    val sheet = sheetWith(
      ref"A1" -> 1,
      ref"B1" -> num("1.0000000000000044"), // rounds to 1.00000000000000
      ref"B2" -> num("1.0000000000000053"), // rounds to 1.00000000000001
      ref"A3" -> -1,
      ref"B3" -> num("-0.9999999999999996"), // rounds to -1.00000000000000
      ref"B4" -> num("-0.9999999999999991"), // rounds to -0.999999999999999
      ref"A5" -> num("1000"),
      ref"B5" -> num("1000.0000000000038"), // rounds to 1000.00000000000
      ref"B6" -> num("1000.0000000000055") // rounds to 1000.00000000001
    )
    assertBool("=A1=B1", true, sheet)
    assertBool("=A1<B1", false, sheet)
    assertBool("=B1<=A1", true, sheet)
    assertBool("=A1>=B1", true, sheet)
    assertBool("=A1<>B1", false, sheet)
    assertBool("=A1=B2", false, sheet)
    assertBool("=A1<B2", true, sheet)
    assertBool("=B2<=A1", false, sheet)
    assertBool("=A1>=B2", false, sheet)
    assertBool("=A1<>B2", true, sheet)
    assertBool("=A3=B3", true, sheet)
    assertBool("=A3=B4", false, sheet)
    assertBool("=A3<B4", true, sheet)
    assertBool("=B4>A3", true, sheet)
    assertBool("=A5=B5", true, sheet)
    assertBool("=A5=B6", false, sheet)
    assertBool("=B6>A5", true, sheet)
  }

  test("#960: a tiny number never equals zero") {
    val sheet = sheetWith(ref"A1" -> 0, ref"B1" -> num("1E-20"))
    assertBool("=A1=B1", false, sheet)
    assertBool("=A1<B1", true, sheet)
    assertBool("=B1=0", false, sheet)
    assertBool("=C1=B1", false, sheet) // an empty cell is 0
  }

  test("#960: the array paths use the same rule") {
    val sheet = sheetWith(
      ref"A1" -> 1,
      ref"A2" -> 1,
      ref"A3" -> -1,
      ref"B1" -> num("1.0000000000000044"),
      ref"B2" -> num("1.0000000000000053"),
      ref"B3" -> num("-0.9999999999999996")
    )
    assertNum("=SUMPRODUCT((A1:A3=B1:B3)*1)", 2, sheet)
    assertNum("=SUMPRODUCT((A1:A3<>B1:B3)*1)", 1, sheet)
    assertNum("=SUMPRODUCT((A1:A3<B1:B3)*1)", 1, sheet)
    assertNum("=SUMPRODUCT((B1:B3<=A1:A3)*1)", 2, sheet)
    assertNum("=SUMPRODUCT((B1:B3>=1)*1)", 2, sheet)
    assertNum("=SUMPRODUCT((B1:B3=1)*1)", 1, sheet)
  }

  test("#960: the rounding reads the double a typed value is held as") {
    // 2.000000000000005 is held as 2.00000000000000488…, which rounds to 2.00000000000000, while
    // 1.000000000000005 is held as 1.00000000000000510…, which rounds to 1.00000000000001;
    // rounding the decimals themselves half up would make all three unequal
    val sheet = sheetWith(
      ref"A1" -> 2,
      ref"B1" -> num("2.000000000000005"),
      ref"A2" -> 1,
      ref"B2" -> num("1.000000000000005"),
      ref"A3" -> 3,
      ref"B3" -> num("3.000000000000005")
    )
    assertBool("=A1=B1", true, sheet)
    assertBool("=A1<B1", false, sheet)
    assertBool("=A2=B2", false, sheet)
    assertBool("=A2<B2", true, sheet)
    assertBool("=A3=B3", true, sheet)
    assertBool("=A3<B3", false, sheet)
  }

  test("#960: numbers beyond the double range compare by their decimals") {
    val sheet = sheetWith(
      ref"A1" -> num("1E400"),
      ref"B1" -> num("1.0000000000000001E400"),
      ref"B2" -> num("1.0000000000001E400"),
      ref"A3" -> num("1E-400"),
      ref"B3" -> num("1.0000000000000001E-400")
    )
    assertBool("=A1=B1", true, sheet)
    assertBool("=A1=B2", false, sheet)
    assertBool("=A1<B2", true, sheet)
    assertBool("=A3=B3", true, sheet)
    assertBool("=A3=0", false, sheet)
  }

  test("#960: far-apart and opposite-sign numbers keep their exact order") {
    val sheet =
      sheetWith(ref"A1" -> 3, ref"B1" -> 5, ref"A2" -> num("-1E-20"), ref"B2" -> num("1E-20"))
    assertBool("=A1<B1", true, sheet)
    assertBool("=A1=B1", false, sheet)
    assertBool("=A2<B2", true, sheet)
    assertBool("=A2=B2", false, sheet)
  }

  test("#960: SWITCH matches a case that agrees to 15 significant digits") {
    // Excel 16.115: SWITCH(1,1.0000000000000044,"eq","ne") is "eq"; the 1.0000000000000053 case
    // does not match
    val sheet = sheetWith(
      ref"A1" -> 1,
      ref"B1" -> num("1.0000000000000044"),
      ref"B2" -> num("1.0000000000000053")
    )
    assertEquals(evalAs[Any]("=SWITCH(A1,B1,\"eq\",\"ne\")", sheet), Right("eq"))
    assertEquals(evalAs[Any]("=SWITCH(A1,B2,\"eq\",\"ne\")", sheet), Right("ne"))
    assertEquals(evalAs[Any]("=SWITCH(5/3-1,0.6666666666666667,\"eq\",\"ne\")", sheet), Right("eq"))
  }
