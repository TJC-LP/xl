package com.tjclp.xl.formula.parser

import munit.FunSuite

/** GH-1175: the reference operators and array constants Excel refuses in validation criteria. */
class ValidationFormulaSpec extends FunSuite:

  private def refused(text: String): Option[String] = ValidationFormula.check(text)

  private def assertRefused(text: String, construct: String)(using munit.Location): Unit =
    val verdict = refused(text)
    assert(verdict.exists(_.contains(construct)), s"$text -> $verdict")

  private def assertAccepted(text: String)(using munit.Location): Unit =
    assertEquals(refused(text), None, text)

  test("GH-1175: the range operator on a function result is refused (the reported formula)") {
    assertRefused("$T$34:INDEX($T$34:$T$45,COUNT($T$34:$T$45))", "range operator")
  }

  test("GH-1175: the range operator between two function results is refused") {
    assertRefused("INDEX($T$34:$T$45,1):INDEX($T$34:$T$45,3)", "range operator")
  }

  test("GH-1175: a chained range operator over cell references is refused") {
    assertRefused("$T$34:$T$40:$T$45", "range operator")
  }

  test("GH-1175: union and intersection are refused") {
    assertRefused("($T$34:$T$36,$U$34:$U$36)", "union")
    assertRefused("$T$34:$T$45 $T$36:$U$40", "intersection")
  }

  test("GH-1175: an array constant is refused") {
    assertRefused("{\"a\",\"b\"}", "array constant")
    assertRefused("SUM({1,2})>0", "array constant")
  }

  test("GH-1175: the rule reaches function arguments and operator operands") {
    assertRefused("SUM($T$34:INDEX($T$34:$T$45,3))>0", "range operator")
    assertRefused("COUNTIF($T$34:INDEX($T$34:$T$45,3),D5)>0", "range operator")
    assertRefused("MAX($T$34:INDEX($T$34:$T$45,3))", "range operator")
    assertRefused("SUM(($T$34:$T$36,$U$34:$U$36))>=0", "union")
    assertRefused("1+ROWS($T$34:$T$40 $T$36:$T$45)", "intersection")
  }

  test("GH-1175: plain areas, names, OFFSET, INDIRECT and inline lists are accepted") {
    Vector(
      "$T$34:$T$45",
      "T34:T45",
      "$T:$T",
      "$3:$3",
      "Data!$A$1:$A$5",
      "'Lists 2'!$A$1:$A$5",
      "Src",
      "OFFSET($T$34,0,0,5,1)",
      "INDIRECT(\"T34:T45\")",
      "\"a:b,c d\"",
      "\"Yes,No\"",
      "SUM($T$34:$T$36)>=0",
      "AND(D6>0,D6<10)",
      "INDEX($T$34:$T$45,1)",
      "COUNTIF(Data!$T$34:$T$45,D7)>=0",
      "0",
      "DATE(2026,1,1)",
      "_xlfn.ANCHORARRAY($E$2)",
      "Data!$A$1:Data!$A$5"
    ).foreach(assertAccepted)
  }

  test("GH-1175: a text the parser refuses is not a finding") {
    Vector("SUM(", "\"unterminated", "", "A1:").foreach(assertAccepted)
  }
