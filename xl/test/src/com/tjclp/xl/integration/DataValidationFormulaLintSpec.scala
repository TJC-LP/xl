package com.tjclp.xl.integration

import java.nio.file.{Files, Path}

import munit.FunSuite

import com.tjclp.xl.{*, given}
import com.tjclp.xl.ooxml.lint.{Finding, LintCategory, LintSeverity}

/**
 * GH-1175: a list validation sourced from `ref:INDEX(…)` is written as given, and Excel removes it
 * on open; `Excel.lint` (the `xl lint` rule set) reports it, and the defined-name workaround lints
 * clean.
 */
class DataValidationFormulaLintSpec extends FunSuite:

  private val dynamicRange = "$T$34:INDEX($T$34:$T$45,COUNT($T$34:$T$45))"

  private def lintOf(wb: Workbook): Vector[Finding] =
    val path = Files.createTempFile("dv-formula-lint", ".xlsx")
    try
      Excel.write(wb, path.toString)
      Excel.lint(path).fold(e => fail(e.message), identity)
    finally Files.deleteIfExists(path): Unit

  private def scorecard(source: String): Sheet =
    Sheet("Scorecard")
      .put("T34" -> 1, "T35" -> 2)
      .withDataValidation(ref"D4:D4", DataValidation.list(source))

  test("GH-1175: the reported list source is a repair finding on the sheet part") {
    val findings = lintOf(Workbook(scorecard(dynamicRange)))
    val dv = findings.filter(_.category == LintCategory.DataValidationFormulaRejected)
    assertEquals(dv.size, 1, findings.toString)
    assertEquals(dv.head.severity, LintSeverity.Repair)
    assertEquals(dv.head.part, "xl/worksheets/sheet1.xml")
    assert(dv.head.message.contains("range operator"), dv.head.toString)
  }

  test("GH-1175: a plain range and the defined-name workaround lint clean") {
    assertEquals(lintOf(Workbook(scorecard("$T$34:$T$45"))), Vector.empty[Finding])
    val viaName = Workbook(scorecard("ScoreWeeks"))
      .withDefinedName(
        "ScoreWeeks",
        "Scorecard!$T$34:INDEX(Scorecard!$T$34:$T$45,COUNT(Scorecard!$T$34:$T$45))"
      )
    assertEquals(lintOf(viaName), Vector.empty[Finding])
  }
