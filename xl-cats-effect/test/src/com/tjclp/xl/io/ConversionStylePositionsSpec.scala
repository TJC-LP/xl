package com.tjclp.xl.io

import munit.FunSuite

class ConversionStylePositionsSpec extends FunSuite:
  test("source named XF identities split coalesced columns and preserve row and cell precedence") {
    val positions = new ConversionStylePositions
    val source =
      <worksheet><cols><col min="1" max="1" style="2"/><col min="2" max="2" style="3"/></cols><sheetData><row r="1" s="4" customFormat="1"><c r="A1" s="2"/><c r="B1"/></row></sheetData></worksheet>
    val generated =
      <worksheet><cols><col min="1" max="2" style="0" width="12"/></cols><sheetData><row r="1"><c r="A1"/><c r="B1"/></row></sheetData></worksheet>
    assert(positions.captureXml(source, Map(2 -> 7, 3 -> 8, 4 -> 9)).isRight)
    val dest = positions.applyXml(generated).fold(e => fail(e.message), identity)
    assertEquals(
      (dest \\ "col").map(e => (e \@ "min", e \@ "max", e \@ "style", e \@ "width")).toVector,
      Vector(("1", "1", "7", "12"), ("2", "2", "8", "12"))
    )
    assertEquals((dest \\ "row").head \@ "s", "9")
    assertEquals((dest \\ "c").map(_ \@ "s").toVector, Vector("7", "9"))
  }
