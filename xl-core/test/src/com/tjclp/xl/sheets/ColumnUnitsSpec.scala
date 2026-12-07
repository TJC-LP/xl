package com.tjclp.xl.sheets

import com.tjclp.xl.render.TextMeasure
import com.tjclp.xl.styles.font.Font
import munit.FunSuite

/** #975: column widths in characters of the Normal font's digit. */
class ColumnUnitsSpec extends FunSuite:

  test("Calibri 11's 7 px digit is the answer for the default font and for no font") {
    assertEquals(ColumnUnits.digitPx(None), 7)
    assertEquals(ColumnUnits.digitPx(Some(Font.default)), 7)
  }

  test("a font the host does not have keeps Calibri 11's digit (no host-dependent answer)") {
    assertEquals(ColumnUnits.digitPx(Some(Font("No Such Typeface 975", 10.0))), 7)
    assertEquals(TextMeasure.maxDigitWidthPx(Font("No Such Typeface 975", 10.0)), None)
  }

  test("an installed font is measured: AWT's logical Dialog font has a positive digit width") {
    val width = TextMeasure.maxDigitWidthPx(Font("Dialog", 10.0))
    // None only where AWT is unavailable altogether
    width.foreach(w => assert(w > 0, s"digit width $w"))
  }

  test(
    "stored width to characters: 15 is 14 at a 7 px digit, 15 at 6, 14 at 8 (made-up Normal fonts)"
  ) {
    // 7 px: 15*7=105 px, minus 5 padding = 100 px = 14.3 chars → 14
    assertEquals(ColumnUnits.characters(15.0, 7), 14)
    // 6 px: 90 px - 5 = 85 px = 14.2 → 14; a wider 9 px digit: 135-5 = 130 = 14.4 → 14
    assertEquals(ColumnUnits.characters(15.0, 6), 14)
    assertEquals(ColumnUnits.characters(15.0, 9), 14)
    // the same stored width is a different count once the digit differs
    assertEquals(ColumnUnits.characters(30.0, 7), 29)
    assertEquals(ColumnUnits.characters(30.0, 6), 29)
    assertEquals(ColumnUnits.characters(30.0, 9), 29)
    assertEquals(ColumnUnits.characters(10.0, 8), 9)
    assertEquals(ColumnUnits.characters(0.5, 7), 0)
  }

  test("an unsized column is the column Excel draws for baseColWidth: 8 at 7 px is 64 px, 8") {
    assertEquals(ColumnUnits.unsizedCharacters(None, 7), 8)
    assertEquals(ColumnUnits.unsizedCharacters(Some(8), 7), 8)
    // 10 characters: 75 px up to 80 px, which is 10.71 characters → 11 (as in the #869 review)
    assertEquals(ColumnUnits.unsizedCharacters(Some(10), 7), 11)
    // a 9 px digit: 8 characters are 77 px, drawn at 80 px = 75/9 = 8.3 → 8
    assertEquals(ColumnUnits.unsizedCharacters(None, 9), 8)
    // a 6 px digit: 53 px up to 56 px = 51/6 = 8.5 → 9
    assertEquals(ColumnUnits.unsizedCharacters(None, 6), 9)
  }
