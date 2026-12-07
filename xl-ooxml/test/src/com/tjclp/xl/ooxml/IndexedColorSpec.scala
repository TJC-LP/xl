package com.tjclp.xl.ooxml

import munit.FunSuite

import scala.xml.Elem

import com.tjclp.xl.styles.color.Color

/**
 * Regression tests for indexed color support (#84).
 *
 * Excel files can use indexed colors (0-63 standard palette). This test ensures we parse them
 * correctly into RGB Color values.
 */
class IndexedColorSpec extends FunSuite:

  // Parse a color element via WorkbookStyles by embedding it in a font element
  private def parseColorFromXml(colorXml: Elem): Option[Color] =
    // Create a minimal styles.xml structure and parse it
    val stylesXml = <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
      <fonts count="1">
        <font>
          <sz val="11"/>
          <name val="Calibri"/>
          {colorXml}
        </font>
      </fonts>
      <fills count="1">
        <fill><patternFill patternType="none"/></fill>
      </fills>
      <borders count="1">
        <border><left/><right/><top/><bottom/><diagonal/></border>
      </borders>
      <cellXfs count="1">
        <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
      </cellXfs>
    </styleSheet>

    WorkbookStyles
      .fromXml(stylesXml)
      .toOption
      .flatMap(_.cellStyles.headOption)
      .flatMap(_.font.color)

  test("indexed color 0 (black) parses to RGB 0x000000") {
    val xml = <color indexed="0"/>
    val color = parseColorFromXml(xml)
    color match
      case Some(Color.Rgb(argb)) =>
        val rgb = argb & 0xffffff
        assertEquals(rgb, 0x000000, "Index 0 should be black")
      case other =>
        fail(s"Expected Rgb color, got: $other")
  }

  test("indexed color 1 (white) parses to RGB 0xFFFFFF") {
    val xml = <color indexed="1"/>
    val color = parseColorFromXml(xml)
    color match
      case Some(Color.Rgb(argb)) =>
        val rgb = argb & 0xffffff
        assertEquals(rgb, 0xffffff, "Index 1 should be white")
      case other =>
        fail(s"Expected Rgb color, got: $other")
  }

  test("indexed color 2 (red) parses to RGB 0xFF0000") {
    val xml = <color indexed="2"/>
    val color = parseColorFromXml(xml)
    color match
      case Some(Color.Rgb(argb)) =>
        val rgb = argb & 0xffffff
        assertEquals(rgb, 0xff0000, "Index 2 should be red")
      case other =>
        fail(s"Expected Rgb color, got: $other")
  }

  test("indexed color 18 (navy) parses to RGB 0x000080") {
    val xml = <color indexed="18"/>
    val color = parseColorFromXml(xml)
    color match
      case Some(Color.Rgb(argb)) =>
        val rgb = argb & 0xffffff
        assertEquals(rgb, 0x000080, "Index 18 should be navy")
      case other =>
        fail(s"Expected Rgb color, got: $other")
  }

  test("indexed color 63 (gray 80%) parses to RGB 0x333333") {
    val xml = <color indexed="63"/>
    val color = parseColorFromXml(xml)
    color match
      case Some(Color.Rgb(argb)) =>
        val rgb = argb & 0xffffff
        assertEquals(rgb, 0x333333, "Index 63 should be gray 80%")
      case other =>
        fail(s"Expected Rgb color, got: $other")
  }

  test("indexed color 64 denotes the automatic foreground") {
    val xml = <color indexed="64"/>
    val color = parseColorFromXml(xml)
    assertEquals(color, None, "Index 64+ should return None")
  }

  test("RGB color takes precedence over indexed") {
    // When both rgb and indexed are present, rgb should win
    val xml = <color rgb="FFFF0000" indexed="18"/>
    val color = parseColorFromXml(xml)
    color match
      case Some(Color.Rgb(argb)) =>
        val rgb = argb & 0xffffff
        assertEquals(rgb, 0xff0000, "RGB should take precedence")
      case other =>
        fail(s"Expected Rgb color, got: $other")
  }

  test("theme color takes precedence over indexed") {
    // When both theme and indexed are present, theme should win
    val xml = <color theme="1" indexed="18"/>
    val color = parseColorFromXml(xml)
    color match
      case Some(Color.Theme(_, _)) =>
        () // Theme color parsed correctly
      case other =>
        fail(s"Expected Theme color, got: $other")
  }

  test("00RRGGBB format (openpyxl) parses as opaque color (#354)") {
    // openpyxl writes colors as 00RRGGBB where 00 doesn't mean transparent
    // This is a format quirk - the 00 alpha should be treated as opaque (FF)
    val xml = <color rgb="00FF0000"/>
    val color = parseColorFromXml(xml)
    color match
      case Some(Color.Rgb(argb)) =>
        val alpha = (argb >> 24) & 0xff
        val rgb = argb & 0xffffff
        assertEquals(rgb, 0xff0000, "Should parse red component correctly")
        assertEquals(alpha, 0xff, "00 alpha should be treated as opaque (FF)")
      case other =>
        fail(s"Expected Rgb color, got: $other")
  }

  test("FFRRGGBB format parses with correct alpha") {
    val xml = <color rgb="FFFF0000"/>
    val color = parseColorFromXml(xml)
    color match
      case Some(Color.Rgb(argb)) =>
        val alpha = (argb >> 24) & 0xff
        assertEquals(alpha, 0xff, "FF alpha should remain FF")
      case other =>
        fail(s"Expected Rgb color, got: $other")
  }

  test("semi-transparent AARRGGBB format preserves alpha") {
    // 80 = 50% opacity, should be preserved
    val xml = <color rgb="80FF0000"/>
    val color = parseColorFromXml(xml)
    color match
      case Some(Color.Rgb(argb)) =>
        val alpha = (argb >> 24) & 0xff
        assertEquals(alpha, 0x80, "50% alpha should be preserved")
      case other =>
        fail(s"Expected Rgb color, got: $other")
  }

  test("a partial workbook palette distinguishes equal-looking indexed fills on preserving saves") {
    import com.tjclp.xl.ooxml.style.{StyleIndex, OoxmlStyles}
    import com.tjclp.xl.styles.fill.Fill

    val root = <styleSheet>
      <fonts><font><color indexed="63"/></font></fonts>
      <fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>
        <fill><patternFill patternType="solid"><fgColor indexed="0"/></patternFill></fill>
        <fill><patternFill patternType="solid"><fgColor indexed="1"/></patternFill></fill></fills>
      <borders><border diagonalUp="1"><diagonal style="thin"><color indexed="0"/></diagonal></border></borders>
      <cellXfs><xf fontId="0" fillId="2" borderId="0"/><xf fontId="0" fillId="3" borderId="0"/></cellXfs>
      <colors><indexedColors><rgbColor rgb="00112233"/><rgbColor rgb="FF112233"/></indexedColors></colors>
    </styleSheet>
    val styles = WorkbookStyles.fromXml(root).fold(fail(_), identity)
    val ink = Color.Rgb(0xff112233)
    assertEquals(styles.cellStyles.map(_.fill), Vector.fill(2)(Fill.Solid(ink)))
    assertEquals(styles.cellStyles(0).font.color, Some(Color.Rgb(0xff333333)))
    assertEquals(styles.borders(0).diagonal.side.color, Some(ink))
    val index = StyleIndex(
      styles.fonts,
      styles.fills,
      styles.borders,
      styles.customNumFmts,
      styles.cellStyles,
      Map.empty
    )
    val xml = OoxmlStyles(index, preserved = styles.preserved).toXml
    assertEquals((xml \ "cellXfs" \ "xf").map(_ \@ "fillId").toVector, Vector("2", "3"))
    assertEquals(
      (xml \ "fills" \ "fill" \ "patternFill" \ "fgColor").map(_ \@ "indexed").toVector,
      Vector("0", "1")
    )
    assertEquals(
      (xml \ "borders" \ "border" \ "diagonal" \ "color").map(_ \@ "indexed").toVector,
      Vector("0")
    )
  }
