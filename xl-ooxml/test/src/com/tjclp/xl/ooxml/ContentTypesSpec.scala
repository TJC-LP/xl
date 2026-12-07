package com.tjclp.xl.ooxml

import munit.FunSuite

class ContentTypesSpec extends FunSuite:
  test("forSheetIndices emits overrides for given sheet indices") {
    val contentTypes =
      ContentTypes.forSheetIndices(Seq(3, 1, 3), hasStyles = true, hasSharedStrings = false)

    val overrides = contentTypes.overrides
    assert(overrides.contains("/xl/workbook.xml"), "Workbook override missing")
    assert(overrides.contains("/xl/styles.xml"), "Styles override missing")
    assertEquals(overrides.contains("/xl/worksheets/sheet3.xml"), true)
    assertEquals(overrides.contains("/xl/worksheets/sheet1.xml"), true)
    // Ensure no unwanted sheet2 entry when not requested
    assertEquals(overrides.contains("/xl/worksheets/sheet2.xml"), false)
  }

  test("forSheetIndices adds VML overrides when comments are present") {
    val contentTypes =
      ContentTypes.forSheetIndices(
        Seq(1, 2),
        hasStyles = false,
        hasSharedStrings = false,
        sheetsWithComments = Set(2)
      )

    val overrides = contentTypes.overrides
    assertEquals(
      overrides.get("/xl/drawings/vmlDrawing2.vml"),
      Some(XmlUtil.ctVmlDrawing)
    )
    assert(!overrides.contains("/xl/drawings/vmlDrawing1.vml"))
  }

  private def types(entries: String) = ContentTypes.fromXml(
    scala.xml.XML.loadString(
      s"""<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">$entries</Types>"""
    )
  )

  test("case-variant declarations that agree on the content type are not ambiguous") {
    val parsed = types(
      """<Default Extension="png" ContentType="image/png"/><Default Extension="PNG" ContentType="image/png"/>""" +
        """<Override PartName="/xl/a.xml" ContentType="application/xml"/><Override PartName="/XL/A.xml" ContentType="application/xml"/>"""
    ).fold(e => fail(e), identity)
    // One declaration per case-folded name, keeping the first spelling, so the package written
    // back never repeats a Default extension (OPC forbids case-insensitive duplicates).
    assertEquals(parsed.defaults, Map("png" -> "image/png"))
    assertEquals(parsed.overrides, Map("/xl/a.xml" -> "application/xml"))
  }

  test("case-variant declarations with conflicting content types remain ambiguous") {
    assert(
      types(
        """<Default Extension="png" ContentType="image/png"/><Default Extension="PNG" ContentType="image/x-png"/>"""
      ).isLeft
    )
    assert(
      types(
        """<Override PartName="/xl/a.xml" ContentType="application/xml"/><Override PartName="/XL/A.xml" ContentType="text/xml"/>"""
      ).isLeft
    )
  }
