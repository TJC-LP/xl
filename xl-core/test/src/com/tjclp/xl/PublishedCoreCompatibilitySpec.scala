package com.tjclp.xl

import scala.collection.immutable.ArraySeq
import scala.deriving.Mirror
import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.context.{ModificationTracker, SourceContent, SourceContext, SourceFingerprint}
import com.tjclp.xl.ooxml.PartManifest
import com.tjclp.xl.protection.*
import com.tjclp.xl.sheets.{AutoFilterState, Sheet}
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.workbooks.WorkbookMetadata
import munit.FunSuite

class PublishedCoreCompatibilitySpec extends FunSuite:
  /**
   * Exercise the 0.28.1 constructor, factory, copy and product-mirror entry points with their
   * original JVM arity. The old copy signature must preserve data introduced by a later client.
   */
  private def check[A <: Product & AnyRef](base: A, extended: A, width: Int)(using
    companion: Mirror.ProductOf[A]
  ): Unit =
    val cls = base.getClass
    val ctor = cls.getConstructors
      .find(_.getParameterCount == width)
      .getOrElse(fail(s"missing ${cls.getName}($width parameters)"))
    val parameters = ctor.getParameterTypes
    val args = extended.productIterator.take(width).map(_.asInstanceOf[AnyRef]).toArray
    val factory = companion.getClass.getMethod("apply", parameters*)
    val copy = cls.getMethod("copy", parameters*)
    assertEquals(ctor.newInstance(args*), base: AnyRef)
    assertEquals(factory.invoke(companion, args*), base: AnyRef)
    assertEquals(copy.invoke(extended, args*), extended: AnyRef)
    assertEquals(companion.fromProduct(Tuple.fromArray(args)), base)

  test("0.28.1 case-class callers keep their binary entry points and later editing metadata") {
    val string = com.tjclp.xl.richtext.RichText.plain("A")
    check(string, string.withPhonetics(com.tjclp.xl.richtext.PhoneticText.ruby(0, 1, "a")), 1)
    val style = CellStyle()
    check(style, style.withProtection(CellProtection(false, true)), 6)
    val sheet = Sheet(SheetName.unsafe("Model"))
    check(sheet, sheet.withProtection(SheetProtection()), 19)
    val group = com.tjclp.xl.charts.SparklineGroup(
      Vector(
        com.tjclp.xl.charts.Sparkline(com.tjclp.xl.addressing.ARef.from0(0, 0), Some("A2:A3"))
      )
    )
    val withSparklines = sheet.copy(sparklineGroups = Vector(group))
    check(sheet, withSparklines, 19)
    check(sheet, withSparklines, 20)
    val w = Some(WorkbookProtection(lockStructure = true))
    val f = Some(FileSharing(readOnlyRecommended = true))
    val meta = WorkbookMetadata(); check(meta, meta.copy(protection = w, fileSharing = f), 12)
    val ctx = SourceContext(
      SourceContent.InMemory(ArraySeq.empty[Byte]),
      PartManifest.empty,
      ModificationTracker(),
      SourceFingerprint(0, ArraySeq.empty[Byte])
    )
    check(ctx, ctx.copy(protectionAsRead = Some(w), fileSharingAsRead = Some(f)), 11)
    val shifted = ctx.copy(xmlGridEdits =
      Map(
        "xl/worksheets/sheet1.xml" -> Vector(
          com.tjclp.xl.context.WorksheetGridEdit(true, 1, 2)
        )
      )
    )
    check(ctx, shifted, 11)
    check(ctx, shifted, 13)

  }

  test("published border and style overlay entry points preserve the added diagonal") {
    import com.tjclp.xl.styles.border.*
    import com.tjclp.xl.ops.StyleOverlay
    val d = DiagonalBorder.both(BorderSide(BorderStyle.DashDot))
    check(Border.none, Border.none.withDiagonal(d), 4)
    check(StyleOverlay.empty, StyleOverlay.empty.copy(borderDiagonal = Some(d)), 17)
  }

  test("a compiled 0.28.1 filter keeps its original Remove ordinal") {
    assertEquals(AutoFilterState.Remove.ordinal, 1)
    assertEquals(AutoFilterState.fromOrdinal(1), AutoFilterState.Remove)
  }

  test("published font and style overlay signatures preserve a newly applied strike") {
    import com.tjclp.xl.styles.font.Font
    import com.tjclp.xl.ops.StyleOverlay
    check(Font.default, Font.default.withStrike(), 6)
    check(StyleOverlay.empty, StyleOverlay.empty.copy(strike = Some(true)), 17)
  }

  test("published font and style overlay copies retain super/subscript positioning") {
    import com.tjclp.xl.styles.font.{Font, FontScript}
    import com.tjclp.xl.ops.StyleOverlay
    check(Font.default, Font.default.withScript(FontScript.Subscript), 6)
    check(StyleOverlay.empty, StyleOverlay.empty.copy(script = Some(FontScript.Superscript)), 17)
  }
