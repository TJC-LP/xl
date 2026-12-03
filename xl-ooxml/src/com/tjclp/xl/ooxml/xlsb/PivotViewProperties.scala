package com.tjclp.xl.ooxml.xlsb

import scala.xml.Elem

/** Flag bits, captions, and scalar fields of BrtBeginSXView and BrtBeginSXVD (§2.4.273/278). */
private[xlsb] final class PivotViewProperties(val p: PivotPart):
  import p.*
  private final case class Bit(
    xmlName: String,
    position: Int,
    default: Boolean = false,
    invert: Boolean = false
  ):
    def unpack(word: Int): (String, String) =
      xmlName -> (if (((word >>> position) & 1) != 0) ^ invert then "1" else "0")
    def pack(e: Elem): Int = if bool(e, xmlName, default) ^ invert then 1 << position else 0
  private def positive(name: String, bit: Int, default: Boolean = false) = Bit(name, bit, default)
  private def negative(name: String, bit: Int, default: Boolean = true) =
    Bit(name, bit, default, true)
  private val view = Vector(
    Vector(
      positive("showItems", 8, true),
      positive("editData", 9),
      positive("disableFieldList", 10),
      negative("showCalcMbrs", 12),
      negative("visualTotals", 13),
      positive("showMultipleLabel", 14, true),
      negative("showDataDropDown", 16),
      negative("showDrill", 20),
      positive("printDrill", 21),
      positive("showMemberPropertyTips", 22, true),
      negative("showDataTips", 23),
      negative("showHeaders", 31)
    ),
    Vector(
      negative("showDropZones", 0),
      negative("asteriskTotals", 1, false),
      positive("showEmptyRow", 2),
      positive("showEmptyCol", 3),
      positive("enableWizard", 4, true),
      positive("enableDrill", 5, true),
      positive("enableFieldProperties", 6, true),
      positive("preserveFormatting", 7, true),
      positive("useAutoFormatting", 8),
      positive("showError", 9),
      positive("showMissing", 10, true),
      positive("pageOverThenDown", 11),
      positive("subtotalHiddenItems", 12),
      positive("rowGrandTotals", 13, true),
      positive("colGrandTotals", 14, true),
      positive("fieldPrintTitles", 15),
      positive("itemPrintTitles", 17),
      positive("mergeItem", 18),
      positive("applyNumberFormats", 24),
      positive("applyFontFormats", 25),
      positive("applyAlignmentFormats", 26),
      positive("applyBorderFormats", 27),
      positive("applyPatternFormats", 28),
      positive("applyWidthHeightFormats", 29)
    ),
    Vector(
      positive("compact", 0, true),
      positive("outline", 1),
      positive("outlineData", 2),
      positive("compactData", 3, true),
      negative("gridDropZones", 4, false),
      positive("published", 5),
      negative("immersive", 8),
      negative("multipleFieldFilters", 9),
      positive("fieldListSortAscending", 12),
      negative("customListSort", 14)
    )
  )
  private val captions = Vector(
    ("dataCaption", 1, 19, false),
    ("grandTotalCaption", 1, 20, false),
    ("errorCaption", 2, 6, true),
    ("missingCaption", 2, 7, true),
    ("pageStyle", 1, 21, false),
    ("pivotTableStyle", 1, 22, false),
    ("vacatedStyle", 1, 23, false),
    ("tag", 1, 30, false),
    ("colHeaderCaption", 2, 11, false),
    ("rowHeaderCaption", 2, 10, false)
  )
  val viewAttrs = view.flatten.map(_.xmlName).toSet ++ captions.map(_._1) ++ Set(
    "createdVersion",
    "indent",
    "pageWrap",
    "updatedVersion",
    "minRefreshableVersion",
    "autoFormatId",
    "cacheId",
    "name",
    "dataOnRows",
    "chartFormat",
    "dataPosition"
  )
  private def sign(v: Int) = if v == 0 then "0" else "1"

  def readView(c: PivotPart#Cursor): Elem =
    val w = Vector.fill(3)(c.int())
    if (w(0) & 0x800) != 0 then fail("unsupported reenter-on-load pivot behavior")
    val axis = c.byte(); if !Set(1, 2)(axis) then fail("invalid pivot data axis")
    val page = c.byte(); val updated = c.byte(); val min = c.byte(); val pos = c.int();
    val format = c.word(); c.word()
    val chart = c.unsigned(); val cache = c.unsigned(); val name = c.wide()
    val strings = captions.collect {
      case (key, word, bit, invert) if (((w(word) >>> bit) & 1) != 0) ^ invert => key -> c.wide()
    }
    c.end()
    xml(
      "pivotTableDefinition",
      view.zip(w).flatMap((flags, bits) => flags.map(_.unpack(bits))) ++ strings ++ Vector(
        "createdVersion" -> (w(0) & 255).toString,
        "indent" -> ((w(0) >>> 24) & 127).toString,
        "pageWrap" -> page.toString,
        "updatedVersion" -> updated.toString,
        "minRefreshableVersion" -> min.toString,
        "autoFormatId" -> format.toString,
        "cacheId" -> cache,
        "name" -> name,
        "dataOnRows" -> sign(axis & 1),
        "chartFormat" -> chart
      ) ++ Option.when(pos >= 0)("dataPosition" -> pos.toString)
    )

  def writeView(e: Elem, o: Biff12Out): Unit =
    val bits = view.map(_.foldLeft(0)((a, b) => a | b.pack(e))).toArray
    bits(0) |= number(e, "createdVersion", max = 255) | (number(e, "indent", 1, max = 127) << 24)
    captions.foreach { (k, i, b, inv) => if attr(e, k).isDefined ^ inv then bits(i) |= (1 << b) }
    bits.foreach(o.int); o.byte(if bool(e, "dataOnRows") then 1 else 2);
    o.byte(number(e, "pageWrap", max = 255))
    o.byte(number(e, "updatedVersion", max = 255));
    o.byte(number(e, "minRefreshableVersion", max = 255))
    o.int(number(e, "dataPosition", -1)); o.short(number(e, "autoFormatId", max = 65535));
    o.short(0); o.int(number(e, "chartFormat")); o.int(number(e, "cacheId"))
    o.wideString(required(e, "name"));
    captions.foreach((key, _, _, _) => attr(e, key).foreach(o.wideString))

  val axes = Map(1 -> "axisRow", 2 -> "axisCol", 4 -> "axisPage")
  private val subs = Vector(
    "defaultSubtotal",
    "sumSubtotal",
    "countASubtotal",
    "avgSubtotal",
    "maxSubtotal",
    "minSubtotal",
    "productSubtotal",
    "countSubtotal",
    "stdDevSubtotal",
    "stdDevPSubtotal",
    "varSubtotal",
    "varPSubtotal"
  )
  private val first = subs.zipWithIndex.map((name, i) => positive(name, 8 + i, i == 0)) ++ Vector(
    positive("dataField", 3),
    positive("allDrilled", 24),
    negative("showDropDowns", 25),
    positive("hiddenLevel", 26),
    positive("compact", 28, true),
    positive("dataSourceSort", 31)
  )
  private val second = Vector(
    positive("dragToRow", 0, true),
    positive("dragToCol", 1, true),
    positive("dragToPage", 2, true),
    positive("dragOff", 3, true),
    positive("dragToData", 4, true),
    positive("showAll", 5, true),
    positive("outline", 6, true),
    positive("insertBlankRow", 7),
    positive("subtotalTop", 8, true),
    positive("serverField", 9),
    positive("insertPageBreak", 11),
    positive("autoShow", 14),
    positive("topAutoShow", 15, true),
    positive("hideNewItems", 16),
    positive("measureFilter", 17),
    negative("includeNewItemsInFilter", 18, false),
    positive("multipleItemSelectionAllowed", 19),
    positive("nonAutoSortDefault", 20),
    positive("showPropCell", 21),
    positive("showPropTip", 22),
    positive("showPropAsCaption", 23),
    positive("defaultAttributeDrillState", 24)
  )
  private val fieldStrings =
    Vector("name" -> 29, "subtotalCaption" -> 30, "uniqueMemberProperty" -> 27)
  val fieldAttrs = (first ++ second).map(_.xmlName).toSet ++ fieldStrings
    .map(_._1) ++ Set("axis", "numFmtId", "itemPageCount", "rankBy", "sortType")
  def readField(c: PivotPart#Cursor): Elem =
    val f = c.int(); val nf = c.unsigned(); val f2 = c.int(); val items = c.unsigned();
    val rank = c.int()
    val axis = f & 7
    val strings = fieldStrings.collect { case (k, b) if (f & (1 << b)) != 0 => k -> c.wide() };
    c.end()
    val sort =
      if (f2 & 4096) == 0 then "manual" else if (f2 & 8192) != 0 then "ascending" else "descending"
    xml(
      "pivotField",
      first.map(_.unpack(f)) ++ second
        .map(_.unpack(f2)) ++ strings ++ axes.get(axis).map("axis" -> _) ++ Option.when(rank >= 0)(
        "rankBy" -> rank.toString
      ) ++ Vector("numFmtId" -> nf, "itemPageCount" -> items, "sortType" -> sort)
    )
  def writeField(e: Elem, o: Biff12Out): Unit =
    val a = attr(e, "axis").fold(0)(v =>
      axes.find(_._2 == v).map(_._1).getOrElse(fail("unsupported pivot axis"))
    )
    val f = first.foldLeft(a)((n, b) => n | b.pack(e))
    o.int(fieldStrings.foldLeft(f) { case (n, (k, b)) =>
      if attr(e, k).isDefined then n | 1 << b else n
    });
    o.int(number(e, "numFmtId"))
    val sort = attr(e, "sortType").getOrElse("manual") match
      case "manual" => 0
      case "ascending" => 0x3000
      case "descending" => 0x1000
      case _ => fail("invalid pivot field sort type")
    o.int(second.foldLeft(sort)((n, b) => n | b.pack(e))); o.int(number(e, "itemPageCount", 10));
    o.int(number(e, "rankBy", -1))
    fieldStrings.foreach((k, _) => attr(e, k).foreach(o.wideString))
