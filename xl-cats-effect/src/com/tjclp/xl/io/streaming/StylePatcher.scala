package com.tjclp.xl.io.streaming

import scala.xml.*
import com.tjclp.xl.styles.CellStyle
import com.tjclp.xl.styles.border.{Border, BorderSide, BorderStyle}
import com.tjclp.xl.styles.fill.{Fill, PatternType}
import com.tjclp.xl.styles.font.{Font, Underline}
import com.tjclp.xl.styles.numfmt.NumFmt
import com.tjclp.xl.styles.alignment.{Align, HAlign, VAlign}
import com.tjclp.xl.styles.color.Color
import com.tjclp.xl.ooxml.{XmlSecurity, XmlUtil}
import com.tjclp.xl.ooxml.style.{ColorHelpers, OoxmlStyles}
import com.tjclp.xl.error.XLResult
import java.util.Locale

/**
 * Patches styles.xml to add new CellStyle entries with O(small) memory.
 *
 * styles.xml is typically <1MB so full parse is acceptable. The real memory savings come from not
 * loading the worksheet data.
 */
@SuppressWarnings(Array("org.wartremover.warts.AsInstanceOf"))
object StylePatcher:

  /**
   * Add a new style to styles.xml, returning updated XML and the new style ID.
   *
   * @param stylesXml
   *   The original styles.xml content
   * @param newStyle
   *   The CellStyle to add
   * @return
   *   XLResult containing (updated styles.xml content, new cellXf index)
   */
  def addStyle(stylesXml: String, newStyle: CellStyle): XLResult[(String, Int)] =
    XmlSecurity.parseSafe(stylesXml, "styles.xml").map(parsed => addStyleToElem(parsed, newStyle))

  /**
   * Add multiple styles to styles.xml, returning updated XML and style ID mapping.
   *
   * @param stylesXml
   *   The original styles.xml content
   * @param newStyles
   *   Map of identifier to CellStyle to add
   * @return
   *   XLResult containing (updated styles.xml content, Map[identifier -> new cellXf index])
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  def addStyles[K](
    stylesXml: String,
    newStyles: Map[K, CellStyle]
  ): XLResult[(String, Map[K, Int])] =
    XmlSecurity.parseSafe(stylesXml, "styles.xml").flatMap { initialParsed =>
      var parsed = initialParsed
      val mapping = scala.collection.mutable.Map[K, Int]()
      var error: Option[com.tjclp.xl.error.XLError] = None

      val styleSeq = newStyles.toSeq
      var i = 0
      while i < styleSeq.length && error.isEmpty do
        val (key, style) = styleSeq(i)
        val (updated, newId) = addStyleToElem(parsed, style)
        XmlSecurity.parseSafe(updated, "styles.xml") match
          case Right(p) =>
            parsed = p
            mapping(key) = newId
          case Left(e) =>
            error = Some(e)
        i += 1

      error match
        case Some(e) => Left(e)
        case None => Right((XmlUtil.compact(parsed), mapping.toMap))
    }

  /**
   * Get existing style by index from styles.xml.
   *
   * @param stylesXml
   *   The styles.xml content
   * @param styleId
   *   The cellXf index
   * @return
   *   XLResult containing CellStyle if found, None if index doesn't exist
   */
  def getStyle(stylesXml: String, styleId: Int): XLResult[Option[CellStyle]] =
    XmlSecurity.parseSafe(stylesXml, "styles.xml").map(parsed => extractStyle(parsed, styleId))

  /**
   * Merge styles: combines existing style with new style properties.
   *
   * @param existing
   *   The existing CellStyle
   * @param overlay
   *   The new style properties to merge
   * @return
   *   Merged CellStyle
   */
  def mergeStyles(existing: CellStyle, overlay: CellStyle): CellStyle =
    // Merge font
    val mergedFont = Font(
      name =
        if overlay.font.name != Font.default.name then overlay.font.name else existing.font.name,
      sizePt =
        if overlay.font.sizePt != Font.default.sizePt then overlay.font.sizePt
        else existing.font.sizePt,
      bold = overlay.font.bold || existing.font.bold,
      italic = overlay.font.italic || existing.font.italic,
      underline =
        if overlay.font.underline != Underline.None then overlay.font.underline
        else existing.font.underline,
      color = overlay.font.color.orElse(existing.font.color)
    )

    // Merge fill
    val mergedFill = overlay.fill match
      case Fill.None if existing.fill != Fill.None => existing.fill
      case other => other

    // Merge border - prefer overlay if specified, else existing
    val mergedBorder = mergeBorders(existing.border, overlay.border)

    // Merge numFmt - prefer overlay if not General
    val mergedNumFmt = overlay.numFmt match
      case NumFmt.General => existing.numFmt
      case other => other

    // Merge alignment
    val mergedAlign =
      if overlay.align == Align.default then existing.align
      else
        // Merge individual components
        val h =
          if overlay.align.horizontal != HAlign.General then overlay.align.horizontal
          else existing.align.horizontal
        val v =
          if overlay.align.vertical != VAlign.Bottom then overlay.align.vertical
          else existing.align.vertical
        val wrap = overlay.align.wrapText || existing.align.wrapText
        val indent =
          if overlay.align.indent > 0 then overlay.align.indent else existing.align.indent
        val rotation =
          if overlay.align.textRotation != 0 then overlay.align.textRotation
          else existing.align.textRotation
        Align(h, v, wrap, indent, rotation)

    CellStyle(
      mergedFont,
      mergedFill,
      mergedBorder,
      mergedNumFmt,
      align = mergedAlign,
      protection = overlay.protection.orElse(existing.protection)
    )

  private def mergeBorders(existing: Border, overlay: Border): Border =
    def mergeSide(e: BorderSide, o: BorderSide): BorderSide =
      if o.style != BorderStyle.None then o
      else if e.style != BorderStyle.None then e
      else BorderSide.none

    Border(
      left = mergeSide(existing.left, overlay.left),
      right = mergeSide(existing.right, overlay.right),
      top = mergeSide(existing.top, overlay.top),
      bottom = mergeSide(existing.bottom, overlay.bottom)
    )

  private def addStyleToElem(root: Elem, newStyle: CellStyle): (String, Int) =
    // Extract existing component collections
    val fonts = (root \ "fonts").headOption.map(_.asInstanceOf[Elem]).getOrElse(<fonts count="0"/>)
    val fills = (root \ "fills").headOption.map(_.asInstanceOf[Elem]).getOrElse(<fills count="0"/>)
    val borders =
      (root \ "borders").headOption.map(_.asInstanceOf[Elem]).getOrElse(<borders count="0"/>)
    val numFmts = (root \ "numFmts").headOption.map(_.asInstanceOf[Elem])
    val cellXfs =
      (root \ "cellXfs").headOption.map(_.asInstanceOf[Elem]).getOrElse(<cellXfs count="0"/>)

    // Find or add font
    val (updatedFonts, fontId) = findOrAddFont(fonts, newStyle.font)

    // Find or add fill
    val (updatedFills, fillId) = findOrAddFill(fills, newStyle.fill)

    // Find or add border
    val (updatedBorders, borderId) = findOrAddBorder(borders, newStyle.border)

    // Find or add numFmt
    val (updatedNumFmts, numFmtId) = findOrAddNumFmt(numFmts, newStyle.numFmt)

    // Add new cellXf
    val existingXfs = (cellXfs \ "xf").toSeq
    val newXfId = existingXfs.size
    val newXf =
      createCellXf(fontId, fillId, borderId, numFmtId, newStyle.align, newStyle.protection)
    val newXfCount = existingXfs.size + 1
    val updatedCellXfs = Elem(
      null,
      "cellXfs",
      new UnprefixedAttribute("count", newXfCount.toString, Null),
      TopScope,
      minimizeEmpty = false,
      (existingXfs :+ newXf)*
    )

    // Rebuild styles.xml with updated components
    val newChildren = root.child.map {
      case e: Elem if e.label == "fonts" => updatedFonts
      case e: Elem if e.label == "fills" => updatedFills
      case e: Elem if e.label == "borders" => updatedBorders
      case e: Elem if e.label == "cellXfs" => updatedCellXfs
      case other => other
    }

    // Add numFmts if needed
    val finalChildren = updatedNumFmts match
      case Some(nf) =>
        val hasNumFmts = newChildren.exists {
          case e: Elem if e.label == "numFmts" => true
          case _ => false
        }
        if hasNumFmts then
          newChildren.map {
            case e: Elem if e.label == "numFmts" => nf
            case other => other
          }
        else
          // Insert numFmts before fonts (OOXML order)
          val insertIdx = newChildren.indexWhere {
            case e: Elem if e.label == "fonts" => true
            case _ => false
          }
          if insertIdx >= 0 then
            newChildren.take(insertIdx) ++ Seq(nf) ++ newChildren.drop(insertIdx)
          else newChildren :+ nf
      case None => newChildren

    val updatedRoot = Elem(
      root.prefix,
      root.label,
      root.attributes,
      root.scope,
      minimizeEmpty = false,
      finalChildren*
    )
    (XmlUtil.compact(updatedRoot), newXfId)

  private def findOrAddFont(fonts: Elem, font: Font): (Elem, Int) =
    val existingFonts = (fonts \ "font").toSeq
    val fontXml = fontToXml(font)

    // Check if font already exists (by comparing XML structure)
    val existing = existingFonts.zipWithIndex.find { case (f, _) =>
      XmlUtil.compact(f.asInstanceOf[Elem]) == XmlUtil.compact(fontXml)
    }

    existing match
      case Some((_, idx)) => (fonts, idx)
      case None =>
        val newCount = existingFonts.size + 1
        val updated = Elem(
          null,
          "fonts",
          new UnprefixedAttribute("count", newCount.toString, Null),
          TopScope,
          minimizeEmpty = false,
          (existingFonts :+ fontXml)*
        )
        (updated, existingFonts.size)

  private def findOrAddFill(fills: Elem, fill: Fill): (Elem, Int) =
    val existingFills = (fills \ "fill").toSeq
    val fillXml = fillToXml(fill)

    val existing = existingFills.zipWithIndex.find { case (f, _) =>
      XmlUtil.compact(f.asInstanceOf[Elem]) == XmlUtil.compact(fillXml)
    }

    existing match
      case Some((_, idx)) => (fills, idx)
      case None =>
        val newCount = existingFills.size + 1
        val updated = Elem(
          null,
          "fills",
          new UnprefixedAttribute("count", newCount.toString, Null),
          TopScope,
          minimizeEmpty = false,
          (existingFills :+ fillXml)*
        )
        (updated, existingFills.size)

  private def findOrAddBorder(borders: Elem, border: Border): (Elem, Int) =
    val existingBorders = (borders \ "border").toSeq
    val borderXml = borderToXml(border)

    val existing = existingBorders.zipWithIndex.find { case (b, _) =>
      XmlUtil.compact(b.asInstanceOf[Elem]) == XmlUtil.compact(borderXml)
    }

    existing match
      case Some((_, idx)) => (borders, idx)
      case None =>
        val newCount = existingBorders.size + 1
        val updated = Elem(
          null,
          "borders",
          new UnprefixedAttribute("count", newCount.toString, Null),
          TopScope,
          minimizeEmpty = false,
          (existingBorders :+ borderXml)*
        )
        (updated, existingBorders.size)

  private def findOrAddNumFmt(
    numFmts: Option[Elem],
    numFmt: NumFmt
  ): (Option[Elem], Int) =
    numFmt match
      case NumFmt.Custom(code) =>
        val existing = numFmts.map(n => (n \ "numFmt").toSeq).getOrElse(Seq.empty)

        // Check if custom format already exists
        val found = existing.find(nf => (nf \ "@formatCode").text == code)
        found match
          case Some(nf) =>
            val id = (nf \ "@numFmtId").text.toIntOption.getOrElse(164)
            (numFmts, id)
          case None =>
            val nextId = existing
              .flatMap(nf => (nf \ "@numFmtId").text.toIntOption)
              .maxOption
              .map(_ + 1)
              .getOrElse(164)

            val newNumFmt =
              XmlUtil.elem("numFmt", "numFmtId" -> nextId.toString, "formatCode" -> code)()

            val updated = numFmts match
              case Some(elem) =>
                Elem(
                  null,
                  "numFmts",
                  new UnprefixedAttribute("count", (existing.size + 1).toString, Null),
                  TopScope,
                  minimizeEmpty = false,
                  (existing :+ newNumFmt)*
                )
              case None =>
                Elem(
                  null,
                  "numFmts",
                  new UnprefixedAttribute("count", "1", Null),
                  TopScope,
                  minimizeEmpty = false,
                  newNumFmt
                )

            (Some(updated), nextId)

      case builtin =>
        // One source of truth (GH-408): the canonical NumFmt.builtInId table — the same one
        // the in-memory StyleSerializer writes — so both write paths emit identical ids.
        // builtInId is total for every non-Custom variant; the fallback is unreachable.
        (numFmts, NumFmt.builtInId(builtin).getOrElse(0))

  private def createCellXf(
    fontId: Int,
    fillId: Int,
    borderId: Int,
    numFmtId: Int,
    align: Align,
    protection: Option[com.tjclp.xl.protection.CellProtection]
  ): Elem =
    val baseAttrs = Seq(
      "fontId" -> fontId.toString,
      "fillId" -> fillId.toString,
      "borderId" -> borderId.toString,
      "numFmtId" -> numFmtId.toString
    )

    // Add applyX attributes if non-default
    val applyAttrs = scala.collection.mutable.ListBuffer[(String, String)]()
    if fontId > 0 then applyAttrs += "applyFont" -> "1"
    if fillId > 0 then applyAttrs += "applyFill" -> "1"
    if borderId > 0 then applyAttrs += "applyBorder" -> "1"
    if numFmtId > 0 then applyAttrs += "applyNumberFormat" -> "1"
    if protection.nonEmpty then applyAttrs += "applyProtection" -> "1"
    if align != Align.default then applyAttrs += "applyAlignment" -> "1"

    val allAttrs = (baseAttrs ++ applyAttrs.toSeq).foldRight(Null: MetaData) { case ((k, v), acc) =>
      new UnprefixedAttribute(k, v, acc)
    }

    val children =
      Option.when(align != Align.default)(alignmentToXml(align)).toList ++ protection.toList.map {
        p =>
          <protection hidden={if p.hidden then "1" else "0"} locked={
            if p.locked then "1" else "0"
          }/>
      }
    Elem(null, "xf", allAttrs, TopScope, minimizeEmpty = children.isEmpty, children*)

  /**
   * A colour child (`<color>`, `<fgColor>`, `<bgColor>`) spelled as the DOM/SAX serializers spell
   * it: `rgb` as 8 upper-case hex digits; a theme colour by its OOXML theme INDEX
   * (`ColorHelpers.themeSlotToIndex` — ECMA-376 §18.8.3 orders lt1, dk1, lt2, dk2, so Dark1 is
   * `theme="1"`, NOT `slot.ordinal`, which wrote Dark1/Light1 and Dark2/Light2 swapped on the
   * streaming path only), with the tint in Excel's form and omitted when zero (GH-448).
   */
  private def colorElem(label: String, color: Color): Elem =
    val attrs: MetaData = color match
      case Color.Rgb(argb) => new UnprefixedAttribute("rgb", f"$argb%08X", Null)
      case Color.Theme(slot, tint) =>
        val tintAttr: MetaData =
          OoxmlStyles.tintToken(tint).fold(Null)(t => new UnprefixedAttribute("tint", t, Null))
        new UnprefixedAttribute("theme", ColorHelpers.themeSlotToIndex(slot).toString, tintAttr)
    Elem(null, label, attrs, TopScope, minimizeEmpty = true)

  private def fontToXml(font: Font): Elem =
    val children = scala.collection.mutable.ListBuffer[Elem]()
    if font.bold then children += <b/>
    if font.italic then children += <i/>
    font.underline match
      case Underline.None => ()
      case Underline.Single => children += <u/>
      case other => children += <u val={Underline.token(other)}/>
    children += <sz val={font.sizePt.toString}/>
    font.color.foreach(color => children += colorElem("color", color))
    children += <name val={font.name}/>
    Elem(null, "font", Null, TopScope, minimizeEmpty = false, children.toSeq*)

  private def fillToXml(fill: Fill): Elem =
    fill match
      case Fill.None => <fill><patternFill patternType="none"/></fill>
      case Fill.Solid(color) =>
        val pfElem = Elem(
          null,
          "patternFill",
          new UnprefixedAttribute("patternType", "solid", Null),
          TopScope,
          minimizeEmpty = false,
          colorElem("fgColor", color)
        )
        Elem(null, "fill", Null, TopScope, minimizeEmpty = false, pfElem)
      case Fill.Pattern(fgColor, bgColor, patternType) =>
        // GH-566: colour children only when present (absent = Excel's automatic colour), and the
        // canonical camelCase ST_PatternType token — `toString.toLowerCase` wrote schema-invalid
        // `darkhorizontal`-style tokens on the streaming path
        val pf = scala.collection.mutable.ListBuffer[Elem]()
        fgColor.foreach(color => pf += colorElem("fgColor", color))
        bgColor.foreach(color => pf += colorElem("bgColor", color))
        val pfAttrs = new UnprefixedAttribute("patternType", PatternType.token(patternType), Null)
        val pfElem =
          Elem(null, "patternFill", pfAttrs, TopScope, minimizeEmpty = pf.isEmpty, pf.toSeq*)
        <fill>{pfElem}</fill>

  private def borderToXml(border: Border): Elem =
    def sideToXml(label: String, side: BorderSide): Elem =
      if side.style == BorderStyle.None then Elem(null, label, Null, TopScope, minimizeEmpty = true)
      else
        val styleStr = side.style.toString.toLowerCase(Locale.ROOT)
        val styleAttr = new UnprefixedAttribute("style", styleStr, Null)
        val colorChild = side.color.map(colorElem("color", _))
        Elem(
          null,
          label,
          styleAttr,
          TopScope,
          minimizeEmpty = colorChild.isEmpty,
          colorChild.toList*
        )

    val sides = Seq(
      sideToXml("left", border.left),
      sideToXml("right", border.right),
      sideToXml("top", border.top),
      sideToXml("bottom", border.bottom),
      sideToXml("diagonal", BorderSide.none) // OOXML requires diagonal element
    )

    <border>{sides}</border>

  private def alignmentToXml(align: Align): Elem =
    val attrs = scala.collection.mutable.ListBuffer[(String, String)]()
    if align.horizontal != HAlign.General then
      val hAlignStr = align.horizontal match
        case HAlign.CenterContinuous => "centerContinuous"
        case other => other.toString.toLowerCase(Locale.ROOT)
      attrs += "horizontal" -> hAlignStr
    if align.vertical != VAlign.Bottom then
      val vAlignStr = align.vertical.toString.toLowerCase(Locale.ROOT)
      attrs += "vertical" -> vAlignStr
    if align.wrapText then attrs += "wrapText" -> "1"
    if align.indent > 0 then attrs += "indent" -> align.indent.toString
    if align.textRotation != 0 then attrs += "textRotation" -> align.textRotation.toString

    val attrMeta = attrs.foldRight(Null: MetaData) { case ((k, v), acc) =>
      new UnprefixedAttribute(k, v, acc)
    }
    Elem(null, "alignment", attrMeta, TopScope, minimizeEmpty = true)

  private def extractStyle(root: Elem, styleId: Int): Option[CellStyle] =
    val cellXfs = (root \ "cellXfs" \ "xf")
    cellXfs.lift(styleId).map { xf =>
      val fontId = (xf \ "@fontId").text.toIntOption.getOrElse(0)
      val fillId = (xf \ "@fillId").text.toIntOption.getOrElse(0)
      val borderId = (xf \ "@borderId").text.toIntOption.getOrElse(0)
      val numFmtId = (xf \ "@numFmtId").text.toIntOption.getOrElse(0)

      val font = extractFont(root, fontId)
      val fill = extractFill(root, fillId)
      val border = extractBorder(root, borderId)
      val numFmt = extractNumFmt(root, numFmtId)
      val align = extractAlignment(xf)

      CellStyle(
        font,
        fill,
        border,
        numFmt,
        align = align,
        protection = com.tjclp.xl.ooxml.ProtectionXml.cell(xf, root \ "cellStyleXfs" \ "xf")
      )
    }

  private def extractFont(root: Elem, fontId: Int): Font =
    val fonts = (root \ "fonts" \ "font")
    fonts
      .lift(fontId)
      .map { f =>
        val bold = (f \ "b").nonEmpty
        val italic = (f \ "i").nonEmpty
        // u@val per ST_UnderlineValues (GH-423): bare <u/> means single; unknown tokens
        // read lenient as Single (mirrors the DOM StyleParser)
        val underline = (f \ "u").headOption match
          case Some(u) =>
            u.attribute("val")
              .map(attr => Underline.fromToken(attr.text).getOrElse(Underline.Single))
              .getOrElse(Underline.Single)
          case None => Underline.None
        // Font requires sizePt > 0; treat non-positive (or NaN) sizes from malformed files
        // as absent so the streaming path stays total
        val size = (f \ "sz" \ "@val").text.toDoubleOption.filter(_ > 0).getOrElse(11.0)
        val name = (f \ "name" \ "@val").text match
          case "" => "Calibri"
          case n => n
        val color = extractColor(f \ "color")
        Font(name, size, bold, italic, underline, color)
      }
      .getOrElse(Font.default)

  private def extractFill(root: Elem, fillId: Int): Fill =
    val fills = (root \ "fills" \ "fill")
    fills
      .lift(fillId)
      .flatMap { f =>
        val pf = (f \ "patternFill")
        if pf.isEmpty then None
        else
          // GH-566: every ST_PatternType token in any casing (the DOM StyleParser's leniency); a
          // texture keeps whichever colours are present — an absent one is Excel's automatic
          // colour, not a reason to read the fill back as solid or none
          PatternType.fromToken((pf \ "@patternType").text) match
            case None | Some(PatternType.None) => Some(Fill.None)
            case Some(PatternType.Solid) =>
              extractColor(pf \ "fgColor") match
                case Some(fg) => Some(Fill.Solid(fg))
                case None => Some(Fill.None)
            case Some(texture) =>
              Some(
                Fill.Pattern(extractColor(pf \ "fgColor"), extractColor(pf \ "bgColor"), texture)
              )
      }
      .getOrElse(Fill.None)

  private def extractBorder(root: Elem, borderId: Int): Border =
    val borders = (root \ "borders" \ "border")
    borders
      .lift(borderId)
      .map { b =>
        def extractSide(name: String): BorderSide =
          val side = (b \ name)
          if side.isEmpty then BorderSide.none
          else
            val style = (side \ "@style").text match
              case "thin" => BorderStyle.Thin
              case "medium" => BorderStyle.Medium
              case "thick" => BorderStyle.Thick
              case "dashed" => BorderStyle.Dashed
              case "dotted" => BorderStyle.Dotted
              case "double" => BorderStyle.Double
              case _ => BorderStyle.None
            val color = extractColor(side \ "color")
            BorderSide(style, color)
        Border(
          left = extractSide("left"),
          right = extractSide("right"),
          top = extractSide("top"),
          bottom = extractSide("bottom")
        )
      }
      .getOrElse(Border.none)

  private def extractNumFmt(root: Elem, numFmtId: Int): NumFmt =
    // DOM StyleParser parity (GH-408): declared <numFmt> entries win with their code kept
    // VERBATIM as Custom (GH-404), then the canonical builtin table, then General.
    val declared = (root \ "numFmts" \ "numFmt")
      .find(nf => (nf \ "@numFmtId").text.toIntOption.contains(numFmtId))
      .map(nf => NumFmt.Custom((nf \ "@formatCode").text))
    declared.orElse(NumFmt.fromId(numFmtId)).getOrElse(NumFmt.General)

  private def extractAlignment(xf: Node): Align =
    val alignment = (xf \ "alignment")
    if alignment.isEmpty then Align.default
    else
      val h = (alignment \ "@horizontal").text match
        case "left" => HAlign.Left
        case "center" => HAlign.Center
        case "right" => HAlign.Right
        case "justify" => HAlign.Justify
        case "fill" => HAlign.Fill
        case _ => HAlign.General
      val v = (alignment \ "@vertical").text match
        case "top" => VAlign.Top
        case "center" => VAlign.Middle
        case "bottom" => VAlign.Bottom
        case "justify" => VAlign.Justify
        case "distributed" => VAlign.Distributed
        case _ => VAlign.Bottom
      val wrap = (alignment \ "@wrapText").text == "1"
      // OOXML indent is an unsigned int; ignore negative values from malformed files so the
      // streaming path stays total (Align requires indent >= 0), matching the DOM StyleParser
      val indent = (alignment \ "@indent").text.toIntOption.filter(_ >= 0).getOrElse(0)
      // ST_TextRotation admits 0-180 plus 255; drop anything else, matching the DOM StyleParser
      val rotation = (alignment \ "@textRotation").text.toIntOption
        .filter(v => (v >= 0 && v <= 180) || v == Align.VerticalTextRotation)
        .getOrElse(0)
      Align(h, v, wrap, indent, rotation)

  private def extractColor(nodes: NodeSeq): Option[Color] =
    nodes.headOption.flatMap { c =>
      val rgb = (c \ "@rgb").text
      val theme = (c \ "@theme").text
      val tint = (c \ "@tint").text.toDoubleOption.getOrElse(0.0)

      if rgb.nonEmpty then
        // Parse ARGB hex string
        try
          val argb = java.lang.Long.parseLong(rgb, 16).toInt
          Some(Color.Rgb(argb))
        catch case _: Exception => None
      else if theme.nonEmpty then
        // the OOXML theme index → slot (the inverse of colorElem's mapping; the DOM parser's own)
        theme.toIntOption
          .flatMap(ColorHelpers.themeSlotFromIndex)
          .map(slot => Color.Theme(slot, tint))
      else None
    }
