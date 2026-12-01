package com.tjclp.xl.ooxml.worksheet

import scala.xml.Elem

import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.cells.{CellValue, FormulaKind}
import com.tjclp.xl.ooxml.XmlUtil.{
  decodeXstring,
  getAttr,
  getAttrOpt,
  getChild,
  getChildren,
  getTextPreservingWhitespace,
  parseTextRuns
}
import com.tjclp.xl.ooxml.{
  FormulaKindCodec,
  FormulaStorage,
  SharedFormula,
  SharedStringIndex,
  SharedStrings,
  XmlReadable
}

/** Reader for parsing OoxmlWorksheet from XML */
object WorksheetReader extends XmlReadable[OoxmlWorksheet]:

  /** Parse worksheet from XML (XmlReadable trait compatibility) */
  def fromXml(elem: Elem): Either[String, OoxmlWorksheet] =
    fromXmlWithSST(elem, None)

  /** Parse worksheet from XML with optional SharedStrings table */
  def fromXmlWithSST(elem: Elem, sst: Option[SharedStrings]): Either[String, OoxmlWorksheet] =
    for
      // Parse sheetData (required)
      sheetDataElem <- getChild(elem, "sheetData")
      rowElems = getChildren(sheetDataElem, "row")
      // GH-370: collect shared masters before parsing any cells. Although Excel normally emits
      // the master first, OOXML does not require physical row/cell order to match coordinates.
      // A two-pass DOM read therefore also handles a dependent that precedes its master in XML.
      sharedFormulaMasters = parseSharedFormulaMasters(
        rowElems.flatMap(row => getChildren(row, "c"))
      )
      rows <- parseRows(rowElems, sst, sharedFormulaMasters)

      // Parse mergeCells (optional)
      mergedRanges <- parseMergeCells(elem)

      // Extract ALL preserved metadata elements (all optional)
      sheetPr = (elem \ "sheetPr").headOption.collect { case e: Elem => rebindUsedNamespaces(e) }
      dimension = (elem \ "dimension").headOption.collect { case e: Elem =>
        rebindUsedNamespaces(e)
      }
      sheetViews = (elem \ "sheetViews").headOption.collect { case e: Elem =>
        rebindUsedNamespaces(e)
      }
      sheetFormatPr = (elem \ "sheetFormatPr").headOption.collect { case e: Elem =>
        rebindUsedNamespaces(e)
      }
      cols = (elem \ "cols").headOption.collect { case e: Elem => rebindUsedNamespaces(e) }

      conditionalFormatting = elem.child.collect {
        case e: Elem if e.label == "conditionalFormatting" => rebindUsedNamespaces(e)
      }
      // GH-375: the single <dataValidations> container gets a dedicated field (was preservedKnown)
      dataValidations = (elem \ "dataValidations").headOption.collect { case e: Elem =>
        rebindUsedNamespaces(e)
      }
      printOptions = (elem \ "printOptions").headOption.collect { case e: Elem =>
        rebindUsedNamespaces(e)
      }
      rowBreaks = (elem \ "rowBreaks").headOption.collect { case e: Elem =>
        rebindUsedNamespaces(e)
      }
      colBreaks = (elem \ "colBreaks").headOption.collect { case e: Elem =>
        rebindUsedNamespaces(e)
      }
      customPropertiesWs = (elem \ "customProperties").headOption.collect { case e: Elem =>
        rebindUsedNamespaces(e)
      }

      pageMargins = (elem \ "pageMargins").headOption.collect { case e: Elem =>
        rebindUsedNamespaces(e)
      }
      pageSetup = (elem \ "pageSetup").headOption.collect { case e: Elem =>
        rebindUsedNamespaces(e)
      }
      headerFooter = (elem \ "headerFooter").headOption.collect { case e: Elem =>
        rebindUsedNamespaces(e)
      }

      drawing = (elem \ "drawing").headOption.collect { case e: Elem => rebindUsedNamespaces(e) }
      legacyDrawing = (elem \ "legacyDrawing").headOption.collect { case e: Elem =>
        rebindUsedNamespaces(e)
      }
      picture = (elem \ "picture").headOption.collect { case e: Elem => rebindUsedNamespaces(e) }
      oleObjects = (elem \ "oleObjects").headOption.collect { case e: Elem =>
        rebindUsedNamespaces(e)
      }
      controls = (elem \ "controls").headOption.collect { case e: Elem => rebindUsedNamespaces(e) }

      tableParts = (elem \ "tableParts").headOption.collect { case e: Elem =>
        rebindUsedNamespaces(e)
      }

      extLst = (elem \ "extLst").headOption.collect { case e: Elem => rebindUsedNamespaces(e) }

      // Inline labels we recognize (single source of truth in WorksheetHelpers so the
      // preservation invariant can be guarded by a test — see worksheetKnownElements).
      otherElements = elem.child.collect {
        case e: Elem if !worksheetKnownElements.contains(e.label) => e
      }
      // GH-232: capture inline known elements that have NO dedicated field (dataValidations,
      // sheetProtection, autoFilter, hyperlinks, ...) so they survive a sheet modification.
      preservedKnownMap = elem.child.collect {
        case e: Elem if preservedKnownLabels.contains(e.label) => e.label -> rebindUsedNamespaces(e)
      }.toMap
    yield OoxmlWorksheet(
      rows,
      mergedRanges,
      sheetPr,
      dimension,
      sheetViews,
      sheetFormatPr,
      cols,
      conditionalFormatting,
      dataValidations,
      printOptions,
      rowBreaks,
      colBreaks,
      customPropertiesWs,
      pageMargins,
      pageSetup,
      headerFooter,
      drawing,
      legacyDrawing,
      picture,
      oleObjects,
      controls,
      tableParts,
      extLst,
      otherElements.toSeq,
      rootAttributes = elem.attributes,
      rootScope = Option(elem.scope).getOrElse(defaultWorksheetScope),
      preservedKnown = preservedKnownMap
    )

  private def parseMergeCells(worksheetElem: Elem): Either[String, Set[CellRange]] =
    // mergeCells is optional
    (worksheetElem \ "mergeCells").headOption match
      case None => Right(Set.empty)
      case Some(mergeCellsElem: Elem) =>
        val mergeCellElems = getChildren(mergeCellsElem, "mergeCell")
        val parsed = mergeCellElems.map { elem =>
          for
            refStr <- getAttr(elem, "ref")
            range <- CellRange.parse(refStr)
          yield range
        }
        val errors = parsed.collect { case Left(err) => err }
        if errors.nonEmpty then Left(s"MergeCell parse errors: ${errors.mkString(", ")}")
        else Right(parsed.collect { case Right(range) => range }.toSet)
      case _ => Right(Set.empty) // Non-Elem node, ignore

  private def parseRows(
    elems: Seq[Elem],
    sst: Option[SharedStrings],
    sharedFormulaMasters: Map[SharedFormula.Index, SharedFormula.Master]
  ): Either[String, Seq[OoxmlRow]] =
    val parsed = elems.map { e =>
      for
        rStr <- getAttr(e, "r")
        rowIdx <- rStr.toIntOption.toRight(s"Invalid row index: $rStr")

        // Optimization: Extract all attributes once into Map for O(1) lookups (was O(n) per attr = O(11n) total)
        // This avoids 11 DOM traversals per row (1-2% speedup for 10k rows)
        attrs = e.attributes.asAttrMap

        // Extract ALL row attributes for byte-perfect preservation
        spans = attrs.get("spans")
        style = attrs.get("s").flatMap(_.toIntOption)
        height = attrs.get("ht").flatMap(_.toDoubleOption)
        customHeight = attrs.get("customHeight").contains("1")
        customFormat = attrs.get("customFormat").contains("1")
        hidden = attrs.get("hidden").contains("1")
        outlineLevel = attrs.get("outlineLevel").flatMap(_.toIntOption)
        collapsed = attrs.get("collapsed").contains("1")
        thickBot = attrs.get("thickBot").contains("1")
        thickTop = attrs.get("thickTop").contains("1")
        dyDescent = attrs.get("x14ac:dyDescent").flatMap(_.toDoubleOption)

        cellElems = getChildren(e, "c")
        cells <- parseCells(cellElems, sst, sharedFormulaMasters)
      yield OoxmlRow(
        rowIdx,
        cells,
        spans,
        style,
        height,
        customHeight,
        customFormat,
        hidden,
        outlineLevel,
        collapsed,
        thickBot,
        thickTop,
        dyDescent
      )
    }

    val errors = parsed.collect { case Left(err) => err }
    if errors.nonEmpty then Left(s"Row parse errors: ${errors.mkString(", ")}")
    else Right(parsed.collect { case Right(row) => row })

  private def parseCells(
    elems: Seq[Elem],
    sst: Option[SharedStrings],
    sharedFormulaMasters: Map[SharedFormula.Index, SharedFormula.Master]
  ): Either[String, Seq[OoxmlCell]] =
    val parsed = elems.map { e =>
      for
        refStr <- getAttr(e, "r")
        ref <- ARef.parse(refStr)
        cellType = getAttrOpt(e, "t").getOrElse("")
        styleIdx = getAttrOpt(e, "s").flatMap(_.toIntOption)
        // GH-714: kept raw; the reader resolves it through the metadata part
        cellMetadata = getAttrOpt(e, "cm").flatMap(_.trim.toIntOption)
        value <- parseCellValue(e, ref, cellType, sst, sharedFormulaMasters)
      yield OoxmlCell(ref, value, styleIdx, cellType, cellMetadata)
    }

    val errors = parsed.collect { case Left(err) => err }
    if errors.nonEmpty then Left(s"Cell parse errors: ${errors.mkString(", ")}")
    else Right(parsed.collect { case Right(cell) => cell })

  private def parseCellValue(
    elem: Elem,
    ref: ARef,
    cellType: String,
    sst: Option[SharedStrings],
    sharedFormulaMasters: Map[SharedFormula.Index, SharedFormula.Master]
  ): Either[String, CellValue] =
    // Check for formula element first (before cellType dispatch). A shared dependent has an empty
    // <f t="shared" si="N"/>; resolve it from the master's expression instead of treating its
    // cached <v> as a literal (GH-370).
    (elem \ "f").headOption.collect { case formula: Elem => formula } match
      case Some(formulaElem) if getAttrOpt(formulaElem, "t").contains("shared") =>
        val ownExpression = formulaElem.text.trim
        val sharedIndex = getAttrOpt(formulaElem, "si").flatMap(SharedFormula.parseIndex)
        val masterRange = getAttrOpt(formulaElem, "ref")
          .flatMap(CellRange.parse(_).toOption)
          .filter(_.contains(ref))
        val isMaster = ownExpression.nonEmpty && sharedIndex.isDefined && masterRange.isDefined
        val expression =
          if isMaster then ownExpression
          else
            sharedIndex
              .flatMap(sharedFormulaMasters.get)
              .filter(_.range.exists(_.contains(ref)))
              .map(master => SharedFormula.translate(master, ref))
              // A malformed shared formula with no usable group index remains readable using its
              // own text. When si is valid, however, non-master text is stale/junk by definition
              // and must never override the real master.
              .orElse(Option.when(sharedIndex.isEmpty && ownExpression.nonEmpty)(ownExpression))
              // A malformed/orphan shared dependent must remain visibly formula-shaped. Falling
              // back to its cached literal would recreate the silent data loss GH-370 fixes.
              .getOrElse("#REF!")
        // GH-556: the model keeps the bare (formula-bar) spelling of post-2007 functions
        Right(
          CellValue.Formula(
            FormulaStorage.fromStored(expression),
            parseFormulaCache(elem, cellType)
          )
        )

      case Some(formulaElem) =>
        // GH-430: non-shared records. `t="array"`/`t="dataTable"` attrs are modeled per cell —
        // exactly the cells whose XML carried a record keep one (no group inference). A record
        // whose load-bearing `ref` is missing/corrupt degrades VISIBLY (array keeps its text as a
        // plain formula; dataTable falls back to its cached constant) — never invent a range.
        // GH-556: the model keeps the bare (formula-bar) spelling of post-2007 functions
        val text = FormulaStorage.fromStored(formulaElem.text.trim)
        FormulaKindCodec.fromAttrs(
          getAttrOpt(formulaElem, "t"),
          name => getAttrOpt(formulaElem, name)
        ) match
          case Some(dt: FormulaKind.DataTable) =>
            // The record IS the formula: the XML carries no text; display text is derived.
            Right(
              CellValue.Formula(
                FormulaKind.displayExpression(dt),
                parseFormulaCache(elem, cellType),
                dt
              )
            )
          case Some(arr: FormulaKind.ArrayFormula) if text.nonEmpty =>
            Right(CellValue.Formula(text, parseFormulaCache(elem, cellType), arr))
          case Some(plain: FormulaKind.Normal) if text.nonEmpty =>
            // GH-435: a plain formula's own ca/aca flags.
            Right(CellValue.Formula(text, parseFormulaCache(elem, cellType), plain))
          case _ if text.nonEmpty =>
            Right(CellValue.Formula(text, parseFormulaCache(elem, cellType)))
          case _ =>
            // No material formula - dispatch on cellType as before.
            parseCellValueWithoutFormula(elem, cellType, sst)

      case _ =>
        // No formula element - dispatch on cellType as before.
        parseCellValueWithoutFormula(elem, cellType, sst)

  /** Collect every well-formed non-empty shared master; first duplicate wins. */
  private def parseSharedFormulaMasters(
    cells: Seq[Elem]
  ): Map[SharedFormula.Index, SharedFormula.Master] =
    cells.foldLeft(Map.empty[SharedFormula.Index, SharedFormula.Master]) { (masters, cell) =>
      (cell \ "f").headOption.collect { case formula: Elem => formula } match
        case Some(formula)
            if getAttrOpt(formula, "t").contains("shared") && formula.text.trim.nonEmpty =>
          (for
            refText <- getAttrOpt(cell, "r")
            ref <- ARef.parse(refText).toOption
            sharedIndex <- getAttrOpt(formula, "si").flatMap(SharedFormula.parseIndex)
            range <- getAttrOpt(formula, "ref")
              .flatMap(CellRange.parse(_).toOption)
              .filter(_.contains(ref))
          yield (sharedIndex, SharedFormula.Master(ref, formula.text.trim, Some(range)))) match
            case Some((sharedIndex, master)) if !masters.contains(sharedIndex) =>
              masters.updated(sharedIndex, master)
            case _ => masters
        case _ => masters
    }

  /** Parse the cached result of a formula according to the cell's `t` attribute. */
  private def parseFormulaCache(elem: Elem, cellType: String): Option[CellValue] =
    (elem \ "v").headOption.map(_.text).flatMap { valueText =>
      cellType match
        case "n" | "" =>
          try Some(CellValue.Number(BigDecimal(valueText)))
          catch case _: NumberFormatException => None
        case "b" =>
          valueText match
            case "1" | "true" => Some(CellValue.Bool(true))
            case "0" | "false" => Some(CellValue.Bool(false))
            case _ => None
        case "e" =>
          import com.tjclp.xl.cells.CellError
          CellError.parse(valueText).toOption.map(CellValue.Error.apply)
        case "str" | "inlineStr" => Some(CellValue.Text(decodeXstring(valueText)))
        case _ => None
    }

  /** Parse cell value when no formula element is present */
  private def parseCellValueWithoutFormula(
    elem: Elem,
    cellType: String,
    sst: Option[SharedStrings]
  ): Either[String, CellValue] =
    cellType match
      case "inlineStr" | "str" =>
        // Both "inlineStr" and "str" cell types use <is> for inline strings
        // Check for rich text (<is><r>) vs simple text (<is><t>)
        (elem \ "is").headOption match
          case None =>
            // Fallback: "str" type may have text in <v> element (preserving whitespace).
            // GH-460: a childless <c t="inlineStr"/> is openpyxl's serialization of value="" —
            // off-spec (an inlineStr's value lives in <is>), but Excel, openpyxl and xl's
            // streaming readers all treat it as a blank cell, so the in-memory path does too (the
            // style index survives on the cell; `xl lint` reports the shape as `empty-inline-str`).
            (elem \ "v").headOption
              .collect { case e: Elem => e }
              .map(e => decodeXstring(getTextPreservingWhitespace(e))) match
              case Some(text) => Right(CellValue.Text(text))
              case None => Right(CellValue.Empty)
          case Some(isElem: Elem) =>
            val rElems = getChildren(isElem, "r")

            val base: Either[String, CellValue] =
              if rElems.nonEmpty then
                // Rich text: parse runs with formatting
                parseTextRuns(rElems).map(CellValue.RichText.apply)
              else
                // Simple text: extract from <t> (preserving whitespace, decoding _xHHHH_ — GH-288).
                // GH-460: an <is/> with neither <t> nor <r> is an inline string that is present but
                // empty — the empty string, exactly like <is><t></t></is> and like the streaming
                // reader reads it; only the childless cell above is blank.
                (isElem \ "t").headOption
                  .collect { case e: Elem => e }
                  .map(e => decodeXstring(getTextPreservingWhitespace(e))) match
                  case Some(text) => Right(CellValue.Text(text))
                  case None => Right(CellValue.Text(""))
            base.flatMap(com.tjclp.xl.ooxml.PhoneticXml.attach(isElem, _))
          case _ => Left(s"$cellType <is> is not an Elem")

      case "s" =>
        // SST index - resolve using SharedStrings table (SharedStringIndex: the rule the writer's
        // reference scan uses too)
        (elem \ "v").headOption.map(_.text) match
          case Some(idxStr) =>
            SharedStringIndex.parse(idxStr) match
              case Some(idx) =>
                (for {
                  sharedStrings <- sst
                  entry <- sharedStrings.apply(idx)
                } yield sharedStrings.toCellValue(entry)) match
                  case Some(cellValue) => Right(cellValue)
                  case None =>
                    // SST index out of bounds -> CellError.Ref (not parse failure)
                    Right(CellValue.Error(com.tjclp.xl.cells.CellError.Ref))
              case None =>
                // Invalid SST index format -> CellError.Value
                Right(CellValue.Error(com.tjclp.xl.cells.CellError.Value))
          case None => Left("SST cell missing <v>")

      case "n" | "" =>
        // Number
        (elem \ "v").headOption.map(_.text) match
          case Some(numStr) =>
            try Right(CellValue.Number(BigDecimal(numStr)))
            catch case _: NumberFormatException => Left(s"Invalid number: $numStr")
          case None => Right(CellValue.Empty) // Empty numeric cell

      case "b" =>
        // Boolean
        (elem \ "v").headOption.map(_.text) match
          case Some("1") | Some("true") => Right(CellValue.Bool(true))
          case Some("0") | Some("false") => Right(CellValue.Bool(false))
          case other => Left(s"Invalid boolean value: $other")

      case "e" =>
        // Error
        (elem \ "v").headOption.map(_.text) match
          case Some(errStr) =>
            import com.tjclp.xl.cells.CellError
            CellError.parse(errStr).map(CellValue.Error.apply)
          case None => Left("Error cell missing <v>")

      case other =>
        Left(s"Unsupported cell type: $other")
