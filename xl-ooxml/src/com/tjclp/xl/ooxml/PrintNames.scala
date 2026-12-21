package com.tjclp.xl.ooxml

import com.tjclp.xl.addressing.{CellRange, Column, Row, SheetName}
import com.tjclp.xl.api.Sheet
import com.tjclp.xl.ops.ColSpan
import com.tjclp.xl.sheets.{PageSetup, RepeatColumns}
import com.tjclp.xl.workbooks.DefinedName

/**
 * Print area / print titles defined-name mapping (GH-259).
 *
 * Excel stores a sheet's print area and repeated rows and columns as sheet-scoped workbook defined
 * names (`_xlnm.Print_Area` / `_xlnm.Print_Titles` with `localSheetId`). The typed home for both is
 * `PageSetup` (printArea, repeatRows, repeatColumns). This object converts between that model and
 * the defined-name formulas.
 *
 * Only modelable formula shapes are lifted into the model on read: a single absolute range for
 * Print_Area (`Sheet1!$A$1:$D$20`) and absolute title spans (`Sheet1!$A:$B,Sheet1!$1:$3`).
 * Multi-range areas, unsupported titles, and any name carrying an attribute beyond name, formula
 * and scope (hidden, a comment, a description, …, GH-696) stay in `WorkbookMetadata.definedNames`
 * verbatim, so nothing is lost on rewrite.
 *
 * The write side — the PageSetup → defined-name derivation — lives in xl-core as
 * `Workbook.effectiveDefinedNames` (GH-674), so every consumer of the table (the writer here, the
 * evaluator's `WorkbookSummary`, `xl describe --full`) reports the print names a read lifted.
 */
private[xl] object PrintNames:

  /** Defined name Excel uses for a sheet's print area (the core constant, GH-462). */
  val PrintArea: String = DefinedName.PrintArea

  /** Defined name Excel uses for a sheet's repeated print titles (rows and/or columns). */
  val PrintTitles: String = DefinedName.PrintTitles

  private val BareSheetRe = """[\p{L}_][\p{L}\p{Nd}_.]*""".r
  private val AbsRangeRe = """^\$([A-Za-z]{1,3})\$([0-9]+):\$([A-Za-z]{1,3})\$([0-9]+)$""".r
  private val AbsCellRe = """^\$([A-Za-z]{1,3})\$([0-9]+)$""".r
  private val ColumnSpanRe = """^\$([A-Za-z]{1,3}):\$([A-Za-z]{1,3})$""".r
  private val RowSpanRe = """^\$([0-9]+):\$([0-9]+)$""".r

  /**
   * Quote a sheet name for use in a defined-name formula, matching Excel's convention. Delegates to
   * the shared predicate (GH-263): simple names stay bare; names with special characters, leading
   * digits, or that would parse as cell references (Q1, A1, R1C1) are wrapped in single quotes with
   * embedded quotes doubled.
   */
  def quoteSheetName(name: String): String = SheetName.quoteForFormula(name)

  /** Format a Print_Area formula, e.g. `Sheet1!$A$1:$D$20` or `'Q1 Report'!$A$1:$D$20`. */
  def printAreaFormula(sheet: SheetName, area: CellRange): String =
    DefinedName.printAreaFormula(sheet, area)

  /** Format a row-span Print_Titles formula, e.g. `Sheet1!$1:$3`. */
  def printTitlesFormula(sheet: SheetName, rows: (Int, Int)): String =
    DefinedName.printTitlesFormula(sheet, rows)

  /**
   * Split a `Sheet!rest` or `'Quoted Sheet'!rest` formula prefix, unescaping `''` to `'`. Returns
   * None when the formula has no (single) sheet qualifier.
   */
  private def splitSheetPrefix(formula: String): Option[(String, String)] =
    if formula.startsWith("'") then
      @annotation.tailrec
      def findClose(i: Int): Option[Int] =
        if i >= formula.length then None
        else if formula.charAt(i) == '\'' then
          if i + 1 < formula.length && formula.charAt(i + 1) == '\'' then findClose(i + 2)
          else Some(i)
        else findClose(i + 1)
      findClose(1).flatMap { close =>
        val name = formula.substring(1, close).replace("''", "'")
        val rest = formula.substring(close + 1)
        if rest.startsWith("!") then Some((name, rest.drop(1))) else None
      }
    else
      val bang = formula.indexOf('!')
      if bang <= 0 then None
      else Some((formula.substring(0, bang), formula.substring(bang + 1)))

  /**
   * Parse a Print_Area formula into a CellRange when it is a single absolute range (or cell) scoped
   * to the given sheet. Multi-range areas (comma-separated) are not modeled.
   */
  def parsePrintArea(formula: String, sheet: SheetName): Option[CellRange] =
    splitSheetPrefix(formula.trim).filter((name, _) => name == sheet.value).flatMap { (_, rest) =>
      rest match
        case AbsRangeRe(c1, r1, c2, r2) => CellRange.parse(s"$c1$r1:$c2$r2").toOption
        case AbsCellRe(c, r) => CellRange.parse(s"$c$r:$c$r").toOption
        case _ => None
    }

  final case class Titles(
    rows: Option[(Int, Int)] = None,
    columns: Option[RepeatColumns] = None
  )

  /**
   * A title is one fully qualified absolute row and/or column span in either order. Consume the
   * sheet qualifier before looking for a comma: quoted sheet names may themselves contain commas.
   * Never lift a prefix of a name we cannot reproduce.
   */
  def parsePrintTitles(
    formula: String,
    sheet: SheetName,
    uniqueFold: Boolean = true
  ): Option[Titles] =
    def add(span: String, titles: Titles): Option[Titles] = span match
      case RowSpanRe(a, b) if titles.rows.isEmpty =>
        for
          start <- a.toIntOption
          end <- b.toIntOption
          if start >= 1 && start <= end && end <= Row.MaxIndex0 + 1
        yield titles.copy(rows = Some((start, end)))
      case ColumnSpanRe(a, b) if titles.columns.isEmpty =>
        for
          start <- Column.fromLetter(a).toOption
          end <- Column.fromLetter(b).toOption
          if start.index0 <= end.index0
          span <- RepeatColumns.from(ColSpan(start, end)).toOption
        yield titles.copy(columns = Some(span))
      case _ => None

    def matchesSheet(name: String): Boolean =
      name == sheet.value || (uniqueFold && SheetName(name).exists(_.folded == sheet.folded))

    def qualified(text: String): Option[String] =
      val part = text.trim
      splitSheetPrefix(part).collect {
        // A comma in an unquoted prefix joins two references, even if a tab has that exact name.
        case (name, rest)
            if (part.startsWith("'") || BareSheetRe.matches(name)) && matchesSheet(name) =>
          rest
      }

    qualified(formula).flatMap { rest =>
      val (first, tail) = rest.span(_ != ',')
      add(first.trim, Titles()).flatMap { titles =>
        if tail.isEmpty then Some(titles)
        else qualified(tail.drop(1)).flatMap(add(_, titles))
      }
    }

  /**
   * Read side: lift modelable sheet-scoped print names into each Sheet's PageSetup and drop them
   * from the metadata list (the writer re-derives them from the model). Unmodelable names are left
   * in the metadata verbatim and the corresponding PageSetup fields stay None.
   *
   * @return
   *   (sheets with print area and titles populated, defined names minus the lifted ones)
   */
  def extract(
    sheets: Vector[Sheet],
    names: Vector[DefinedName],
    includeAreas: Boolean = true
  ): (Vector[Sheet], Vector[DefinedName]) =
    if names.isEmpty then (sheets, names)
    else
      // Case-insensitive, as Excel reads the identifier: a foreign writer's `_XLNM.PRINT_AREA` IS
      // the sheet's print area, and re-deriving it spells it canonically. Only a name with no
      // attribute past its scope lifts: the re-derived name carries none (GH-696). The whole-value
      // comparison is deliberate, so a field added to DefinedName blocks the lift unedited.
      // Scan large name tables once. Leave ambiguous duplicates entirely in metadata.
      def candidates(name: String): Map[Int, DefinedName] =
        names
          .filter(dn => dn.localSheetId.isDefined && DefinedName.sameName(dn.name, name))
          .groupBy(_.localSheetId)
          .collect {
            case (Some(idx), Vector(dn))
                if dn == DefinedName(dn.name, dn.formula, dn.localSheetId) =>
              idx -> dn
          }
      val areas = if includeAreas then candidates(PrintArea) else Map.empty[Int, DefinedName]
      val titleNames = candidates(PrintTitles)
      // SheetName.indexIn semantics for each title without rescanning every tab per qualifier.
      lazy val foldedCounts = sheets.groupMapReduce(_.name.folded)(_ => 1)(_ + _)

      val parsed = sheets.zipWithIndex.map { case (sheet, idx) =>
        val area = areas
          .get(idx)
          .flatMap(dn => parsePrintArea(dn.formula, sheet.name).map(dn -> _))
        val titles = titleNames
          .get(idx)
          .flatMap { dn =>
            val uniqueFold = foldedCounts.get(sheet.name.folded).contains(1)
            parsePrintTitles(dn.formula, sheet.name, uniqueFold).map(dn -> _)
          }
        (area, titles)
      }

      val updatedSheets = sheets.zip(parsed).map { case (sheet, (area, titles)) =>
        if area.isEmpty && titles.isEmpty then sheet
        else
          val base = sheet.pageSetup.getOrElse(PageSetup())
          sheet.copy(pageSetup =
            Some(
              base.copy(
                printArea = area.map(_._2).orElse(base.printArea),
                repeatRows = titles.flatMap(_._2.rows),
                repeatColumns = titles.flatMap(_._2.columns)
              )
            )
          )
      }
      val lifted = parsed.flatMap((a, t) => a.map(_._1).toList ++ t.map(_._1).toList).toSet
      (updatedSheets, names.filterNot(lifted.contains))
