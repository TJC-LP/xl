package com.tjclp.xl.ooxml.xlsb

import java.util.Locale

import cats.syntax.all.*

import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.cells.{CellValue, FormulaKind}
import com.tjclp.xl.ooxml.FormulaStorage
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.sheets.CellStore
import com.tjclp.xl.workbooks.{CalcMode, CalcPr, DefinedName, Workbook}

/** The XTI and defined-name indices used by workbook and sheet formula records. */
private[xl] final class XlsbCalculation(
  wb: Workbook,
  streamHasFormulas: Boolean = false,
  streamedSymbols: Vector[String] = Vector.empty,
  externalBooks: Vector[(String, Vector[String])] = Vector.empty,
  externalDefinitions: Map[Int, XlsbExternalNames.Symbols] = Map.empty
):
  private val sheets = wb.sheets.zipWithIndex.map((s, i) => i -> s.name.value).toMap
  private val extXtis = externalBooks.zipWithIndex.flatMap { case ((_, tabs), book) =>
    tabs.zipWithIndex.map((name, tab) => (book + 1, tab, s"[${book + 1}]$name"))
  }
  private val qualified = sheets ++ extXtis.zipWithIndex.map { (x, i) =>
    (wb.sheets.size + i) -> x._3
  }
  // A workbook-scoped table can use an existing external sheet XTI. For a link with no
  // tab-name cache allocate its own -2/-2 XTI without renumbering any preexisting sheet XTI.
  private val booksWithoutTabs = externalBooks.zipWithIndex.collect {
    case ((_, tabs), i)
        if tabs.isEmpty || externalDefinitions.get(i + 1).exists(_.names.nonEmpty) =>
      i + 1
  }
  private val tableBookXtis =
    booksWithoutTabs.zipWithIndex.map((book, i) => (qualified.size + i) -> book).toMap
  private val externalXtiBooks =
    extXtis.zipWithIndex.map((e, i) => (wb.sheets.size + i) -> e._1).toMap ++ tableBookXtis
  private val tableSymbols =
    if !wb.sheets.exists(_.tables.nonEmpty) then Map.empty[Int, XlsbFormula.Table]
    else
      val (ordered, _, _) = com.tjclp.xl.ooxml.XlsxWriter.buildTablesData(wb, Map.empty)
      ordered.iterator.flatMap { (i, entries) =>
        entries.iterator.map { (t, id) =>
          id.toInt -> XlsbFormula.Table(
            wb.sheets(i).name.value,
            t.name,
            t.displayName,
            t.range,
            t.columns.map(_.name)
          )
        }
      }.toMap
  private val names = wb.effectiveDefinedNames.zipWithIndex.map((n, i) => (i + 1) -> n)
  private val hasFormulas =
    streamHasFormulas || wb.sheets.exists(s =>
      s.cells.hasTag(CellStore.FormulaTags) || s.sparklineGroups.nonEmpty
    )

  private val reserved = scala.collection.mutable.LinkedHashMap.empty[String, String]
  private val declared = names
    .groupMap(_._2.localSheetId)(_._2.name.toUpperCase(Locale.ROOT))
    .view
    .mapValues(_.toSet)
    .toMap

  private def register(symbol: String, scope: Option[Int]): Unit =
    val key = symbol.toUpperCase(Locale.ROOT)
    if !declared.get(None).exists(_(key)) && !declared.get(scope).exists(_(key)) then
      reserved.getOrElseUpdate(key, symbol)

  /** Returns true when a caller encoding rows lazily must refresh its context. */
  def discover(expression: String, scope: Option[Int] = None): Boolean =
    val before = reserved.size
    XlsbCalculation.symbols(expression).foreach(n => register(n, scope))
    reserved.size != before

  streamedSymbols.foreach(n => register(n, None))
  names.foreach((_, n) => discover(n.formula, n.localSheetId))
  wb.sheets.zipWithIndex.foreach { (sheet, index) =>
    def scan(text: String): Boolean = discover(text, Some(index))
    if sheet.cells.hasTag(CellStore.FormulaTags) then
      sheet.cells.iterator.foreach(_.value match
        case f: CellValue.Formula => scan(f.expression); ()
        case _ => ())
    XlsbCalculation.visitFeatureFormulas(sheet)(text => { scan(text); () })

  }
  def symbolCount: Int = reserved.size

  def generatedNames: Vector[String] = reserved.valuesIterator.toVector
  private def localSymbols = generatedNames.filterNot(XlsbCalculation.isAddin)
  private def addinSymbols = generatedNames.filter(XlsbCalculation.isAddin)

  private val selfGlobalIndex = qualified.size + tableBookXtis.size
  private val qualifiedNames = names.flatMap { (id, n) =>
    val spelling = n.localSheetId match
      case None => Some("[0]!" + n.name)
      case Some(tab) =>
        sheets
          .get(tab)
          .map(owner => com.tjclp.xl.addressing.SheetName.quoteForFormula(owner) + "!" + n.name)
    spelling.map(id -> _)
  }.toMap
  private val addinIndex = selfGlobalIndex + (if qualifiedNames.isEmpty then 0 else 1)

  def context(scope: Option[Int]): XlsbFormula.Context =
    // A sheet-scoped name shadows the workbook name at the same spelling.
    val visible = names.filter(_._2.localSheetId.isEmpty) ++ scope.toList.flatMap(i =>
      names.filter(_._2.localSheetId.contains(i))
    )
    val resolved =
      visible.iterator.map((i, n) => n.name.toLowerCase(Locale.ROOT) -> (i, n.name)).toMap
    val shadowed = names.collect {
      case (id, n)
          if n.localSheetId.isEmpty && resolved
            .get(n.name.toLowerCase(Locale.ROOT))
            .exists(_._1 != id) =>
        id -> ("[0]!" + n.name)
    }
    val extras = localSymbols.zipWithIndex.map((s, i) => (names.size + i + 1) -> s)
    XlsbFormula.Context(
      qualified,
      resolved.valuesIterator.toMap ++ shadowed ++ extras.filterNot((_, n) =>
        resolved.contains(n.toLowerCase(Locale.ROOT))
      ),
      addinSymbols.zipWithIndex
        .map((n, i) => (addinIndex, i + 1) -> n)
        .toMap,
      selfGlobalXtis = if qualifiedNames.isEmpty then Set.empty else Set(selfGlobalIndex),
      selfNames = qualifiedNames,
      tables = tableSymbols,
      currentSheet = scope.flatMap(sheets.get),
      externalBooks = externalXtiBooks,
      externalDefinitions = externalDefinitions,
      externalBookScopes = tableBookXtis.keySet
    )

  def workbookRecords: XLResult[Array[Byte]] =
    for
      definitions <- names.traverse((_, n) => nameRecord(n))
      _ <- Either.cond(
        generatedNames.forall(_.length <= 255),
        (),
        XLError.InvalidWorkbook("XLSB formula identifier exceeds 255 code units")
      )
      calc <- calcProperties
    yield Biff12Out.encode { out =>
      if hasFormulas || names.nonEmpty || externalBooks.nonEmpty then
        out.record(353) // BrtBeginExternals
        out.record(357) // BrtSupSelf
        externalBooks.foreach { (rid, _) => out.record(355, Biff12Out.encode(_.wideString(rid))) }
        if addinSymbols.nonEmpty then
          out.record(667)
          addinSymbols.foreach(n => out.record(361, Biff12Out.encode(_.wideString(n))))
        out.record(
          362,
          Biff12Out.encode { p =>
            p.int(addinIndex + (if addinSymbols.nonEmpty then 1 else 0))
            wb.sheets.indices.foreach { i =>
              p.int(0) // BrtSupSelf is the first supporting book
              p.int(i)
              p.int(i)
            }
            extXtis.foreach((book, tab, _) => { p.int(book); p.int(tab); p.int(tab) })
            booksWithoutTabs.foreach(book => { p.int(book); p.int(-2); p.int(-2) })
            if qualifiedNames.nonEmpty then { p.int(0); p.int(-2); p.int(-2) }
            if addinSymbols.nonEmpty then { p.int(1 + externalBooks.size); p.int(-2); p.int(-2) }
          }
        )
        out.record(354)
      definitions.foreach(out.record(39, _))
      localSymbols.foreach(name => out.record(39, XlsbCalculation.symbolRecord(name)))
      calc.foreach(out.record(157, _))
    }

  private def nameRecord(n: DefinedName): XLResult[Array[Byte]] =
    if n.localSheetId.exists(i => !sheets.contains(i)) then
      Left(XLError.InvalidWorkbook(s"invalid scope for XLSB defined name '${n.name}'"))
    else
      // BIFF12 encodes a whole-row print title as a 3-D area across the full column grid.
      val formula = (for
        scope <- n.localSheetId if n.name == DefinedName.PrintTitles
        sheet <- wb.sheets.lift(scope)
        rows <- sheet.pageSetup.flatMap(_.repeatRows)
        if n.formula == DefinedName.printTitlesFormula(sheet.name, rows)
      yield s"${com.tjclp.xl.addressing.SheetName.quoteForFormula(sheet.name.value)}!$$A$$${rows._1}:$$XFD$$${rows._2}")
        .getOrElse(n.formula)
      XlsbCalculation.nameRecord(n.copy(formula = formula), context(n.localSheetId))

  private def calcProperties: XLResult[Option[Array[Byte]]] =
    wb.metadata.calcPr.orElse(Option.when(hasFormulas)(CalcPr())).traverse { c =>
      val count = c.maxIterations.getOrElse(100)
      val delta = c.maxChange.getOrElse(BigDecimal("0.001")).toDouble
      if !delta.isFinite || count < 0 then
        Left(XLError.InvalidWorkbook("invalid XLSB iterative calculation properties"))
      else
        Right(Biff12Out.encode { out =>
          out.int(c.calcId.getOrElse(0))
          val mode = c.calcMode.getOrElse(CalcMode.Auto) match
            case CalcMode.Manual => 0
            case CalcMode.Auto => 1
            case CalcMode.AutoNoTable => 2
          out.int(mode)
          out.int(count)
          out.double(delta)
          out.int(1)
          val flags = 0x0a | (if c.fullCalcOnLoad.getOrElse(hasFormulas) then 1 else 0) |
            (if c.iterativeCalculation then 4 else 0)
          out.short(flags)
        })
    }

private[xl] object XlsbCalculation:
  private[xlsb] val futureFlags = 0x2000b // fHidden, fFunc, fProc and fFutureFunction
  private[xlsb] val futureError: Vector[Byte] = Vector[Byte](2, 0, 0, 0, 0x1c, 0x1d, 0, 0, 0, 0)
  def isAddin(name: String): Boolean = name.regionMatches(true, 0, "_xll.", 0, 5)

  def nameRecord(n: DefinedName, ctx: XlsbFormula.Context): XLResult[Array[Byte]] =
    val future = n.name.regionMatches(true, 0, "_xlfn.", 0, 6)
    val parameter = n.name.regionMatches(true, 0, "_xlpm.", 0, 6)
    if (future || parameter) && n == DefinedName(n.name, "#NAME?", hidden = true) then
      Right(XlsbCalculation.symbolRecord(n.name))
    else if future && FormulaStorage.FutureFunctions.contains(
        FormulaStorage.bareFunctionName(n.name).toUpperCase(Locale.ROOT)
      )
    then
      Left(
        XLError.UnsupportedCapability(
          "write XLSB",
          s"reserved future-function name '${n.name}'",
          "The BIFF12 declaration requires a hidden workbook-scoped #NAME? placeholder."
        )
      )
    else ordinaryNameRecord(n, ctx)

  private def ordinaryNameRecord(n: DefinedName, ctx: XlsbFormula.Context): XLResult[Array[Byte]] =
    val builtin = n.name.startsWith("_xlnm.")
    val spelling = if builtin then n.name.drop(6) else n.name
    val invalid = n.localSheetId.exists(_ < 0) || spelling.isEmpty || spelling.length > 255 ||
      n.comment.exists(_.length > 255)
    if invalid then Left(XLError.InvalidWorkbook(s"invalid XLSB defined name '${n.name}'"))
    else if n.otherAttributes.nonEmpty || n.xlm || n.vbProcedure || n.function || n.shortcutKey.nonEmpty ||
      n.customMenu.nonEmpty || n.description.nonEmpty || n.help.nonEmpty || n.statusBar.nonEmpty || n.functionGroupId.nonEmpty
    then
      Left(
        XLError.UnsupportedCapability(
          "write XLSB",
          s"macro or extension attributes on defined name '${n.name}'",
          "Use an ordinary defined name."
        )
      )
    else
      val encoded =
        if n.formula.isEmpty then Right(new Array[Byte](8))
        else XlsbFormula.encode(n.formula, ARef.from0(0, 0), ctx)
      encoded.map { expression =>
        Biff12Out.encode { out =>
          val flags = (if n.hidden then 1 else 0) | (if builtin then 32 else 0) |
            (if n.publishToServer then 0x8000 else 0) | (if n.workbookParameter then 0x10000 else 0)
          out.int(flags)
          out.byte(0)
          out.int(n.localSheetId.getOrElse(-1))
          out.wideString(spelling)
          out.bytes(expression)
          n.comment.fold(out.int(-1))(out.wideString)
        }
      }

  private[xlsb] def addinName(name: String): String = if isAddin(name) then name else "_xll." + name

  def visitFeatureFormulas(sheet: com.tjclp.xl.sheets.Sheet)(scan: String => Unit): Unit =
    sheet.tables.toVector.sortBy(_._1).foreach { (_, table) =>
      table.columns.foreach(_.totalsRowFunction.foreach {
        case com.tjclp.xl.tables.TotalsRowFunction.Custom(text) => scan(text); ()
        case _ => ()
      })
    }
    sheet.sparklineGroups.foreach { g =>
      g.dates.foreach(scan); g.sparklines.foreach(_.source.foreach(scan))
    }
    def bound(v: com.tjclp.xl.cf.Cfvo): Unit = v match
      case com.tjclp.xl.cf.Cfvo.Formula(f) => scan(f); ()
      case _ => ()
    sheet.conditionalFormats.foreach {
      case c: com.tjclp.xl.cf.ConditionalFormat.Rules =>
        c.rules.foreach {
          case e: com.tjclp.xl.cf.CfRule.Expression => scan(e.formula); ()
          case v: com.tjclp.xl.cf.CfRule.CellIs =>
            scan(v.formula1); v.formula2.foreach(scan)
          case scale: com.tjclp.xl.cf.CfRule.ColorScale =>
            bound(scale.min.cfvo); scale.mid.foreach(p => bound(p.cfvo)); bound(scale.max.cfvo)
          case bar: com.tjclp.xl.cf.CfRule.DataBar => bound(bar.min); bound(bar.max)
          case _ => ()
        }
      case _ => ()
    }
    sheet.dataValidations.foreach {
      case d: com.tjclp.xl.sheets.DataValidation.Rules =>
        d.kind match
          case com.tjclp.xl.sheets.DvKind.Custom(s) => scan(s)
          case com.tjclp.xl.sheets.DvKind.List(s) => scan(s)
          case com.tjclp.xl.sheets.DvKind.Bounded(_, _, f1, f2) =>
            scan(f1); f2.foreach(scan)
          case _ => ()
      case _ => ()
    }

  /** A callable that has no Ftab opcode uses PtgName followed by PtgFuncVar(User). */
  def symbols(expression: String): Vector[String] =
    FormulaStorage.binarySymbols(
      expression,
      token => !XlsbFunctions.byName.contains(token.toUpperCase(Locale.ROOT))
    )

  /**
   * A future function carries the Excel-mandated #NAME? expression and hidden macro flags.
   * LET/LAMBDA lexical operands are hidden names and are independent of the evaluator's registry.
   */
  private[xlsb] def symbolRecord(name: String): Array[Byte] =
    val function = name.regionMatches(true, 0, "_xlfn.", 0, 6)
    Biff12Out.encode { p =>
      val parameter = name.regionMatches(true, 0, "_xlpm.", 0, 6)
      p.int(if function then futureFlags else if parameter then 1 else 0)
      p.byte(0); p.int(-1); p.wideString(name)
      if function || parameter then p.bytes(futureError.toArray)
      else { p.int(0); p.int(0) } // An unresolved user call has neither tokens nor ancillary bytes.
      p.int(-1)
      if function then (0 until 4).foreach(_ => p.int(-1))
    }

  def formulaRecord(
    f: CellValue.Formula,
    at: ARef,
    header: Array[Byte],
    context: XlsbFormula.Context,
    date1904: Boolean
  ): XLResult[Array[Byte]] =
    f.kind match
      case FormulaKind.Normal(aca, ca) =>
        XlsbFormula.encode(f.expression, at, context).flatMap { tokens =>
          cachedRecord(f.cachedValue, header, tokens, aca || ca || f.cachedValue.isEmpty, date1904)
        }
      case _ =>
        Left(
          XLError.UnsupportedCapability(
            "write XLSB",
            s"array or data-table formula at ${at.toA1}",
            "Use an ordinary formula."
          )
        )

  /**
   * BIFF12 requires a cached field. An uncached authored formula uses an empty string result and
   * requests recalculation when Excel opens the workbook (GrbitFmla.fAlwaysCalc).
   */
  def cachedRecord(
    value: Option[CellValue],
    header: Array[Byte],
    tokens: Array[Byte],
    recalc: Boolean,
    date1904: Boolean
  ): XLResult[Array[Byte]] =
    def record(kind: Int)(write: Biff12Out => Unit): XLResult[Array[Byte]] =
      Right(
        Biff12Out.encode(
          _.record(
            kind,
            Biff12Out.encode { out =>
              out.bytes(header)
              write(out)
              out.short(if recalc then 2 else 0)
              out.bytes(tokens)
            }
          )
        )
      )
    value.getOrElse(CellValue.Empty) match
      case CellValue.Empty => record(8)(_.wideString(""))
      case CellValue.Text(s) if s.length < 32768 => record(8)(_.wideString(s))
      case CellValue.Number(n) =>
        XlsbNumber.nearest(n, "formula cache").flatMap(d => record(9)(_.double(d.value)))
      case CellValue.DateTime(t) =>
        record(9)(_.double(CellValue.dateTimeToExcelSerial(t, date1904)))
      case CellValue.Bool(b) => record(10)(_.byte(if b then 1 else 0))
      case CellValue.Error(e) =>
        XlsbWriter.errorCodes
          .get(e)
          .toRight(XLError.InvalidWorkbook(s"unsupported XLSB error ${e.toExcel}"))
          .flatMap(code => record(11)(_.byte(code)))
      case _ => Left(XLError.InvalidWorkbook("invalid or unrepresentable XLSB formula cache"))
