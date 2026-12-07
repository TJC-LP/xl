package com.tjclp.xl.ooxml.xlsb

import java.util.{Arrays, Locale}
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.context.XlsbAxisFormulaSyntax
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook

/**
 * Prepare compatible temporary BIFF12 symbol tables for a model-only structural edit. The workbook
 * metadata is immutable; no input is reopened. IDs only need to agree across this
 * encode/translate/decode operation. The file writer preserves the original source records.
 */
private[xl] final class XlsbStructuralFormulaSyntax(
  book: XlsbParts.Book,
  sourcePaths: Map[String, String]
) extends XlsbAxisFormulaSyntax:
  def forSheet(
    before: Workbook,
    positioned: Vector[Sheet],
    owner: SheetName,
    target: SheetName,
    rows: Boolean,
    first: Int,
    delta: Int
  ): (String, ARef, ARef) => Option[String] =
    rewriter(before, positioned, Some(owner), target, rows, first, delta, nameFormula = false)

  override def forNames(
    before: Workbook,
    positioned: Vector[Sheet],
    owner: Option[SheetName],
    target: SheetName,
    rows: Boolean,
    first: Int,
    delta: Int
  ): String => Option[String] =
    val run = rewriter(before, positioned, owner, target, rows, first, delta, nameFormula = true)
    val origin = ARef.from0(0, 0)
    text => run(text, origin, origin)

  private def rewriter(
    before: Workbook,
    positioned: Vector[Sheet],
    owner: Option[SheetName],
    target: SheetName,
    rows: Boolean,
    first: Int,
    delta: Int,
    nameFormula: Boolean
  ): (String, ARef, ARef) => Option[String] =
    val current =
      before.sourceContext.fold(Map.empty[String, SheetName])(_.sheetPathMapping.map(_.swap))
    val tabs = book.tabs.map(t =>
      sourcePaths.get(t.relId).flatMap(current.get).fold(t)(n => t.copy(name = n))
    )
    val scope = owner.fold(-1)(n => tabs.indexWhere(_.name == n))
    val ctx = book.tables.context(tabs, scope, book.tables.linked.view.mapValues(_.tabs).toMap)
    val existing = ctx.sheets.valuesIterator.map(_.toUpperCase(Locale.ROOT)).toSet
    val additional =
      before.sheets.map(_.name.value).filterNot(n => existing(n.toUpperCase(Locale.ROOT)))
    val sheets =
      ctx.sheets ++ additional.zipWithIndex.map((n, i) => (book.tables.xtis.size + i) -> n)
    def tableFields(all: Vector[Sheet]) = all.flatMap(s =>
      s.tables.toVector.sortBy(_._1).map { (_, t) =>
        (s.name.folded, t.name.toUpperCase(Locale.ROOT)) -> XlsbFormula
          .Table(s.name.value, t.name, t.displayName, t.range, t.columns.map(_.name))
      }
    )
    val initial = tableFields(before.sheets)
    val ids = initial.zipWithIndex.map((entry, i) => entry._1 -> (i + 1)).toMap
    val tables = initial.map((k, t) => ids(k) -> t).toMap
    val nextTables = tableFields(positioned).flatMap((k, t) => ids.get(k).map(_ -> t)).toMap
    val names = before.metadata.definedNames
      .filter(n =>
        n.localSheetId.isEmpty || before.sheets
          .lift(n.localSheetId.getOrElse(-1))
          .exists(s => owner.contains(s.name))
      )
      .map(_.name)
    val known = ctx.names.valuesIterator.map(_.toUpperCase(Locale.ROOT)).toSet
    val added =
      names.filterNot(n => known(n.toUpperCase(Locale.ROOT))).distinctBy(_.toUpperCase(Locale.ROOT))
    val bound = ctx.names ++ added.zipWithIndex.map((n, i) => (book.tables.names.size + i + 1) -> n)
    val fixed =
      ctx.copy(sheets = sheets, names = bound, tables = tables, currentSheet = owner.map(_.value))
    val spellings = bound.valuesIterator.map(_.toUpperCase(Locale.ROOT)).toSet
    val extern = book.tables.xtis.zipWithIndex.collect {
      case (x, i) if book.tables.suppliers.lift(x.supplier).exists {
            case XlsbFormulaTables.Supplier.External(_) | XlsbFormulaTables.Supplier.Addin => true
            case _ => false
          } =>
        i
    }.toSet
    val edit = XlsbFormulaGridEdit.Edit(
      target.value,
      if rows then XlsbFormulaGridEdit.Axis.Rows else XlsbFormulaGridEdit.Axis.Columns,
      first,
      delta
    )
    (text, old, next) =>
      val symbols =
        XlsbCalculation.symbols(text).filterNot(n => spellings(n.toUpperCase(Locale.ROOT)))
      val available =
        if symbols.isEmpty then fixed
        else
          fixed.copy(names =
            bound ++ symbols.zipWithIndex.map((n, i) =>
              (book.tables.names.size + added.size + i + 1) -> n
            )
          )
      for
        // A defined name is encoded from A1 as in XlsbCalculation, then relocated using
        // name-relative operands. The shared-definition encoder excludes legal name 3-D refs.
        raw <- XlsbFormula.encode(text, old, available).toOption
        shifted <- XlsbFormulaGridEdit
          .rewrite(
            raw,
            old,
            next,
            owner.fold("")(_.value),
            edit,
            available,
            shared = nameFormula,
            unaffectedXtis = extern
          )
          .toOption
        result <-
          if Arrays.equals(raw, shifted) then Some(text)
          else
            XlsbFormula
              .decode(shifted, next, available.copy(tables = nextTables), shared = nameFormula)
              .toOption
              .collect { case XlsbFormula.Decoded.Expression(s, _) => s }
      yield result
