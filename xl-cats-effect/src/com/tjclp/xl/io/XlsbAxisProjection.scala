package com.tjclp.xl.io

import java.util.Arrays
import cats.syntax.all.*
import com.tjclp.xl.addressing.{ARef, CellRange, Column, GridAxisShift, Row}
import com.tjclp.xl.cells.{Cell, CellValue, FormulaKind}
import com.tjclp.xl.context.{XlsbAxisStep, XlsbSource}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.{
  XlsbAxisNames,
  XlsbAxisWorksheet,
  XlsbCellTable,
  XlsbFormula,
  XlsbFormulaGridEdit,
  XlsbFormulaTables,
  XlsbParts
}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.{DefinedName, Workbook}

/**
 * Physical grid state immediately after a sequence of recorded source operations. All other
 * worksheet properties remain the inputs to the existing independent package overlays.
 */
private[io] object XlsbAxisProjection:
  final case class Grid(
    bytes: Array[Byte],
    model: Sheet,
    removed: Int,
    sourceFormulas: Map[ARef, (CellValue.Formula, CellValue)]
  ):
    def retained(target: Sheet): Sheet =
      sourceFormulas.foldLeft(target) { case (s, (ref, (old, native))) =>
        s.cells.valueAt(ref) match
          case CellValue.Formula(text, cache, kind) if text == old.expression && kind == old.kind =>
            val value = native match
              case f: CellValue.Formula => f.copy(cachedValue = cache)
              case scalar => scalar
            s.copy(cells = s.cells.updatedValue(ref, value))
          case _ => s
      }
  final case class Plan(
    book: Array[Byte],
    definedNames: Vector[DefinedName],
    grids: Map[String, Grid],
    extraParts: Map[String, Array[Byte]],
    pivots: XlsbAxisPivotParts,
    tableParts: XlsbAxisTableParts
  )

  /**
   * Excel retains the qualifier on a dead 3-D cell token (Sheet!#REF!); the text shifter may print
   * the same dead reference as #REF!. Recognize only actual source sheet names outside quoted
   * string literals. A caller's changes to a name, including a string constant, still compare
   * unequal.
   */
  def sameNames(a: Vector[DefinedName], b: Vector[DefinedName], sheets: Vector[String]): Boolean =
    def normalized(text: String, requested: String): String =
      if !text.contains("!#REF!") then text
      else
        val qualifiers = sheets
          .map(s => com.tjclp.xl.addressing.SheetName.quoteForFormula(s) + "!#REF!")
          .sortBy(-_.length)
        val out = new StringBuilder
        var i = 0; var quoted = false
        while i < text.length do
          val ch = text.charAt(i)
          if ch == '"' then
            out += ch; i += 1
            if quoted && i < text.length && text.charAt(i) == '"' then { out += '"'; i += 1 }
            else quoted = !quoted
          else
            val edge =
              i == 0 || (!text.charAt(i - 1).isLetterOrDigit && !"._".contains(text.charAt(i - 1)))
            val token =
              if !quoted && edge then
                qualifiers.find(q => text.regionMatches(true, i, q, 0, q.length))
              else None
            token match
              case Some(q) =>
                // An existing error may retain its qualifier next to a newly deleted reference.
                // Drop only the qualifier missing at this position in the requested expression.
                if requested.startsWith("#REF!", out.length) then out ++= "#REF!"
                else out ++= text.substring(i, i + q.length)
                i += q.length
              case None => out += ch; i += 1
        out.toString
    a.size == b.size && a.zip(b).forall { (x, y) =>
      // The text shifter may have dropped the native sheet qualifier. An explicit
      // change to a different sheet (Other!#REF!) must reach the writer.
      x == y || (x.copy(formula = y.formula) == y && normalized(x.formula, y.formula) == y.formula)
    }

  /**
   * Compare the projected BrtName table in the same form as a preserving read (#685). Lift only
   * modelable titles and derive them in sheet order, columns before rows. Keep the order of
   * ordinary names. Start with empty tabs so an edited PageSetup cannot mask an edit.
   */
  private def modelNames(names: Vector[DefinedName], sheets: Vector[Sheet]): Vector[DefinedName] =
    if !names.exists(n => DefinedName.sameName(n.name, DefinedName.PrintTitles)) then names
    else
      val (tabs, rest) = com.tjclp.xl.ooxml.PrintNames.extract(
        sheets.map(s => Sheet(s.name)),
        names,
        includeAreas = false
      )
      rest ++ DefinedName.fromPageSetups(tabs, includeAreas = false)

  private final case class Step(
    edit: XlsbFormulaGridEdit.Edit,
    tables: Map[Int, XlsbFormula.Table],
    direct: Boolean
  )

  private def coordinated(sheet: String, dependent: String): XLError =
    XLError.UnsupportedCapability(
      "save sheet-level XLSB grid edit",
      dependent,
      s"Use a workbook-wide StructuralEditor operation for '$sheet' to move $dependent with its source."
    )

  /**
   * The public sheet shift moves the cell but leaves its expression alone. A checked edit
   * interleaved with such a shift will start from that visible expression. Only replace it with the
   * native result when the caller still has that same expression at save time.
   */
  private def visibleFormula(
    original: CellValue.Formula,
    at: ARef,
    owner: String,
    steps: Vector[Step],
    context: XlsbFormula.Context,
    external: Set[Int]
  ): CellValue.Formula =
    if steps.forall(_.direct) || original.kind.isInstanceOf[FormulaKind.OpaqueBinary] then original
    else
      steps
        .foldLeft(Option((at, original.expression))) { (state, step) =>
          state.flatMap { (from, text) =>
            val edit = step.edit
            val local = owner.equalsIgnoreCase(edit.sheet)
            val destination = if local then point(edit, from) else Some(from)
            destination.flatMap { to =>
              if step.direct then Some((to, text))
              else
                val ctx = context.copy(tables = step.tables)
                for
                  bytes <- XlsbFormula.encode(text, from, ctx).toOption
                  next <- XlsbFormulaGridEdit
                    .rewrite(
                      bytes,
                      from,
                      to,
                      owner,
                      edit,
                      ctx,
                      shared = false,
                      unaffectedXtis = external
                    )
                    .toOption
                  decoded <- XlsbFormula.decode(next, to, ctx).toOption
                  result <- decoded match
                    case XlsbFormula.Decoded.Expression(value, _) => Some(value)
                    case _ => None
                yield (to, result)
            }
          }
        }
        .fold(original)((_, text) => original.copy(expression = text))

  private def point(e: XlsbFormulaGridEdit.Edit, ref: ARef): Option[ARef] = e.axis match
    case XlsbFormulaGridEdit.Axis.Rows =>
      GridAxisShift
        .point(ref.row.index0, e.first, e.delta, Row.MaxIndex0)
        .map(r => ARef.from0(ref.col.index0, r))
    case XlsbFormulaGridEdit.Axis.Columns =>
      GridAxisShift
        .point(ref.col.index0, e.first, e.delta, Column.MaxIndex0)
        .map(c => ARef.from0(c, ref.row.index0))
  private def table(t: XlsbFormula.Table, e: XlsbFormulaGridEdit.Edit): Option[XlsbFormula.Table] =
    val r = t.range
    if !t.sheet.equalsIgnoreCase(e.sheet) then Some(t)
    else
      e.axis match
        case XlsbFormulaGridEdit.Axis.Rows =>
          GridAxisShift
            .interval(r.rowStart.index0, r.rowEnd.index0, e.first, e.delta, Row.MaxIndex0)
            .map { (a, b) =>
              t.copy(range =
                CellRange(ARef.from0(r.colStart.index0, a), ARef.from0(r.colEnd.index0, b))
              )
            }
        case XlsbFormulaGridEdit.Axis.Columns =>
          GridAxisShift
            .interval(r.colStart.index0, r.colEnd.index0, e.first, e.delta, Column.MaxIndex0)
            .map { (a, b) =>
              val mapped = t.columns.zipWithIndex.flatMap { (n, i) =>
                GridAxisShift
                  .point(i + r.colStart.index0, e.first, e.delta, Column.MaxIndex0)
                  .map(_ -> n)
              }.toMap
              t.copy(
                range = CellRange(ARef.from0(a, r.rowStart.index0), ARef.from0(b, r.rowEnd.index0)),
                columns = (a to b).map(c => mapped.getOrElse(c, s"Column${c - a + 1}")).toVector
              )
            }

  def prepare(
    pkg: XlsbImport.Package,
    c: XlsbImport.Catalog,
    binary: XlsbSource,
    config: ReaderConfig
  ): XLResult[Option[Plan]] =
    if binary.axisSteps.isEmpty then Right(None)
    else
      for
        data <- pkg.modelData(c)
        stepsAndTables <- binary.axisSteps.foldM((Vector.empty[Step], data.tables)) {
          case ((steps, tables), raw) =>
            c.worksheets
              .find(_._2 == raw.part)
              .toRight(
                XLError.InvalidWorkbook(s"missing source worksheet for grid edit: ${raw.part}")
              )
              .map { (tab, path) =>
                val edit = XlsbFormulaGridEdit.Edit(
                  tab.name.value,
                  if raw.rows then XlsbFormulaGridEdit.Axis.Rows
                  else XlsbFormulaGridEdit.Axis.Columns,
                  raw.first,
                  raw.delta
                )
                (
                  steps :+ Step(edit, tables, raw.direct),
                  tables.flatMap { (i, t) => table(t, edit).map(i -> _) }
                )
              }
        }
        (steps, afterTables) = stepsAndTables
        external = c.book.tables.xtis.zipWithIndex.collect {
          case (x, i) if c.book.tables.suppliers.lift(x.supplier).exists {
                case XlsbFormulaTables.Supplier.External(_) | XlsbFormulaTables.Supplier.Addin =>
                  true
                case _ => false
              } =>
            i
        }.toSet
        oldBook <- pkg.part(c.main)
        names <- steps.foldM(oldBook) { (b, step) =>
          def context(scope: Int) = c.book.tables
            .context(c.book.tabs, scope, data.externalTabs)
            .copy(tables = step.tables, currentSheet = c.book.tabs.lift(scope).map(_.name.value))
          val owner = c.book.tabs match
            case Vector(only) => Some(only.name.value)
            case _ => None
          for
            adjusted <- com.tjclp.xl.ooxml.xlsb.XlsbFutureHeaders(
              c.main,
              b,
              owner,
              step.edit,
              context(-1),
              external
            )
            next <- XlsbAxisNames(c.main, adjusted, c.book, step.edit, context, external)
            _ <- Either.cond(
              !step.direct || Arrays.equals(adjusted, next),
              (),
              coordinated(step.edit.sheet, "a defined name")
            )
          yield next
        }
        decodedBook <- XlsbParts.workbook(c.main, names, model = true)
        named <- decodedBook.tables
          .copy(linked = c.book.tables.linked)
          .definitions(decodedBook.tabs, data.externalTabs, afterTables)
        parsedNames = modelNames(c.positions.namesToModel(named), binary.baseline.sheets)
        sourceSheets = binary.baseline.sheets.map(s => s.name -> s).toMap
        projected <- c.tabs.filter(t => t.kind.isEmpty || t.kind.exists(_.isMacro)).flatTraverse {
          slot =>
            slot.path.toList.toVector.traverse { path =>
              val tab = slot.tab
              for
                old <- pkg.part(path)
                moved <- steps.foldM((old, 0)) { case ((bytes, n), step) =>
                  val ctx = data.context(tab).copy(tables = step.tables)
                  val other = step.direct && !tab.name.value.equalsIgnoreCase(step.edit.sheet)
                  val chartMoves = other && sourceSheets
                    .get(tab.name)
                    .exists(s =>
                      s.drawings.nonEmpty && s
                        .shiftChartRefs(
                          step.edit.sheet,
                          step.edit.axis == XlsbFormulaGridEdit.Axis.Rows,
                          step.edit.first,
                          step.edit.delta
                        )
                        .drawings != s.drawings
                    )
                  if chartMoves then
                    Left(coordinated(step.edit.sheet, s"a chart on '${tab.name.value}'"))
                  else
                    XlsbAxisWorksheet(path, bytes, tab.name, step.edit, ctx, external)
                      .flatMap(res =>
                        Either.cond(
                          !other || Arrays.equals(bytes, res.bytes),
                          (res.bytes, n + res.removedSharedStrings),
                          coordinated(step.edit.sheet, s"formulas on '${tab.name.value}'")
                        )
                      )
                }
                (bytes, removed) = moved
                result <- sourceSheets.get(tab.name) match
                  case None => Right((path, None, Option.when(!Arrays.equals(old, bytes))(bytes)))
                  case Some(s) =>
                    if Arrays.equals(old, bytes) then Right((path, None, None))
                    else
                      for cells <- XlsbParts.worksheetModel(
                          path,
                          bytes,
                          tab.name,
                          data.strings,
                          config,
                          data.context(tab).copy(tables = afterTables),
                          data.registry,
                          (r, off) => data.rich(r, off, config.maxStringLength),
                          data.dynamic
                        )
                      yield
                        val local =
                          steps.map(_.edit).filter(_.sheet.equalsIgnoreCase(tab.name.value))
                        def dest(a: ARef) =
                          local.foldLeft(Option(a))((p, e) => p.flatMap(point(e, _)))
                        val properties = s.rowProperties.flatMap { (r, p) =>
                          local
                            .filter(_.axis == XlsbFormulaGridEdit.Axis.Rows)
                            .foldLeft(Option(r.index0))((x, e) =>
                              x.flatMap(GridAxisShift.point(_, e.first, e.delta, Row.MaxIndex0))
                            )
                            .map(i => Row.from0(i) -> p)
                        }
                        var store = cells.cells
                        val direct = steps.exists(step =>
                          step.direct && step.edit.sheet.equalsIgnoreCase(tab.name.value)
                        )
                        val sourceFormulas = Map.newBuilder[ARef, (CellValue.Formula, CellValue)]
                        s.cells.iterator.foreach { cell =>
                          dest(cell.ref).foreach { r =>
                            cell.hyperlink.foreach(link =>
                              store
                                .get(r)
                                .foreach(n => store = store.updated(n.copy(hyperlink = Some(link))))
                            )
                            cell.value match
                              case f: CellValue.Formula
                                  if direct || f.kind.isInstanceOf[FormulaKind.OpaqueBinary] =>
                                val value = store.valueAt(r)
                                val visible =
                                  if direct then
                                    visibleFormula(
                                      f,
                                      cell.ref,
                                      tab.name.value,
                                      steps,
                                      data.context(tab),
                                      external
                                    )
                                  else f
                                if value != visible then sourceFormulas += r -> (visible, value)
                              case _ => ()
                          }
                        }
                        (
                          path,
                          Some(
                            Grid(
                              bytes,
                              s.copy(cells = store, rowProperties = properties),
                              removed,
                              sourceFormulas.result()
                            )
                          ),
                          None
                        )
              yield result
            }
        }
        // Hidden macro sheets have no model. Their 3-D references still follow the edit.
        macroParts <- projected.flatTraverse { (p, _, extra) =>
          extra.toList.toVector.traverse { b =>
            val rp = XlsbImport.relsPath(p)
            if pkg.entry(rp).isEmpty then Right(Map(p -> b))
            else
              for
                links <- pkg.relationships(rp)
                idx <- links.relationships
                  .filter(_.`type`.endsWith("/xlBinaryIndex"))
                  .toList
                  .traverse(r =>
                    pkg.target(p, r).flatMap(ip => XlsbCellTable.index(p, b).map(ip -> _))
                  )
              yield idx.toMap.updated(p, b)
          }
        }
      yield Some(
        Plan(
          names,
          parsedNames,
          projected.collect { case (p, Some(g), _) => p -> g }.toMap,
          macroParts.flatten.toMap,
          XlsbAxisPivotParts(binary.baseline, steps.map(_.edit), data.tables),
          XlsbAxisTableParts(
            steps.map(s => com.tjclp.xl.ooxml.xlsb.XlsbAxisTableFormulas.Step(s.edit, s.tables)),
            c.tabs.flatMap(slot => slot.path.map(_ -> data.context(slot.tab))).toMap,
            external
          )
        )
      )
