package com.tjclp.xl.formula.eval

import java.util.Locale
import scala.collection.mutable
import cats.syntax.all.*
import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.formula.printer.FormulaOps
import com.tjclp.xl.ooxml.FormulaStorage
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.tables.TotalsRowFunction
import com.tjclp.xl.workbooks.Workbook

/** A copied sheet gets fresh table identities and its own sheet-scoped defined names. */
private[xl] object SheetCopier:
  def append(wb: Workbook, source: Sheet, target: SheetName): XLResult[Workbook] =
    def key(s: String) = s.toLowerCase(Locale.ROOT)
    val occupied = mutable.Set.from(
      wb.sheets.iterator
        .flatMap(_.allTables.iterator)
        .flatMap(t =>
          Iterator(key(t.name), key(t.displayName))
        ) ++ wb.metadata.definedNames.iterator.map(n => key(n.name))
    )
    val allocated = source.allTables.toVector.sortBy(_.name).map { t =>
      val id = Iterator
        .from(2)
        .map { i =>
          val suffix = s"_$i"
          t.displayName.take(255 - suffix.length) + suffix
        }
        .find(s => !occupied(key(s)))
        .getOrElse(t.displayName)
      occupied += key(id)
      t -> id
    }
    val aliases =
      allocated.flatMap((t, id) => Vector(key(t.name) -> id, key(t.displayName) -> id)).toMap
    def rebind(text: String): XLResult[String] =
      FormulaOps.renameSheet(
        FormulaStorage.rebindTables(text, source.name.value, aliases),
        source.name,
        target
      )
    for
      index <- wb.sheetIndexOf(source.name)
      tables <- allocated.traverse { (t, id) =>
        t.columns
          .traverse { c =>
            c.totalsRowFunction match
              case Some(TotalsRowFunction.Custom(text)) =>
                rebind(text).map(f => c.copy(totalsRowFunction = Some(TotalsRowFunction.Custom(f))))
              case _ => Right(c)
          }
          .map(cols => id -> t.copy(name = id, displayName = id, columns = cols))
      }
      base = Workbook.remapChartSheetNames(
        source.copy(name = target, tables = tables.toMap),
        Map(source.name.folded -> target)
      )
      rewritten <- SheetRenamer.rewriteSheetText(base, source.name)(rebind).left.map(_.error)
      local <- wb.metadata.definedNames.filter(_.localSheetId.contains(index)).traverse { n =>
        StructuralEditor
          .splitTopLevelCommas(n.formula)
          .traverse(rebind)
          .map(parts => n.copy(formula = parts.mkString(","), localSheetId = Some(wb.sheets.size)))
      }
      copy = wb.put(rewritten.getOrElse(base))
    yield
      if local.isEmpty then copy
      else
        copy.copy(
          metadata = copy.metadata.copy(definedNames = copy.metadata.definedNames ++ local),
          sourceContext = copy.sourceContext.map(_.markMetadataModified)
        )
