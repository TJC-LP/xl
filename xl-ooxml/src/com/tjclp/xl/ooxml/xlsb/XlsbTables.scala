package com.tjclp.xl.ooxml.xlsb

import java.util.Locale

import cats.syntax.all.*
import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.TableConversions
import com.tjclp.xl.tables.{TableColumn, TableSpec, TotalsRowFunction}

/** MS-XLSB §2.1.7.51 TABLE, including the optional autoFilter and totals formulas. */
private[xlsb] object XlsbTables:
  def write(t: TableSpec, id: Long, context: XlsbFormula.Context): XLResult[Array[Byte]] =
    val header = if t.showHeaderRow then 1 else 0
    val totals = if t.showTotalsRow then 1 else 0
    val table = TableConversions.toOoxml(t, id, None)
    val r = t.range
    val inGrid = r.rowStart.index0 >= 0 && r.colStart.index0 >= 0 &&
      r.rowEnd.index0 <= Row.MaxIndex0 && r.colEnd.index0 <= Column.MaxIndex0
    val validNames = t.name.nonEmpty && t.name.length < 256 && t.displayName.nonEmpty &&
      t.displayName.length < 256 && !t.displayName.toLowerCase(Locale.ROOT).startsWith("_xl")
    val uniqueColumns = t.columns.distinctBy(_.id).size == t.columns.size &&
      t.columns.distinctBy(_.name.toLowerCase(Locale.ROOT)).size == t.columns.size
    for
      _ <- Either.cond(
        id > 0 && id <= 0xfffffffeL && t.isValid && inGrid &&
          r.height > header + totals && validNames && uniqueColumns,
        (),
        XLError.InvalidWorkbook(s"invalid XLSB table '${t.name}'")
      )
      cols <- t.columns.zipWithIndex.traverse { (c, col) =>
        column(c, ARef.from0(t.range.start.col.index0 + col, t.range.end.row.index0), context)
      }
    yield Biff12Out.encode { out =>
      out.record(
        343,
        Biff12Out.encode { p =>
          XlsbWriter.writeRange(p, t.range)
          p.int(0) // LTRANGE
          p.int(id.toInt)
          p.int(header)
          p.int(totals)
          p.int(totals) // fShownTotalRow
          (0 until 6).foreach(_ => p.int(-1)) // no differential formatting overrides
          p.int(0) // no external connection
          p.wideString(t.name)
          p.wideString(t.displayName)
          (0 until 4).foreach(_ => p.int(-1)) // comment and three optional cell style names
        }
      )
      table.autoFilter.foreach(r => filter(out, r))
      out.record(345, Biff12Out.encode(_.int(cols.size)))
      cols.foreach(out.bytes)
      out.record(346)
      out.record(
        513,
        Biff12Out.encode { p =>
          p.short(4) // first/last columns off, row stripes on (TableConversions)
          val name = table.styleInfo.map(_.name).getOrElse("")
          if name.isEmpty then p.int(-1) else p.wideString(name)
        }
      )
      out.record(344)
    }

  def filter(out: Biff12Out, range: CellRange): Unit =
    out.record(161, Biff12Out.encode(p => XlsbWriter.writeRange(p, range)))
    out.record(162)

  private def column(
    c: TableColumn,
    at: ARef,
    context: XlsbFormula.Context
  ): XLResult[Array[Byte]] =
    import TotalsRowFunction.*
    val function = c.totalsRowFunction match
      case None => 0
      case Some(Average) => 1
      case Some(Count) => 2
      case Some(CountNums) => 3
      case Some(Max) => 4
      case Some(Min) => 5
      case Some(Sum) => 6
      case Some(StdDev) => 7
      case Some(Var) => 8
      case Some(_: Custom) => 9
    val expression = c.totalsRowFunction.collect { case Custom(text) => text }
    for
      _ <- Either.cond(
        c.id > 0 && c.id <= 0xfffffffeL && c.name.nonEmpty && c.name.length < 256 &&
          c.totalsRowLabel.forall(
            _.length <= 8189
          ) && !(expression.isDefined && c.totalsRowLabel.isDefined),
        (),
        XLError.InvalidWorkbook(s"invalid XLSB table column '${c.name}'")
      )
      totalFormula <- expression.traverse(XlsbFormula.encode(_, at, context))
    yield Biff12Out.encode { out =>
      out.record(
        347,
        Biff12Out.encode { p =>
          p.int(c.id.toInt)
          p.int(function)
          (0 until 3).foreach(_ => p.int(-1))
          p.int(0)
          p.int(-1) // stName: the internal column handle is optional
          p.wideString(c.name)
          c.totalsRowLabel.fold(p.int(-1))(p.wideString)
          (0 until 3).foreach(_ => p.int(-1))
        }
      )
      totalFormula.foreach(f => out.record(352, Biff12Out.encode { p => p.byte(0); p.bytes(f) }))
      out.record(348)
    }
