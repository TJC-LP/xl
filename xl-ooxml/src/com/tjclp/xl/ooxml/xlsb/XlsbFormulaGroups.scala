package com.tjclp.xl.ooxml.xlsb

import scala.collection.mutable
import scala.util.boundary, boundary.break

import cats.syntax.all.*

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.cells.{ArrayMode, Cell, CellValue, FormulaKind}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.sheets.{CellStore, Sheet}

/**
 * CSE/spill members reference the master with PtgExp, including cells with empty saved results. A
 * data table has one record at the first result cell and ordinary cached cells in its interior.
 */
private[xl] object XlsbFormulaGroups:
  final case class Group(
    range: CellRange,
    master: Array[Byte],
    pointer: Array[Byte],
    array: Boolean,
    dynamic: Boolean,
    calculate: Boolean
  )

  def plan(sheet: Sheet, context: XlsbFormula.Context): XLResult[Vector[Group]] =
    if !sheet.cells.hasTag(CellStore.FormulaTags) then Right(Vector.empty)
    else
      // Excel can put dataTable only on the anchor. Other OOXML producers repeat the same
      // declaration on each result cell. BIFF12 has one BrtTable and ordinary result cells.
      val formulas = sheet.cells.iterator.collect { case Cell(at, f: CellValue.Formula, _, _) =>
        at -> f
      }.toVector
      val tables = formulas
        .collect { case (at, CellValue.Formula(_, _, d: FormulaKind.DataTable)) => at -> d }
        .groupBy(_._2.ref.start)
      val force = mutable.Set.empty[ARef]
      val invalid = tables.exists { (anchor, members) =>
        if members.exists(_._2.ca) then force += anchor
        members.find(_._1 == anchor) match
          case None => true
          case Some((_, master)) =>
            members.exists { (at, kind) =>
              !master.ref.contains(at) || kind.copy(ca = false) != master.copy(ca = false)
            }
      }
      if invalid then
        Left(XLError.InvalidWorkbook("inconsistent repeated XLSB data-table declarations"))
      else
        formulas
          .traverse { (ref, f) =>
            f.kind match
              case d: FormulaKind.DataTable if ref == d.ref.start && force(ref) =>
                dataTable(ref, d.copy(ca = true)).map(Some(_))
              case _ => forCell(ref, f, context)
          }
          .map(_.flatten)

  def forCell(
    at: ARef,
    f: CellValue.Formula,
    context: XlsbFormula.Context
  ): XLResult[Option[Group]] =
    f.kind match
      case a: FormulaKind.ArrayFormula => array(at, f, a, context).map(Some(_))
      case d: FormulaKind.DataTable if d.ref.contains(at) && at != d.ref.start => Right(None)
      case d: FormulaKind.DataTable => dataTable(at, d).map(Some(_))
      case _ => Right(None)

  private def legal(at: ARef, range: CellRange): Boolean =
    at == range.start && range.rowStart.index0 >= 0 && range.colStart.index0 >= 0 &&
      range.rowEnd.index0 <= Row.MaxIndex0 && range.colEnd.index0 <= Column.MaxIndex0

  private def array(
    at: ARef,
    f: CellValue.Formula,
    kind: FormulaKind.ArrayFormula,
    context: XlsbFormula.Context
  ): XLResult[Group] =
    val r = kind.ref
    for
      _ <- Either.cond(
        legal(at, r),
        (),
        XLError.InvalidWorkbook(s"invalid XLSB array range at ${at.toA1}")
      )
      _ <- Either.cond(
        kind.mode != ArrayMode.Dynamic(collapsed = true),
        (),
        XLError.UnsupportedCapability(
          "write XLSB",
          "collapsed dynamic arrays",
          "MS-XLSB reserves fCollapsed and requires it to be zero."
        )
      )
      // A single byte array cannot contain more than Int.MaxValue bytes. Every array cell
      // requires a BIFF12 formula record, a Cell header, flags and a complete PtgExp frame.
      _ <- Either.cond(
        r.width.toLong * r.height * 32 < Int.MaxValue,
        (),
        XLError.InvalidWorkbook(s"XLSB array ${r.toA1} exceeds the in-memory worksheet size limit")
      )
      formula <- XlsbFormula.encode(f.expression, at, context)
    yield
      val master = Biff12Out.encode(
        _.record(
          426,
          Biff12Out.encode { p =>
            XlsbWriter.writeRange(p, r); p.byte(if kind.aca then 1 else 0); p.bytes(formula)
          }
        )
      )
      val exp = Biff12Out.encode { p =>
        p.int(5); p.byte(1); p.int(at.row.index0); p.int(4); p.int(at.col.index0)
      }
      Group(r, master, exp, true, kind.mode == ArrayMode.Dynamic(), kind.ca)

  private def dataTable(at: ARef, d: FormulaKind.DataTable): XLResult[Group] =
    def writeInput(p: Biff12Out, ref: Option[ARef]): Unit =
      p.int(ref.fold(0)(_.row.index0))
      p.int(ref.fold(0)(_.col.index0))
    val validInputs = d.r1.isDefined || d.del1
    val validSecond = if d.dt2D then d.r2.isDefined || d.del2 else d.r2.isEmpty && !d.del2
    Either.cond(
      legal(
        at,
        d.ref
      ) && d.ref.rowStart.index0 > 0 && d.ref.colStart.index0 > 0 && validInputs && validSecond, {
        val master = Biff12Out.encode(
          _.record(
            428,
            Biff12Out.encode { p =>
              XlsbWriter.writeRange(p, d.ref)
              writeInput(p, d.r1)
              writeInput(p, d.r2)
              p.byte(
                (if d.dtr then 1 else 0) | (if d.dt2D then 2 else 0) | (if d.del1 then 4 else 0) |
                  (if d.del2 then 8 else 0) | (if d.ca then 16 else 0)
              )
            }
          )
        )
        Group(d.ref, master, Array.emptyByteArray, false, false, d.ca)
      },
      XLError.InvalidWorkbook(s"invalid XLSB data-table range or inputs at ${at.toA1}")
    )

  /** Rows are generated lazily; only the current row and one cursor per formula group are live. */
  final class Rows(groups: Vector[Group]):
    final private case class Cursor(row: Int, group: Group)
    private given Ordering[Cursor] =
      Ordering.by[Cursor, (Int, Int)](c => (c.row, c.group.range.colStart.index0)).reverse
    private val pending = mutable.PriorityQueue.empty[Cursor]
    def add(group: Group): Unit = {
      pending.enqueue(Cursor(group.range.rowStart.index0, group)); ()
    }
    groups.foreach(add)

    def nextRow: Option[Int] = pending.headOption.map(_.row)

    def cells(row: Int, stored: Vector[Cell]): XLResult[Vector[(Cell, Option[Group])]] = boundary:
      if !nextRow.contains(row) then Right(stored.map(_ -> None))
      else
        val byCol = mutable.Map.from(stored.map(c => c.col.index0 -> (c, Option.empty[Group])))
        while nextRow.contains(row) do
          val cursor = pending.dequeue()
          val g = cursor.group
          val start = g.range.colStart.index0
          val last = if g.array then g.range.colEnd.index0 else start
          (start to last).foreach { col =>
            val ref = ARef.from0(col, row)
            val (cell, previous) = byCol.getOrElse(col, Cell.empty(ref) -> None)
            if previous.nonEmpty || (cell.value
                .isInstanceOf[CellValue.Formula] && ref != g.range.start)
            then break(Left(XLError.InvalidWorkbook(s"overlapping formulas at ${ref.toA1}")))
            byCol.update(col, cell -> Some(g))
          }
          if g.array && row < g.range.rowEnd.index0 then pending.enqueue(Cursor(row + 1, g))
        Right(byCol.toVector.sortBy(_._1).map(_._2))
