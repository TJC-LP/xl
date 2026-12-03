package com.tjclp.xl.ooxml.xlsb

import cats.syntax.all.*
import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.cells.{ArrayMode, Cell, CellValue, FormulaKind}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.sheets.CellStore

/**
 * Resolve PtgExp using the record immediately after the master cell. Keeping unresolved anchors
 * until sheet end also handles formula members that are physically earlier than the master.
 */
private[xl] object XlsbSheetFormulas:
  enum Group(val range: CellRange):
    case Shared(r: CellRange, formula: Array[Byte]) extends Group(r)
    case ArrayGroup(r: CellRange, formula: Array[Byte], always: Boolean, mode: ArrayMode)
        extends Group(r)
    case Table(r: CellRange, kind: FormulaKind.DataTable) extends Group(r)

  def parseCell(
    r: Biff12.Record,
    cell: Cell,
    context: XlsbFormula.Context
  ): XLResult[(XlsbFormula.Decoded, Boolean)] =
    val cacheLength = cell.value match
      case CellValue.Text(s) => 4 + 2 * s.length
      case _: CellValue.Number => 8
      case _ => 1
    val flagsOffset = 8 + cacheLength
    for
      flags <- r.byte(flagsOffset)
      _ <- r.byte(flagsOffset + 1)
      formula <- XlsbFormula.decode(r.payloadBytes.drop(flagsOffset + 2), cell.ref, context)
    yield formula -> ((flags & 2) != 0)

  def typed(
    cell: Cell,
    parsed: XlsbFormula.Decoded,
    kind: FormulaKind,
    master: Option[ARef]
  ): Cell =
    val (text, actual) = parsed match
      case XlsbFormula.Decoded.Expression(text, _) => text -> kind
      case XlsbFormula.Decoded.Opaque(reason, bytes) =>
        "#NAME?" -> FormulaKind.OpaqueBinary(reason, bytes, master)
      case XlsbFormula.Decoded.SharedAnchor(_, bytes) =>
        "#NAME?" -> FormulaKind.OpaqueBinary("nested PtgExp", bytes, master)
    cell.copy(value = CellValue.Formula(text, Some(cell.value), actual))

  def readGroup(r: Biff12.Record, mode: ArrayMode = ArrayMode.Legacy): XLResult[Group] =
    def address(row: Int, col: Int): XLResult[ARef] =
      Either.cond(
        row >= 0 && row <= Row.MaxIndex0 && col >= 0 && col <= Column.MaxIndex0,
        ARef.from0(col, row),
        r.invalid("off-grid group address")
      )
    def input(offset: Int, present: Boolean): XLResult[Option[ARef]] =
      if !present then Right(None)
      else
        for
          row <- r.int(offset)
          col <- r.int(offset + 4)
          ref <- address(row, col)
        yield Some(ref)
    for
      firstRow <- r.int(0)
      lastRow <- r.int(4)
      firstCol <- r.int(8)
      lastCol <- r.int(12)
      start <- address(firstRow, firstCol)
      end <- address(lastRow, lastCol)
      _ <- Either.cond(
        firstRow <= lastRow && firstCol <= lastCol,
        (),
        r.invalid("inverted formula range")
      )
      range = CellRange(start, end)
      group <- r.kind match
        case 426 =>
          r.byte(16)
            .map(flags => Group.ArrayGroup(range, r.payloadBytes.drop(17), (flags & 1) != 0, mode))
        case 427 => Right(Group.Shared(range, r.payloadBytes.drop(16)))
        case _ =>
          for
            flags <- r.byte(32)
            two = (flags & 2) != 0
            r1 <- input(16, (flags & 4) == 0)
            r2 <- input(24, two && (flags & 8) == 0)
          yield Group.Table(
            range,
            FormulaKind.DataTable(
              range,
              two,
              (flags & 1) != 0,
              r1,
              r2,
              (flags & 4) != 0,
              (flags & 8) != 0,
              (flags & 16) != 0
            )
          )
    yield group

  /**
   * A shared bounding rectangle may overlap another group. Its master is the first participating
   * formula cell, which its PtgExp identifies. Arrays and what-if tables retain a corner anchor.
   */
  def groupAnchor(record: Biff12.Record, g: Group, preceding: Option[ARef]): XLResult[ARef] =
    g match
      case _: Group.Shared =>
        preceding
          .filter(g.range.contains)
          .toRight(record.invalid("shared definition without a master cell inside its bounds"))
      case _: Group.ArrayGroup =>
        preceding
          .filter(_ == g.range.start)
          .toRight(record.invalid("array definition without its corner master cell"))
      case _: Group.Table => Right(g.range.start)

  def member(
    cell: Cell,
    anchor: ARef,
    ca: Boolean,
    bytes: Vector[Byte],
    group: Option[Group],
    context: XlsbFormula.Context
  ): XLResult[Cell] =
    def missing(reason: String) = Right(
      typed(
        cell,
        XlsbFormula.Decoded.Opaque(reason, bytes),
        FormulaKind.Normal(ca = ca),
        Some(anchor)
      )
    )
    group match
      case None => missing(s"missing shared/array master ${anchor.toA1}")
      case Some(g) if !g.range.contains(cell.ref) =>
        missing(s"cell outside the group at ${anchor.toA1}")
      case Some(Group.Shared(_, raw)) =>
        XlsbFormula
          .decode(raw, cell.ref, context, shared = true)
          .map(f => typed(cell, f, FormulaKind.Normal(ca = ca), Some(anchor)))
      case Some(Group.ArrayGroup(range, raw, always, mode)) if cell.ref == anchor =>
        XlsbFormula
          .decode(raw, anchor, context)
          .map(f =>
            typed(
              cell,
              f,
              FormulaKind.ArrayFormula(range, aca = always, ca = ca, mode = mode),
              Some(anchor)
            )
          )
      case Some(Group.Table(_, dt)) if cell.ref == anchor =>
        Right(
          cell.copy(value =
            CellValue.Formula(FormulaKind.displayExpression(dt), Some(cell.value), dt)
          )
        )
      case Some(_) => Right(cell)

  final class Groups(context: XlsbFormula.Context):
    private val groups = scala.collection.mutable.Map.empty[ARef, Group]
    private val pending = Vector.newBuilder[(Cell, ARef, Boolean, Vector[Byte])]
    private var lastFormula: Option[ARef] = None
    private var arrayMode: ArrayMode = ArrayMode.Legacy

    def cell(r: Biff12.Record, cell: Cell, mode: ArrayMode = ArrayMode.Legacy): XLResult[Cell] =
      parseCell(r, cell, context).map { (formula, ca) =>
        arrayMode = mode
        lastFormula = formula match
          case XlsbFormula.Decoded.SharedAnchor(anchor, _) if anchor == cell.ref => Some(anchor)
          case _ => None
        formula match
          case XlsbFormula.Decoded.SharedAnchor(master, original) =>
            pending += ((cell, master, ca, original))
            cell
          case other => typed(cell, other, FormulaKind.Normal(ca = ca), None)
      }

    def group(r: Biff12.Record, row: Int, col: Int): XLResult[Unit] =
      for
        g <- readGroup(r, arrayMode)
        anchor <- groupAnchor(
          r,
          g,
          lastFormula.filter(a => a.row.index0 == row && a.col.index0 == col)
        )
        _ <- Either.cond(
          !groups.contains(anchor),
          groups.update(anchor, g),
          r.invalid("duplicate formula group master")
        )
      yield ()

    def resolve(store: CellStore): XLResult[CellStore] =
      val resolved = pending.result().foldM(store) { case (cells, (cell, anchor, ca, bytes)) =>
        member(cell, anchor, ca, bytes, groups.get(anchor), context).map(cells.updated)
      }
      resolved.flatMap { initial =>
        // Data table members can be ordinary BrtCell* records containing the last result.
        groups.valuesIterator
          .collect { case Group.Table(range, kind) => range.start -> kind }
          .toVector
          .foldM(initial) { case (cells, (ref, dt)) =>
            cells.get(ref).toRight(XLError.ParseError(ref.toA1, "missing data table anchor")).map {
              cell =>
                val saved = cell.value match
                  case CellValue.Formula(_, cache, _) => cache
                  case value => Some(value)
                cells.updated(
                  cell.copy(value = CellValue.Formula(FormulaKind.displayExpression(dt), saved, dt))
                )
            }
          }
      }
