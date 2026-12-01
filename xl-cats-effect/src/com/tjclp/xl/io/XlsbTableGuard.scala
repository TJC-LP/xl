package com.tjclp.xl.io

import java.util.Locale

import com.tjclp.xl.cells.{CellValue, FormulaKind}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.tables.{TableSpec, TotalsRowFunction}
import com.tjclp.xl.workbooks.Workbook

/**
 * A live PtgList identifies the table by idList and its columns by ordinal. Never leave a cell or a
 * name pointing at a removed ID or at a different field after a schema change.
 */
private[io] object XlsbTableGuard:
  def removable(
    id: Long,
    name: String,
    book: Workbook,
    rawNames: Vector[Vector[Byte]]
  ): XLResult[Unit] =
    check(id, name, None, book, rawNames)

  def columns(
    id: Long,
    before: TableSpec,
    after: TableSpec,
    book: Workbook,
    rawNames: Vector[Vector[Byte]]
  ): XLResult[Unit] =
    val ids = after.columns.map(_.id)
    val moved = before.columns.zipWithIndex.collect {
      case (c, i) if !ids.lift(i).contains(c.id) => i -> c.name
    }.toMap
    if moved.isEmpty then Right(()) else check(id, before.name, Some(moved), book, rawNames)

  private def check(
    id: Long,
    name: String,
    columns: Option[Map[Int, String]],
    book: Workbook,
    rawNames: Vector[Vector[Byte]]
  ): XLResult[Unit] =
    def text(s: String) = mentions(s, name, columns)
    def raw(v: Vector[Byte]) =
      com.tjclp.xl.ooxml.xlsb.XlsbFormulaReindex.tableReferences(v.toArray) match
        case Right(refs) =>
          refs.exists { (table, range) =>
            Integer.toUnsignedLong(table) == id && columns.forall { moved =>
              range.exists((a, b) => moved.keysIterator.exists(i => a <= i && i <= b))
            }
          }
        case Left(_) => possibleReference(v, id, columns)
    val inNames = rawNames.exists(raw) || book.metadata.definedNames.exists(n => text(n.formula))
    val inTotals = book.sheets.exists(
      _.tables.valuesIterator.exists(_.columns.exists(_.totalsRowFunction.exists {
        case TotalsRowFunction.Custom(s) => text(s); case _ => false
      }))
    )
    val cell =
      book.sheets.iterator.flatMap(s => s.cells.iterator.map(c => (s.name, c))).collectFirst {
        case (s, c) if (c.value match
              case CellValue.Formula(_, _, FormulaKind.OpaqueBinary(_, bytes, _)) => raw(bytes)
              case CellValue.Formula(expr, _, _) => text(expr)
              case _ => false
            ) =>
          s.value + "!" + c.ref.toA1
      }
    Either.cond(
      !inNames && !inTotals && cell.isEmpty,
      (),
      XLError.UnsupportedCapability(
        "edit XLSB table references",
        name,
        cell.fold("defined name or totals formula depends on the table")(at =>
          s"$at can refer to the affected table or column"
        )
      )
    )

  /**
   * An opaque token may have an unknown length, so lack of the fixed PtgList header and ID anywhere
   * in its token area proves independence. A matching opaque byte sequence is treated
   * conservatively until its surrounding token dialect can be decoded.
   */
  private def possibleReference(
    v: Vector[Byte],
    id: Long,
    columns: Option[Map[Int, String]]
  ): Boolean =
    def u(i: Int) = v(i) & 255
    def short(i: Int) = u(i) | (u(i + 1) << 8)
    def int(i: Int): Long = short(i).toLong | (short(i + 2).toLong << 16)
    if v.isEmpty then false
    else if v.size < 8 then true
    else
      val length = int(0)
      if length > v.size - 8 then true
      else
        (4 until (4 + length.toInt - 13)).exists { i =>
          if u(i) != 0x18 || u(i + 1) != 0x19 || int(i + 6) != id then false
          else
            val flags = short(i + 4)
            (flags & 0x3000) == 0 && columns.forall { moved =>
              (flags & 3) match
                case 0 => false
                case 1 => moved.contains(short(i + 10))
                case _ => moved.contains(short(i + 10)) || moved.contains(short(i + 12))
            }
        }

  private def mentions(formula: String, name: String, cols: Option[Map[Int, String]]): Boolean =
    val wanted = name.toLowerCase(Locale.ROOT)
    def ident(c: Char) = c.isLetterOrDigit || c == '_' || c == '.' || c == '\\'
    @scala.annotation.tailrec
    def quoted(i: Int, q: Char): Int =
      if i >= formula.length then i
      else if formula(i) != q then quoted(i + 1, q)
      else if i + 1 < formula.length && formula(i + 1) == q then quoted(i + 2, q)
      else i + 1
    @scala.annotation.tailrec
    def bracket(i: Int, depth: Int): Int =
      if i >= formula.length || depth == 0 then i
      else
        formula(i) match
          case '\'' => bracket((i + 2).min(formula.length), depth)
          case '[' => bracket(i + 1, depth + 1)
          case ']' => bracket(i + 1, depth - 1)
          case _ => bracket(i + 1, depth)
    @scala.annotation.tailrec
    def scan(i: Int): Boolean =
      if i >= formula.length then false
      else if formula(i) == '"' || formula(i) == '\'' then scan(quoted(i + 1, formula(i)))
      else if formula(i) == '[' then scan(bracket(i + 1, 1))
      else if ident(formula(i)) then
        val end = formula.indexWhere(c => !ident(c), i) match
          case -1 => formula.length
          case n => n
        val qualified = formula.substring(i, end).toLowerCase(Locale.ROOT) == wanted && !formula
          .lift(end)
          .exists(c => c == '!' || c == '(')
        if qualified && cols.forall { changed =>
            formula.lift(end).contains('[') && {
              val selector = formula
                .substring(end, bracket(end + 1, 1))
                .replace("'", "")
                .toLowerCase(Locale.ROOT)
              changed.valuesIterator.exists(c =>
                selector.contains(c.replace("'", "").toLowerCase(Locale.ROOT))
              )
            }
          }
        then true
        else scan(end)
      else scan(i + 1)
    scan(0)
