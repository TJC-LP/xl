package com.tjclp.xl.ooxml.xlsb

import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.tables.{TableAutoFilter, TableColumn, TableSpec, TableStyle, TotalsRowFunction}

/** Table part (§2.1.7.51). The optional ACUID preceding BrtBeginList is valid in Excel files. */
private[xl] object XlsbTableReader:
  private final case class Header(
    id: Long,
    name: String,
    display: String,
    range: CellRange,
    headers: Boolean,
    totals: Boolean
  )
  private final case class Column(column: TableColumn, custom: Boolean)
  final case class Parsed(id: Long, table: TableSpec)
  private final case class State(
    header: Option[Header] = None,
    ended: Boolean = false,
    columns: Vector[TableColumn] = Vector.empty,
    pending: Option[Column] = None,
    expectedCols: Option[Int] = None,
    filter: Boolean = false,
    style: TableStyle = TableStyle.None,
    extensions: List[Int] = Nil
  )

  private val functions: Vector[Option[TotalsRowFunction]] = Vector(
    None,
    Some(TotalsRowFunction.Average),
    Some(TotalsRowFunction.Count),
    Some(TotalsRowFunction.CountNums),
    Some(TotalsRowFunction.Max),
    Some(TotalsRowFunction.Min),
    Some(TotalsRowFunction.Sum),
    Some(TotalsRowFunction.StdDev),
    Some(TotalsRowFunction.Var),
    None
  )

  def read(
    path: String,
    bytes: Array[Byte],
    decodeFormula: (Array[Byte], ARef) => XLResult[Option[String]]
  ): XLResult[Parsed] =
    Biff12
      .foldFrames(path, bytes, State()) { (s, r) =>
        r.kind match
          case _ if s.ended => Left(r.invalid("data after table end"))
          case 35 | 37 => Right(s.copy(extensions = (r.kind + 1) :: s.extensions))
          case 36 | 38 =>
            s.extensions match
              case e :: tail if e == r.kind => Right(s.copy(extensions = tail))
              case _ => Left(r.invalid("unexpected table extension end"))
          case _ if s.extensions.nonEmpty => Right(s)
          case 343 if s.header.isEmpty =>
            for
              bounds <- XlsbSheetObjects.range(r, 0)
              id <- r.int(20)
              headers <- r.int(24)
              totals <- r.int(28)
              (name, at) <- nullable(r, 64)
              (display, _) <- nullable(r, at)
              identifier <- name
                .orElse(display)
                .filter(_.nonEmpty)
                .toRight(r.invalid("table has no name"))
            yield s.copy(header =
              Some(
                Header(
                  id.toLong & 0xffffffffL,
                  identifier,
                  display.getOrElse(identifier),
                  bounds,
                  headers != 0,
                  totals != 0
                )
              )
            )
          case _ if s.header.isEmpty => Left(r.invalid("missing table header"))
          case 161 => Right(s.copy(filter = true))
          case 345 => r.int(0).map(n => s.copy(expectedCols = Some(n)))
          case 347 if s.pending.isEmpty =>
            for
              id <- r.int(0)
              func <- r.int(4)
              total <- functions.lift(func).toRight(r.invalid(s"invalid total function $func"))
              (name, at) <- nullable(r, 24)
              (caption, next) <- nullable(r, at)
              (label, _) <- nullable(r, next)
              title <- caption
                .orElse(name)
                .filter(_.nonEmpty)
                .toRight(r.invalid("table column has no caption"))
            yield s.copy(pending =
              Some(Column(TableColumn(id.toLong & 0xffffffffL, title, label, total), func == 9))
            )
          case 352 =>
            for
              table <- s.header.toRight(r.invalid("missing table header"))
              col <- s.pending.toRight(r.invalid("total formula outside table column"))
              _ <- r.byte(0)
              at = ARef.from0(
                table.range.colStart.index0 + s.columns.size,
                table.range.rowEnd.index0
              )
              formula <- decodeFormula(r.payloadBytes.drop(1), at)
            yield s.copy(pending =
              Some(
                col.copy(column =
                  col.column.copy(totalsRowFunction = formula.map(TotalsRowFunction.Custom.apply))
                )
              )
            )
          case 348 =>
            s.pending
              .toRight(r.invalid("missing column start"))
              .map(c => s.copy(columns = s.columns :+ c.column, pending = None))
          case 513 => nullable(r, 2).map((n, _) => s.copy(style = style(n)))
          case 344 => Right(s.copy(ended = true))
          case _ => Right(s)
      }
      .flatMap { s =>
        for
          h <- s.header.toRight(XLError.ParseError(path, "missing table header"))
          _ <- Either.cond(
            s.ended && s.extensions.isEmpty && s.pending.isEmpty && s.expectedCols
              .contains(s.columns.size) && h.range.width == s.columns.size,
            (),
            XLError.ParseError(path, "incomplete table or inconsistent column count")
          )
        yield Parsed(
          h.id,
          TableSpec(
            h.name,
            h.display,
            h.range,
            s.columns,
            h.headers,
            h.totals,
            Option.when(s.filter)(TableAutoFilter(true)),
            s.style
          )
        )
      }

  private def nullable(r: Biff12.Record, at: Int): XLResult[(Option[String], Int)] =
    r.int(at)
      .flatMap(n =>
        if n == -1 then Right(None -> (at + 4))
        else r.string(at, 255).map(s => Some(s) -> (at + 4 + 2 * s.length))
      )

  private def style(s: Option[String]): TableStyle = s match
    case Some(n) if n.startsWith("TableStyleLight") =>
      n.drop(15).toIntOption.map(TableStyle.Light.apply).getOrElse(TableStyle.None)
    case Some(n) if n.startsWith("TableStyleDark") =>
      n.drop(14).toIntOption.map(TableStyle.Dark.apply).getOrElse(TableStyle.None)
    case Some(n) if n.startsWith("TableStyleMedium") =>
      n.drop(16).toIntOption.map(TableStyle.Medium.apply).getOrElse(TableStyle.None)
    case _ => TableStyle.None
