package com.tjclp.xl.ooxml.xlsb

import cats.syntax.all.*
import com.tjclp.xl.addressing.CellRange
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.sheets.*
import com.tjclp.xl.styles.Dxf

/** Worksheet/table AutoFilter (§2.2.4.4), including typed filter operands and cached thresholds. */
private[xl] object XlsbFilters:
  import XlsbStyleRecords.u16

  private final case class ColumnData(
    id: Int,
    hidden: Boolean,
    button: Boolean,
    start: Int,
    records: Vector[Biff12.Record] = Vector.empty
  )
  final case class Inspection(
    state: Option[AutoFilterState],
    opaqueColumns: Boolean,
    unmodeledColumnIds: Vector[Int] = Vector.empty
  )

  /**
   * The standard column/predicate records are meaningful only inside the active worksheet
   * AutoFilter.
   */
  val modernRecordKinds: Set[Int] = XlsbFilterAlternates.kinds
  val columnRecordKinds: Set[Int] = (163 to 175).toSet

  def read(
    path: String,
    bytes: Array[Byte],
    dxfs: Vector[Option[Dxf]] = Vector.empty,
    filterPart: Boolean = false
  ): XLResult[Inspection] =
    final case class State(
      range: Option[CellRange] = None,
      active: Boolean = false,
      col: Option[ColumnData] = None,
      columns: Vector[FilterColumn] = Vector.empty,
      opaque: Vector[Int] = Vector.empty
    )
    Biff12
      .fold(
        path,
        bytes,
        if filterPart then 161 else 129,
        if filterPart then 162 else 130,
        State()
      ) { (s, r) =>
        r.kind match
          case 161 if s.range.isEmpty =>
            XlsbSheetObjects.range(r, 0).map(v => s.copy(range = Some(v), active = true))
          case 163 if s.active && s.col.isEmpty =>
            for
              id <- r.int(0); flags <- r.u16(4)
              _ <- Either.cond(
                s.range.exists(range => id >= 0 && id < range.width),
                (),
                r.invalid("filter column outside range")
              )
            yield s
              .copy(col = Some(ColumnData(id, (flags & 1) != 0, (flags & 2) == 0, r.endOffset)))
          case 164 if s.active =>
            s.col.toRight(r.invalid("missing filter column start")).flatMap { c =>
              // Unknown future/alternate-content records are preserved by retaining the source filter.
              val contiguous = c.records.foldLeft(c.start)((pos, f) =>
                if pos == f.frameOffset then f.endOffset else -1
              ) == r.frameOffset
              val decoded =
                if contiguous && !c.records.exists(XlsbFilterAlternates.isModern) then
                  criterion(c.records, dxfs)
                else
                  XlsbFilterAlternates.decode(
                    path,
                    java.util.Arrays.copyOfRange(bytes, c.start, r.frameOffset),
                    dxfs
                  )
              decoded.map(k =>
                s.copy(
                  col = None,
                  columns = s.columns ++ k.map(FilterColumn(c.id, _, c.hidden, c.button)).toList,
                  opaque = if k.isEmpty then s.opaque :+ c.id else s.opaque
                )
              )
            }
          case 162 if s.active && s.col.isEmpty => Right(s.copy(active = false))
          case 161 | 162 | 163 | 164 if s.active => Left(r.invalid("invalid AutoFilter nesting"))
          case _ if s.col.nonEmpty =>
            Right(s.copy(col = s.col.map(c => c.copy(records = c.records :+ r))))
          case k if s.active && columnRecordKinds(k) =>
            Left(r.invalid("filter criterion outside a column"))
          case _ => Right(s)
      }
      .flatMap { s =>
        Either.cond(
          !s.active && s.col.isEmpty && (s.columns
            .map(_.colId) ++ s.opaque).distinct.size == s.columns.size + s.opaque.size,
          Inspection(
            s.range.map(r =>
              if s.columns.isEmpty then AutoFilterState.Ranged(r)
              else AutoFilterState.Filtered(r, s.columns)
            ),
            s.opaque.nonEmpty,
            s.opaque
          ),
          XLError.ParseError(path, "incomplete filter or duplicate filter column")
        )
      }

  private def decimal(r: Biff12.Record, at: Int): XLResult[BigDecimal] =
    r.double(at)
      .flatMap(v =>
        Either.cond(v.isFinite, BigDecimal.decimal(v), r.invalid("non-finite filter value"))
      )

  private[xlsb] def criterion(
    frames: Vector[Biff12.Record],
    dxfs: Vector[Option[Dxf]],
    modern: Boolean = false
  ): XLResult[Option[FilterCriteria]] =
    frames match
      case Vector() => Right(Some(FilterCriteria.All))
      case Vector(r) if r.kind == 170 =>
        for
          flags <- r.byte(0); v <- decimal(r, 1);
          applied <- if (flags & 4) != 0 then decimal(r, 9).map(Some(_)) else Right(None)
        yield Some(FilterCriteria.Top10(v, (flags & 1) != 0, (flags & 2) != 0, applied))
      case Vector(r) if r.kind == 171 =>
        for
          code <- r.int(0);
          kind <- dynamic(code).toRight(r.invalid(s"invalid dynamic filter $code"));
          flags <- r.byte(4)
          v <- if (flags & 1) != 0 then decimal(r, 5).map(Some(_)) else Right(None)
          max <-
            if (flags & 1) != 0 && code >= 8 && code <= 23 then decimal(r, 13).map(Some(_))
            else Right(None)
        yield Some(FilterCriteria.Dynamic(kind, v, max))
      case Vector(r) if r.kind == 168 =>
        for
          id <- r.int(0); fill <- r.int(4)
          _ <- Either.cond(
            id >= 0 && (fill == 0 || fill == 1),
            (),
            r.invalid("invalid color filter")
          )
        yield Some(FilterCriteria.ColorFilter(id, fill == 1, dxfs.lift(id).flatten))
      case Vector(r) if r.kind == (if modern then 1181 else 169) =>
        for
          kind <- r.int(0); id <- r.int(4)
          icon <- (if kind == -1 then Some(FilterIconSet.NoIcons)
                   else FilterIconSet.values.lift(kind).filterNot(_ == FilterIconSet.NoIcons))
            .toRight(r.invalid("invalid filter icon set"))
        yield Some(FilterCriteria.IconFilter(icon, id))
      case start +: middle :+ end
          if start.kind == 165 && end.kind == 166 && middle
            .forall(r => r.kind == (if modern then 1177 else 167) || r.kind == 175) =>
        for
          blank <- start.int(0)
          _ <- Either.cond(blank == 0 || blank == 1, (), start.invalid("invalid filter blank flag"))
          values <- middle
            .filter(_.kind == (if modern then 1177 else 167))
            .traverse(_.string(0, 32767))
          dates <- middle.filter(_.kind == 175).traverse(date)
        yield Some(FilterCriteria.Values(values, blank != 0, dates))
      case start +: middle :+ end
          if start.kind == (if modern then 1178
                            else 172) && end.kind == 173 && middle.size <= 2 && middle.forall(
            _.kind == (if modern then 1180 else 174)
          ) =>
        for
          combined <- start.int(0)
          _ <- Either.cond(
            combined == 0 || combined == 1,
            (),
            start.invalid("invalid custom-filter conjunction")
          )
          filters <- middle.traverse(custom)
        yield Some(FilterCriteria.Custom(filters, combined == 0))
      case _ => Right(None)

  private def dynamic(code: Int) = if code >= 0 && code <= 2 then
    DynamicFilterKind.values.lift(code)
  else if code >= 8 then DynamicFilterKind.values.lift(code - 5)
  else None
  private def date(r: Biff12.Record) = for
    y <- r.u16(0); m <- r.u16(2); d <- r.int(4); h <- r.u16(8); min <- r.u16(10); s <- r.u16(12)
    id <- r.int(20);
    part <- FilterDatePart.values.lift(id).toRight(r.invalid("invalid date grouping"))
    value = FilterDateGroup(
      part,
      y,
      if id >= 1 then m else 1,
      if id >= 2 then d else 1,
      if id >= 3 then h else 0,
      if id >= 4 then min else 0,
      if id >= 5 then s else 0
    )
    _ <- Either.cond(validDate(value), (), r.invalid("invalid date group fields"))
  yield value

  private def validDate(d: FilterDateGroup): Boolean =
    d.year >= 0 && d.year <= 9999 && d.month >= 1 && d.month <= 12 && d.day >= 1 && d.day <= 31 &&
      d.hour >= 0 && d.hour <= 23 && d.minute >= 0 && d.minute <= 59 && d.second >= 0 && d.second <= 59

  private def custom(r: Biff12.Record) = for
    typ <- r.byte(0); op <- r.byte(1);
    cmp <- FilterCompareOp.values
      .lift(op - 1)
      .toRight(r.invalid("invalid custom filter comparison"))
    _ <- r.byte(9)
    v <- typ match
      case 4 => decimal(r, 2).map(FilterOperand.Number.apply)
      case 6 => r.string(10, 32767).map(FilterOperand.Text.apply)
      case 8 =>
        r.byte(2)
          .flatMap(b =>
            Either.cond(b <= 1, FilterOperand.Bool(b != 0), r.invalid("invalid Boolean criterion"))
          )
      case 12 => Right(FilterOperand.Blanks)
      case 14 => Right(FilterOperand.NonBlanks)
      case _ => Left(r.invalid("invalid custom filter operand"))
  yield CustomFilter(cmp, v)

  def write(
    state: Option[AutoFilterState],
    dxfIds: Map[Dxf, Int] = Map.empty
  ): XLResult[Array[Byte]] =
    state match
      case None | Some(AutoFilterState.Remove) => Right(Array.emptyByteArray)
      case Some(AutoFilterState.Ranged(r)) => encode(r, Vector.empty, dxfIds)
      case Some(AutoFilterState.Filtered(r, columns)) => encode(r, columns, dxfIds)

  private def encode(
    ref: CellRange,
    cols: Vector[FilterColumn],
    ids: Map[Dxf, Int]
  ): XLResult[Array[Byte]] = for
    _ <- XlsbRuleFields.anchor(Vector(ref))
    _ <- Either.cond(
      cols.distinctBy(_.colId).size == cols.size && cols.forall(c =>
        c.colId >= 0 && c.colId < ref.width
      ),
      (),
      XLError.InvalidWorkbook("invalid filter column index")
    )
    records <- cols.sortBy(_.colId).traverse(c => writeCriterion(c.criterion, ids).map(c -> _))
  yield Biff12Out.encode { out =>
    out.record(
      161,
      Biff12Out.encode { p =>
        Vector(ref.rowStart.index0, ref.rowEnd.index0, ref.colStart.index0, ref.colEnd.index0)
          .foreach(p.int)
      }
    )
    records.foreach { (c, k) =>
      out.record(
        163,
        Biff12Out.encode { p =>
          p.int(c.colId);
          p.short((if c.hiddenButton then 1 else 0) | (if c.showButton then 0 else 2))
        }
      )
      out.bytes(k); out.record(164)
    }
    out.record(162)
  }

  private[xlsb] def writeCriterion(
    k: FilterCriteria,
    ids: Map[Dxf, Int],
    modern: Boolean = false
  ): XLResult[Array[Byte]] =
    def valid(b: Boolean, msg: String)(write: Biff12Out => Unit): XLResult[Array[Byte]] =
      Either.cond(b, Biff12Out.encode(write), XLError.InvalidWorkbook(msg))
    k match
      case v if !modern && FilterCriteria.requiresOffice2010(v) =>
        XlsbFilterAlternates.write(v, None, ids)
      case FilterCriteria.Alternate(primary, fallback) =>
        XlsbFilterAlternates.write(primary, fallback, ids)
      case FilterCriteria.All => Right(Array.emptyByteArray)
      case FilterCriteria.Values(values, blank, dates) =>
        valid(
          values.forall(s => s.nonEmpty && s.length <= (if modern then 32767 else 255)) && dates
            .forall(validDate),
          "invalid values filter"
        ) { out =>
          out.record(165, Biff12Out.encode { p => p.int(if blank then 1 else 0); p.int(0) })
          values.foreach(s =>
            out.record(if modern then 1177 else 167, Biff12Out.encode(_.wideString(s)))
          )
          dates.foreach(d =>
            out.record(
              175,
              Biff12Out.encode { p =>
                p.short(d.year); p.short(d.month); p.int(d.day); p.short(d.hour); p.short(d.minute);
                p.short(d.second); p.short(0); p.int(0); p.int(d.by.ordinal)
              }
            )
          )
          out.record(166)
        }
      case FilterCriteria.Custom(filters, and) =>
        valid(
          filters.nonEmpty && filters.size <= 2 && filters.forall(_.value match
            case FilterOperand.Text(s) => s.length <= (if modern then 32767 else 255);
            case FilterOperand.Number(n) => n.toDouble.isFinite;
            case _ => true),
          "invalid custom filter"
        ) { out =>
          out.record(if modern then 1178 else 172, Biff12Out.encode(_.int(if and then 0 else 1)))
          filters.foreach(f =>
            out.record(
              if modern then 1180 else 174,
              Biff12Out.encode { p =>
                val typ = f.value match
                  case FilterOperand.Number(_) => 4;
                  case FilterOperand.Text(_) => 6;
                  case FilterOperand.Bool(_) => 8;
                  case FilterOperand.Blanks => 12;
                  case FilterOperand.NonBlanks => 14
                p.byte(typ); p.byte(1 + f.operator.ordinal)
                f.value match
                  case FilterOperand.Number(n) => p.double(n.toDouble)
                  case FilterOperand.Bool(b) => p.long(if b then 1 else 0)
                  case FilterOperand.Text(s) => p.long(0); p.wideString(s)
                  case _ => p.long(0)
              }
            )
          )
          out.record(173)
        }
      case FilterCriteria.Top10(n, top, pct, applied) =>
        valid(
          n.toDouble.isFinite && applied.forall(_.toDouble.isFinite),
          "invalid top-ten filter"
        ) { out =>
          out.record(
            170,
            Biff12Out.encode { p =>
              p.byte(
                (if top then 1 else 0) | (if pct then 2 else 0) | (if applied.nonEmpty then 4
                                                                   else 0)
              );
              p.double(n.toDouble); p.double(applied.fold(0.0)(_.toDouble))
            }
          )
        }
      case FilterCriteria.Dynamic(t, v, max) =>
        valid(
          v.forall(_.toDouble.isFinite) && max.forall(_.toDouble.isFinite),
          "invalid dynamic filter"
        ) { out =>
          out.record(
            171,
            Biff12Out.encode { p =>
              p.int(if t.ordinal <= 2 then t.ordinal else t.ordinal + 5);
              p.byte(if v.nonEmpty || max.nonEmpty then 1 else 0);
              p.double(v.fold(0.0)(_.toDouble)); p.double(max.fold(0.0)(_.toDouble))
            }
          )
        }
      case FilterCriteria.ColorFilter(id, fill, dxf) =>
        val chosen = dxf.fold(Option.when(id >= 0 && ids.valuesIterator.contains(id))(id))(ids.get)
        chosen
          .toRight(XLError.StyleError("color filter refers to a missing differential style"))
          .map(n =>
            Biff12Out.encode(
              _.record(168, Biff12Out.encode { p => p.int(n); p.int(if fill then 1 else 0) })
            )
          )
      case FilterCriteria.IconFilter(set, id) =>
        valid(id >= -1 && id <= 4, "invalid icon filter") { out =>
          out.record(
            if modern then 1181 else 169,
            Biff12Out.encode { p =>
              p.int(if set == FilterIconSet.NoIcons then -1 else set.ordinal); p.int(id)
            }
          )
        }
