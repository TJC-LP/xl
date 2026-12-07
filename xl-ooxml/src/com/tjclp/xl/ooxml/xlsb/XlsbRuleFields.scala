package com.tjclp.xl.ooxml.xlsb

import java.util.Arrays

import cats.syntax.all.*
import com.tjclp.xl.addressing.{ARef, CellRange, Row, Column}
import com.tjclp.xl.error.{XLError, XLResult}

private[xlsb] object XlsbRuleFields:
  type Decode = (Array[Byte], ARef) => XLResult[Option[String]]
  type Encode = (String, ARef) => XLResult[Array[Byte]]

  def sqref(r: Biff12.Record, at: Int): XLResult[(Vector[CellRange], Int)] =
    for
      count <- r.int(at)
      _ <- Either.cond(
        count > 0 && count <= 65535 && count <= (r.payloadSize - at - 4) / 16,
        (),
        r.invalid("invalid sqref range count")
      )
      ranges <- (0 until count).toVector.traverse(i => XlsbSheetObjects.range(r, at + 4 + i * 16))
    yield ranges -> (at + 4 + count * 16)

  def sqref(p: Biff12Out, ranges: Vector[CellRange]): Unit =
    p.int(ranges.size)
    ranges.foreach { r =>
      p.int(r.rowStart.index0)
      p.int(r.rowEnd.index0)
      p.int(r.colStart.index0)
      p.int(r.colEnd.index0)
    }

  def anchor(rs: Vector[CellRange]): XLResult[ARef] =
    rs.headOption.toRight(XLError.InvalidRange("sqref", "missing range")).flatMap { first =>
      val valid = rs.size <= 65535 && rs.forall(r =>
        r.rowStart.index0 >= 0 && r.colStart.index0 >= 0 && r.rowEnd.index0 <= Row.MaxIndex0 && r.colEnd.index0 <= Column.MaxIndex0
      )
      Either.cond(
        valid,
        rs.drop(1)
          .foldLeft(first.start)((a, r) =>
            ARef.from0(a.col.index0.min(r.colStart.index0), a.row.index0.min(r.rowStart.index0))
          ),
        XLError.InvalidRange("sqref", "range outside XLSB grid")
      )
    }

  def nullable(r: Biff12.Record, at: Int, max: Int): XLResult[(Option[String], Int)] =
    r.int(at)
      .flatMap(n =>
        if n == -1 then Right(None -> (at + 4))
        else r.string(at, max).map(s => Some(s) -> (at + 4 + 2 * s.length))
      )

  def nullable(out: Biff12Out, s: Option[String]): Unit = s.fold(out.int(-1))(out.wideString)

  /** All parsed-formula variants here contain independent token and ancillary byte counts. */
  def formula(r: Biff12.Record, at: Int): XLResult[(Option[Array[Byte]], Int)] =
    for
      cce <- r.int(at)
      _ <- Either.cond(
        cce >= 0 && cce < 16385 && cce <= r.payloadSize - at - 8,
        (),
        r.invalid("invalid formula token size")
      )
      tail = at + 4 + cce
      extra <- r.int(tail)
      _ <- Either.cond(
        extra >= 0 && extra <= r.payloadSize - tail - 4 && (cce > 0 || extra == 0),
        (),
        r.invalid("invalid formula ancillary size")
      )
      end = tail + 4 + extra
    yield Option.when(cce > 0)(Arrays.copyOfRange(r.payloadBytes, at, end)) -> end

  def required(r: Biff12.Record, s: Option[String]): XLResult[String] =
    s.toRight(r.invalid("missing or unmodeled rule formula"))
