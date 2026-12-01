package com.tjclp.xl.io.streaming

import java.io.InputStream
import scala.collection.mutable
import scala.util.boundary, boundary.break
import cats.syntax.all.*

import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row, SheetName}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.Biff12
import com.tjclp.xl.workbooks.DataSourceCatalog.*

/**
 * Stream only pivot/cache/connection metadata records. Never inflate the pivot cache records part.
 */
private[io] object DataSourceRecords:
  private def scan(
    path: String,
    in: InputStream,
    cfg: ReaderConfig,
    begin: Int,
    end: Int,
    keep: Set[Int]
  )(consume: Biff12.Record => XLResult[Unit]): XLResult[Unit] =
    scanAt(path, in, cfg, begin, end, keep)((_, r) => consume(r))

  private def scanAt(
    path: String,
    in: InputStream,
    cfg: ReaderConfig,
    begin: Int,
    end: Int,
    keep: Set[Int]
  )(consume: (Long, Biff12.Record) => XLResult[Unit]): XLResult[Unit] = boundary:
    val input = new XlsbRecordInput(path, in, cfg, begin, allowLeadingExtensions = true)
    def take[A](a: XLResult[A]) = a.fold(e => break(Left(e)), identity)
    while true do
      take(input.next()) match
        case None => break(Left(XLError.ParseError(path, s"missing end record $end")))
        case Some(h) if h.kind == end =>
          take(input.discard(h))
          break(
            Either.cond(
              input.atEnd,
              (),
              XLError.ParseError(path, "records after closing delimiter")
            )
          )
        case Some(h) if keep(h.kind) =>
          val pos = input.position; take(consume(pos, take(input.read(h))))
        case Some(h) => take(input.discard(h))
    Right(())

  private def uint(n: Int): Long = java.lang.Integer.toUnsignedLong(n)
  private def range(r: Biff12.Record, at: Int): XLResult[CellRange] = for
    r0 <- r.int(at); r1 <- r.int(at + 4); c0 <- r.int(at + 8); c1 <- r.int(at + 12)
    _ <- Either.cond(
      r0 >= 0 && r0 <= r1 && r1 <= Row.MaxIndex0 && c0 >= 0 && c0 <= c1 && c1 <= Column.MaxIndex0,
      (),
      r.invalid("invalid pivot range")
    )
  yield CellRange(ARef.from0(c0, r0), ARef.from0(c1, r1))

  def cacheRefs(path: String, bytes: Array[Byte]): XLResult[Vector[(Long, String)]] =
    Biff12.fold(path, bytes, 131, 132, Vector.empty[(Long, String)]) { (acc, r) =>
      if r.kind != 386 then Right(acc)
      else (r.int(0), r.string(4, 255)).mapN((id, rid) => acc :+ (uint(id) -> rid))
    }

  def pivot(
    path: String,
    sheet: SheetName,
    in: InputStream,
    cfg: ReaderConfig
  ): XLResult[PivotTable] =
    var info = Option.empty[(String, Long, Boolean)]
    var location = Option.empty[CellRange]
    scan(path, in, cfg, 280, 315, Set(280, 314)) { r =>
      if r.kind == 314 then range(r, 0).map(v => location = Some(v))
      else
        (r.string(32, cfg.maxStringLength), r.int(28), r.byte(1)).mapN((name, id, b) =>
          info = Some((name, uint(id), (b & 4) == 0))
        )
    }.flatMap { _ =>
      for
        (name, id, fields) <- info.toRight(XLError.ParseError(path, "missing pivot table header"))
        bounds <- location.toRight(XLError.ParseError(path, "missing pivot output range"))
      yield PivotTable(name, sheet, id, bounds, fields, path)
    }

  def cache(
    id: Long,
    path: String,
    in: InputStream,
    cfg: ReaderConfig,
    records: Option[String]
  ): XLResult[PivotCache] =
    var source = Option.empty[Source]
    var header = Option.empty[(Option[Long], Boolean, Boolean)]
    val fields = Vector.newBuilder[String]
    scan(path, in, cfg, 179, 180, Set(179, 185, 187, 183)) { r =>
      r.kind match
        case 179 =>
          (r.int(17), r.byte(3)).mapN((n, f) =>
            header = Some((Option.when((f & 1) != 0)(uint(n)), (f & 4) != 0, (f & 16) != 0))
          )
        case 185 =>
          (r.int(0), r.int(4)).mapN { (k, conn) =>
            val kind = Map(0 -> "worksheet", 1 -> "external", 2 -> "consolidation", 3 -> "scenario")
              .getOrElse(k, s"source-$k")
            source = Some(Source(kind, connectionId = Option.when(conn != 0)(uint(conn))))
          }
        case 187 =>
          for
            named <- r.byte(0)
            flags <- r.byte(2)
            sh <- if (flags & 2) != 0 then r.string(3, 31).map(Some(_)) else Right(None)
            skip = 3 + sh.fold(0)(x => 4 + 2 * x.length)
            rel <- if (flags & 1) != 0 then r.string(skip, 255).map(Some(_)) else Right(None)
            at = skip + rel.fold(0)(x => 4 + 2 * x.length)
            selector <-
              if (named & 1) != 0 then
                r.string(at, cfg.maxStringLength).map(n => Source("worksheet", sh, name = Some(n)))
              else range(r, at).map(r => Source("worksheet", sh, range = Some(r)))
          yield source = Some(selector)
        case _ => r.string(20, cfg.maxStringLength).map(n => { fields += n; () })
    }.flatMap { _ =>
      for
        (n, refresh, enabled) <- header.toRight(XLError.ParseError(path, "missing cache header"))
        src <- source.toRight(XLError.ParseError(path, "missing pivot cache source"))
      yield PivotCache(id, src, fields.result(), n, refresh, enabled, path, records)
    }

  def connections(path: String, in: InputStream, cfg: ReaderConfig): XLResult[Vector[Connection]] =
    val values = Vector.newBuilder[Connection]
    scan(path, in, cfg, 429, 430, Set(201)) { r =>
      for
        interval <- (r.byte(4), r.byte(5)).mapN((a, b) => a | (b << 8))
        flags <- r.byte(6); strings <- r.byte(8); typ <- r.int(10); id <- r.int(18)
        at <- List(1, 2, 4).foldM(23)((at, flag) =>
          if (strings & flag) == 0 then Right(at)
          else r.string(at, cfg.maxStringLength).map(s => at + 4 + 2 * s.length)
        )
        name <- r.string(at, cfg.maxStringLength)
      yield {
        values += Connection(
          uint(id),
          name,
          uint(typ),
          (flags & 0x20) != 0,
          (flags & 0x10) != 0,
          interval,
          path
        );
        ()
      }
    }.map(_ => values.result())

  /** Physical byte to patch in an otherwise untouched BIFF12 part. */
  final case class Bit(offset: Long, mask: Int, on: Boolean)

  def changes(
    path: String,
    in: InputStream,
    cfg: ReaderConfig,
    edits: Vector[Edit]
  ): XLResult[Vector[Bit]] =
    val result = Vector.newBuilder[Bit]
    val (begin, end, kind) = edits.headOption match
      case Some(_: Edit.CacheRefreshOnOpen) => (179, 180, 179)
      case Some(_: Edit.PivotFieldList) => (280, 315, 280)
      case _ => (429, 430, 201)
    scanAt(path, in, cfg, begin, end, Set(kind)) { (position, r) =>
      val plan: XLResult[Option[(Int, Int, Boolean)]] = kind match
        case 179 => Right(edits.collectFirst { case Edit.CacheRefreshOnOpen(_, on) => (3, 4, on) })
        case 280 => Right(edits.collectFirst { case Edit.PivotFieldList(_, _, on) => (1, 4, !on) })
        case _ =>
          r.int(18)
            .map(i =>
              edits.collectFirst {
                case Edit.ConnectionRefreshOnOpen(id, on) if id == uint(i) => (6, 32, on)
              }
            )
      plan.flatMap(_.traverse { (at, mask, on) =>
        r.byte(at).map { old =>
          if ((old & mask) != 0) != on then result += Bit(position + at, mask, on)
        }
      }.map(_ => ()))
    }.map(_ => result.result().sortBy(_.offset))
