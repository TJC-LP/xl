package com.tjclp.xl.ooxml.xlsb

import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.sheets.FilterCriteria
import com.tjclp.xl.styles.Dxf

/** Office 2010 ACFILTERCONTENT. Keep the alternative for the original Excel 2007 reader. */
private[xlsb] object XlsbFilterAlternates:
  import XlsbStyleRecords.u16
  val kinds = Set(1177, 1178, 1180, 1181)
  def isModern(r: Biff12.Record): Boolean = kinds(r.kind)
  def decode(
    path: String,
    data: Array[Byte],
    dxfs: Vector[Option[Dxf]]
  ): XLResult[Option[FilterCriteria]] =
    type Frames = Vector[Biff12.Record]
    def group(rs: Frames, modern: Boolean): Option[(Frames, Frames)] = for
      head <- rs.headOption if head.kind == 37 && head.payloadSize == 6
      count <- head.u16(0).toOption if count == 1
      version <- head.u16(2).toOption
      bits <- head.u16(4).toOption
      if (if modern then version >= 0xe00 && version < 0xf00 && bits == 0x8000
          else version >= 0xc00 && version < 0xd00 && bits == 0)
      end = rs.indexWhere(_.kind == 38) if end >= 1
    yield rs.slice(1, end) -> rs.drop(end + 1)
    def layout(rs: Frames): Option[(Frames, Frames)] =
      val advanced = group(rs, true).orElse {
        // ACCUSTOMFILTER may be present without the opening alternative-content header.
        Option.when(rs.headOption.exists(_.kind == 1178) && rs.exists(_.kind == 173)) {
          val end = rs.indexWhere(_.kind == 173)
          rs.take(end + 1) -> rs.drop(end + 1)
        }
      }
      advanced.flatMap { (primary, rest) =>
        if rest.isEmpty then Some(primary -> Vector.empty)
        else
          group(rest, false).collect {
            case (fallback, remaining) if remaining.isEmpty => primary -> fallback
          }
      }
    Biff12.foldFrames(path, data, Vector.empty[Biff12.Record])((a, r) => Right(a :+ r)).flatMap {
      rs =>
        layout(rs) match
          case Some((a, b)) if a.exists(isModern) =>
            for
              primary <- XlsbFilters.criterion(a, dxfs, true)
              legacy <-
                if b.isEmpty then Right(None)
                else
                  XlsbFilters
                    .criterion(b, dxfs)
                    .map(_.collect { case f: FilterCriteria.Custom => f })
            yield primary
              .filter(_ => b.isEmpty || legacy.isDefined)
              .map(p => FilterCriteria.Alternate(p, legacy))
          case _ => Right(None)
    }

  def write(
    primary: FilterCriteria,
    fallback: Option[FilterCriteria.Custom],
    ids: Map[Dxf, Int]
  ): XLResult[Array[Byte]] =
    val supported = primary match
      case FilterCriteria.Values(_, _, ds) => ds.isEmpty
      case _: FilterCriteria.IconFilter | _: FilterCriteria.Custom => true
      case _ => false
    for
      _ <- Either.cond(
        supported && !fallback.exists(FilterCriteria.requiresOffice2010),
        (),
        XLError.InvalidWorkbook("unsupported Office 2010 filter choice")
      )
      a <- XlsbFilters.writeCriterion(primary, ids, true)
      b <- fallback.traverse(v => XlsbFilters.writeCriterion(v, ids))
    yield Biff12Out.encode { out =>
      def header(ver: Int, product: Int) =
        out.record(37, Biff12Out.encode(p => { p.short(1); p.short(ver); p.short(product) }))
      primary match
        case _: FilterCriteria.Custom => out.bytes(a)
        case _ => header(0xe02, 0x8000); out.bytes(a); out.record(38)
      header(0xc00, 0); b.foreach(out.bytes); out.record(38)
    }
