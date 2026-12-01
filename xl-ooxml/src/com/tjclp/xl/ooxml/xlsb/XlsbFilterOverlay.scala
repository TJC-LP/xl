package com.tjclp.xl.ooxml.xlsb

import java.util.Arrays

import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.sheets.*
import com.tjclp.xl.styles.Dxf

/**
 * Editing the filter range does not regenerate existing criteria. Typed edits preserve unchanged
 * column blocks and retain sibling sort/extension records verbatim.
 */
private[xl] object XlsbFilterOverlay:
  import XlsbWorksheetSpans.*

  def patch(
    path: String,
    source: Array[Byte],
    before: Option[AutoFilterState],
    after: Option[AutoFilterState],
    dxfIds: Map[Dxf, Int] = Map.empty
  ): XLResult[Array[Byte]] =
    if before == after then Right(source)
    else
      val retained = before.toList.flatMap {
        case AutoFilterState.Filtered(_, columns) =>
          columns.collect {
            case FilterColumn(_, FilterCriteria.ColorFilter(id, _, Some(d)), _, _) => d -> id
          }
        case _ => Nil
      }.toMap ++ dxfIds
      for
        rs <- collect(path, source)
        encoded <- XlsbFilters.write(after, retained)
        effective = after.flatMap(_.rangeOption)
        patches <- (rs.first(161), effective) match
          case (None, None) => Right(Vector.empty)
          case (None, Some(_)) => Right(Vector(rs.insertion(161, encoded)))
          case (Some(begin), None) =>
            rs.after(begin, 162)
              .toRight(begin.invalid("missing filter end"))
              .map(end => Vector(Patch(begin.frameOffset, end.endOffset, Array.emptyByteArray)))
          case (Some(begin), Some(range)) =>
            for
              end <- rs.after(begin, 162).toRight(begin.invalid("missing filter end"))
              _ <- Either.cond(
                begin.payloadSize == 16,
                (),
                begin.invalid("invalid filter range record")
              )
              fields = Biff12Out.encode(p =>
                Vector(
                  range.rowStart.index0,
                  range.rowEnd.index0,
                  range.colStart.index0,
                  range.colEnd.index0
                ).foreach(p.int)
              )
              children <- after match
                case Some(f: AutoFilterState.Filtered) =>
                  columnChanges(path, source, rs, begin, end, before, f, retained)
                case _ =>
                  rs.all(163)
                    .filter(r =>
                      r.frameOffset > begin.frameOffset && r.frameOffset < end.frameOffset
                    )
                    .traverse_ { r =>
                      r.int(0)
                        .flatMap(id =>
                          Either.cond(
                            id >= 0 && id < range.width,
                            (),
                            r.invalid("existing criteria fall outside the resized filter range")
                          )
                        )
                    }
                    .map(_ => Vector.empty)
            yield Vector(frame(begin, fields)) ++ children
        result <- render(path, source, patches)
      yield result

  private def columnChanges(
    path: String,
    bytes: Array[Byte],
    rs: SheetRecords,
    begin: Biff12.Record,
    end: Biff12.Record,
    previous: Option[AutoFilterState],
    next: AutoFilterState.Filtered,
    ids: Map[Dxf, Int]
  ): XLResult[Vector[Patch]] =
    val old =
      previous.collect { case AutoFilterState.Filtered(_, cols) => cols }.getOrElse(Vector.empty)
    val starts =
      rs.all(163).filter(r => r.frameOffset >= begin.endOffset && r.frameOffset < end.frameOffset)
    for
      originals <- starts.traverse { r =>
        for
          id <- r.int(0)
          close <- rs.after(r, 164).toRight(r.invalid("missing filter column end"))
        yield (id, r, close, Arrays.copyOfRange(bytes, r.frameOffset, close.endOffset))
      }
      oldById = old.map(c => c.colId -> c).toMap
      opaque = originals.filterNot(v => oldById.contains(v._1))
      _ <- Either.cond(
        opaque.forall { (id, _, _, _) =>
          id >= 0 && id < next.ref.width && !next.columns.exists(_.colId == id)
        },
        (),
        XLError.UnsupportedCapability(
          "edit XLSB filter criteria",
          path,
          "edit would replace or clip an unmodeled source filter column"
        )
      )
      known = originals.flatMap { (id, r, e, raw) => oldById.get(id).map(c => (c, r, e, raw)) }
      entries <- next.columns.sortBy(_.colId).traverse { c =>
        val exact = known.find(_._1 == c)
        val shifted = known.filter(_._1.copy(colId = c.colId) == c)
        exact.orElse(Option.when(shifted.size == 1)(shifted(0))) match
          case Some((orig, start, _, raw)) =>
            val copy = raw.clone()
            if orig.colId != c.colId then
              le(copy).putInt(start.payloadOffset - start.frameOffset, c.colId)
            Right(copy)
          case None =>
            XlsbFilters.write(Some(AutoFilterState.Filtered(next.ref, Vector(c))), ids).flatMap {
              b =>
                Biff12
                  .foldFrames(path, b, Vector.empty[Biff12.Record])((v, r) => Right(v :+ r))
                  .flatMap { fs =>
                    (fs.find(_.kind == 163), fs.find(_.kind == 164)) match
                      case (Some(s), Some(e)) =>
                        Right(Arrays.copyOfRange(b, s.frameOffset, e.endOffset))
                      case _ => Left(XLError.InvalidWorkbook("missing generated filter column"))
                  }
            }
      }
    yield
      val all = (next.columns.sortBy(_.colId).map(_.colId).zip(entries) ++ opaque.map(
        (id, _, _, raw) => id -> raw
      )).sortBy(_._1).map(_._2)
      val change = originals.zipWithIndex.flatMap { case ((_, s, e, raw), i) =>
        val payload = all.lift(i).getOrElse(Array.emptyByteArray)
        Option.unless(Arrays.equals(raw, payload))(Patch(s.frameOffset, e.endOffset, payload))
      }
      val extra = all.drop(originals.size)
      if extra.isEmpty then change
      else
        val at = originals.lastOption.fold(begin.endOffset)(_._3.endOffset)
        change :+ Patch(at, at, Biff12Out.encode(out => extra.foreach(out.bytes)))
