package com.tjclp.xl.ooxml.xlsb

import java.util.Locale
import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.tables.TableSpec

/**
 * Reconcile local pivot cache worksheet sources when their backing table is renamed or converted to
 * an ordinary range. External and unrelated defined-name sources remain untouched.
 */
private[xlsb] object XlsbPivotTableSources:
  final case class Change(before: TableSpec, after: Option[TableSpec])
  def patch(
    path: String,
    bytes: Array[Byte],
    sheet: String,
    changes: Vector[Change]
  ): XLResult[Option[Array[Byte]]] =
    val names = changes
      .flatMap(c =>
        Vector(c.before.name, c.before.displayName).map(s => s.toLowerCase(Locale.ROOT) -> c)
      )
      .toMap
    for
      structure <- Biff12.foldFrames(
        path,
        bytes,
        (List.empty[Int], false, false, Vector.empty[Biff12.Record])
      ) { case ((extensions, started, done, records), r) =>
        r.kind match
          case _ if done => Left(r.invalid("data following pivot cache definition"))
          case 35 | 37 => Right(((r.kind + 1) :: extensions, started, false, records))
          case 36 | 38 =>
            extensions match
              case expected :: rest if expected == r.kind => Right((rest, started, false, records))
              case _ => Left(r.invalid("unexpected pivot extension end"))
          case _ if extensions.nonEmpty => Right((extensions, started, false, records))
          case 179 if !started => Right((Nil, true, false, records))
          case _ if !started => Left(r.invalid("missing pivot cache definition"))
          case 187 => Right((Nil, true, false, records :+ r))
          case 180 => Right((Nil, true, true, records))
          case _ => Right((Nil, true, false, records))
      }
      _ <- Either.cond(
        structure._3,
        (),
        XLError.ParseError(path, "incomplete pivot cache definition")
      )
      edits <- structure._4
        .traverse { r =>
          for
            flag <- r.byte(0); builtin <- r.byte(1); loc <- r.byte(2)
            change <-
              if (flag & 1) == 0 || (builtin & 1) != 0 || (loc & 1) != 0 then Right(None)
              else
                for
                  scope <- if (loc & 2) != 0 then r.string(3, 31).map(Some(_)) else Right(None)
                  at = 3 + scope.fold(0)(s => 4 + s.length * 2)
                  sourceName <- r.string(at, 255)
                  candidate = names
                    .get(sourceName.toLowerCase(Locale.ROOT))
                    .filter(_ => scope.forall(_.equalsIgnoreCase(sheet)))
                  patch <- candidate.traverse(c => rewrite(path, r, at, sourceName, c, sheet))
                yield patch.flatten
          yield change
        }
        .map(_.flatten)
      result <-
        if edits.isEmpty then Right(None)
        else XlsbWorksheetSpans.render(path, bytes, edits).map(Some(_))
    yield result

  private def rewrite(
    path: String,
    r: Biff12.Record,
    nameAt: Int,
    name: String,
    c: Change,
    sheet: String
  ): XLResult[Option[XlsbWorksheetSpans.Patch]] = c.after match
    case Some(table)
        if table.columns.map(c => (c.id, c.name)) != c.before.columns.map(c => (c.id, c.name)) =>
      Left(
        XLError.UnsupportedCapability(
          "edit pivot source table schema",
          path,
          "cached fields and pivot field IDs must be remapped"
        )
      )
    case Some(table) =>
      val desired =
        if name.equalsIgnoreCase(c.before.displayName) then table.displayName else table.name
      val raw = r.payloadBytes
      Right(
        Option.unless(desired == name)(
          XlsbWorksheetSpans.frame(
            r,
            raw.take(nameAt) ++ Biff12Out.encode(_.wideString(desired)) ++ raw.drop(
              nameAt + 4 + 2 * name.length
            )
          )
        )
      )
    case None =>
      val t = c.before
      val bottom = t.range.rowEnd.index0 - (if t.showTotalsRow then 1 else 0)
      Either.cond(
        t.showHeaderRow && bottom >= t.range.rowStart.index0,
        Some(
          XlsbWorksheetSpans.frame(
            r,
            Biff12Out.encode { p =>
              p.byte(0); p.byte(0); p.byte(2); p.wideString(sheet)
              Vector(
                t.range.rowStart.index0,
                bottom,
                t.range.colStart.index0,
                t.range.colEnd.index0
              ).foreach(p.int)
            }
          )
        ),
        XLError.UnsupportedCapability(
          "remove table used by a pivot",
          path,
          "pivot source has no cell header row"
        )
      )
