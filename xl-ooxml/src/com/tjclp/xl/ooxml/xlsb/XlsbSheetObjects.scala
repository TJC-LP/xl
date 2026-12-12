package com.tjclp.xl.ooxml.xlsb

import cats.syntax.all.*
import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.cells.{CellValue, Comment, Hyperlink}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{OoxmlComment, OoxmlComments, Relationships, XmlUtil, XlsxReader}
import com.tjclp.xl.richtext.RichText
import com.tjclp.xl.sheets.{RangeHyperlink, Sheet}
import com.tjclp.xl.styles.font.Font

/**
 * Sheet-owned OPC references in MS-XLSB worksheet, comment and drawing parts. Display and tooltip
 * strings remain available even though the domain's Hyperlink models only its target.
 */
private[xl] object XlsbSheetObjects:
  final case class Link(
    range: CellRange,
    relId: String,
    location: String,
    tooltip: String,
    display: String
  )
  final case class References(
    links: Vector[Link] = Vector.empty,
    drawing: Option[String] = None,
    tables: Vector[String] = Vector.empty
  )

  def references(path: String, bytes: Array[Byte]): XLResult[References] =
    Biff12.fold(path, bytes, 129, 130, References()) { (state, r) =>
      r.kind match
        case 494 =>
          for
            target <- range(r, 0)
            encoded <- XlsbRuleFields.nullable(r, 16, 255)
            (relationship, next) = encoded
            loc <- r.string(next, 2083)
            // Some native producers use the null RelID sentinel for a workbook-local link.
            _ <- Either.cond(
              relationship.isDefined || loc.nonEmpty,
              (),
              r.invalid("null hyperlink relationship without a local destination")
            )
            tipAt = next + 4 + 2 * loc.length
            tip <- r.string(tipAt, 255)
            caption <- r.string(tipAt + 4 + 2 * tip.length, 32767)
          yield state.copy(links =
            state.links :+ Link(target, relationship.getOrElse(""), loc, tip, caption)
          )
        case 550 =>
          for
            id <- r.string(0, 255)
            _ <- Either.cond(
              id.nonEmpty && state.drawing.isEmpty,
              (),
              r.invalid("invalid drawing relationship")
            )
          yield state.copy(drawing = Some(id))
        case 661 => r.string(0, 255).map(id => state.copy(tables = state.tables :+ id))
        case _ => Right(state)
    }

  def withHyperlinks(
    path: String,
    sheet: Sheet,
    refs: References,
    relationships: Relationships
  ): XLResult[Sheet] =
    val rels = relationships.relationships.iterator.map(r => r.id -> r).toMap
    refs.links.foldM(sheet) { (s, link) =>
      val target =
        if link.relId.isEmpty then Right(link.location)
        else
          rels
            .get(link.relId)
            .filter(r => r.`type` == XmlUtil.relTypeHyperlink)
            .toRight(XLError.ParseError(path, s"missing hyperlink relationship ${link.relId}"))
            .map(r =>
              if link.location.isEmpty then r.target
              else r.target.takeWhile(_ != '#') + "#" + link.location
            )
      target.map { t =>
        val h = Hyperlink(t)
        if link.range.start == link.range.end then s.setHyperlink(link.range, h)
        else
          val cleared = s.removeHyperlinks(link.range)
          val ranged = RangeHyperlink(
            link.range,
            h,
            Option.when(link.tooltip.nonEmpty)(link.tooltip),
            Option.when(link.display.nonEmpty)(link.display)
          )
          cleared.copy(rangeHyperlinks = cleared.rangeHyperlinks :+ ranged)
      }
    }

  private[xlsb] def range(r: Biff12.Record, offset: Int): XLResult[CellRange] = for
    r0 <- r.int(offset)
    r1 <- r.int(offset + 4)
    c0 <- r.int(offset + 8)
    c1 <- r.int(offset + 12)
    _ <- Either.cond(
      r0 >= 0 && r0 <= r1 && r1 <= Row.MaxIndex0 && c0 >= 0 && c0 <= c1 && c1 <= Column.MaxIndex0,
      (),
      r.invalid("invalid worksheet range")
    )
  yield CellRange(ARef.from0(c0, r0), ARef.from0(c1, r1))

  def readComments(
    path: String,
    bytes: Array[Byte],
    fonts: Vector[Font],
    limit: Int,
    runProperties: Vector[Option[String]] = Vector.empty
  ): XLResult[Map[ARef, Comment]] =
    rawComments(path, bytes, fonts, limit, runProperties).flatMap { notes =>
      val authors = notes.authors.map(a => if a.trim.isEmpty then "" else a)
      XlsxReader.convertToDomainComments(notes.copy(authors = authors), path)
    }

  /** BrtBeginComment and BrtCommentText are decoded identically by full and targeted reads. */
  def commentHeader(r: Biff12.Record, authorCount: Int): XLResult[(ARef, Int)] =
    for
      id <- r.int(0)
      _ <- Either.cond(id >= 0 && id < authorCount, (), r.invalid(s"missing comment author $id"))
      ref <- range(r, 4)
      _ <- Either.cond(ref.start == ref.end, (), r.invalid("invalid or duplicate comment cell"))
    yield ref.start -> id

  def commentText(
    r: Biff12.Record,
    fonts: Vector[Font],
    limit: Int,
    runProperties: Vector[Option[String]]
  ): XLResult[RichText] =
    XlsbRichString.read(r, 0, fonts, limit, runProperties).flatMap { decoded =>
      decoded.value match
        case CellValue.Text(t) => Right(RichText.plain(t))
        case CellValue.RichText(t) => Right(t)
        case _ => Left(r.invalid("invalid comment text"))
    }

  /** Stored authors, note bodies, formatting and revision identifiers for package conversion. */
  def rawComments(
    path: String,
    bytes: Array[Byte],
    fonts: Vector[Font],
    limit: Int,
    runProperties: Vector[Option[String]]
  ): XLResult[OoxmlComments] =
    final case class Item(ref: ARef, authorId: Int, text: Option[RichText], uid: Option[String])
    final case class State(
      authors: Vector[String] = Vector.empty,
      pending: Option[Item] = None,
      notes: Vector[OoxmlComment] = Vector.empty,
      seen: Set[ARef] = Set.empty
    )
    for
      ids <- XlsbStyleUids.read(path, bytes, 635)
      state <- Biff12.fold(path, bytes, 628, 629, State()) { (s, r) =>
        r.kind match
          case 632 => r.string(0, 54).map(author => s.copy(authors = s.authors :+ author))
          case 635 if s.pending.isEmpty =>
            for
              (ref, id) <- commentHeader(r, s.authors.size)
              _ <- Either.cond(!s.seen(ref), (), r.invalid("invalid or duplicate comment cell"))
              _ <- r.byte(
                35
              ) // validate the fixed-length payload, including its legacy sharing GUID
            yield s.copy(pending = Some(Item(ref, id, None, ids.get(r.frameOffset).map(_.text))))
          case 637 =>
            for
              item <- s.pending.filter(_.text.isEmpty).toRight(r.invalid("unexpected comment text"))
              rt <- commentText(r, fonts, limit, runProperties)
            yield s.copy(pending = Some(item.copy(text = Some(rt))))
          case 636 =>
            s.pending.toRight(r.invalid("missing comment start")).map { item =>
              val note = OoxmlComment(
                item.ref,
                item.authorId,
                item.text.getOrElse(RichText.plain("")),
                guid = item.uid
              )
              s.copy(pending = None, notes = s.notes :+ note, seen = s.seen + item.ref)
            }
          case 635 | 629 if s.pending.isDefined => Left(r.invalid("unfinished comment"))
          case _ => Right(s)
      }
      _ <- Either.cond(state.pending.isEmpty, (), XLError.ParseError(path, "unfinished comment"))
    yield OoxmlComments(state.authors, state.notes)
