package com.tjclp.xl.ooxml.xlsb

import cats.syntax.all.*
import com.tjclp.xl.addressing.{ARef, CellRange, Column, Row}
import com.tjclp.xl.cells.{CellValue, Comment, Hyperlink}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{Relationships, XmlUtil, XlsxReader}
import com.tjclp.xl.richtext.RichText
import com.tjclp.xl.sheets.Sheet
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
            relationship <- r.string(16, 255)
            next = 20 + relationship.length * 2
            loc <- r.string(next, 2083)
            tipAt = next + 4 + 2 * loc.length
            tip <- r.string(tipAt, 255)
            caption <- r.string(tipAt + 4 + 2 * tip.length, 32767)
          yield state.copy(links = state.links :+ Link(target, relationship, loc, tip, caption))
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
      target.map(t => s.setHyperlink(link.range, Hyperlink(t)))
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
    final case class Item(ref: ARef, author: String, text: Option[RichText])
    final case class State(
      authors: Vector[String] = Vector.empty,
      pending: Option[Item] = None,
      comments: Map[ARef, Comment] = Map.empty
    )
    Biff12
      .fold(path, bytes, 628, 629, State()) { (s, r) =>
        r.kind match
          case 632 => r.string(0, 54).map(author => s.copy(authors = s.authors :+ author))
          case 635 if s.pending.isEmpty =>
            for
              id <- r.int(0)
              author <- s.authors.lift(id).toRight(r.invalid(s"missing comment author $id"))
              ref <- range(r, 4)
              _ <- Either.cond(
                ref.start == ref.end && !s.comments.contains(ref.start),
                (),
                r.invalid("invalid or duplicate comment cell")
              )
              _ <- r.byte(35) // the remainder contains the persisted GUID
            yield s.copy(pending = Some(Item(ref.start, author, None)))
          case 637 =>
            for
              item <- s.pending.filter(_.text.isEmpty).toRight(r.invalid("unexpected comment text"))
              decoded <- XlsbRichString.read(r, 0, fonts, limit, runProperties)
              rt <- decoded.value match
                case CellValue.Text(t) => Right(RichText.plain(t))
                case CellValue.RichText(t) => Right(t)
                case _ => Left(r.invalid("invalid comment text"))
            yield s.copy(pending = Some(item.copy(text = Some(rt))))
          case 636 =>
            s.pending.toRight(r.invalid("missing comment start")).map { item =>
              val text =
                XlsxReader.stripAuthorPrefix(item.text.getOrElse(RichText.plain("")), item.author)
              s.copy(
                pending = None,
                comments = s.comments.updated(
                  item.ref,
                  Comment(text, Option.when(item.author.trim.nonEmpty)(item.author))
                )
              )
            }
          case 635 | 629 if s.pending.isDefined => Left(r.invalid("unfinished comment"))
          case _ => Right(s)
      }
      .map(_.comments)
