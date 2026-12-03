package com.tjclp.xl.ooxml.xlsb

import java.io.ByteArrayInputStream
import java.nio.charset.StandardCharsets
import scala.util.Try
import scala.xml.{Elem, UnprefixedAttribute, XML}

import cats.syntax.all.*
import com.tjclp.xl.addressing.{ARef, Column, Row}
import com.tjclp.xl.cells.{CellValue, Comment}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{OoxmlComment, OoxmlComments, VmlDrawing, XmlSecurity}
import com.tjclp.xl.richtext.RichText
import com.tjclp.xl.styles.font.Font

/** Retain source note GUIDs, author indices, untouched RichStr bytes and unrelated VML controls. */
private[xl] object XlsbNoteOverlay:
  import XlsbWorksheetSpans.*
  private final case class Note(
    ref: ARef,
    start: Biff12.Record,
    end: Biff12.Record,
    text: Option[Biff12.Record],
    prefix: Int
  )

  def comments(
    path: String,
    source: Option[Array[Byte]],
    before: Map[ARef, Comment],
    after: Map[ARef, Comment],
    fonts: Vector[Font],
    rawFontIds: Map[String, Int] = Map.empty
  ): XLResult[Option[Array[Byte]]] =
    if before == after then Right(source)
    else if after.isEmpty then Right(None)
    else
      val bytes = source.getOrElse(Biff12Out.encode { p =>
        Vector(628, 630, 631, 633, 634, 629).foreach(p.record(_))
      })
      for
        frames <- Biff12.fold(path, bytes, 628, 629, Vector.empty[Biff12.Record])((fs, r) =>
          Right(fs :+ r)
        )
        names <- frames.filter(_.kind == 632).traverse(_.string(0, 54))
        authorsEnd <- frames
          .find(_.kind == 631)
          .toRight(XLError.ParseError(path, "missing authors end"))
        listStart <- frames
          .find(_.kind == 633)
          .toRight(XLError.ParseError(path, "missing comment list"))
        listEnd <- frames
          .find(_.kind == 634)
          .toRight(XLError.ParseError(path, "missing comment list end"))
        notes <- sourceNotes(frames, listStart)
        _ <- Either.cond(
          notes.map(_.ref).toSet == before.keySet,
          (),
          XLError.InvalidWorkbook("source note set changed during edit")
        )
        newAuthors = after.valuesIterator.map(author).toSet.diff(names.toSet).toVector.sorted
        _ <- Either.cond(
          newAuthors.forall(n => n.length <= 54),
          (),
          XLError.InvalidWorkbook("XLSB note author exceeds 54 UTF-16 code units")
        )
        ids = (names ++ newAuthors).zipWithIndex.toMap
        fontIds = fonts.zipWithIndex.reverseIterator.toMap
        existing <- notes.traverse(n =>
          changes(n, before(n.ref), after.get(n.ref), ids, fonts, fontIds, rawFontIds)
        )
        added <- (after.keySet -- before.keySet).toVector
          .sortBy(a => (a.row.index0, a.col.index0))
          .traverse { ref =>
            for
              _ <- Either.cond(
                ref.row.index0 >= 0 && ref.row.index0 <= Row.MaxIndex0 && ref.col.index0 >= 0 && ref.col.index0 <= Column.MaxIndex0,
                (),
                XLError.InvalidWorkbook("note outside worksheet bounds")
              )
              body <- text(after(ref), fonts, fontIds, rawFontIds)
            yield Biff12Out.encode { p =>
              p.record(
                635,
                Biff12Out.encode { q =>
                  q.int(ids(author(after(ref)))); q.int(ref.row.index0); q.int(ref.row.index0);
                  q.int(ref.col.index0); q.int(ref.col.index0); q.long(0); q.long(0)
                }
              )
              p.bytes(body); p.record(636)
            }
          }
        authorPatch = Patch(
          authorsEnd.frameOffset,
          authorsEnd.frameOffset,
          Biff12Out.encode(p =>
            newAuthors.foreach(n => p.record(632, Biff12Out.encode(_.wideString(n))))
          )
        )
        additions = Patch(
          listEnd.frameOffset,
          listEnd.frameOffset,
          Biff12Out.encode(p => added.foreach(p.bytes))
        )
        result <- render(path, bytes, existing.flatten ++ Vector(authorPatch, additions))
      yield Some(result)

  private def author(c: Comment) = c.author.map(_.trim).filter(_.nonEmpty).getOrElse(" ")

  private def sourceNotes(
    frames: Vector[Biff12.Record],
    begin: Biff12.Record
  ): XLResult[Vector[Note]] =
    final case class State(
      prefix: Int,
      pending: Option[(ARef, Biff12.Record)],
      body: Option[Biff12.Record],
      notes: Vector[Note]
    )
    frames
      .foldM(State(begin.endOffset, None, None, Vector.empty)) { (s, r) =>
        r.kind match
          case 635 if s.pending.isEmpty =>
            XlsbSheetObjects.range(r, 4).map(ref => s.copy(pending = Some(ref.start -> r)))
          case 637 if s.pending.isDefined && s.body.isEmpty => Right(s.copy(body = Some(r)))
          case 636 =>
            s.pending.toRight(r.invalid("missing note header")).map { (ref, header) =>
              State(r.endOffset, None, None, s.notes :+ Note(ref, header, r, s.body, s.prefix))
            }
          case 635 | 637 => Left(r.invalid("invalid note sequence"))
          case 634 if s.pending.nonEmpty => Left(r.invalid("unterminated note"))
          case _ => Right(s)
      }
      .map(_.notes)

  private def changes(
    n: Note,
    old: Comment,
    updated: Option[Comment],
    authors: Map[String, Int],
    fonts: Vector[Font],
    fontIds: Map[Font, Int],
    rawFontIds: Map[String, Int]
  ): XLResult[Vector[Patch]] = updated match
    case None => Right(Vector(Patch(n.prefix, n.end.endOffset, Array.emptyByteArray)))
    case Some(now) if now == old => Right(Vector.empty)
    case Some(now) =>
      val names =
        if author(old) != author(now) then
          Vector(
            Patch(
              n.start.payloadOffset,
              n.start.payloadOffset + 4,
              Biff12Out.encode(_.int(authors(author(now))))
            )
          )
        else Vector.empty
      if now.text == old.text then Right(names)
      else
        text(now, fonts, fontIds, rawFontIds).map { raw =>
          val patch = n.text.fold(Patch(n.end.frameOffset, n.end.frameOffset, raw))(t =>
            Patch(t.frameOffset, t.endOffset, raw)
          )
          names :+ patch
        }

  private def text(
    comment: Comment,
    fonts: Vector[Font],
    ids: Map[Font, Int],
    rawFontIds: Map[String, Int]
  ): XLResult[Array[Byte]] =
    val runs = comment.text.runs.filter(_.text.nonEmpty)
    runs.headOption match
      case None => Right(Array.emptyByteArray)
      case Some(first) =>
        for
          default <- fonts.headOption.toRight(
            XLError.StyleError("a binary note requires a default font")
          )
          initial = first.copy(font = first.font.orElse(Some(default)))
          raw <- XlsbRichString.write(
            CellValue.RichText(comment.text.copy(runs = initial +: runs.drop(1))),
            ids,
            0,
            fonts.size,
            None,
            rawFontIds
          )
        yield Biff12Out.encode(_.record(637, raw))

  private val vmlNs = "urn:schemas-microsoft-com:vml"
  private val excelNs = "urn:schemas-microsoft-com:office:excel"

  /**
   * An unchanged set of note locations leaves all VML bytes untouched. A non-note drawing (form
   * control, shape, image or group) remains in place even when the last note disappears.
   */
  def vml(
    path: String,
    source: Option[Array[Byte]],
    before: Set[ARef],
    after: Set[ARef],
    sheetIndex: Int
  ): XLResult[Option[Array[Byte]]] =
    if before == after then Right(source)
    else
      def generated(refs: Set[ARef]) =
        val comments = refs.toVector
          .sortBy(a => (a.row.index0, a.col.index0))
          .map(r => OoxmlComment(r, 0, RichText.plain("")))
        VmlDrawing.generateForComments(OoxmlComments(Vector(" "), comments), sheetIndex)
      source match
        case None =>
          Right(Option.when(after.nonEmpty)(generated(after).getBytes(StandardCharsets.UTF_8)))
        case Some(bytes) =>
          for
            original <- Try(
              XML
                .withSAXParser(XmlSecurity.secureSaxParserFactory().newSAXParser())
                .load(new ByteArrayInputStream(bytes))
            ).toEither.left.map(e => XLError.ParseError(path, e.toString))
            template <- XmlSecurity.parseSafe(generated(after -- before), path)
          yield
            def attr(e: Elem, name: String) = e.attribute(name).map(_.text)
            def note(e: Elem): Option[ARef] =
              e.child
                .collectFirst {
                  case c: Elem
                      if c.namespace == excelNs && c.label == "ClientData" && attr(c, "ObjectType")
                        .contains("Note") =>
                    c
                }
                .flatMap { c =>
                  def num(n: String) = c.child
                    .collectFirst {
                      case v: Elem if v.namespace == excelNs && v.label == n => v.text.trim
                    }
                    .flatMap(_.toIntOption)
                  for row <- num("Row"); col <- num("Column") yield ARef.from0(col, row)
                }
            val removed = before -- after
            def clean(e: Elem): Elem = e.copy(child = e.child.flatMap {
              case v: Elem
                  if v.namespace == vmlNs && v.label == "shape" && note(v).exists(removed) =>
                Seq.empty
              case v: Elem => Seq(clean(v)); case n => Seq(n)
            })
            val kept = clean(original)
            val all = (original \\ "_").collect { case e: Elem => e }
            val usedIds = all.flatMap(e => attr(e, "id")).toSet
            val first = usedIds
              .flatMap(_.stripPrefix("_x0000_s").toIntOption)
              .maxOption
              .getOrElse(1023)
              .toLong + 1
            val types = template.child.collect {
              case e: Elem
                  if e.namespace == vmlNs && e.label == "shapetype" && !attr(e, "id").exists(
                    usedIds
                  ) =>
                e
            }
            val shapes = template.child
              .collect { case e: Elem if e.namespace == vmlNs && e.label == "shape" => e }
              .zipWithIndex
              .map { (s, i) =>
                s % new UnprefixedAttribute("id", s"_x0000_s${first + i}", scala.xml.Null)
              }
            val hasOtherShapes = kept.child.collect { case e: Elem => e }.exists { e =>
              !(e.namespace == vmlNs && e.label == "shapetype" && attr(e, "id").contains(
                "_x0000_t202"
              )) &&
              !(e.namespace == "urn:schemas-microsoft-com:office:office" && e.label == "shapelayout")
            }
            Option.when(after.nonEmpty || hasOtherShapes)(
              kept
                .copy(child =
                  kept.child ++ (if shapes.nonEmpty then types else Seq.empty) ++ shapes
                )
                .toString
                .getBytes(StandardCharsets.UTF_8)
            )
