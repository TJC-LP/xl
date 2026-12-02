package com.tjclp.xl.ooxml.xlsb

import java.util.Arrays
import java.nio.{ByteBuffer, ByteOrder}

import cats.syntax.all.*
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.context.XlsbAxisStep
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{Relationship, Relationships, XmlUtil}
import com.tjclp.xl.ooxml.worksheet.{HyperlinkEntry, collectHyperlinks}
import com.tjclp.xl.sheets.Sheet

/**
 * Preserve original hyperlink records and relationship IDs, allocating new external targets around
 * existing OPC relationships. Nothing dereferences the targets.
 */
private[xl] object XlsbHyperlinkOverlay:
  import XlsbWorksheetSpans.*

  final case class Result(bytes: Array[Byte], relationships: Relationships)
  private final case class Source(
    range: CellRange,
    target: String,
    link: XlsbSheetObjects.Link,
    record: Biff12.Record
  )

  def patch(
    path: String,
    bytes: Array[Byte],
    before: Sheet,
    after: Sheet,
    rels: Relationships,
    axis: Vector[XlsbAxisStep] = Vector.empty
  ): XLResult[Result] =
    val oldModel = collectHyperlinks(before)
    val model = collectHyperlinks(after, rels.relationships.iterator.map(_.id).toSet)
    def values(entries: Seq[HyperlinkEntry]) =
      entries.map(h => (h.ref, h.target, h.tooltip, h.display))
    if values(oldModel) == values(model) && (axis.isEmpty || oldModel.isEmpty) then
      Right(Result(bytes, rels))
    else
      for
        frames <- collect(path, bytes)
        refs <- XlsbSheetObjects.references(path, bytes)
        source <- refs.links.zip(frames.all(494)).traverse { (h, r) =>
          val resolved =
            if h.relId.isEmpty then Right(h.location)
            else
              rels
                .findById(h.relId)
                .filter(_.`type` == XmlUtil.relTypeHyperlink)
                .toRight(r.invalid(s"missing hyperlink relationship ${h.relId}"))
                .map(q =>
                  if h.location.isEmpty then q.target
                  else q.target.takeWhile(_ != '#') + "#" + h.location
                )
          resolved.map(t => Source(h.range, t, h, r))
        }
        moved = source.flatMap { s =>
          axis
            .foldLeft(Option(s.range))((r, e) =>
              r.flatMap(Sheet.shiftRange(_, e.rows, e.first, math.abs(e.delta), e.delta < 0))
            )
            .map(_ -> s)
        }
        byKey = moved.map((range, s) => (range, s.target) -> s).toMap
        byTarget = source.distinctBy(_.target).map(s => s.target -> s).toMap
        byRange = moved.toMap
        desired <- model.toVector.traverse { h =>
          val ref = CellRange.parse(h.ref).orElse(ARef.parse(h.ref).map(r => CellRange(r, r)))
          ref.left.map(e => XLError.InvalidRange(h.ref, e)).flatMap { range =>
            val original = byKey.get(range -> h.target)
            val exact = original.filter(s =>
              h.tooltip.forall(_ == s.link.tooltip) && h.display.forall(_ == s.link.display)
            )
            exact match
              case Some(s) =>
                val frame = Arrays.copyOfRange(bytes, s.record.frameOffset, s.record.endOffset)
                if range != s.range then
                  val dest = ByteBuffer.wrap(frame).order(ByteOrder.LITTLE_ENDIAN)
                  dest.position(s.record.payloadOffset - s.record.frameOffset)
                  dest.putInt(range.rowStart.index0).putInt(range.rowEnd.index0)
                  dest.putInt(range.colStart.index0).putInt(range.colEnd.index0)
                Right((range, frame, s.link.relId, None))
              case None =>
                // A range split inherits the original external relation, tooltip and display text.
                val src = original.orElse(byTarget.get(h.target))
                val id = src.map(_.link.relId).getOrElse(if h.external then h.relId else "")
                val location = src
                  .map(_.link.location)
                  .getOrElse(if h.external then "" else h.target.stripPrefix("#"))
                val meta = src.orElse(byRange.get(range))
                val tip = h.tooltip.orElse(meta.map(_.link.tooltip)).getOrElse("")
                val display = h.display.orElse(meta.map(_.link.display)).getOrElse("")
                val link = XlsbSheetObjects.Link(range, id, location, tip, display)
                val newRel = Option.when(h.external && src.isEmpty)(
                  Relationship(id, XmlUtil.relTypeHyperlink, h.target, Some("External"))
                )
                payload(link).map(b => (range, b, id, newRel))
          }
        }
        assignments = desired.map((range, b, _, _) => range -> b).toMap
        overlap = byRange.keySet
        replacements = byRange.flatMap((range, s) =>
          assignments.get(range).map(b => s.record.frameOffset -> b)
        )
        patches = source.flatMap { s =>
          val replacement = replacements.getOrElse(s.record.frameOffset, Array.emptyByteArray)
          Option.unless(
            replacement.length == s.record.endOffset - s.record.frameOffset &&
              Arrays.equals(
                bytes,
                s.record.frameOffset,
                s.record.endOffset,
                replacement,
                0,
                replacement.length
              )
          )(
            Patch(
              if replacement.isEmpty then frames.startIncludingUid(s.record)
              else s.record.frameOffset,
              s.record.endOffset,
              replacement
            )
          )
        }
        additions = desired.filterNot(d => overlap(d._1))
        pending =
          if additions.isEmpty then patches
          else
            patches :+ frames.insertion(
              494,
              Biff12Out.encode(out => additions.foreach(d => out.bytes(d._2)))
            )
        result <- render(path, bytes, pending)
      yield
        val unused =
          source.iterator.map(_.link.relId).filter(_.nonEmpty).toSet -- desired.iterator.map(_._3)
        val retained =
          rels.relationships.filterNot(r => r.`type` == XmlUtil.relTypeHyperlink && unused(r.id))
        Result(result, Relationships(retained ++ desired.flatMap(_._4).distinctBy(_.id)))

  private def payload(link: XlsbSheetObjects.Link): XLResult[Array[Byte]] =
    Either.cond(
      link.relId.length <= 255 && link.location.length <= 2083 && link.tooltip.length <= 255 && link.display.length <= 32767,
      Biff12Out.encode(
        _.record(
          494,
          Biff12Out.encode { p =>
            val r = link.range
            Vector(r.rowStart.index0, r.rowEnd.index0, r.colStart.index0, r.colEnd.index0)
              .foreach(p.int)
            Vector(link.relId, link.location, link.tooltip, link.display).foreach(p.wideString)
          }
        )
      ),
      XLError.InvalidWorkbook("hyperlink text exceeds XLSB limits")
    )
