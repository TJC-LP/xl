package com.tjclp.xl.ooxml.xlsb

import java.util.Arrays

import cats.syntax.all.*

import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.cf.ConditionalFormat
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.sheets.{DataValidation, Sheet}
import com.tjclp.xl.styles.Dxf

/**
 * Surgical edits to classic validation/conditional-format collections. A model edit can be
 * interleaved with opaque source rules. Unchanged modeled blocks reuse their original encoding,
 * including extensions, and retain their relative position among the unknown blocks.
 */
private[xl] object XlsbRuleOverlay:
  import XlsbRuleFields.*
  import XlsbWorksheetSpans.*

  private final case class Entry[A](
    from: Int,
    until: Int,
    value: Option[A],
    raw: Array[Byte],
    extended: Boolean,
    uid: Array[Byte] = Array.emptyByteArray
  )
  private def sheet(bytes: Array[Byte]): Array[Byte] = Biff12Out.encode { o =>
    o.record(129); o.bytes(bytes); o.record(130)
  }

  def patch(
    path: String,
    source: Array[Byte],
    before: Sheet,
    after: Sheet,
    decode: Decode,
    encode: Encode,
    oldDxfs: Vector[Option[Dxf]],
    dxfIds: Map[Dxf, Int],
    axisSteps: Vector[com.tjclp.xl.context.XlsbAxisStep] = Vector.empty
  ): XLResult[Array[Byte]] =
    val cf = before.conditionalFormats != after.conditionalFormats;
    val dv = before.dataValidations != after.dataValidations
    if !cf && !dv then Right(source)
    else
      for
        frames <- collect(path, source)
        cps <-
          if cf then
            cfChanges(
              path,
              source,
              frames,
              before.conditionalFormats,
              after.conditionalFormats,
              decode,
              encode,
              oldDxfs,
              dxfIds
            )
          else Right(Vector.empty)
        dvs <-
          if dv then
            dvChanges(
              path,
              source,
              frames,
              before.dataValidations,
              after.dataValidations,
              decode,
              encode,
              axisSteps
            )
          else Right(Vector.empty)
        result <- render(path, source, cps ++ dvs)
      yield result

  private def cfChanges(
    path: String,
    source: Array[Byte],
    frames: SheetRecords,
    before: Vector[ConditionalFormat],
    after: Vector[ConditionalFormat],
    decode: Decode,
    encode: Encode,
    dxfs: Vector[Option[Dxf]],
    ids: Map[Dxf, Int]
  ): XLResult[Vector[Patch]] =
    for
      entries <- frames.all(461).traverse { r =>
        for
          end <- frames.after(r, 462).toRight(r.invalid("missing end of CF block"))
          raw = Arrays.copyOfRange(source, r.frameOffset, end.endOffset)
          data <- XlsbConditionalFormats.read(path, sheet(raw), decode, dxfs)
          ext <- Biff12.foldFrames(path, raw, false)((has, f) =>
            Right(has || f.kind == 35 || f.kind == 37)
          )
        yield Entry(r.frameOffset, end.endOffset, data.blocks.headOption, raw, ext)
      }
      plan <- planEntries(
        path,
        entries,
        before,
        after,
        c => XlsbConditionalFormats.write(Vector(c), encode, ids)
      )
    yield
      val additions =
        if plan._2.nonEmpty then Vector(frames.insertion(461, plan._2)) else Vector.empty
      plan._1 ++ additions

  private def dvChanges(
    path: String,
    source: Array[Byte],
    frames: SheetRecords,
    before: Vector[DataValidation],
    after: Vector[DataValidation],
    decode: Decode,
    encode: Encode,
    axisSteps: Vector[com.tjclp.xl.context.XlsbAxisStep]
  ): XLResult[Vector[Patch]] =
    frames.first(573) match
      case None => XlsbValidations.write(after, encode).map(b => Vector(frames.insertion(573, b)))
      case Some(start) =>
        for
          end <- frames.after(start, 574).toRight(start.invalid("missing validation end record"))
          header = start.payloadBytes
          _ <- Either.cond(header.length >= 18, (), start.invalid("short validation header"))
          physical = frames
            .all(64)
            .filter(r => r.frameOffset > start.frameOffset && r.frameOffset < end.frameOffset)
          entries <- physical.zipWithIndex.traverse { (r, i) =>
            val from = physical.lift(i - 1).fold(start.endOffset)(_.endOffset)
            val raw = Arrays.copyOfRange(source, from, r.endOffset)
            val singleton = Biff12Out.encode { p =>
              val h = header.clone(); le(h).putInt(14, 1); p.record(573, h); p.bytes(raw);
              p.record(574)
            }
            val prefix = Arrays.copyOfRange(source, from, r.frameOffset)
            for
              uid <- onlyUid(path, prefix)
              value <- XlsbValidations.inspect(path, sheet(singleton), decode)
            yield Entry(
              from,
              r.endOffset,
              value.values.headOption,
              raw,
              prefix.nonEmpty && !uid,
              if uid then prefix else Array.emptyByteArray
            )
          }
          plan <- planEntries(
            path,
            entries,
            before,
            after,
            v =>
              XlsbValidations.write(Vector(v), encode).flatMap { group =>
                Biff12.foldFrames(path, group, Array.emptyByteArray) { (raw, r) =>
                  Right(
                    if r.kind == 64 then Arrays.copyOfRange(group, r.frameOffset, r.endOffset)
                    else raw
                  )
                }
              },
            oldLocation = v => validationLocation(v, axisSteps),
            newLocation = v => validationLocation(v, Vector.empty)
          )
          count = after.size + entries.count(_.value.isEmpty)
          _ <- Either.cond(count <= 65534, (), start.invalid("too many validations"))
        yield
          if count == 0 then Vector(Patch(start.frameOffset, end.endOffset, Array.emptyByteArray))
          else
            le(header).putInt(14, count)
            val added =
              if plan._2.nonEmpty then Vector(Patch(end.frameOffset, end.frameOffset, plan._2))
              else Vector.empty
            Vector(frame(start, header)) ++ plan._1 ++ added

  private type Location = Vector[(ARef, ARef)]
  private def validationLocation(
    v: DataValidation,
    steps: Vector[com.tjclp.xl.context.XlsbAxisStep]
  ): Option[Location] = v match
    case rule: DataValidation.Rules =>
      val areas = steps.foldLeft(rule.ranges) { (xs, e) =>
        xs.flatMap { r =>
          if e.rows then
            com.tjclp.xl.addressing.GridAxisShift
              .interval(
                r.rowStart.index0,
                r.rowEnd.index0,
                e.first,
                e.delta,
                com.tjclp.xl.addressing.Row.MaxIndex0
              )
              .map((a, b) =>
                CellRange(ARef.from0(r.colStart.index0, a), ARef.from0(r.colEnd.index0, b))
              )
          else
            com.tjclp.xl.addressing.GridAxisShift
              .interval(
                r.colStart.index0,
                r.colEnd.index0,
                e.first,
                e.delta,
                com.tjclp.xl.addressing.Column.MaxIndex0
              )
              .map((a, b) =>
                CellRange(ARef.from0(a, r.rowStart.index0), ARef.from0(b, r.rowEnd.index0))
              )
        }
      }
      Option.when(areas.nonEmpty)(areas.map(r => r.start -> r.end))
    case _ => None

  private def planEntries[A](
    path: String,
    entries: Vector[Entry[A]],
    before: Vector[A],
    after: Vector[A],
    encode: A => XLResult[Array[Byte]],
    oldLocation: A => Option[Location] = (_: A) => None,
    newLocation: A => Option[Location] = (_: A) => None
  ): XLResult[(Vector[Patch], Array[Byte])] =
    val original = entries.flatMap(e => e.value.map(_ -> e))
    if original.map(_._1) != before then
      Left(XLError.InvalidWorkbook(s"source rule projection changed for $path"))
    else
      val available = scala.collection.mutable.Map.from(
        original.groupMap(_._1)(_._2).view.mapValues(scala.collection.mutable.Queue.from).toMap
      )
      // Reserve unchanged entries first. A new/edited rule cannot take the identity of an
      // unchanged rule appearing later in the sequence.
      val matched = after.map(a => a -> available.get(a).flatMap(_.dequeueFirst(_ => true)))
      val uidByLocation = available.valuesIterator.flatten
        .filter(_.uid.nonEmpty)
        .flatMap(e => e.value.flatMap(oldLocation).map(_ -> e))
        .toVector
        .groupMap(_._1)(_._2)
      val targetCounts = matched
        .collect { case (a, None) => newLocation(a) }
        .flatten
        .groupMapReduce(identity)(_ => 1)(_ + _)
      matched
        .traverse {
          case (_, Some(old)) => Right(old.raw)
          case (a, None) =>
            val loc = newLocation(a)
            loc.flatMap(uidByLocation.get) match
              case Some(Vector(old)) if loc.exists(k => targetCounts.get(k).contains(1)) =>
                encode(a).map(old.uid ++ _)
              case Some(_) =>
                Left(
                  XLError.UnsupportedCapability(
                    "edit a validation",
                    path,
                    "several changes share the same source validation identity"
                  )
                )
              case None => encode(a)
        }
        .flatMap { replacements =>
          val abandoned = available.valuesIterator.flatten.exists(_.extended)
          Either.cond(
            !abandoned, {
              val edits = original.zipWithIndex.flatMap { case ((_, e), i) =>
                val replacement = replacements.lift(i).getOrElse(Array.emptyByteArray)
                Option
                  .unless(Arrays.equals(replacement, e.raw))(Patch(e.from, e.until, replacement))
              }
              edits -> Biff12Out.encode(p => replacements.drop(original.size).foreach(p.bytes))
            },
            XLError.UnsupportedCapability(
              "edit an extended rule",
              path,
              "its attached source extension has no independent edit semantics"
            )
          )
        }

  /** Append newly referenced DXFs to the source styles part without renumbering existing rules. */
  def extendDxfs(
    path: String,
    source: Array[Byte],
    needed: Vector[Dxf]
  ): XLResult[(Array[Byte], Map[Dxf, Int])] =
    for
      old <- XlsbDxfs.read(path, source)
      existing = old.zipWithIndex.flatMap((d, i) => d.map(_ -> i)).toMap
      add = needed.distinct.filterNot(existing.contains)
      extras <- add.traverse(XlsbDxfs.write)
      bytes <-
        if extras.isEmpty then Right(source)
        else
          for
            ends <- Biff12.fold(
              path,
              source,
              278,
              279,
              (Option.empty[Biff12.Record], Option.empty[Biff12.Record])
            ) { case ((begin, end), r) =>
              Right(
                (if r.kind == 505 then Some(r) else begin, if r.kind == 506 then Some(r) else end)
              )
            }
            start <- ends._1.toRight(XLError.ParseError(path, "missing DXF section"))
            end <- ends._2.toRight(XLError.ParseError(path, "missing DXF end"))
            oldCount <- start.int(0)
            _ <- Either.cond(oldCount == old.size, (), start.invalid("incorrect DXF count"))
            merged <- render(
              path,
              source,
              Vector(
                Patch(
                  start.payloadOffset,
                  start.payloadOffset + 4,
                  Biff12Out.encode(_.int(oldCount + extras.size))
                ),
                Patch(
                  end.frameOffset,
                  end.frameOffset,
                  Biff12Out.encode(p => extras.foreach(p.record(507, _)))
                )
              )
            )
          yield merged
    yield bytes -> (existing ++ add.zipWithIndex.map((d, i) => d -> (old.size + i)))
