package com.tjclp.xl.ooxml.xlsb

import java.util.Arrays
import scala.xml.Elem
import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.ProtectionXml
import com.tjclp.xl.protection.{WorkbookProtection, SheetProtection}

/**
 * Patch only the author-edited permission bits/verifiers on a source part. The untouched verifier
 * slot of workbook protection can carry its own salt, spin count and algorithm.
 */
private[xl] object XlsbProtectionEdits:
  import XlsbProtection.Owner
  import XlsbWorksheetSpans.{Patch, frame, le, render}

  def book(
    path: String,
    bytes: Array[Byte],
    old: Option[WorkbookProtection],
    next: Option[WorkbookProtection]
  ): XLResult[Array[Byte]] =
    if old == next then Right(bytes)
    else
      patch(
        path,
        bytes,
        Owner.Book,
        ProtectionXml.bookElement(None, old),
        ProtectionXml.bookElement(None, next)
      )
  def sheet(
    path: String,
    bytes: Array[Byte],
    old: Option[SheetProtection],
    next: Option[SheetProtection]
  ): XLResult[Array[Byte]] =
    if old == next then Right(bytes)
    else
      patch(
        path,
        bytes,
        Owner.Sheet,
        ProtectionXml.sheetElement(None, old),
        ProtectionXml.sheetElement(None, next)
      )

  /**
   * Install a converted source protection element in a freshly written target part, replacing any
   * group that was already emitted by the typed model.
   */
  def setElement(
    path: String,
    bytes: Array[Byte],
    owner: Owner,
    value: Elem
  ): XLResult[Array[Byte]] =
    val bounds = if owner == Owner.Book then (131, 132) else (129, 130)
    for
      payload <- XlsbProtection.binary(value, owner)
      state <- Biff12.fold(
        path,
        bytes,
        bounds._1,
        bounds._2,
        (Vector.empty[Biff12.Record], Option.empty[Int])
      ) { case ((rs, old), r) =>
        val at = owner match
          case Owner.Book =>
            if r.kind == 135 || r.kind == 143 then old.orElse(Some(r.frameOffset)) else old
          case Owner.Chart => if r.kind == 140 || r.kind == 146 then Some(r.endOffset) else old
          case Owner.Sheet => if r.kind == 146 || r.kind == 663 then Some(r.endOffset) else old
        Right((if r.kind == owner.iso || r.kind == owner.legacy then rs :+ r else rs, at))
      }
      (records, at) = state
      edits <- records.headOption match
        case Some(first) =>
          Right(
            Patch(first.frameOffset, first.endOffset, payload) +:
              records.drop(1).map(r => Patch(r.frameOffset, r.endOffset, Array.emptyByteArray))
          )
        case None =>
          at.toRight(XLError.ParseError(path, "missing protection insertion point"))
            .map(i => Vector(Patch(i, i, payload)))
      result <- render(path, bytes, edits)
    yield result

  private def patch(
    path: String,
    bytes: Array[Byte],
    o: Owner,
    old: Option[Elem],
    next: Option[Elem]
  ): XLResult[Array[Byte]] =
    val bounds = if o == Owner.Book then (131, 132) else (129, 130)
    val before = old.map(_.attributes.asAttrMap).getOrElse(Map.empty)
    val after = next.map(_.attributes.asAttrMap).getOrElse(Map.empty)
    val changed = (before.keySet ++ after.keySet).filter(k => before.get(k) != after.get(k))
    for
      parts <- Biff12.fold(
        path,
        bytes,
        bounds._1,
        bounds._2,
        (Vector.empty[Biff12.Record], Option.empty[Int])
      ) { case ((rs, at), r) =>
        val offset =
          if o == Owner.Book then
            if r.kind == 135 || r.kind == 143 then at.orElse(Some(r.frameOffset)) else at
          else if r.kind == 146 || r.kind == 663 then Some(r.endOffset)
          else at
        Right((if r.kind == o.iso || r.kind == o.legacy then rs :+ r else rs, offset))
      }
      (records, at) = parts
      preserveVerifiers = !changed.exists(k =>
        isHash(k) || k.toLowerCase(java.util.Locale.ROOT).endsWith("password")
      )
      canonical <- next
        .traverse(XlsbProtection.encode(_, o, preserveVerifiers))
        .map(_.getOrElse(Array.emptyByteArray))
      fresh <- Biff12.foldFrames(path, canonical, Map.empty[Int, Biff12.Record])((m, r) =>
        Right(m.updated(r.kind, r))
      )
      decoded <- records.traverse { r =>
        if next.isEmpty then Right(Some(Patch(r.frameOffset, r.endOffset, Array.emptyByteArray)))
        else if r.kind == o.iso && !fresh.contains(o.iso) && changed.exists(k => isHash(k)) then
          Right(Some(Patch(r.frameOffset, r.endOffset, Array.emptyByteArray)))
        else
          update(r, fresh.get(r.kind), o, changed, after).map(p =>
            Option.unless(Arrays.equals(p, r.payloadBytes))(frame(r, p))
          )
      }
      missing = Vector(o.iso, o.legacy).filter(k =>
        fresh.contains(k) && !records.exists(_.kind == k)
      )
      added <- missing.traverse { k =>
        val insert =
          if k == o.iso then records.find(_.kind == o.legacy).map(_.frameOffset).orElse(at)
          else records.find(_.kind == o.iso).map(_.endOffset).orElse(at)
        insert
          .toRight(XLError.ParseError(path, "missing protection record position"))
          .map(i =>
            Patch(
              i,
              i,
              Biff12Out.encode(_.record(k, fresh(k).payloadBytes)),
              if k == o.iso then 0 else 1
            )
          )
      }
      result <- render(path, bytes, decoded.flatten ++ added)
    yield result

  private def isHash(k: String): Boolean =
    Vector("hashValue", "saltValue", "algorithmName", "spinCount").exists(n =>
      k.equalsIgnoreCase(n) || k.endsWith(n.capitalize)
    )
  private def update(
    r: Biff12.Record,
    canonical: Option[Biff12.Record],
    o: Owner,
    changed: Set[String],
    attrs: Map[String, String]
  ): XLResult[Array[Byte]] =
    val strong = r.kind == o.iso
    val ps = XlsbProtection.prefixes(o)
    val stride = if strong then 4 else 2
    val flagsAt = ps.size * stride
    val flags = XlsbProtection.flags(o)
    val variable = flagsAt + (if o == Owner.Book then 2 else flags.size * 4)
    val raw = r.payloadBytes
    if raw.length < variable then Left(r.invalid("truncated editing protection record"))
    else
      val view = le(raw)
      flags.zipWithIndex.filter((k, _) => changed(k)).foreach { (key, i) =>
        val attr = attrs.get(key).fold(o == Owner.Sheet && XlsbProtection.defaultOn(key))(_ == "1")
        val set = attr ^ XlsbProtection.inverted(o, i)
        if o == Owner.Book then
          val mask = view.getShort(flagsAt) & 65535
          view.putShort(flagsAt, (if set then mask | (1 << i) else mask & ~(1 << i)).toShort)
        else view.putInt(flagsAt + i * 4, if set then 1 else 0)
      }
      if !strong then
        canonical.foreach { c =>
          ps.zipWithIndex.foreach { (prefix, i) =>
            if changed(XlsbProtection.field(prefix, "password")) then
              System.arraycopy(c.payloadBytes, i * 2, raw, i * 2, 2)
          }
        }
        Right(raw)
      else
        val edits = ps.zipWithIndex.filter { (prefix, i) =>
          Vector("spinCount", "hashValue", "saltValue", "algorithmName").exists(n =>
            changed(XlsbProtection.field(prefix, n))
          )
        }
        if edits.isEmpty then Right(raw)
        else
          canonical.toRight(r.invalid("missing replacement ISO verifier")).flatMap { c =>
            for
              previous <- chunks(r, ps.size, variable)
              replacements <- chunks(c, ps.size, variable)
            yield
              val payload = c.payloadBytes
              val changedIds = edits.map(_._2).toSet
              edits.foreach((_, i) => System.arraycopy(payload, i * 4, raw, i * 4, 4))
              Biff12Out.encode { p =>
                p.bytes(raw.take(variable))
                previous.indices.foreach { i =>
                  val (from, end) = if changedIds(i) then replacements(i) else previous(i)
                  p.bytes(Arrays.copyOfRange(if changedIds(i) then payload else raw, from, end))
                }
                p.bytes(raw.drop(previous.lastOption.fold(variable)(_._2)))
              }
          }

  private def chunks(r: Biff12.Record, count: Int, start: Int): XLResult[Vector[(Int, Int)]] =
    def advance(at: Int, wide: Boolean) = r.int(at).flatMap { n =>
      val size = if wide && n == -1 then 0L else n.toLong * (if wide then 2 else 1)
      Either.cond(
        size >= 0 && size <= r.payloadSize - at - 4,
        at + 4 + size.toInt,
        r.invalid("invalid ISO verifier length")
      )
    }
    (0 until count).toVector
      .foldM(start -> Vector.empty[(Int, Int)]) { case ((at, all), _) =>
        for hash <- advance(at, false); salt <- advance(hash, false); end <- advance(salt, true)
        yield end -> (all :+ (at -> end))
      }
      .map(_._2)
