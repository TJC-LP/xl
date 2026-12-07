package com.tjclp.xl.ooxml.xlsb

import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.protection.*

/** MS-XLSB §§2.4.678–679. A strong verifier is followed by a legacy record with a zero verifier. */
private[xl] object XlsbFileSharing:
  private val legacy = 548
  private val iso = 676
  private def ushort(r: Biff12.Record, off: Int) =
    (r.byte(off), r.byte(off + 1)).mapN((a, b) => a | (b << 8))
  private def name(r: Biff12.Record, off: Int) =
    r.int(off).flatMap(n => if n == -1 then Right(None) else r.string(off, 54).map(Some(_)))

  def read(previous: Option[FileSharing], r: Biff12.Record): XLResult[FileSharing] =
    val strong = r.kind == iso
    val flagsAt = if strong then 4 else 0
    val userAt = if strong then 6 else 4
    val pwd = previous.fold(ProtectionPassword())(_.reservation)
    for
      flag <- ushort(r, flagsAt)
      _ <- Either.cond(flag <= 1, (), r.invalid("invalid read-only recommendation flag"))
      user <- name(r, userAt)
      password <-
        if strong then
          for
            spin <- r.int(0)
            data <- XlsbIsoPassword.read(r, userAt + 4 + user.fold(0)(_.length * 2))
            verifier <- ProtectionHash.fromStored(
              data.algorithm.getOrElse(""),
              data.hash,
              data.salt,
              Integer.toUnsignedLong(spin)
            )
          yield pwd.copy(iso = Some(verifier))
        else
          ushort(r, 2)
            .flatMap(n => Option.when(n != 0)(n).traverse(LegacyProtectionHash.fromInt))
            .map(v => pwd.copy(legacy = v))
    yield FileSharing(flag != 0, user, password)

  def hasTrailingData(r: Biff12.Record): XLResult[Boolean] =
    val strong = r.kind == iso
    val userAt = if strong then 6 else 4
    for
      u <- name(r, userAt)
      dataAt = userAt + 4 + u.fold(0)(_.length * 2)
      end <- if strong then XlsbIsoPassword.read(r, dataAt).map(_.end) else Right(dataAt)
    yield end < r.payloadSize

  private def valid(v: FileSharing, validateVerifier: Boolean): XLResult[Unit] =
    if v.userName.exists(_.length > 54) then
      Left(XLError.InvalidWorkbook("XLSB write-reservation user name exceeds 54 UTF-16 code units"))
    else if validateVerifier && v.reservation.iso.exists(_.spinCount > 10000000L) then
      Left(XLError.InvalidWorkbook("XLSB write-reservation spin count exceeds 10,000,000"))
    else if validateVerifier && v.reservation.iso.isDefined && v.reservation.legacy.exists(
        _.value != 0
      )
    then Left(XLError.InvalidWorkbook("XLSB ISO write reservation requires a zero legacy verifier"))
    else Right(())

  private def user(p: Biff12Out, n: Option[String]): Unit = n.fold(p.int(-1))(p.wideString)
  private def payload(v: FileSharing, strong: Option[ProtectionHash]) = Biff12Out.encode { p =>
    strong.foreach(h => p.int(h.spinCount.toInt))
    p.short(if v.readOnlyRecommended then 1 else 0)
    if strong.isEmpty then p.short(v.reservation.legacy.fold(0)(_.value))
    user(p, v.userName)
    strong.foreach(h => XlsbIsoPassword.write(p, h))
  }
  def records(v: FileSharing): XLResult[Array[Byte]] = valid(v, true).map(_ =>
    Biff12Out.encode { out =>
      v.reservation.iso.foreach(h => out.record(iso, payload(v, Some(h))))
      out.record(legacy, payload(v, None))
    }
  )

  /**
   * Rewrite individual fields; an unrelated edit retains lexical usernames and the source verifier
   * bytes.
   */
  def overlay(
    path: String,
    bytes: Array[Byte],
    before: Option[FileSharing],
    next: Option[FileSharing]
  ): XLResult[Array[Byte]] =
    import XlsbWorksheetSpans.{Patch, render}
    if before == next then Right(bytes)
    else
      for
        scanned <- Biff12.fold(path, bytes, 131, 132, (Vector.empty[Biff12.Record], 0)) {
          case ((records, pos), r) =>
            Right(
              (
                if r.kind == legacy || r.kind == iso then records :+ r else records,
                if r.kind == 131 || r.kind == 128 then r.endOffset else pos
              )
            )
        }
        (rs, insertAt) = scanned
        edits <- (before, next) match
          case (_, None) =>
            Right(rs.map(r => Patch(r.frameOffset, r.endOffset, Array.emptyByteArray)))
          case (None, Some(v)) => records(v).map(b => Vector(Patch(insertAt, insertAt, b)))
          case (Some(old), Some(v)) =>
            for
              _ <- valid(v, old.reservation != v.reservation)
              changes <- rs.traverse(editedRecord(_, old, v))
              addIso = v.reservation.iso.filter(_ => !rs.exists(_.kind == iso)).map { h =>
                val at = rs.find(_.kind == legacy).fold(insertAt)(_.frameOffset)
                Patch(at, at, Biff12Out.encode(_.record(iso, payload(v, Some(h)))))
              }
            yield changes.flatten ++ addIso
        result <- render(path, bytes, edits)
      yield result

  private def editedRecord(
    r: Biff12.Record,
    before: FileSharing,
    after: FileSharing
  ): XLResult[Option[XlsbWorksheetSpans.Patch]] =
    import XlsbWorksheetSpans.{Patch, frame, le}
    val strong = r.kind == iso
    val changedSecret =
      if strong then before.reservation.iso != after.reservation.iso
      else before.reservation.legacy != after.reservation.legacy
    val changedName = before.userName != after.userName
    val changedFlag = before.readOnlyRecommended != after.readOnlyRecommended
    if strong && after.reservation.iso.isEmpty then
      Right(Some(Patch(r.frameOffset, r.endOffset, Array.emptyByteArray)))
    else if !changedSecret && !changedName && !changedFlag then Right(None)
    else
      val userAt = if strong then 6 else 4
      for
        originalName <- name(r, userAt)
        dataAt = userAt + 4 + originalName.fold(0)(_.length * 2)
        end <-
          if strong && changedSecret then XlsbIsoPassword.read(r, dataAt).map(_.end)
          else Right(dataAt)
      yield
        val raw = r.payloadBytes
        val view = le(raw)
        if changedFlag then
          view.putShort(
            if strong then 4 else 0,
            (if after.readOnlyRecommended then 1 else 0).toShort
          )
        if changedSecret then
          if strong then after.reservation.iso.foreach(h => view.putInt(0, h.spinCount.toInt))
          else view.putShort(2, after.reservation.legacy.fold(0)(_.value).toShort)
        val payload = Biff12Out.encode { p =>
          p.bytes(raw.take(userAt))
          if changedName then user(p, after.userName) else p.bytes(raw.slice(userAt, dataAt))
          if strong && changedSecret then after.reservation.iso.foreach(XlsbIsoPassword.write(p, _))
          p.bytes(raw.drop(end))
        }
        Some(frame(r, payload))
