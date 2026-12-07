package com.tjclp.xl.ooxml.xlsb

import com.tjclp.xl.error.XLResult
import com.tjclp.xl.protection.ProtectionHash

/** MS-XLSB §2.5.80 IsoPasswordData, with its end position for surgical record updates. */
private[xlsb] object XlsbIsoPassword:
  final case class Data(hash: Vector[Byte], salt: Vector[Byte], algorithm: Option[String], end: Int)
  def read(r: Biff12.Record, offset: Int): XLResult[Data] =
    val payload = r.payloadBytes
    def blob(at: Int) = r.int(at).flatMap { n =>
      Either.cond(
        n >= 0 && n <= r.payloadSize - at - 4,
        (at + 4 + n, payload.slice(at + 4, at + 4 + n).toVector),
        r.invalid("invalid verifier byte count")
      )
    }
    for
      (saltAt, hash) <- blob(offset)
      (algAt, salt) <- blob(saltAt)
      n <- r.int(algAt)
      alg <- if n == -1 then Right(None) else r.string(algAt, 32767).map(Some(_))
    yield Data(hash, salt, alg, algAt + 4 + alg.fold(0)(_.length * 2))

  def write(out: Biff12Out, verifier: ProtectionHash): Unit =
    out.int(verifier.hash.size)
    out.bytes(verifier.hash.toArray)
    out.int(verifier.salt.size)
    out.bytes(verifier.salt.toArray)
    out.wideString(verifier.algorithm)
