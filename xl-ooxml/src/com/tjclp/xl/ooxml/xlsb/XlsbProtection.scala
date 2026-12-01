package com.tjclp.xl.ooxml.xlsb

import java.util.Base64
import scala.util.Try
import scala.xml.Elem
import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlUtil

/**
 * Transfer workbook/sheet editing protection and its password verifiers between XML and BIFF12.
 * These records govern editing permissions inside a workbook, separately from package encryption.
 */
private[xl] object XlsbProtection:
  enum Owner(val legacy: Int, val iso: Int, val tag: String):
    case Book extends Owner(534, 677, "workbookProtection")
    case Sheet extends Owner(535, 678, "sheetProtection")
    case Chart extends Owner(669, 679, "sheetProtection")

  private val sheetFlags = Vector(
    "sheet",
    "objects",
    "scenarios",
    "formatCells",
    "formatColumns",
    "formatRows",
    "insertColumns",
    "insertRows",
    "insertHyperlinks",
    "deleteColumns",
    "deleteRows",
    "selectLockedCells",
    "sort",
    "autoFilter",
    "pivotTables",
    "selectUnlockedCells"
  )
  private val bookFlags = Vector("lockStructure", "lockWindows", "lockRevision")
  private val chartFlags = Vector("content", "objects")
  private[xlsb] val defaultOn = Set(
    "formatCells",
    "formatColumns",
    "formatRows",
    "insertColumns",
    "insertRows",
    "insertHyperlinks",
    "deleteColumns",
    "deleteRows",
    "sort",
    "autoFilter",
    "pivotTables"
  )
  private def bool(s: String): XLResult[Boolean] = s match
    case "1" | "true" => Right(true)
    case "0" | "false" => Right(false)
    case _ => Left(XLError.InvalidWorkbook(s"invalid protection flag '$s'"))
  private[xlsb] def flags(o: Owner) = o match
    case Owner.Book => bookFlags
    case Owner.Sheet => sheetFlags
    case Owner.Chart => chartFlags
  private[xlsb] def inverted(o: Owner, i: Int) = o == Owner.Sheet && i > 0
  private[xlsb] def field(prefix: String, name: String) =
    if prefix.isEmpty then name else prefix + name.capitalize
  private[xlsb] def prefixes(o: Owner) =
    if o == Owner.Book then Vector("workbook", "revisions") else Vector("")
  private def hashField(p: String) = field(p, "password")
  private def u16(r: Biff12.Record, at: Int) =
    (r.byte(at), r.byte(at + 1)).mapN((lo, hi) => lo | hi << 8)

  def fromPart(path: String, bytes: Array[Byte], o: Owner): XLResult[Option[Elem]] =
    val envelope = if o == Owner.Book then (131, 132) else (129, 130)
    Biff12
      .fold(path, bytes, envelope._1, envelope._2, Option.empty[Map[String, String]]) { (acc, r) =>
        if r.kind != o.iso && r.kind != o.legacy then Right(acc)
        else read(r, o).map(a => Some(acc.getOrElse(Map.empty) ++ a))
      }
      .map(_.map(attrs => XmlUtil.elem(o.tag, attrs.toVector.sortBy(_._1)*)()))

  private[xlsb] def read(r: Biff12.Record, o: Owner): XLResult[Map[String, String]] =
    val strong = r.kind == o.iso
    val fs = flags(o)
    val start = if strong then 4 else 2
    val ps = prefixes(o)
    val offset = ps.size * start
    val parsedFlags =
      if o == Owner.Book then
        u16(r, offset).map(mask => fs.indices.map(i => fs(i) -> ((mask & (1 << i)) != 0)).toMap)
      else
        fs.indices.toVector
          .traverse(i =>
            r.int(offset + i * 4)
              .flatMap(n =>
                Either.cond(
                  n == 0 || n == 1,
                  fs(i) -> ((n != 0) ^ inverted(o, i)),
                  r.invalid("invalid protection Boolean")
                )
              )
          )
          .map(_.toMap)
    for
      f <- parsedFlags
      hash <-
        if !strong then
          ps.zipWithIndex
            .traverse { (p, i) =>
              u16(r, i * 2).map(h => Option.when(h != 0)(hashField(p) -> f"$h%04X"))
            }
            .map(_.flatten.toMap)
        else
          val payloadOffset = if o == Owner.Book then offset + 2 else offset + fs.size * 4
          ps.zipWithIndex
            .foldM((payloadOffset, Map.empty[String, String])) { case ((at, all), (p, i)) =>
              def blob(off: Int) = r.int(off).flatMap { len =>
                Either
                  .cond(
                    len >= 0 && len.toLong <= r.payloadSize - off - 4,
                    (),
                    r.invalid("invalid password verifier byte count")
                  )
                  .map { _ =>
                    val start = off + 4
                    val data = r.payloadBytes.slice(start, start + len)
                    (start + len, Base64.getEncoder.encodeToString(data))
                  }
              }
              for
                spin <- r.int(i * 4)
                (next, h) <- blob(at)
                (str, salt) <- blob(next)
                length <- r.int(str)
                alg <- if length == -1 then Right("") else r.string(str, 32767)
              yield
                val values = Option
                  .when(h.nonEmpty || salt.nonEmpty || alg.nonEmpty)(
                    Map(
                      field(p, "spinCount") -> java.lang.Integer.toUnsignedString(spin),
                      field(p, "hashValue") -> h,
                      field(p, "saltValue") -> salt,
                      field(p, "algorithmName") -> alg
                    )
                  )
                  .getOrElse(Map.empty)
                (str + 4 + 2 * alg.length, all ++ values)
            }
            .map(_._2)
    yield f.map((k, v) => k -> (if v then "1" else "0")) ++ hash

  def binary(e: Elem, o: Owner): XLResult[Array[Byte]] = encode(e, o, false)

  private[xlsb] def encode(
    e: Elem,
    o: Owner,
    keepNoncanonicalVerifiers: Boolean
  ): XLResult[Array[Byte]] =
    val a = e.attributes.asAttrMap
    val ps = prefixes(o)
    val fs = flags(o)
    val allowed = fs.toSet ++ ps.flatMap(p =>
      Vector("password", "algorithmName", "hashValue", "saltValue", "spinCount").map(field(p, _))
    )
    for
      _ <- Either.cond(
        a.keySet.subsetOf(allowed),
        (),
        XLError.InvalidWorkbook(
          s"unrecognized ${o.tag} attributes: ${(a.keySet -- allowed).toVector.sorted.mkString(", ")}"
        )
      )
      bits <- fs.traverse(n =>
        a.get(n).fold[XLResult[Boolean]](Right(o == Owner.Sheet && defaultOn(n)))(bool)
      )
      legacy <- ps.traverse(p =>
        a.get(hashField(p))
          .fold[XLResult[Int]](Right(0))(s =>
            s.toIntOption(16)
              .filter(v => v >= 0 && v <= 65535)
              .toRight(XLError.InvalidWorkbook("invalid legacy protection hash"))
          )
      )
      strong <- ps.traverse { p =>
        def part(n: String) = a.get(field(p, n))
        def blob(n: String) = Try(
          Base64.getDecoder.decode(part(n).getOrElse("").filterNot(_.isWhitespace))
        ).toEither.left.map(_ => XLError.InvalidWorkbook(s"invalid $n"))
        val has = Vector("hashValue", "saltValue", "algorithmName", "spinCount").exists(n =>
          part(n).isDefined
        )
        if !has then Right(None)
        else
          for
            spin <- part("spinCount")
              .flatMap(_.toLongOption)
              .filter(i =>
                i >= 0 && i <= (if keepNoncanonicalVerifiers then 0xffffffffL else 10000000L)
              )
              .toRight(XLError.InvalidWorkbook("invalid protection spin count"))
            h <- blob("hashValue")
            salt <- blob("saltValue")
            alg <- part("algorithmName")
              .filter(_.nonEmpty)
              .toRight(XLError.InvalidWorkbook("missing protection algorithm"))
            _ <- Either.cond(h.nonEmpty, (), XLError.InvalidWorkbook("empty protection verifier"))
          yield Some((spin.toInt, h, salt, alg))
      }
      _ <- Either.cond(
        keepNoncanonicalVerifiers || !strong.exists(_.nonEmpty) || !legacy.exists(_ != 0),
        (),
        XLError.InvalidWorkbook(
          "XLSB requires zero legacy protection verifiers when an ISO verifier is present"
        )
      )
    yield Biff12Out.encode { out =>
      def writeFlags(p: Biff12Out) =
        if o == Owner.Book then
          p.short(bits.indices.foldLeft(0)((mask, i) => if bits(i) then mask | (1 << i) else mask))
        else bits.zipWithIndex.foreach((b, i) => p.int(if b ^ inverted(o, i) then 1 else 0))
      if strong.exists(_.nonEmpty) then
        out.record(
          o.iso,
          Biff12Out.encode { p =>
            strong.foreach(s => p.int(s.fold(0)(_._1)))
            writeFlags(p)
            strong.foreach {
              case Some((_, h, salt, alg)) =>
                p.int(h.length); p.bytes(h); p.int(salt.length); p.bytes(salt); p.wideString(alg)
              case None => p.int(0); p.int(0); p.int(-1)
            }
          }
        )
      out.record(o.legacy, Biff12Out.encode { p => legacy.foreach(p.short); writeFlags(p) })
    }

  extension (s: String)
    private def toIntOption(radix: Int): Option[Int] = Try(Integer.parseInt(s, radix)).toOption
