package com.tjclp.xl.ooxml.xlsb

import java.time.LocalDateTime
import java.time.format.DateTimeFormatter
import scala.util.Try
import scala.xml.Elem
import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlUtil

/** Scalar PCDI items are used by both shared dictionaries and pivot cache records. */
private[xlsb] object XlsbPivotValues:
  val tags = Vector("m", "n", "b", "e", "s", "d", "x")
  private val fmt = DateTimeFormatter.ofPattern("uuuu-MM-dd'T'HH:mm:ss", java.util.Locale.ROOT)
  private def word(r: Biff12.Record, i: Int) =
    (r.byte(i), r.byte(i + 1)).mapN((lo, hi) => lo | (hi << 8))

  def read(r: Biff12.Record, at: Int, kind: Int): XLResult[(Elem, Int)] =
    def v(s: String, size: Int) = XmlUtil.elem(tags(kind - 20), "v" -> s)() -> (at + size)
    kind match
      case 20 => Right(XmlUtil.elem("m")() -> at)
      case 21 =>
        r.double(at)
          .flatMap(d =>
            Either.cond(
              d.isFinite,
              v(java.lang.Double.toString(d), 8),
              r.invalid("non-finite pivot number")
            )
          )
      case 22 =>
        r.byte(at)
          .flatMap(n => Either.cond(n <= 1, v(n.toString, 1), r.invalid("invalid pivot Boolean")))
      case 23 =>
        r.byte(at)
          .flatMap(n =>
            XlsbWriter.errorCodes
              .find(_._2 == n)
              .map(p => v(p._1.toExcel, 1))
              .toRight(r.invalid("unknown pivot error"))
          )
      case 24 => r.string(at, 32767).map(s => v(s, 4 + 2 * s.length))
      case 25 =>
        for
          y <- word(r, at); m <- word(r, at + 2); day <- r.byte(at + 4); h <- r.byte(at + 5);
          min <- r.byte(at + 6); sec <- r.byte(at + 7)
          dt <- Try(LocalDateTime.of(y, m, day, h, min, sec)).toOption
            .filter(_ => y >= 1900 && y <= 9999)
            .toRight(r.invalid("unrepresentable pivot date"))
        yield v(fmt.format(dt), 8)
      case 26 => r.int(at).map(n => v(java.lang.Integer.toUnsignedString(n), 4))
      case _ => Left(r.invalid("unsupported pivot cache item"))

  def write(e: Elem): XLResult[(Int, Array[Byte])] =
    def fail(s: String) = XLError.InvalidWorkbook(s)
    val k = tags.indexOf(e.label) + 20
    val text = e.attribute("v").map(_.text)
    def encoded(f: Biff12Out => Unit) = k -> Biff12Out.encode(f)
    (e.label, text) match
      case ("m", None) => Right(encoded(_ => ()))
      case ("s", Some(s)) if s.length <= 32767 => Right(encoded(_.wideString(s)))
      case ("b", Some(s)) if Set("0", "false", "1", "true")(s) =>
        Right(encoded(_.byte(if s == "true" || s == "1" then 1 else 0)))
      case ("e", Some(s)) =>
        XlsbWriter.errorCodes
          .find(_._1.toExcel == s)
          .map((_, v) => encoded(_.byte(v)))
          .toRight(fail("unsupported pivot error"))
      case ("n", Some(s)) =>
        // Excel writes 17 significant digits (0.10000000000000001); any decimal spelling of a
        // finite binary64 value stores as that value, and reads back in its shortest form.
        Try(BigDecimal(s)).toOption
          .map(_.toDouble)
          .filter(_.isFinite)
          .map(d => encoded(_.double(d)))
          .toRight(fail("invalid pivot number"))
      case ("x", Some(s)) =>
        s.toLongOption
          .filter(i => i >= 0 && i <= 0xffffffffL)
          .map(i => encoded(_.int(i.toInt)))
          .toRight(fail("invalid pivot dictionary index"))
      case ("d", Some(s)) =>
        Try(LocalDateTime.parse(s)).toOption
          .filter(t => t.getYear >= 1900 && t.getYear <= 9999 && t.getNano == 0)
          .map(t =>
            encoded { p =>
              p.short(t.getYear); p.short(t.getMonthValue); p.byte(t.getDayOfMonth);
              p.byte(t.getHour); p.byte(t.getMinute); p.byte(t.getSecond)
            }
          )
          .toRight(fail("unrepresentable pivot datetime"))
      case _ => Left(fail("unsupported pivot cache value"))
