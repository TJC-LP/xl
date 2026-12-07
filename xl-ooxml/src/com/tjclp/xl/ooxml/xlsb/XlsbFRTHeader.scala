package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import java.nio.charset.StandardCharsets
import scala.util.boundary
import scala.util.boundary.break
import cats.syntax.all.*
import com.tjclp.xl.addressing.CellRange
import com.tjclp.xl.error.{XLError, XLResult}

/**
 * Standard header used by future records of every producer (MS-XLSB §§2.1.6.1, 2.5.59–67). Source
 * offsets are relative to the record payload. A short record implies a blank header whose producer
 * data starts at byte zero.
 */
private[xl] object XlsbFRTHeader:
  final case class RangeField(
    flags: Int,
    count: Int,
    from: Int,
    until: Int,
    private val first: Int
  ):
    def ranges(r: Biff12.Record): XLResult[Vector[CellRange]] =
      (0 until count.max(0)).toVector.traverse(i => XlsbSheetObjects.range(r, first + i * 16))
  final case class FormulaField(flags: Int, parsed: Vector[Byte], from: Int, until: Int)
  final case class Header(
    flags: Int,
    refs: Vector[RangeField],
    sqrefs: Vector[RangeField],
    formulas: Vector[FormulaField],
    relId: Option[String],
    dataOffset: Int,
    private[xlsb] val dependencyEnd: Int
  )

  def read(r: Biff12.Record): XLResult[Header] = boundary:
    if r.payloadSize < 4 then
      break(Right(Header(0, Vector.empty, Vector.empty, Vector.empty, None, 0, 0)))
    def bad(reason: String): Nothing = break(Left(r.invalid(reason)))
    def ok[A](v: XLResult[A]): A = v.fold(e => break(Left(e)), identity)
    var pos = 0
    def take(n: Int): Int =
      if n < 0 || n > r.payloadSize - pos then bad("truncated future-record header")
      val start = pos; pos += n; start
    def int() = ok(r.int(take(4)))
    def count(size: Int, label: String): Int =
      val n = int(); if n < 0 || n > (r.payloadSize - pos) / size then bad(s"invalid $label count");
      n
    lazy val raw = r.payloadBytes
    def ranges(multiple: Boolean): Vector[RangeField] =
      Vector.fill(count(if multiple then 8 else 20, if multiple then "FRTSqrefs" else "FRTRefs")) {
        val from = pos; val flags = int(); val n = if multiple then int() else 1
        if n < -1 || n > (r.payloadSize - pos) / 16 then bad("invalid future range-list length")
        val first = take(n.max(0) * 16)
        RangeField(flags, n, from, pos, first)
      }
    val flags = int()
    val refs = if (flags & 1) != 0 then ranges(false) else Vector.empty
    val sqrefs = if (flags & 2) != 0 then ranges(true) else Vector.empty
    val formulas =
      if (flags & 4) == 0 then Vector.empty
      else
        Vector.fill(count(12, "FRTFormulas")) {
          val properties = int(); val from = pos; val cce = int(); val cb = int()
          if cce < 0 || cce > XlsbFormula.maxTokens || cb < 0 || (cce == 0 && cb != 0) then
            bad("invalid FRTParsedFormula size")
          val tokens = take(cce); val extra = take(cb)
          val frame = Biff12Out.encode { p =>
            p.int(cce); p.bytes(raw.slice(tokens, extra)); p.int(cb); p.bytes(raw.slice(extra, pos))
          }
          FormulaField(properties, frame.toVector, from, pos)
        }
    val dependencies = pos
    val rel = Option.when((flags & 8) != 0) {
      val at = take(2); val length = ok(r.byte(at)) | (ok(r.byte(at + 1)) << 8)
      if length < 1 || length > 255 then bad("invalid future relationship identifier length")
      val s = new String(raw, take(length * 2), length * 2, StandardCharsets.UTF_16LE)
      if s.indexOf(0) >= 0 then bad("invalid future relationship identifier")
      s
    }
    Right(Header(flags, refs, sqrefs, formulas, rel, pos, dependencies))

  /** Convert a ParsedFormula into the future-record field layout with adjacent length words. */
  private[xlsb] def formula(frame: Array[Byte]): XLResult[Array[Byte]] =
    val b = ByteBuffer.wrap(frame).order(ByteOrder.LITTLE_ENDIAN)
    if frame.length < 8 then Left(XLError.InvalidWorkbook("truncated future formula"))
    else
      val cce = b.getInt(0)
      if cce < 0 || cce > XlsbFormula.maxTokens || cce > frame.length - 8 then
        Left(XLError.InvalidWorkbook("invalid future formula token length"))
      else
        val cb = b.getInt(4 + cce)
        Either.cond(
          cb == frame.length - 8 - cce && !(cce == 0 && cb != 0),
          Biff12Out.encode { p =>
            p.int(cce); p.int(cb); p.bytes(frame.slice(4, 4 + cce)); p.bytes(frame.drop(8 + cce))
          },
          XLError.InvalidWorkbook("invalid future formula ancillary length")
        )

  /** Write the standard header for a record with an optional single location and formula. */
  def write(sqref: Option[CellRange], formula: Option[Array[Byte]]): XLResult[Array[Byte]] =
    for
      _ <- sqref.traverse(r => XlsbRuleFields.anchor(Vector(r)))
      encoded <- formula.traverse(XlsbFRTHeader.formula)
    yield Biff12Out.encode { p =>
      p.int((if sqref.isDefined then 2 else 0) | (if encoded.isDefined then 4 else 0))
      sqref.foreach { r => p.int(1); p.int(2); p.int(1); XlsbWriter.writeRange(p, r) }
      encoded.foreach { b => p.int(1); p.int(2); p.bytes(b) }
    }
