package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import scala.collection.mutable
import scala.util.boundary, boundary.break
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.error.{XLError, XLResult}

/** PivotParsedFormula uses cache-local PtgSxName/PName entries for field references. */
private[xlsb] object XlsbPivotFormula:
  private val origin = ARef.from0(0, 0)
  private def quoted(s: String) = "'" + s.replace("'", "''") + "'"
  private def alias(i: Int) = s"_xlPivotField_$i"
  private def walk(data: Array[Byte], encode: Boolean)(name: Int => Int): XLResult[Array[Byte]] =
    boundary:
      def bad(position: Int, why: String): Nothing =
        break(Left(XLError.ParseError(s"pivot formula at byte $position", why)))
      val in = ByteBuffer.wrap(data).order(ByteOrder.LITTLE_ENDIAN)
      if data.length < 8 then bad(0, "incomplete formula")
      val n = in.getInt(0)
      if n < 1 || n > 16384 || n != data.length - 8 || in.getInt(4 + n) != 0 then
        bad(0, "unsupported ancillary data or token length")
      val end = 4 + n
      def u8(i: Int): Int = if i >= end then bad(i, "incomplete token") else data(i) & 255
      def u16(i: Int): Int = u8(i) | (u8(i + 1) << 8)
      val body = Biff12Out.encode { out =>
        var i = 4
        while i < end do
          val span = XlsbTokenLayout.at(i, end, u8, u16, bad, bad)
          if encode && span.kind == 0x23 then
            out.byte(0x18); out.byte(0x1d); out.int(name(in.getInt(i + 1)))
          else if !encode && span.kind == 0x18 && u8(i + 1) == 0x1d then
            out.byte(0x43); out.int(name(in.getInt(i + 2)))
          else
            val allowed = span.kind match
              case k if k >= 3 && k <= 14 || k >= 18 && k <= 23 || k >= 28 && k <= 31 => true
              case 0x19 => Set(0, 16, 64)(u8(i + 1))
              case 0x21 =>
                val id = u16(i + 1); (id < 40 || id > 45) && !Set(47, 189, 195, 196, 199)(id)
              case 0x22 => val id = u16(i + 2); id < 0x8000 && id != 255 && id != 358
              case _ => false
            if !allowed then bad(i, s"unsupported pivot token ${span.tag}")
            out.bytes(java.util.Arrays.copyOfRange(data, i, span.end))
          i = span.end
      }
      if body.length > 16384 then bad(0, "pivot formula is too large")
      Right(Biff12Out.encode(o => { o.int(body.length); o.bytes(body); o.int(0) }))

  def decode(bytes: Array[Byte], fieldIds: Vector[Int], fields: Vector[String]): XLResult[String] =
    boundary:
      def bad(why: String): Nothing = break(Left(XLError.InvalidWorkbook(why)))
      val names = fieldIds.zipWithIndex
        .map((id, i) =>
          (i + 1) -> quoted(
            fields.lift(id).getOrElse(bad("invalid calculated cache field reference"))
          )
        )
        .toMap
      walk(bytes, false)(i =>
        if i >= 0 && i < fieldIds.size then i + 1 else bad("invalid pivot formula name index")
      )
        .flatMap(b => XlsbFormula.decode(b, origin, XlsbFormula.Context(names = names)))
        .flatMap {
          case XlsbFormula.Decoded.Expression(text, _) => Right(text.stripPrefix("="))
          case _ => Left(XLError.InvalidWorkbook("unsupported calculated pivot field expression"))
        }

  def encode(text: String, fields: Vector[String]): XLResult[(Array[Byte], Vector[Int])] = boundary:
    def bad(why: String): Nothing = break(Left(XLError.InvalidWorkbook(why)))
    val lookup = fields.zipWithIndex.map((s, i) => s.toUpperCase(java.util.Locale.ROOT) -> i).toMap
    val context = XlsbFormula.Context(names = fields.indices.map(i => (i + 1) -> alias(i)).toMap)
    val expression = new StringBuilder
    var i = 0
    def word(ch: Char) = ch.isLetterOrDigit || ch == '_' || ch == '.'
    while i < text.length do
      val start = i
      val ch = text(i)
      if ch == '\'' || ch == '"' then
        i += 1; val literal = new StringBuilder; var closed = false
        while i < text.length && !closed do
          val c = text(i); i += 1
          if c != ch then literal += c
          else if i < text.length && text(i) == ch then { literal += ch; i += 1 }
          else closed = true
        if !closed then bad("unterminated quoted pivot formula field or string")
        if ch == '"' then expression.append(text.substring(start, i))
        else
          expression.append(
            alias(
              lookup.getOrElse(
                literal.result().toUpperCase(java.util.Locale.ROOT),
                bad("unknown name in pivot formula")
              )
            )
          )
      else if ch.isLetter || ch == '_' then
        i += 1; while i < text.length && word(text(i)) do i += 1
        val raw = text.substring(start, i)
        val isFunction = text.view.drop(i).dropWhile(_.isWhitespace).headOption.contains('(')
        val replacement =
          if isFunction then None else lookup.get(raw.toUpperCase(java.util.Locale.ROOT))
        if replacement.isEmpty && raw.startsWith("_xlPivotField_") then bad("unknown pivot field")
        expression.append(replacement.fold(raw)(alias))
      else { expression.append(ch); i += 1 }
    val refs = mutable.LinkedHashMap.empty[Int, Int]
    XlsbFormula
      .encode(expression.result(), origin, context)
      .flatMap(b =>
        walk(b, true) { id =>
          if id <= 0 || id > fields.size then bad("pivot formula references unknown field")
          refs.getOrElseUpdate(id - 1, refs.size)
        }
      )
      .map(_ -> refs.keysIterator.toVector)
