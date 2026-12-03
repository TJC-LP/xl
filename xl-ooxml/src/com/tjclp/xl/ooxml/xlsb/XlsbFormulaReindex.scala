package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import scala.collection.mutable
import scala.util.boundary
import scala.util.boundary.break
import com.tjclp.xl.error.{XLError, XLResult}

/**
 * Remap workbook name and supporting-link indices directly inside MS-XLSB parsed formulas. Absence
 * from a map preserves the original ID. None records deletion. Token classes, layout hints,
 * compiler attributes and the ancillary stream survive intact for all unaffected tokens.
 */
private[xl] object XlsbFormulaReindex:
  private final case class Token(start: Int, end: Int, replacement: Option[Array[Byte]])

  /** Origin/field are relative to the containing token. Delta is the PtgAttrGoTo one-byte bias. */
  private final case class Jump(token: Int, field: Int, origin: Int, target: Int, delta: Int)

  /**
   * Resident table IDs and the selected zero-based column ordinals in a cell, name, shared or array
   * formula. None selects all columns. Caller scans group definitions as well as PtgExp members. A
   * foreign/invalid table operand has no dependency on a resident table.
   */
  def tableReferences(frame: Array[Byte]): XLResult[Vector[(Int, Option[(Int, Int)])]] = boundary:
    def bad(at: Int, reason: String): Nothing =
      break(Left(XLError.ParseError(s"binary formula byte $at", reason)))
    def unsupported(at: Int, reason: String): Nothing = break(
      Left(
        XLError.UnsupportedCapability(
          "inspect binary table references",
          reason,
          s"source token at byte $at"
        )
      )
    )
    if frame.length < 8 then bad(0, "truncated parsed formula")
    val in = ByteBuffer.wrap(frame).order(ByteOrder.LITTLE_ENDIAN)
    val n = in.getInt(0)
    if n < 0 || n > XlsbFormula.maxTokens || n > frame.length - 8 || in.getInt(
        4 + n
      ) != frame.length - 8 - n
    then bad(0, "invalid parsed formula lengths")
    val last = 4 + n
    def u8(at: Int): Int = if at < last then frame(at) & 255 else bad(at, "truncated token")
    def u16(at: Int): Int =
      if at <= last - 2 then in.getShort(at) & 65535 else bad(at, "truncated token")
    val refs = Vector.newBuilder[(Int, Option[(Int, Int)])]
    var pos = 4
    while pos < last do
      val t = XlsbTokenLayout.at(pos, last, u8, u16, bad, unsupported)
      if t.kind == 0x18 && u8(pos + 1) == 0x19 then
        val flags = u16(pos + 4)
        if (flags & 0x3000) == 0 then
          val first = u16(pos + 10)
          val cols = flags & 3 match
            case 0 => None
            case 1 => Some(first -> first)
            case 2 => Some(first -> u16(pos + 12))
            case _ => bad(pos, "invalid table column selector")
          refs += in.getInt(pos + 6) -> cols
      pos = t.end
    Right(refs.result())

  def rewrite(
    frame: Array[Byte],
    names: Map[Int, Option[Int]],
    xtis: Map[Int, Option[Int]] = Map.empty,
    localNameXtis: Set[Int] = Set.empty
  ): XLResult[Array[Byte]] = boundary:
    val nameEdits = names.filter((i, n) => !n.contains(i))
    val xtiEdits = xtis.filter((i, n) => !n.contains(i))
    if nameEdits.isEmpty && xtiEdits.isEmpty then break(Right(frame.clone()))
    def invalid(at: Int, msg: String): Nothing =
      break(Left(XLError.ParseError(s"binary formula byte $at", msg)))
    def unsupported(at: Int, msg: String): Nothing = break(
      Left(
        XLError.UnsupportedCapability(
          "rewrite binary formula indices",
          msg,
          s"record at byte $at must be retained"
        )
      )
    )
    if nameEdits.exists((i, n) => i <= 0 || n.exists(_ <= 0)) || xtiEdits.exists((i, n) =>
        i < 0 || i > 65535 || n.exists(k => k < 0 || k > 65535)
      )
    then invalid(0, "invalid one-based name or zero-based XTI mapping")
    if frame.length < 8 then invalid(0, "truncated parsed formula")
    val in = ByteBuffer.wrap(frame).order(ByteOrder.LITTLE_ENDIAN)
    val cce = in.getInt(0)
    if cce < 0 || cce > XlsbFormula.maxTokens || cce > frame.length - 8 then
      invalid(0, "invalid token length")
    val last = 4 + cce
    if in.getInt(last) != frame.length - last - 4 then
      invalid(last, "invalid ancillary-data length")
    val tokens = mutable.ArrayBuffer.empty[Token]
    val jumps = mutable.ArrayBuffer.empty[Jump]
    var pos = 4
    def u8(at: Int): Int =
      if at >= last then invalid(at, "truncated token")
      frame(at) & 255
    def u16(at: Int): Int =
      if at > last - 2 then invalid(at, "truncated token")
      in.getShort(at) & 0xffff
    def i32(at: Int): Int =
      if at > last - 4 then invalid(at, "truncated token")
      in.getInt(at)
    def errorRef(tag: Int, area: Boolean): Array[Byte] =
      val reserved = if area then 12 else 6
      ((tag & 0x60) | (if area then 0x0b else 0x0a)).toByte +: new Array[Byte](reserved)
    def deletedName(tag: Int): Array[Byte] =
      if (tag & 0x60) == 0x20 then errorRef(tag, false) else Array[Byte](0x1c, 0x1d)
    while pos < last do
      val XlsbTokenLayout.Span(tag, kind, end) =
        XlsbTokenLayout.at(pos, last, u8, u16, invalid, unsupported)
      def copyToken() = java.util.Arrays.copyOfRange(frame, pos, end)
      def setShort(b: Array[Byte], off: Int, value: Int): Unit =
        ByteBuffer.wrap(b).order(ByteOrder.LITTLE_ENDIAN).putShort(off, value.toShort); ()
      def setInt(b: Array[Byte], off: Int, value: Int): Unit =
        ByteBuffer.wrap(b).order(ByteOrder.LITTLE_ENDIAN).putInt(off, value); ()
      val updated: Option[Array[Byte]] = kind match
        case 0x23 =>
          nameEdits.get(i32(pos + 1)).map {
            case Some(i) => val b = copyToken(); setInt(b, 1, i); b
            case None => deletedName(tag)
          }
        case 0x39 =>
          val oldXti = u16(pos + 1)
          val xti = xtiEdits.get(oldXti)
          val name = Option.when(localNameXtis(oldXti))(nameEdits.get(i32(pos + 3))).flatten
          if xti.contains(None) || name.contains(None) then Some(deletedName(tag))
          else
            Option.when(xti.nonEmpty || name.nonEmpty) {
              val b = copyToken()
              xti.flatten.foreach(setShort(b, 1, _)); name.flatten.foreach(setInt(b, 3, _)); b
            }
        case 0x3a | 0x3b | 0x3c | 0x3d =>
          xtiEdits.get(u16(pos + 1)).map {
            case Some(i) => val b = copyToken(); setShort(b, 1, i); b
            case None => errorRef(tag, (kind & 1) != 0)
          }
        case 0x18 if u8(pos + 1) == 0x19 =>
          xtiEdits.get(u16(pos + 2)).map {
            case Some(i) => val b = copyToken(); setShort(b, 2, i); b
            case None => unsupported(pos, "deleting the source of a structured table reference")
          }
        case _ => None
      val index = tokens.length
      def jump(field: Int, origin: Int, delta: Int): Unit =
        jumps += Jump(index, field, origin, pos + origin + u16(pos + field) + delta, delta)
      kind match
        case 0x19 =>
          u8(pos + 1) match
            case 2 | 128 => jump(2, 4, 0)
            case 8 => jump(2, 4, 1)
            case 4 => (0 to u16(pos + 2)).foreach(i => jump(4 + i * 2, 4, 0))
            case _ => ()
        case 0x29 => jump(1, 3, 0)
        case 0x26 | 0x27 | 0x28 => jump(5, 7, 0)
        case _ => ()
      tokens += Token(pos, end, updated)
      pos = end
    if !tokens.exists(_.replacement.nonEmpty) then break(Right(frame.clone()))
    val resized = tokens.exists(t => t.replacement.exists(_.length != t.end - t.start))
    val newStarts = mutable.Map.empty[Int, Int]
    var newEnd = 4
    tokens.foreach { t =>
      newStarts.update(t.start, newEnd)
      newEnd += t.replacement.fold(t.end - t.start)(_.length)
    }
    newStarts.update(last, newEnd)
    val newCce = newEnd - 4
    if newCce > XlsbFormula.maxTokens then
      invalid(0, "rewritten formula exceeds the BIFF12 token limit")
    val bytes = new Array[Byte](newEnd + frame.length - last)
    val out = ByteBuffer.wrap(bytes).order(ByteOrder.LITTLE_ENDIAN)
    out.putInt(newCce)
    tokens.foreach { t =>
      t.replacement match
        case Some(b) => out.put(b)
        case None => out.put(frame, t.start, t.end - t.start)
    }
    out.put(frame, last, frame.length - last)
    if resized then
      jumps.foreach { j =>
        val newToken = newStarts(tokens(j.token).start)
        val target = newStarts.getOrElse(
          j.target,
          invalid(tokens(j.token).start, "jump does not target a token boundary")
        )
        val distance = target - newToken - j.origin - j.delta
        if distance < 0 || distance > 65535 then
          invalid(tokens(j.token).start, "invalid rewritten jump distance")
        out.putShort(newToken + j.field, distance.toShort)
      }
    Right(bytes)
