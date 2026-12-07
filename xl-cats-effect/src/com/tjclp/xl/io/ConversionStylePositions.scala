package com.tjclp.xl.io

import java.io.ByteArrayOutputStream
import java.nio.{ByteBuffer, ByteOrder}
import scala.collection.mutable
import scala.util.boundary, boundary.break
import scala.xml.{Elem, Node, Null, UnprefixedAttribute}

import com.tjclp.xl.addressing.{ARef, Column, Row}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.xlsb.{Biff12, Biff12Out}

/**
 * Preserve which named style a cell selected even if its visible formatting is identical to another
 * style. Source coordinates stay stable because all edits were staged first.
 */
private[io] final class ConversionStylePositions:
  private val explicit = mutable.Map.empty[ARef, Int]
  private val rows = mutable.Map.empty[Int, (Int, Boolean)]
  private val cols = Array.fill(Column.MaxIndex0 + 1)(-1)

  private def sourceCell(row: Int, col: Int): Option[Int] = explicit
    .get(ARef.from0(col, row))
    .orElse(rows.get(row).collect { case (id, true) => id })
    .orElse(Option.when(cols(col) >= 0)(cols(col)))

  private def colSpans(start: Int, end: Int): Vector[(Int, Int, Option[Int])] =
    val result = Vector.newBuilder[(Int, Int, Option[Int])]
    var first = start
    var c = start + 1
    while c <= end do
      if cols(c) != cols(first) then
        result += ((first, c - 1, Option.when(cols(first) >= 0)(cols(first))))
        first = c
      c += 1
    result += ((first, end, Option.when(cols(first) >= 0)(cols(first))))
    result.result()

  private def checkGrid(row: Int, col: Int): Boolean =
    row >= 0 && row <= Row.MaxIndex0 && col >= 0 && col <= Column.MaxIndex0

  private def xmlWalk(root: Elem, writing: Boolean, remap: Map[Int, Int]): XLResult[Elem] =
    boundary:
      def fail(msg: String): Nothing = break(Left(XLError.StyleError(msg)))
      def num(n: Node, k: String): Option[Int] =
        n.attribute(k).map(a => a.text.toIntOption.getOrElse(fail(s"invalid worksheet $k")))
      def put(n: Elem, k: String, i: Int) = n % new UnprefixedAttribute(k, i.toString, Null)
      def xf(i: Int) = remap.getOrElse(i, fail(s"missing converted cell XF $i"))
      var previousRow = -1
      Right(root.copy(child = root.child.map {
        case data: Elem if data.label == "sheetData" =>
          data.copy(child = data.child.map {
            case r: Elem if r.label == "row" =>
              val row = num(r, "r").fold(previousRow + 1)(_ - 1)
              if !checkGrid(row, 0) then fail("invalid worksheet row")
              previousRow = row
              if !writing then
                num(r, "s").foreach(i =>
                  rows.update(
                    row,
                    xf(i) -> r.attribute("customFormat").exists(v => Set("1", "true")(v.text))
                  )
                )
              var previousCol = -1
              val children = r.child.map {
                case c: Elem if c.label == "c" =>
                  val ref = c
                    .attribute("r")
                    .map(a => ARef.parse(a.text).fold(fail, identity))
                    .getOrElse(ARef.from0(previousCol + 1, row))
                  val col = ref.col.index0
                  if !checkGrid(row, col) || ref.row.index0 != row then
                    fail("invalid worksheet cell address")
                  previousCol = col
                  if writing then sourceCell(row, col).fold(c)(id => put(c, "s", id))
                  else { num(c, "s").foreach(i => explicit.update(ref, xf(i))); c }
                case n => n
              }
              val updated = r.copy(child = children)
              if writing then
                rows.get(row).fold(updated) { (id, on) =>
                  put(put(updated, "s", id), "customFormat", if on then 1 else 0)
                }
              else updated
            case n => n
          })
        case container: Elem if container.label == "cols" =>
          container.copy(child = container.child.flatMap {
            case c: Elem if c.label == "col" =>
              val start = num(c, "min").getOrElse(fail("missing column start")) - 1
              val end = num(c, "max").getOrElse(fail("missing column end")) - 1
              if !checkGrid(0, start) || !checkGrid(0, end) || end < start then
                fail("invalid column span")
              if writing then
                colSpans(start, end).map { (s, e, style) =>
                  val col = put(put(c, "min", s + 1), "max", e + 1)
                  style.fold(col)(id => put(col, "style", id))
                }
              else {
                num(c, "style").foreach(i => java.util.Arrays.fill(cols, start, end + 1, xf(i)));
                Vector(c)
              }
            case n => Vector(n)
          })
        case n => n
      }))

  def captureXml(root: Elem, map: Map[Int, Int]): XLResult[Unit] =
    xmlWalk(root, false, map).map(_ => ())
  def applyXml(root: Elem): XLResult[Elem] = xmlWalk(root, true, Map.empty)

  private def binaryWalk(
    path: String,
    raw: Array[Byte],
    writing: Boolean,
    remap: Map[Int, Int]
  ): XLResult[Array[Byte]] = boundary:
    val out = new ByteArrayOutputStream()
    var row = -1
    var col = -1
    var cells = false
    var depth = 0
    def xf(i: Int) =
      remap.getOrElse(i, break(Left(XLError.StyleError(s"$path has unmapped cell XF $i"))))
    Biff12
      .foldFrames(path, raw, ()) { (_, r) =>
        def integer(at: Int) = r.int(at).fold(e => break(Left(e)), identity)
        def byte(at: Int) = r.byte(at).fold(e => break(Left(e)), identity)
        def keep(): Unit =
          if writing then out.write(raw, r.frameOffset, r.endOffset - r.frameOffset)
        def changed(f: ByteBuffer => Unit): Unit =
          val p = r.payloadBytes
          f(ByteBuffer.wrap(p).order(ByteOrder.LITTLE_ENDIAN))
          out.write(Biff12Out.encode(_.record(r.kind, p)))
        r.kind match
          case 35 | 37 => depth += 1; keep()
          case 36 | 38 => depth -= 1; keep()
          case _ if depth != 0 => keep()
          case 145 => cells = true; keep()
          case 146 => cells = false; keep()
          case 0 if cells =>
            row = integer(0); col = -1
            if !checkGrid(row, 0) then break(Left(r.invalid("invalid row")))
            val flags = byte(10) | (byte(11) << 8)
            if writing then
              rows.get(row).fold(keep()) { (id, enabled) =>
                changed { p =>
                  p.putInt(4, id);
                  p.putShort(10, ((flags & ~0x4000) | (if enabled then 0x4000 else 0)).toShort); ()
                }
              }
            else if (flags & 0x4000) != 0 then rows.update(row, xf(integer(4)) -> true)
          case k if cells && ((k >= 1 && k <= 18) || k == 62) =>
            val short = k >= 12 && k <= 18
            col = if short then col + 1 else integer(0)
            if !checkGrid(row, col) then break(Left(r.invalid("invalid cell coordinate")))
            val at = if short then 0 else 4
            val data = integer(at)
            if writing then
              sourceCell(row, col).fold(keep())(id =>
                changed { p => p.putInt(at, (data & 0xff000000) | id); () }
              )
            else explicit.update(ARef.from0(col, row), xf(data & 0xffffff))
          case 60 =>
            val first = integer(0); val end = integer(4)
            if !checkGrid(0, first) || !checkGrid(0, end) || end < first then
              break(Left(r.invalid("invalid column span")))
            if writing then
              colSpans(first, end).foreach { (s, e, style) =>
                changed { p =>
                  p.putInt(0, s); p.putInt(4, e); style.foreach(i => p.putInt(12, i)); ()
                }
              }
            else java.util.Arrays.fill(cols, first, end + 1, xf(integer(12)))
          case _ => keep()
        Right(())
      }
      .map(_ => out.toByteArray)

  def captureBinary(path: String, raw: Array[Byte], remap: Map[Int, Int]): XLResult[Unit] =
    binaryWalk(path, raw, false, remap).map(_ => ())
  def applyBinary(path: String, raw: Array[Byte]): XLResult[Array[Byte]] =
    binaryWalk(path, raw, true, Map.empty)
