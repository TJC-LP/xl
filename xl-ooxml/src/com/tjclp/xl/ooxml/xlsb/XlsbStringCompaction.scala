package com.tjclp.xl.ooxml.xlsb

import java.io.ByteArrayOutputStream
import java.nio.{ByteBuffer, ByteOrder}
import scala.collection.mutable
import com.tjclp.xl.error.{XLError, XLResult}

/**
 * Remove unused SST items only when keeping them would violate cstUnique <= cstTotal. Remapping
 * fixed-width BrtCellIsst indices leaves every worksheet byte offset stable.
 */
private[xl] object XlsbStringCompaction:
  final case class Consumer(path: String, bytes: Array[Byte], revisionLog: Boolean)

  private def visit(c: Consumer)(f: (Int, Int) => XLResult[Unit]): XLResult[Unit] =
    var grid = c.revisionLog
    var extensions = List.empty[Int]
    Biff12.foldFrames(c.path, c.bytes, ()) { (_, r) =>
      r.kind match
        case 35 | 37 => extensions = (r.kind + 1) :: extensions; Right(())
        case 36 | 38 =>
          extensions match
            case end :: rest if end == r.kind => extensions = rest; Right(())
            case _ => Left(r.invalid("mismatched extension envelope"))
        case _ if extensions.nonEmpty => Right(())
        case 145 => grid = true; Right(())
        case 146 => grid = false; Right(())
        case 7 | 18 if grid =>
          val pos = if r.kind == 7 then 8 else 4
          r.int(pos).flatMap(i => f(i, r.payloadOffset + pos))
        case _ => Right(())
    }

  def references(c: Consumer): XLResult[Int] =
    var total = 0
    visit(c)((_, _) => { total += 1; Right(()) }).map(_ => total)

  def apply(
    path: String,
    source: Array[Byte],
    newTotal: Int,
    consumers: Vector[Consumer]
  ): XLResult[Map[String, Array[Byte]]] =
    val used = mutable.BitSet.empty
    val items = Vector.newBuilder[Biff12.Record]
    var header = Option.empty[Biff12.Record]
    for
      _ <- Biff12.fold(path, source, 159, 160, ()) { (_, r) =>
        if r.kind == 19 then items += r
        if r.kind == 159 then header = Some(r)
        Right(())
      }
      original = items.result()
      _ <- consumers.foldLeft[XLResult[Unit]](Right(())) { (acc, c) =>
        acc.flatMap(_ =>
          visit(c) { (id, _) =>
            if id < 0 || id >= original.size then
              Left(XLError.ParseError(c.path, s"missing shared string $id"))
            else { used += id; Right(()) }
          }
        )
      }
      _ <- Either.cond(
        newTotal >= used.size,
        (),
        XLError.ParseError(path, "shared-string count is below the number of referenced items")
      )
      begin <- header.toRight(XLError.ParseError(path, "missing SST header"))
      _ <- begin.int(4)
      ids = used.iterator.zipWithIndex.toMap
      updated <- consumers.foldLeft[XLResult[Map[String, Array[Byte]]]](Right(Map.empty)) {
        (acc, c) =>
          acc.flatMap { edits =>
            var copy = Option.empty[Array[Byte]]
            visit(c) { (old, at) =>
              val id = ids.getOrElse(old, old)
              if id != old then
                val bytes = copy.getOrElse { val b = c.bytes.clone(); copy = Some(b); b }
                ByteBuffer.wrap(bytes).order(ByteOrder.LITTLE_ENDIAN).putInt(at, id)
              Right(())
            }.map(_ => copy.fold(edits)(b => edits.updated(c.path, b)))
          }
      }
    yield
      val result = new ByteArrayOutputStream(source.length)
      val data = source.clone()
      val h = ByteBuffer.wrap(data).order(ByteOrder.LITTLE_ENDIAN)
      h.putInt(begin.payloadOffset, newTotal)
      h.putInt(begin.payloadOffset + 4, used.size)
      val last = original.zipWithIndex.foldLeft(0) { case (cursor, (r, i)) =>
        if used(i) then cursor
        else { result.write(data, cursor, r.frameOffset - cursor); r.endOffset }
      }
      result.write(data, last, data.length - last)
      updated.updated(path, result.toByteArray)
