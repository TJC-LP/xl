package com.tjclp.xl.ooxml.xlsb

import java.io.ByteArrayOutputStream
import java.nio.{ByteBuffer, ByteOrder}

import com.tjclp.xl.error.{XLError, XLResult}

/**
 * Raw, non-overlapping replacements in a single worksheet. Track physical source offsets while
 * skipping extension blocks, so future records reusing a base record ID remain uninterpreted.
 */
private[xlsb] object XlsbWorksheetSpans:
  final case class Patch(from: Int, until: Int, bytes: Array[Byte], rank: Int = 0)

  def render(path: String, source: Array[Byte], patches: Vector[Patch]): XLResult[Array[Byte]] =
    val sorted = patches.sortBy(p => (p.from, p.until, p.rank))
    val out = new ByteArrayOutputStream()
    sorted
      .foldLeft[XLResult[Int]](Right(0)) { (last, p) =>
        last.flatMap { begin =>
          if begin > p.from || p.from > p.until || p.until > source.length then
            Left(XLError.ParseError(path, s"overlapping or invalid edit at ${p.from}"))
          else
            out.write(source, begin, p.from - begin)
            out.write(p.bytes, 0, p.bytes.length)
            Right(p.until)
        }
      }
      .map { end =>
        out.write(source, end, source.length - end)
        out.toByteArray
      }

  def frame(r: Biff12.Record, payload: Array[Byte]): Patch =
    Patch(r.frameOffset, r.endOffset, Biff12Out.encode(_.record(r.kind, payload)))

  def le(bytes: Array[Byte]): ByteBuffer = ByteBuffer.wrap(bytes).order(ByteOrder.LITTLE_ENDIAN)

  /** Ordering of top-level worksheet productions following MS-XLSB §2.1.7.62. */
  private val order = Vector(129, 147, 148, 133, 485, 390, 145, 146, 663, 678, 535, 680, 536, 500,
    161, 530, 495, 422, 177, 537, 461, 573, 494, 477, 476, 478, 479, 392, 394, 625, 605, 648, 594,
    550, 551, 552, 562, 638, 643, 554, 660, 130).zipWithIndex.toMap

  final class SheetRecords(val records: Vector[Biff12.Record], val tail: Int):
    def all(id: Int): Vector[Biff12.Record] = records.filter(_.kind == id)
    def first(id: Int): Option[Biff12.Record] = records.find(_.kind == id)
    def after(r: Biff12.Record, id: Int): Option[Biff12.Record] =
      records.find(x => x.kind == id && x.frameOffset >= r.endOffset)
    def insertion(id: Int, bytes: Array[Byte]): Patch =
      val rank = order.getOrElse(id, Int.MaxValue)
      val pos = records
        .find(r => r.kind != 130 && order.get(r.kind).exists(_ > rank))
        .fold(tail)(_.frameOffset)
      Patch(pos, pos, bytes, rank)
    def range(id: Int, end: Int): Option[(Int, Int)] =
      for
        from <- first(id)
        to <- after(from, end)
      yield from.frameOffset -> to.endOffset

  def collect(path: String, bytes: Array[Byte]): XLResult[SheetRecords] =
    // Keeping every BrtRowHdr or scalar cell would make a view edit scale in heap with row count.
    val entries = Vector.newBuilder[Biff12.Record]
    Biff12
      .fold(path, bytes, 129, 130, false) { (inCells, r) =>
        if !inCells || r.kind == 146 then entries += r
        Right(if r.kind == 145 then true else if r.kind == 146 then false else inCells)
      }
      .flatMap { _ =>
        val records = entries.result()
        // Optional trailing FRT/AC blocks precede BrtEndSheet and follow ordinary worksheet parts.
        // Insertions after the last ordinary production must precede those extension frames.
        records
          .dropRight(1)
          .lastOption
          .toRight(XLError.ParseError(path, "empty worksheet"))
          .map(last => new SheetRecords(records, last.endOffset))
      }
