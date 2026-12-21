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

  private def uidTriple(records: Vector[Biff12.Record]): Boolean = records match
    case Vector(begin, id, end)
        if begin.kind == 37 && id.kind == 3072 && id.payloadSize == 16 && end.kind == 38 && end.payloadSize == 0 =>
      Biff12.readExtension(begin).toOption.exists(_.includesExcel)
    case _ => false

  /**
   * An ACUID attaches a GUID to its following worksheet object. Identical record IDs under another
   * producer and AC blocks with additional payloads have different semantics.
   */
  def onlyUid(path: String, bytes: Array[Byte]): XLResult[Boolean] =
    if bytes.isEmpty then Right(false)
    else
      Biff12
        .foldFrames(path, bytes, Vector.empty[Biff12.Record])((found, r) =>
          Right(if found.size < 4 then found :+ r else found)
        )
        .map(uidTriple)

  final class SheetRecords(val records: Vector[Biff12.Record], val tail: Int, source: Array[Byte]):
    private lazy val previousEnd = records.iterator
      .zip(records.iterator.drop(1))
      .map((a, b) => b.frameOffset -> a.endOffset)
      .toMap

    /** Keep an immediately preceding ACUID with its following owner when inserting or deleting. */
    def startIncludingUid(r: Biff12.Record): Int =
      val at = r.frameOffset
      if at < 2 || source(at - 2) != 38 || source(at - 1) != 0 then at
      else
        val prev = previousEnd.getOrElse(at, at)
        val gap = java.util.Arrays.copyOfRange(source, prev, at)
        Biff12
          .foldFrames("worksheet extension", gap, Vector.empty[Biff12.Record])((v, x) =>
            Right((v :+ x).takeRight(3))
          )
          .toOption
          .flatMap {
            case records @ Vector(a, b, c) if uidTriple(records) =>
              Some(prev + a.frameOffset)
            case _ => None
          }
          .getOrElse(at)

    def all(id: Int): Vector[Biff12.Record] = records.filter(_.kind == id)
    def first(id: Int): Option[Biff12.Record] = records.find(_.kind == id)
    def after(r: Biff12.Record, id: Int): Option[Biff12.Record] =
      records.find(x => x.kind == id && x.frameOffset >= r.endOffset)
    def insertion(id: Int, bytes: Array[Byte]): Patch =
      val rank = order.getOrElse(id, Int.MaxValue)
      val pos = records
        .find(r => r.kind != 130 && order.get(r.kind).exists(_ > rank))
        .fold(tail)(startIncludingUid)
      Patch(pos, pos, bytes, rank)
    def range(id: Int, end: Int): Option[(Int, Int)] =
      for
        from <- first(id)
        to <- after(from, end)
      yield from.frameOffset -> to.endOffset

  /**
   * Saved worksheet views have their own print records. Keep both collection boundaries so
   * insertions can precede the whole collection or follow its end, but never select a child.
   * Biff12.fold already skips extension payloads, including any coincident boundary IDs.
   */
  def foldOutsideViews[A](path: String, bytes: Array[Byte], initial: A)(
    consume: (A, Biff12.Record) => XLResult[A]
  ): XLResult[A] =
    // A local flag avoids allocating an additional state tuple for every worksheet cell.
    var inViews = false
    Biff12.fold(path, bytes, 129, 130, initial) { (state, r) =>
      r.kind match
        case 422 if inViews => Left(r.invalid("nested custom view collection"))
        case 422 =>
          inViews = true
          consume(state, r)
        case 425 if !inViews => Left(r.invalid("unexpected custom view collection end"))
        case 425 =>
          inViews = false
          consume(state, r)
        case 130 if inViews => Left(r.invalid("unterminated custom view collection"))
        case _ if inViews => Right(state)
        case _ => consume(state, r)
    }

  def collect(path: String, bytes: Array[Byte]): XLResult[SheetRecords] =
    // Keeping every BrtRowHdr or scalar cell would make a view edit scale in heap with row count.
    val entries = Vector.newBuilder[Biff12.Record]
    foldOutsideViews(path, bytes, false) { (inCells, r) =>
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
          .map(last => new SheetRecords(records, last.endOffset, bytes))
      }
